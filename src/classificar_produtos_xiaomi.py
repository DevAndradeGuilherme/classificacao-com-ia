from __future__ import annotations

import json
import logging
import os
import re
import time
import unicodedata
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd
from dotenv import load_dotenv
from rapidfuzz import fuzz, process
from tqdm import tqdm

try:
    from litellm import completion
except ImportError:
    completion = None

CAMINHO_CSV = "produtos.csv"
CAMINHO_TXT_GRUPOS = "grupos_subgrupos.txt"

ARQUIVO_FILTRADOS = "produtos_filtrados_2025.xlsx"
ARQUIVO_SAIDA = "produtos_categorizados_xiaomi.xlsx"
ARQUIVO_ESTRUTURA_JSON = "estrutura_grupos_extraida.json"
ARQUIVO_GRUPOS_TXT = "grupos_subgrupos_extraidos.txt"
ARQUIVO_CACHE = "cache_classificacoes.json"
ARQUIVO_LOG = "log_classificacao.txt"
ARQUIVO_USO_TOKENS = "uso_tokens_xiaomi.json"

# True = Classificação por IA ativa
# False = Classificação por IA desativada

USAR_IA = True
BASE_URL_IA = "https://api.xiaomimimo.com/v1"
MODELO_IA = "xiaomi_mimo/mimo-v2-flash"

VARIAVEL_API_KEY = "XIAOMI_MIMO_API_KEY"

ANO_MINIMO_VENDA = 2025
CONFIANCA_MINIMA = 70

# True = envia todas as categorias oficiais para a IA.
# False = envia somente candidatos parecidos para economizar tokens.

ENVIAR_ESTRUTURA_COMPLETA_IA = False
MAX_CANDIDATOS_IA = 80

# Quantidade de produtos processados antes de salvar o cache parcial.
SALVAR_CACHE_A_CADA = 20

TENTATIVAS_API = 3
TEMPO_ESPERA_API_SEG = 2
TIMEOUT_API_SEG = 90

ENCODINGS_CANDIDATOS = ["utf-8-sig", "utf-8", "latin1", "cp1252"]

def configurar_logging() -> None:
    logging.basicConfig(
        filename=ARQUIVO_LOG,
        level=logging.INFO,
        format="%(asctime)s | %(levelname)s | %(message)s",
        encoding="utf-8",
    )

    console = logging.StreamHandler()
    console.setLevel(logging.INFO)
    console.setFormatter(logging.Formatter("%(levelname)s | %(message)s"))
    logging.getLogger().addHandler(console)

def limpar_espacos(texto: Any) -> str:
    if texto is None:
        return ""
    texto = str(texto).replace("\ufeff", "").strip()
    texto = re.sub(r"\s+", " ", texto)
    return texto


def remover_acentos(texto: str) -> str:
    texto = unicodedata.normalize("NFD", texto)
    return "".join(ch for ch in texto if unicodedata.category(ch) != "Mn")


def normalizar_texto(texto: Any) -> str:
    texto = limpar_espacos(texto)
    texto = remover_acentos(texto)
    texto = texto.upper()
    texto = re.sub(r"[^A-Z0-9/\s-]", " ", texto)
    texto = re.sub(r"\s+", " ", texto).strip()
    return texto


def valor_vazio(valor: Any) -> bool:
    if valor is None:
        return True
    if pd.isna(valor):
        return True
    return str(valor).strip() == ""


def chave_cache_produto(produto_consolidado: str) -> str:
    return normalizar_texto(produto_consolidado)

def ler_csv_com_encoding(caminho: str) -> pd.DataFrame:
    caminho_path = Path(caminho)

    if not caminho_path.exists():
        raise FileNotFoundError(f"CSV não encontrado: {caminho}")

    ultimo_erro: Optional[Exception] = None

    for encoding in ENCODINGS_CANDIDATOS:
        try:
            df = pd.read_csv(
                caminho_path,
                sep=";",
                dtype=str,
                encoding=encoding,
                engine="python",
                keep_default_na=False,
            )
            logging.info("CSV lido com encoding %s", encoding)
            return df
        except Exception as erro:
            ultimo_erro = erro
            logging.warning("Falha ao ler CSV com encoding %s: %s", encoding, erro)

    raise RuntimeError(f"Erro ao ler o CSV. Último erro: {ultimo_erro}")


def remover_colunas_vazias_sem_nome(df: pd.DataFrame) -> pd.DataFrame:

    colunas_remover = []

    for coluna in df.columns:
        nome = str(coluna).strip()
        if nome.startswith("Unnamed") or nome == "":
            serie = df[coluna].astype(str).str.strip()
            if serie.eq("").all():
                colunas_remover.append(coluna)

    if colunas_remover:
        df = df.drop(columns=colunas_remover)

    return df


def validar_colunas_obrigatorias(df: pd.DataFrame) -> None:
    colunas = set(df.columns)

    if "Descrição" not in colunas:
        raise ValueError('Coluna obrigatória ausente: "Descrição"')

    if "Dat.Ult.Venda" not in colunas:
        raise ValueError('Coluna obrigatória ausente: "Dat.Ult.Venda"')


def filtrar_produtos_com_venda(df: pd.DataFrame) -> pd.DataFrame:
    validar_colunas_obrigatorias(df)

    df = df.copy()
    df["_DatUltVendaConvertida"] = pd.to_datetime(
        df["Dat.Ult.Venda"],
        format="%d/%m/%Y %H:%M:%S",
        errors="coerce",
        dayfirst=True,
    )

    mascara = (
        df["_DatUltVendaConvertida"].notna()
        & (df["_DatUltVendaConvertida"].dt.year >= ANO_MINIMO_VENDA)
    )

    filtrado = df.loc[mascara].copy()

    logging.info(
        "Produtos totais: %s | Produtos filtrados com venda >= %s: %s",
        len(df),
        ANO_MINIMO_VENDA,
        len(filtrado),
    )

    return filtrado


def montar_produto_consolidado(row: pd.Series) -> str:
    descricao = limpar_espacos(row.get("Descrição", ""))
    variedade = limpar_espacos(row.get("Variedade", ""))

    partes = [descricao]
    if variedade:
        partes.append(variedade)

    return limpar_espacos(" ".join(partes))

def ler_texto_com_encoding(caminho: str) -> str:
    caminho_path = Path(caminho)

    if not caminho_path.exists():
        raise FileNotFoundError(f"TXT de grupos não encontrado: {caminho}")

    ultimo_erro: Optional[Exception] = None

    for encoding in ENCODINGS_CANDIDATOS:
        try:
            texto = caminho_path.read_text(encoding=encoding)
            logging.info("TXT de grupos lido com encoding %s", encoding)
            return texto
        except Exception as erro:
            ultimo_erro = erro
            logging.warning("Falha ao ler TXT com encoding %s: %s", encoding, erro)

    raise RuntimeError(f"Erro ao ler o TXT de grupos. Último erro: {ultimo_erro}")


def linha_de_cabecalho_ou_rodape(linha: str) -> bool:
    normalizada = normalizar_texto(linha)

    if not normalizada:
        return True

    padroes = [
        "DIVISOES MERCADOLOGICAS",
        "DIVISOES MERCADOLOGICA",
        "LOGUS ERP",
        "PAGINA",
    ]

    if any(padrao in normalizada for padrao in padroes):
        return True

    if re.search(r"\bP[ÁA]GINA\s+\d+\s*/\s*\d+", linha, flags=re.IGNORECASE):
        return True

    return False


def categoria_invalida(valor: str, nivel: str) -> bool:
    bruto = limpar_espacos(valor)
    normalizado = normalizar_texto(bruto)

    if not normalizado:
        return True

    if re.fullmatch(r"\*+", bruto):
        return True

    placeholders = {
        "X",
        "XX",
        "XXX",
        "XXXX",
        "XXXXX",
        "XXXXXX",
        "XXXXXXX",
        "XXXXXXXX",
        "XXXXXXXXX",
        "XXXXXXXXXX",
        "XXXXXXXXXXX",
        "XXXXXSSS",
    }

    if normalizado in placeholders:
        return True

    # B como grupo/subgrupo genérico não é útil.
    if nivel in {"grupo", "subgrupo"} and normalizado == "B":
        return True

    categorias_tecnicas = {
        "EX",
        "BLOQUEAR",
        "PRODUTOS EXCLUIDOS",
        "PRODUTOS EXCLUÍDOS",
        "CG_INICIAL",
        "CG INICIAL",
    }

    if normalizado in {normalizar_texto(x) for x in categorias_tecnicas}:
        return True

    return False


def extrair_valor_por_prefixo(linha: str) -> Tuple[Optional[str], Optional[str]]:
    padroes = [
        ("departamento", r"^\s*Departamento\s*:\s*(.+?)\s*$"),
        ("secao", r"^\s*Se[cç][aã]o\s*:\s*(.+?)\s*$"),
        ("grupo", r"^\s*Grupo\s*:\s*(.+?)\s*$"),
        ("subgrupo", r"^\s*Sub\s*[-]?\s*Grupo\s*:\s*(.+?)\s*$"),
    ]

    for nivel, padrao in padroes:
        match = re.match(padrao, linha, flags=re.IGNORECASE)
        if match:
            return nivel, limpar_espacos(match.group(1))

    return None, None


def extrair_estrutura_grupos(texto: str) -> List[Dict[str, Any]]:
    estrutura: List[Dict[str, Any]] = []

    departamento_atual: Optional[str] = None
    secao_atual: Optional[str] = None
    grupo_atual: Optional[Dict[str, Any]] = None

    for linha_original in texto.splitlines():
        linha = limpar_espacos(linha_original)

        if linha_de_cabecalho_ou_rodape(linha):
            continue

        nivel, valor = extrair_valor_por_prefixo(linha)

        if nivel is None or valor is None:
            continue

        if categoria_invalida(valor, nivel):
            if nivel == "departamento":
                departamento_atual = None
                secao_atual = None
                grupo_atual = None
            elif nivel == "secao":
                secao_atual = None
                grupo_atual = None
            elif nivel == "grupo":
                grupo_atual = None
            continue

        if nivel == "departamento":
            departamento_atual = valor
            secao_atual = None
            grupo_atual = None

        elif nivel == "secao":
            if departamento_atual:
                secao_atual = valor
                grupo_atual = None

        elif nivel == "grupo":
            if departamento_atual and secao_atual:
                grupo_atual = {
                    "departamento": departamento_atual,
                    "secao": secao_atual,
                    "grupo": valor,
                    "subgrupos": [],
                }
                estrutura.append(grupo_atual)

        elif nivel == "subgrupo":
            if grupo_atual is not None and not categoria_invalida(valor, "subgrupo"):
                if valor not in grupo_atual["subgrupos"]:
                    grupo_atual["subgrupos"].append(valor)

    # Remove grupos sem subgrupos válidos.
    estrutura = [item for item in estrutura if item.get("subgrupos")]

    logging.info("Estrutura extraída: %s grupos com subgrupos", len(estrutura))

    if not estrutura:
        raise ValueError("Nenhuma estrutura válida de grupos/subgrupos foi extraída do TXT.")

    return estrutura


def salvar_estrutura_json(estrutura: List[Dict[str, Any]], caminho: str) -> None:
    Path(caminho).write_text(
        json.dumps(estrutura, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def salvar_estrutura_txt(estrutura: List[Dict[str, Any]], caminho: str) -> None:
    linhas: List[str] = []

    depto_anterior = None
    secao_anterior = None
    grupo_anterior = None

    for item in estrutura:
        departamento = item["departamento"]
        secao = item["secao"]
        grupo = item["grupo"]

        if departamento != depto_anterior:
            linhas.append("")
            linhas.append(f"Departamento: {departamento}")
            depto_anterior = departamento
            secao_anterior = None
            grupo_anterior = None

        if secao != secao_anterior:
            linhas.append(f"  Seção: {secao}")
            secao_anterior = secao
            grupo_anterior = None

        if grupo != grupo_anterior:
            linhas.append(f"    Grupo: {grupo}")
            grupo_anterior = grupo

        for subgrupo in item["subgrupos"]:
            linhas.append(f"      Sub-Grupo: {subgrupo}")

    Path(caminho).write_text("\n".join(linhas).strip() + "\n", encoding="utf-8")

def criar_indice_estrutura(estrutura: List[Dict[str, Any]]) -> Dict[str, Any]:
    indice: Dict[str, Any] = {}

    for item in estrutura:
        dep = limpar_espacos(item["departamento"])
        sec = limpar_espacos(item["secao"])
        gru = limpar_espacos(item["grupo"])

        dep_n = normalizar_texto(dep)
        sec_n = normalizar_texto(sec)
        gru_n = normalizar_texto(gru)

        indice.setdefault(dep_n, {"original": dep, "secoes": {}})
        indice[dep_n]["secoes"].setdefault(sec_n, {"original": sec, "grupos": {}})
        indice[dep_n]["secoes"][sec_n]["grupos"].setdefault(
            gru_n,
            {"original": gru, "subgrupos": {}},
        )

        for sub in item["subgrupos"]:
            sub_original = limpar_espacos(sub)
            sub_n = normalizar_texto(sub_original)
            indice[dep_n]["secoes"][sec_n]["grupos"][gru_n]["subgrupos"][sub_n] = sub_original

    return indice


def listar_categorias_completas(estrutura: List[Dict[str, Any]]) -> List[Dict[str, str]]:
    linhas: List[Dict[str, str]] = []

    for item in estrutura:
        for subgrupo in item["subgrupos"]:
            linhas.append(
                {
                    "departamento": item["departamento"],
                    "secao": item["secao"],
                    "grupo": item["grupo"],
                    "subgrupo": subgrupo,
                    "linha": (
                        f"{item['departamento']} > {item['secao']} > "
                        f"{item['grupo']} > {subgrupo}"
                    ),
                }
            )

    return linhas


def montar_texto_estrutura_oficial(categorias: List[Dict[str, str]]) -> str:
    return "\n".join(c["linha"] for c in categorias)


def selecionar_candidatos_para_ia(
    produto_consolidado: str,
    categorias: List[Dict[str, str]],
    max_candidatos: int = MAX_CANDIDATOS_IA,
) -> List[Dict[str, str]]:
    produto_n = normalizar_texto(produto_consolidado)

    escolhas = {
        c["linha"]: c
        for c in categorias
    }

    resultados = process.extract(
        produto_n,
        list(escolhas.keys()),
        scorer=fuzz.token_set_ratio,
        limit=max_candidatos,
    )

    candidatos = []
    for linha, _score, _idx in resultados:
        candidatos.append(escolhas[linha])

    return candidatos


def estrutura_para_ia(
    produto_consolidado: str,
    categorias: List[Dict[str, str]],
) -> str:
    if ENVIAR_ESTRUTURA_COMPLETA_IA:
        return montar_texto_estrutura_oficial(categorias)

    candidatos = selecionar_candidatos_para_ia(produto_consolidado, categorias)
    return montar_texto_estrutura_oficial(candidatos)

def classificacao_revisar(motivo: str) -> Dict[str, Any]:
    return {
        "Departamento": "REVISAR",
        "Seção": "REVISAR",
        "Grupo": "REVISAR",
        "Subgrupo": "REVISAR",
        "Confiança": 0,
        "Observação": motivo,
        "Fonte_Classificacao": "REVISAR",
    }


def montar_classificacao(
    departamento: str,
    secao: str,
    grupo: str,
    subgrupo: str,
    confianca: int,
    observacao: str,
    fonte: str,
) -> Dict[str, Any]:
    return {
        "Departamento": departamento,
        "Seção": secao,
        "Grupo": grupo,
        "Subgrupo": subgrupo,
        "Confiança": int(confianca),
        "Observação": observacao,
        "Fonte_Classificacao": fonte,
    }


def validar_e_normalizar_classificacao(
    resposta: Dict[str, Any],
    indice: Dict[str, Any],
    fonte: str,
) -> Dict[str, Any]:
    departamento = limpar_espacos(resposta.get("departamento", resposta.get("Departamento", "")))
    secao = limpar_espacos(resposta.get("secao", resposta.get("seção", resposta.get("Seção", ""))))
    grupo = limpar_espacos(resposta.get("grupo", resposta.get("Grupo", "")))
    subgrupo = limpar_espacos(
        resposta.get("subgrupo", resposta.get("sub-grupo", resposta.get("Subgrupo", "")))
    )
    observacao = limpar_espacos(resposta.get("observacao", resposta.get("Observação", "")))

    try:
        confianca = int(float(resposta.get("confianca", resposta.get("Confiança", 0))))
    except Exception:
        return classificacao_revisar("Confiança inválida retornada pela IA")

    if confianca < 0 or confianca > 100:
        return classificacao_revisar("Confiança fora do intervalo 0-100")

    if normalizar_texto(departamento) == "REVISAR":
        return classificacao_revisar(observacao or "Produto marcado para revisão")

    dep_n = normalizar_texto(departamento)
    sec_n = normalizar_texto(secao)
    gru_n = normalizar_texto(grupo)
    sub_n = normalizar_texto(subgrupo)

    if dep_n not in indice:
        return classificacao_revisar("Classificação inválida retornada pela IA: departamento inexistente")

    secoes = indice[dep_n]["secoes"]
    if sec_n not in secoes:
        return classificacao_revisar("Classificação inválida retornada pela IA: seção não pertence ao departamento")

    grupos = secoes[sec_n]["grupos"]
    if gru_n not in grupos:
        return classificacao_revisar("Classificação inválida retornada pela IA: grupo não pertence à seção")

    subgrupos = grupos[gru_n]["subgrupos"]
    if sub_n not in subgrupos:
        return classificacao_revisar("Classificação inválida retornada pela IA: subgrupo não pertence ao grupo")

    if confianca < CONFIANCA_MINIMA:
        return classificacao_revisar(
            f"Confiança abaixo de {CONFIANCA_MINIMA}. Sugestão descartada: "
            f"{departamento} > {secao} > {grupo} > {subgrupo}"
        )

    return montar_classificacao(
        departamento=indice[dep_n]["original"],
        secao=secoes[sec_n]["original"],
        grupo=grupos[gru_n]["original"],
        subgrupo=subgrupos[sub_n],
        confianca=confianca,
        observacao=observacao,
        fonte=fonte,
    )


def categoria_exata_existe(
    indice: Dict[str, Any],
    departamento: str,
    secao: str,
    grupo: str,
    subgrupo: str,
) -> Optional[Dict[str, str]]:
    dep_n = normalizar_texto(departamento)
    sec_n = normalizar_texto(secao)
    gru_n = normalizar_texto(grupo)
    sub_n = normalizar_texto(subgrupo)

    if dep_n not in indice:
        return None

    secoes = indice[dep_n]["secoes"]
    if sec_n not in secoes:
        return None

    grupos = secoes[sec_n]["grupos"]
    if gru_n not in grupos:
        return None

    subgrupos = grupos[gru_n]["subgrupos"]
    if sub_n not in subgrupos:
        return None

    return {
        "departamento": indice[dep_n]["original"],
        "secao": secoes[sec_n]["original"],
        "grupo": grupos[gru_n]["original"],
        "subgrupo": subgrupos[sub_n],
    }


def obter_subgrupos_do_grupo(
    indice: Dict[str, Any],
    departamento: str,
    secao: str,
    grupo: str,
) -> Optional[Dict[str, str]]:
    dep_n = normalizar_texto(departamento)
    sec_n = normalizar_texto(secao)
    gru_n = normalizar_texto(grupo)

    if dep_n not in indice:
        return None

    secoes = indice[dep_n]["secoes"]
    if sec_n not in secoes:
        return None

    grupos = secoes[sec_n]["grupos"]
    if gru_n not in grupos:
        return None

    return grupos[gru_n]["subgrupos"]


def resolver_subgrupo_por_preferencia(
    produto_n: str,
    indice: Dict[str, Any],
    departamento: str,
    secao: str,
    grupo: str,
    preferencias: List[str],
) -> Optional[Dict[str, str]]:
    subgrupos = obter_subgrupos_do_grupo(indice, departamento, secao, grupo)

    if not subgrupos:
        return None

    for pref in preferencias:
        pref_n = normalizar_texto(pref)
        if pref_n in subgrupos:
            categoria = categoria_exata_existe(indice, departamento, secao, grupo, subgrupos[pref_n])
            if categoria:
                return categoria

    for sub_n, sub_original in subgrupos.items():
        if sub_n and sub_n in produto_n:
            categoria = categoria_exata_existe(indice, departamento, secao, grupo, sub_original)
            if categoria:
                return categoria

    melhores = process.extract(
        produto_n,
        list(subgrupos.keys()),
        scorer=fuzz.token_set_ratio,
        limit=1,
    )

    if melhores:
        sub_n, score, _idx = melhores[0]
        if score >= 88:
            categoria = categoria_exata_existe(indice, departamento, secao, grupo, subgrupos[sub_n])
            if categoria:
                return categoria

    if len(subgrupos) == 1:
        sub_original = next(iter(subgrupos.values()))
        return categoria_exata_existe(indice, departamento, secao, grupo, sub_original)

    return None

def contem_qualquer(produto_n: str, termos: List[str]) -> bool:
    return any(normalizar_texto(termo) in produto_n for termo in termos)


def classificar_por_regras_locais(
    row: pd.Series,
    indice: Dict[str, Any],
) -> Optional[Dict[str, Any]]:
    produto = row.get("Produto_Consolidado", "")
    produto_n = normalizar_texto(produto)

    regras: List[Dict[str, Any]] = [
        {
            "termos": ["BALAO", "BOLA 10", "BOLA 11", "ARTLATEX", "PIC PIC"],
            "dep": "BAZAR",
            "sec": "ARTIGO P/FESTA",
            "gru": "BOLAS E BALAO",
            "prefs": ["BALAO METALIZADO", "BALAO TEMATICO", "BIG BALAO", "BALAO CROMADO", "BALAO COMUM"],
            "obs": "Regra local: produto relacionado a balões/festa.",
        },
        {
            "termos": ["BOIA"],
            "dep": "BAZAR",
            "sec": "LAZER",
            "gru": "LAZER",
            "prefs": ["BOIA"],
            "obs": "Regra local: produto relacionado a boia/lazer.",
        },
        {
            "termos": ["BATEDOR DE OVOS", "BATEDOR TIPO PERA", "BATEDOR"],
            "dep": "BAZAR",
            "sec": "ARTIGOS P/CASA",
            "gru": "UTENSILIOS DO LAR",
            "prefs": ["BATEDOR"],
            "obs": "Regra local: utensílio doméstico tipo batedor.",
        },
        {
            "termos": ["BISNAGUINHA"],
            "dep": "ALIMENTOS",
            "sec": "MERCEARIA",
            "gru": "PADARIA",
            "prefs": ["BISNAGUINHAS"],
            "obs": "Regra local: produto de padaria/bisnaguinha.",
        },
        {
            "termos": ["BISCOITO", "BISC ", "BISC.", "COOKIE", "COOKIES", "WAFER"],
            "dep": "ALIMENTOS",
            "sec": "MERCEARIA",
            "gru": "BISCOITOS",
            "prefs": ["COOKIES", "WAFER", "RECHEADOS", "DOCE", "SALGADO", "BISCOITOS"],
            "obs": "Regra local: produto relacionado a biscoitos.",
        },
        {
            "termos": ["CHOCOLATE", "BOMBOM", " BIS "],
            "dep": "ALIMENTOS",
            "sec": "BOMBONIERE",
            "gru": "CHOCOLATE",
            "prefs": ["BOMBOM", "BARRA", "CHOCOLATE", "BIS"],
            "obs": "Regra local: produto de bomboniere/chocolate.",
        },
        {
            "termos": ["CLIPS", "GRAMPO", "BOBINA TERMICA", "BOBINA PDV"],
            "dep": "BAZAR",
            "sec": "PAPELARIA",
            "gru": "ESCRITORIO",
            "prefs": ["CLIPS", "GRAMPO", "BOBINA", "BOBINA TERMICA"],
            "obs": "Regra local: material de escritório/papelaria.",
        },
        {
            "termos": ["CANETA", "LAPIS", "BORRACHA", "APONTADOR", "BLOCO ADESIVO", "BLOCO DE ANOTACAO"],
            "dep": "BAZAR",
            "sec": "PAPELARIA",
            "gru": "MATERIAL ESCOLAR",
            "prefs": ["CANETA", "LAPIS", "BORRACHA", "APONTADOR", "BLOCO", "BLOCO ADESIVO"],
            "obs": "Regra local: material escolar/papelaria.",
        },
        {
            "termos": ["BASE P/BOLO", "BASE PARA BOLO", "BICO", "BISNAGA P/CONFEITAR", "FORMA ACETATO", "FORMA P/CHOCOLATE"],
            "dep": "BAZAR",
            "sec": "CONFEITARIA",
            "gru": "UTENSILIOS CONFEITARIA",
            "prefs": ["BICO", "FORMA", "BISNAGA", "BASE", "UTENSILIOS"],
            "obs": "Regra local: utensílio de confeitaria.",
        },
        {
            "termos": ["BARRACA", "BONECA", "BEYBLADE", "BATMAN", "HOT WHEELS", "CARRINHO", "BRINQUEDO"],
            "dep": "BAZAR",
            "sec": "BRINQUEDOS",
            "gru": "BRINQUEDOS",
            "prefs": ["BONECA", "CARRINHO", "DIVERSOS", "BRINQUEDOS"],
            "obs": "Regra local: brinquedo.",
        },
        {
            "termos": ["ALCOOL", "ÁLCOOL"],
            "dep": "DPH",
            "sec": "LIMPEZA",
            "gru": "LIMP - GERAL",
            "prefs": ["ALCOOL", "ÁLCOOL"],
            "obs": "Regra local: limpeza/álcool.",
        },
        {
            "termos": ["AGUA SANITARIA", "ÁGUA SANITÁRIA"],
            "dep": "DPH",
            "sec": "LIMPEZA",
            "gru": "LIMP - GERAL",
            "prefs": ["AGUA SANITARIA", "ÁGUA SANITÁRIA"],
            "obs": "Regra local: limpeza/água sanitária.",
        },
        {
            "termos": ["DETERGENTE", "ESPONJA", "SACO DE LIXO", "MULTIUSO"],
            "dep": "DPH",
            "sec": "LIMPEZA",
            "gru": "LIMP - GERAL",
            "prefs": ["DETERGENTE", "ESPONJA", "SACO DE LIXO", "MULTIUSO"],
            "obs": "Regra local: produto de limpeza.",
        },
    ]

    if contem_qualquer(produto_n, ["BICARBONATO", "BEIJINHO", "BRIGADEIRO"]):
        return None

    for regra in regras:
        if not contem_qualquer(produto_n, regra["termos"]):
            continue

        prefs = list(regra["prefs"])

        if regra["gru"] == "BOLAS E BALAO":
            if "METALIZADO" in produto_n:
                prefs = ["BALAO METALIZADO", "METALIZADO"]
            elif "CROMADO" in produto_n:
                prefs = ["BALAO CROMADO", "CROMADO"]
            elif "BIG" in produto_n:
                prefs = ["BIG BALAO"]
            elif any(t in produto_n for t in ["TEMATICO", "PERSONAGEM", "MINNIE", "MICKEY", "PATRULHA", "FROZEN"]):
                prefs = ["BALAO TEMATICO", "TEMATICO"]
            else:
                prefs = ["BALAO COMUM", "BALAO"]

        categoria = resolver_subgrupo_por_preferencia(
            produto_n=produto_n,
            indice=indice,
            departamento=regra["dep"],
            secao=regra["sec"],
            grupo=regra["gru"],
            preferencias=prefs,
        )

        if categoria:
            return montar_classificacao(
                departamento=categoria["departamento"],
                secao=categoria["secao"],
                grupo=categoria["grupo"],
                subgrupo=categoria["subgrupo"],
                confianca=90,
                observacao=regra["obs"],
                fonte="REGRA_LOCAL",
            )

    return None


def classificar_por_fuzzy_conservador(
    row: pd.Series,
    categorias: List[Dict[str, str]],
    indice: Dict[str, Any],
) -> Optional[Dict[str, Any]]:

    produto = row.get("Produto_Consolidado", "")
    produto_n = normalizar_texto(produto)

    escolhas = {
        normalizar_texto(f"{c['grupo']} {c['subgrupo']}"): c
        for c in categorias
    }

    if not escolhas:
        return None

    resultado = process.extractOne(
        produto_n,
        list(escolhas.keys()),
        scorer=fuzz.token_set_ratio,
    )

    if not resultado:
        return None

    chave, score, _idx = resultado

    if score < 96:
        return None

    candidato = escolhas[chave]

    termos_categoria = set(chave.split())
    termos_produto = set(produto_n.split())
    termos_relevantes = {
        termo for termo in termos_categoria
        if len(termo) >= 4 and termo not in {"GERAL", "DIVERSOS", "OUTROS"}
    }

    if termos_relevantes and not (termos_relevantes & termos_produto):
        return None

    validada = validar_e_normalizar_classificacao(
        {
            "departamento": candidato["departamento"],
            "secao": candidato["secao"],
            "grupo": candidato["grupo"],
            "subgrupo": candidato["subgrupo"],
            "confianca": 85,
            "observacao": f"Regra fuzzy local com score {score}.",
        },
        indice=indice,
        fonte="REGRA_LOCAL",
    )

    if validada["Fonte_Classificacao"] == "REVISAR":
        return None

    return validada

def carregar_cache(caminho: str) -> Dict[str, Any]:
    path = Path(caminho)

    if not path.exists():
        return {}

    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception as erro:
        logging.warning("Não foi possível carregar cache. Um novo será criado. Erro: %s", erro)
        return {}


def salvar_cache(cache: Dict[str, Any], caminho: str) -> None:
    Path(caminho).write_text(
        json.dumps(cache, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )

def criar_resumo_tokens_vazio() -> Dict[str, Any]:
    return {
        "chamadas_ia": 0,
        "prompt_tokens": 0,
        "completion_tokens": 0,
        "total_tokens": 0,
        "produtos_cache": 0,
        "produtos_regra_local": 0,
        "produtos_revisar": 0,
        "produtos_xiaomi_mimo": 0,
        "detalhes_chamadas": [],
    }


def extrair_uso_tokens(resposta: Any) -> Dict[str, int]:

    usage = {}

    try:
        if isinstance(resposta, dict):
            usage = resposta.get("usage") or {}
        else:
            usage = getattr(resposta, "usage", {}) or {}
    except Exception:
        usage = {}

    def pegar(*nomes: str) -> int:
        for nome in nomes:
            try:
                valor = usage.get(nome, 0) if isinstance(usage, dict) else getattr(usage, nome, 0)
                if valor is not None:
                    return int(valor)
            except Exception:
                pass
        return 0

    prompt_tokens = pegar("prompt_tokens", "input_tokens")
    completion_tokens = pegar("completion_tokens", "output_tokens")
    total_tokens = pegar("total_tokens")

    if total_tokens == 0:
        total_tokens = prompt_tokens + completion_tokens

    return {
        "prompt_tokens": prompt_tokens,
        "completion_tokens": completion_tokens,
        "total_tokens": total_tokens,
    }


def somar_uso_tokens(
    resumo_tokens: Dict[str, Any],
    uso: Dict[str, int],
    produto: str,
    modelo: str,
) -> None:
    resumo_tokens["chamadas_ia"] += 1
    resumo_tokens["prompt_tokens"] += int(uso.get("prompt_tokens", 0))
    resumo_tokens["completion_tokens"] += int(uso.get("completion_tokens", 0))
    resumo_tokens["total_tokens"] += int(uso.get("total_tokens", 0))

    resumo_tokens["detalhes_chamadas"].append(
        {
            "produto": produto,
            "modelo": modelo,
            "prompt_tokens": int(uso.get("prompt_tokens", 0)),
            "completion_tokens": int(uso.get("completion_tokens", 0)),
            "total_tokens": int(uso.get("total_tokens", 0)),
        }
    )


def salvar_resumo_tokens(resumo_tokens: Dict[str, Any], caminho: str) -> None:
    Path(caminho).write_text(
        json.dumps(resumo_tokens, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )

def montar_prompt_ia(row: pd.Series, estrutura_oficial: str) -> str:
    descricao = limpar_espacos(row.get("Descrição", ""))
    variedade = limpar_espacos(row.get("Variedade", ""))
    tipo = limpar_espacos(row.get("Tipo", ""))
    sistematica = limpar_espacos(row.get("Sistemática~Abastec.", ""))
    equiv = limpar_espacos(row.get("Equiv.", ""))
    mix = limpar_espacos(row.get("Mix", ""))
    saldo = limpar_espacos(row.get("Saldo Estoque", ""))
    dat_ult_venda = limpar_espacos(row.get("Dat.Ult.Venda", ""))
    produto_consolidado = limpar_espacos(row.get("Produto_Consolidado", ""))

    return f"""
Você é um classificador de produtos de supermercado, mercearia, bazar, festa, descartáveis, confeitaria, papelaria, brinquedos, higiene, limpeza e utilidades domésticas.

Sua tarefa é classificar o produto abaixo usando SOMENTE a estrutura oficial de departamentos, seções, grupos e subgrupos fornecida.

Produto:
Descrição: {descricao}
Variedade: {variedade}
Tipo: {tipo}
Sistemática de Abastecimento: {sistematica}
Equiv: {equiv}
Mix: {mix}
Saldo Estoque: {saldo}
Data Última Venda: {dat_ult_venda}

Produto consolidado:
{produto_consolidado}

Estrutura oficial permitida:
{estrutura_oficial}

Responda SOMENTE em JSON válido, sem explicações fora do JSON:

{{
  "departamento": "",
  "secao": "",
  "grupo": "",
  "subgrupo": "",
  "confianca": 0,
  "observacao": ""
}}

Regras obrigatórias:
- Use somente departamento, seção, grupo e subgrupo existentes na estrutura oficial.
- Nunca invente departamento.
- Nunca invente seção.
- Nunca invente grupo.
- Nunca invente subgrupo.
- O subgrupo escolhido deve pertencer ao grupo informado.
- O grupo escolhido deve pertencer à seção informada.
- A seção escolhida deve pertencer ao departamento informado.
- Se houver dúvida, retorne:
  "departamento": "REVISAR",
  "secao": "REVISAR",
  "grupo": "REVISAR",
  "subgrupo": "REVISAR",
  "confianca": 0
- A confiança deve ser um número inteiro de 0 a 100.
- A observação deve explicar brevemente o motivo da classificação.
- Se o produto for ambíguo, incompleto ou puder pertencer a mais de uma categoria, marque para revisão.
- Retorne apenas JSON válido.

Exemplos de raciocínio esperado:
- Produto com “BOLA 11”, “BALAO”, “ARTLATEX”, “PIC PIC” ou similar deve provavelmente pertencer a BAZAR > ARTIGO P/FESTA > BOLAS E BALAO, escolhendo o subgrupo mais adequado.
- Produto com “BATEDOR DE OVOS” pode pertencer a BAZAR > ARTIGOS P/CASA > UTENSILIOS DO LAR > BATEDOR.
- Produto com “BISNAGUINHA” pode pertencer a ALIMENTOS > MERCEARIA > PADARIA > BISNAGUINHAS.
- Produto com “BISC”, “BISCOITO”, “COOKIE”, “WAFER” ou similar pode pertencer a ALIMENTOS > MERCEARIA > BISCOITOS.
- Produto com “BOIA” pode pertencer a BAZAR > LAZER > LAZER > BOIA.
- Produto com “BATERIA”, “PILHA” ou similar pode pertencer a BAZAR > PAPELARIA > ESCRITORIO > PILHA, caso a estrutura oficial permita.
- Produto com “BEIJINHO”, “BRIGADEIRO”, “COCO RALADO”, “CHANTILLY” ou itens de confeitaria alimentícia deve ser avaliado entre ALIMENTOS > CONFEITARIA ALIMENT e demais grupos alimentícios.
- Produto com “BASE P/BOLO”, “BICO”, “FORMA”, “BISNAGA P/CONFEITAR” ou utensílios de confeitaria deve ser avaliado em BAZAR > CONFEITARIA.
- Produto com “BOBINA TERMICA”, “BLOCO”, “CANETA”, “CLIPS” ou itens de escritório deve ser avaliado em BAZAR > PAPELARIA.
- Produto com “ALCOOL”, “DETERGENTE”, “ESPONJA”, “SACO DE LIXO” ou itens de limpeza deve ser avaliado em DPH > LIMPEZA.
""".strip()


def extrair_json_da_resposta(texto: str) -> Dict[str, Any]:
    texto = limpar_espacos(texto)

    if texto.startswith("```"):
        texto = re.sub(r"^```(?:json)?", "", texto, flags=re.IGNORECASE).strip()
        texto = re.sub(r"```$", "", texto).strip()

    try:
        return json.loads(texto)
    except json.JSONDecodeError:
        pass

    inicio = texto.find("{")
    fim = texto.rfind("}")

    if inicio >= 0 and fim > inicio:
        trecho = texto[inicio : fim + 1]
        return json.loads(trecho)

    raise ValueError("Resposta não contém JSON válido")


def chamar_ia_xiaomi(prompt: str, api_key: str) -> Tuple[Dict[str, Any], Dict[str, int]]:
    if completion is None:
        raise ImportError("Biblioteca litellm não instalada. Rode: pip install litellm")

    mensagens = [
        {
            "role": "system",
            "content": (
                "Você classifica produtos usando apenas a estrutura oficial fornecida. "
                "Responda sempre somente JSON válido."
            ),
        },
        {
            "role": "user",
            "content": prompt,
        },
    ]

    ultimo_erro: Optional[Exception] = None

    for tentativa in range(1, TENTATIVAS_API + 1):
        try:
            resposta = completion(
                model=MODELO_IA,
                messages=mensagens,
                api_key=api_key,
                api_base=BASE_URL_IA,
                temperature=0,
                max_tokens=500,
                timeout=TIMEOUT_API_SEG,
                drop_params=True,
            )

            conteudo = resposta["choices"][0]["message"]["content"]
            uso_tokens = extrair_uso_tokens(resposta)
            return extrair_json_da_resposta(conteudo), uso_tokens

        except Exception as erro:
            ultimo_erro = erro
            logging.warning(
                "Erro na chamada Xiaomi MiMo. Tentativa %s/%s. Erro: %s",
                tentativa,
                TENTATIVAS_API,
                erro,
            )
            time.sleep(TEMPO_ESPERA_API_SEG * tentativa)

    raise RuntimeError(f"Falha na API Xiaomi MiMo após tentativas. Último erro: {ultimo_erro}")

def classificar_produto(
    row: pd.Series,
    indice: Dict[str, Any],
    categorias: List[Dict[str, str]],
    cache: Dict[str, Any],
    api_key: Optional[str],
    resumo_tokens: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    produto_consolidado = limpar_espacos(row.get("Produto_Consolidado", ""))
    chave_cache = chave_cache_produto(produto_consolidado)

    if chave_cache in cache:
        cached = dict(cache[chave_cache])
        validada = validar_e_normalizar_classificacao(cached, indice=indice, fonte="CACHE")

        if validada["Fonte_Classificacao"] != "REVISAR":
            validada["Fonte_Classificacao"] = "CACHE"
            if resumo_tokens is not None:
                resumo_tokens["produtos_cache"] += 1
            return validada

        # Se estava em revisão no cache, reutiliza como revisão.
        if cached.get("Fonte_Classificacao") == "REVISAR":
            if resumo_tokens is not None:
                resumo_tokens["produtos_revisar"] += 1
            return classificacao_revisar(cached.get("Observação", "Produto já estava marcado para revisão no cache"))

    regra = classificar_por_regras_locais(row, indice)
    if regra:
        cache[chave_cache] = regra
        if resumo_tokens is not None:
            resumo_tokens["produtos_regra_local"] += 1
        return regra

    fuzzy = classificar_por_fuzzy_conservador(row, categorias, indice)
    if fuzzy:
        cache[chave_cache] = fuzzy
        if resumo_tokens is not None:
            resumo_tokens["produtos_regra_local"] += 1
        return fuzzy

    if not USAR_IA:
        revisao = classificacao_revisar(
            "Classificação com IA desabilitada por configuração. Produto não classificado por cache/regra local/fuzzy."
        )
        cache[chave_cache] = revisao
        if resumo_tokens is not None:
            resumo_tokens["produtos_revisar"] += 1
        return revisao

    if not api_key:
        revisao = classificacao_revisar(
            f"Sem chave {VARIAVEL_API_KEY} configurada. Não foi possível chamar a IA."
        )
        cache[chave_cache] = revisao
        if resumo_tokens is not None:
            resumo_tokens["produtos_revisar"] += 1
        return revisao

    try:
        estrutura_oficial = estrutura_para_ia(produto_consolidado, categorias)
        prompt = montar_prompt_ia(row, estrutura_oficial)
        resposta_ia, uso_tokens = chamar_ia_xiaomi(prompt, api_key=api_key)
        if resumo_tokens is not None:
            somar_uso_tokens(
                resumo_tokens=resumo_tokens,
                uso=uso_tokens,
                produto=produto_consolidado,
                modelo=MODELO_IA,
            )

        validada = validar_e_normalizar_classificacao(
            resposta_ia,
            indice=indice,
            fonte="XIAOMI_MIMO",
        )

        cache[chave_cache] = validada
        if resumo_tokens is not None:
            if validada.get("Fonte_Classificacao") == "XIAOMI_MIMO":
                resumo_tokens["produtos_xiaomi_mimo"] += 1
            elif validada.get("Fonte_Classificacao") == "REVISAR":
                resumo_tokens["produtos_revisar"] += 1
        return validada

    except Exception as erro:
        logging.exception("Erro ao classificar produto com IA: %s", produto_consolidado)
        revisao = classificacao_revisar(f"Erro na chamada ou resposta da IA: {erro}")
        cache[chave_cache] = revisao
        if resumo_tokens is not None:
            resumo_tokens["produtos_revisar"] += 1
        return revisao

def salvar_excel(df: pd.DataFrame, caminho: str) -> None:
    try:
        df.to_excel(caminho, index=False, engine="openpyxl")
        logging.info("Arquivo Excel salvo: %s", caminho)
    except Exception as erro:
        logging.exception("Erro ao salvar Excel %s", caminho)
        raise RuntimeError(f"Erro ao salvar Excel {caminho}: {erro}") from erro

def executar() -> None:
    configurar_logging()
    load_dotenv()

    logging.info("Iniciando classificação de produtos.")

    api_key = os.getenv(VARIAVEL_API_KEY)

    if not USAR_IA:
        logging.warning("IA desabilitada. Produtos sem regra local/fuzzy serão marcados como REVISAR.")
    elif not api_key:
        logging.warning(
            "Variável de ambiente %s não encontrada. Produtos sem regra local serão marcados como REVISAR.",
            VARIAVEL_API_KEY,
        )
    else:
        logging.info("IA habilitada usando modelo %s e base URL %s", MODELO_IA, BASE_URL_IA)

    df = ler_csv_com_encoding(CAMINHO_CSV)
    df.columns = [limpar_espacos(col) for col in df.columns]
    df = remover_colunas_vazias_sem_nome(df)

    df_filtrado = filtrar_produtos_com_venda(df)
    df_filtrado["Produto_Consolidado"] = df_filtrado.apply(montar_produto_consolidado, axis=1)

    df_filtrado_intermediario = df_filtrado.drop(columns=["_DatUltVendaConvertida"], errors="ignore")
    salvar_excel(df_filtrado_intermediario, ARQUIVO_FILTRADOS)

    texto_grupos = ler_texto_com_encoding(CAMINHO_TXT_GRUPOS)
    estrutura = extrair_estrutura_grupos(texto_grupos)

    salvar_estrutura_json(estrutura, ARQUIVO_ESTRUTURA_JSON)
    salvar_estrutura_txt(estrutura, ARQUIVO_GRUPOS_TXT)

    indice = criar_indice_estrutura(estrutura)
    categorias = listar_categorias_completas(estrutura)
    cache = carregar_cache(ARQUIVO_CACHE)

    resultados: List[Dict[str, Any]] = []
    resumo_tokens = criar_resumo_tokens_vazio()

    for idx, row in tqdm(
        df_filtrado.iterrows(),
        total=len(df_filtrado),
        desc="Classificando produtos",
    ):
        resultado = classificar_produto(
            row=row,
            indice=indice,
            categorias=categorias,
            cache=cache,
            api_key=api_key,
            resumo_tokens=resumo_tokens,
        )
        resultados.append(resultado)

        if len(resultados) % SALVAR_CACHE_A_CADA == 0:
            salvar_cache(cache, ARQUIVO_CACHE)

    df_resultados = pd.DataFrame(resultados)
    df_final = pd.concat(
        [
            df_filtrado.drop(columns=["_DatUltVendaConvertida"], errors="ignore").reset_index(drop=True),
            df_resultados.reset_index(drop=True),
        ],
        axis=1,
    )

    colunas_novas = [
        "Produto_Consolidado",
        "Departamento",
        "Seção",
        "Grupo",
        "Subgrupo",
        "Confiança",
        "Observação",
        "Fonte_Classificacao",
    ]

    colunas_originais = [
        col for col in df.columns
        if col in df_final.columns and col not in colunas_novas
    ]

    colunas_finais = colunas_originais + [col for col in colunas_novas if col in df_final.columns]
    df_final = df_final[colunas_finais]

    salvar_excel(df_final, ARQUIVO_SAIDA)
    salvar_cache(cache, ARQUIVO_CACHE)
    salvar_resumo_tokens(resumo_tokens, ARQUIVO_USO_TOKENS)

    logging.info("Processo concluído.")
    logging.info("Resumo de uso de tokens: chamadas_ia=%s | prompt_tokens=%s | completion_tokens=%s | total_tokens=%s",
                 resumo_tokens["chamadas_ia"],
                 resumo_tokens["prompt_tokens"],
                 resumo_tokens["completion_tokens"],
                 resumo_tokens["total_tokens"])
    logging.info("Saídas geradas:")
    logging.info("- %s", ARQUIVO_FILTRADOS)
    logging.info("- %s", ARQUIVO_SAIDA)
    logging.info("- %s", ARQUIVO_ESTRUTURA_JSON)
    logging.info("- %s", ARQUIVO_GRUPOS_TXT)
    logging.info("- %s", ARQUIVO_CACHE)
    logging.info("- %s", ARQUIVO_LOG)
    logging.info("- %s", ARQUIVO_USO_TOKENS)

    print("\nProcesso concluído.")
    print(f"Produtos filtrados: {len(df_filtrado)}")
    print(f"Arquivo intermediário: {ARQUIVO_FILTRADOS}")
    print(f"Arquivo final: {ARQUIVO_SAIDA}")
    print(f"Estrutura JSON: {ARQUIVO_ESTRUTURA_JSON}")
    print(f"Estrutura TXT: {ARQUIVO_GRUPOS_TXT}")
    print(f"Cache: {ARQUIVO_CACHE}")
    print(f"Log: {ARQUIVO_LOG}")
    print(f"Uso de tokens: {ARQUIVO_USO_TOKENS}")
    print("\nResumo de tokens Xiaomi MiMo:")
    print(f"Chamadas de IA: {resumo_tokens['chamadas_ia']}")
    print(f"Tokens de entrada: {resumo_tokens['prompt_tokens']}")
    print(f"Tokens de saída: {resumo_tokens['completion_tokens']}")
    print(f"Tokens totais: {resumo_tokens['total_tokens']}")


if __name__ == "__main__":
    try:
        executar()
    except Exception as erro:
        logging.exception("Falha geral na execução.")
        print(f"\nErro: {erro}")
        print(f"Veja detalhes em: {ARQUIVO_LOG}")
        raise
