# Classificador de Produtos com IA

Projeto em Python para filtrar produtos com venda recente e classificá-los em uma estrutura de Departamento, Seção, Grupo e Subgrupo usando regras locais, cache e integração opcional com IA.

## Objetivo

Automatizar a classificação mercadológica de produtos a partir de uma planilha CSV e de uma estrutura oficial de grupos/subgrupos.

## Estrutura do projeto

```text
classificador-produtos-ia/
├── src/
│   └── classificar_produtos_xiaomi.py
├── data/
│   ├── input/
│   │   ├── produtos_exemplo.csv
│   │   └── grupos_subgrupos_exemplo.txt
│   ├── output/
│   │   └── .gitkeep
│   └── cache/
│       └── .gitkeep
├── docs/
│   └── SEGURANCA.md
├── .env.example
├── .gitignore
├── requirements.txt
└── README.md
```

## Instalação

```bash
python -m venv .venv

# Windows
.venv\Scripts\activate

# Linux/Mac
source .venv/bin/activate

pip install -r requirements.txt
```

## Configuração

Copie o arquivo de exemplo:

```bash
cp .env.example .env
```

Depois, preencha sua chave de API no `.env`:

```env
XIAOMI_MIMO_API_KEY=sua_chave_aqui
```

## Como executar

```bash
python src/classificar_produtos_xiaomi.py
```

> Observação: o script original pode usar nomes fixos de arquivos. Caso queira rodar com os exemplos, ajuste as constantes de entrada no início do arquivo para apontar para `data/input/produtos_exemplo.csv` e `data/input/grupos_subgrupos_exemplo.txt`.

## Funcionalidades

- Leitura de produtos via CSV;
- filtro por data de última venda;
- leitura da estrutura oficial de grupos e subgrupos;
- classificação por regras locais;
- classificação por IA quando habilitada;
- geração de planilhas de saída;
- registro de uso de tokens;
- cache de classificações para reduzir custo em novas execuções.

