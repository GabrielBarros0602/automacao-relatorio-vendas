# Automação de relatório de vendas

Script em Python que transforma uma planilha de vendas bagunçada (Excel ou CSV) em um relatório pronto em Excel, com indicadores, tabelas e gráficos. Os dados de exemplo são fictícios.

![Antes e depois](docs/antes_depois.png)

## O problema

Pequenos negócios costumam controlar vendas em planilhas preenchidas à mão: nomes escritos de formas diferentes, preços digitados como texto, datas em formatos mistos, linhas repetidas e células vazias. Montar o relatório mensal a partir disso consome horas e gera erros.

## O que o script faz

1. Lê a planilha (`.xlsx`, `.xls` ou `.csv`).
2. Padroniza nomes de produtos, vendedores, categorias e regiões (espaços e maiúsculas/minúsculas).
3. Converte preços como `R$ 1.299,90` e datas como `30/10/2026` para valores de verdade.
4. Remove linhas duplicadas e linhas sem dados essenciais, e informa quantas foram removidas.
5. Calcula faturamento, pedidos, unidades, ticket médio e destaques (produto, vendedor e mês).
6. Grava um relatório em Excel com as abas Resumo (indicadores e gráficos), Por produto, Por vendedor, Por mês e Dados limpos.

## Como usar

```bash
pip install -r requirements.txt

# opcional: gerar a planilha de exemplo
python gerar_dados_exemplo.py

# gerar o relatório
python gerar_relatorio.py --entrada dados/vendas_exemplo.xlsx
python gerar_relatorio.py --entrada minhas_vendas.csv --saida relatorio.xlsx
```

Colunas esperadas na planilha (a ordem e o uso de acentos não importam): `Pedido`, `Data`, `Produto`, `Categoria`, `Vendedor`, `Região`, `Quantidade`, `Preço Unitário`.

## Decisões de projeto

- **Duplicadas:** duas linhas só são duplicadas se forem idênticas em todos os campos, incluindo o número do pedido. Duas vendas iguais com pedidos diferentes são mantidas.
- **Linhas incompletas:** linhas sem data, quantidade ou preço são removidas do relatório e contadas na aba Resumo, para que nada suma sem aviso. O script não inventa valores faltantes.
- **Conferência:** o total do relatório de exemplo foi conferido contra um cálculo independente feito a partir da tabela de preços usada para gerar os dados.

## Testes

```bash
python -m pytest
```

Os testes cobrem a conversão de preços, a leitura de `.xlsx` e `.csv`, a limpeza (padronização, duplicadas e incompletas), os indicadores, o relatório em Excel, o fluxo completo pela linha de comando e o tratamento de erros (arquivo inexistente e colunas ausentes).

## Tecnologias

Python, pandas, openpyxl e pytest.

## Desenvolvimento

```powershell
pip install -r requirements-dev.txt
ruff check .
ruff format --check .
mypy
pytest --cov --cov-fail-under=90
```

A integração contínua roda os mesmos comandos a cada push. As decisões de arquitetura estão
registradas em [`docs/adr/`](docs/adr/README.md), as convenções de commit e de branch em
[`CONTRIBUTING.md`](CONTRIBUTING.md) e os próximos passos em [`docs/backlog.md`](docs/backlog.md).
A cobertura mínima exigida pelo CI é 90%.

## English

A script that turns a messy sales spreadsheet (Excel or CSV) into a finished Excel report: it normalises names, reads Brazilian prices and dates, removes exact duplicates and incomplete rows while counting them, and writes a summary with charts plus tables by product, seller and month. The example data is fictional. Run `python gerar_relatorio.py --entrada dados/vendas_exemplo.xlsx`.
