"""Transforma uma planilha de vendas bagunçada em um relatório pronto em Excel.

O script lê um arquivo .xlsx ou .csv, limpa os dados (nomes, preços, datas,
duplicadas e linhas incompletas), calcula os indicadores principais e grava um
relatório com resumo, tabelas por produto/vendedor/mês e gráficos.

Uso:
    python gerar_relatorio.py --entrada dados/vendas_exemplo.xlsx
    python gerar_relatorio.py --entrada minhas_vendas.csv --saida relatorio.xlsx
"""

from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from pathlib import Path
from typing import cast

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.worksheet.worksheet import Worksheet

COLUNAS_OBRIGATORIAS = [
    "pedido",
    "data",
    "produto",
    "categoria",
    "vendedor",
    "regiao",
    "quantidade",
    "preco_unitario",
]
FORMATO_MOEDA = "R$ #,##0.00"
COR_CABECALHO = "1F4E78"
COR_DESTAQUE = "DDEBF7"


# --------------------------------------------------------------------------
# Leitura e limpeza
# --------------------------------------------------------------------------
def _normalizar_nome_coluna(nome: str) -> str:
    """'Preço Unitário ' -> 'preco_unitario'."""
    sem_acento = unicodedata.normalize("NFKD", str(nome)).encode("ascii", "ignore")
    limpo = re.sub(r"\s+", "_", sem_acento.decode().strip().lower())
    return limpo


def para_numero(valor) -> float:
    """Converte 'R$ 1.299,90', '59,90', 59.9 ou vazio em float (NaN se inválido)."""
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return float("nan")
    if isinstance(valor, (int, float)):
        return float(valor)
    texto = re.sub(r"[^\d,.\-]", "", str(valor))
    if not texto:
        return float("nan")
    if "," in texto:  # formato brasileiro: ponto separa milhar, vírgula o decimal
        texto = texto.replace(".", "").replace(",", ".")
    try:
        return float(texto)
    except ValueError:
        return float("nan")


def ler_planilha(caminho: Path) -> pd.DataFrame:
    if not caminho.exists():
        raise FileNotFoundError(f"Arquivo não encontrado: {caminho}")
    if caminho.suffix.lower() in {".xlsx", ".xls"}:
        return pd.read_excel(caminho)
    if caminho.suffix.lower() == ".csv":
        return pd.read_csv(caminho, sep=None, engine="python")
    raise ValueError("Formato não suportado. Use .xlsx, .xls ou .csv.")


def limpar(bruto: pd.DataFrame) -> tuple[pd.DataFrame, dict]:
    """Padroniza os dados e devolve (tabela limpa, resumo de qualidade)."""
    df = bruto.copy()
    df.columns = [_normalizar_nome_coluna(c) for c in df.columns]

    faltando = [c for c in COLUNAS_OBRIGATORIAS if c not in df.columns]
    if faltando:
        raise ValueError(f"Colunas ausentes na planilha: {', '.join(faltando)}")
    df = df[COLUNAS_OBRIGATORIAS]

    qualidade = {"linhas_lidas": len(df)}

    for coluna in ["produto", "categoria", "vendedor", "regiao"]:
        df[coluna] = df[coluna].astype("string").str.strip().str.title()

    df["data"] = pd.to_datetime(df["data"], format="mixed", dayfirst=True, errors="coerce")
    df["quantidade"] = df["quantidade"].map(para_numero)
    df["preco_unitario"] = df["preco_unitario"].map(para_numero)

    antes = len(df)
    df = df.drop_duplicates()
    qualidade["duplicadas_removidas"] = antes - len(df)

    antes = len(df)
    df = df.dropna(subset=["pedido", "data", "produto", "vendedor", "quantidade", "preco_unitario"])
    df = df[(df["quantidade"] > 0) & (df["preco_unitario"] > 0)]
    qualidade["incompletas_removidas"] = antes - len(df)

    df = df.sort_values("data").reset_index(drop=True)
    df["total"] = (df["quantidade"] * df["preco_unitario"]).round(2)
    df["mes"] = df["data"].dt.strftime("%Y-%m")
    qualidade["linhas_finais"] = len(df)
    return df, qualidade


# --------------------------------------------------------------------------
# Indicadores
# --------------------------------------------------------------------------
def _agrupar(df: pd.DataFrame, chave: str, ordenar_por_total: bool = True) -> pd.DataFrame:
    tabela = (
        df.groupby(chave)
        .agg(faturamento=("total", "sum"), unidades=("quantidade", "sum"), pedidos=("pedido", "nunique"))
        .reset_index()
    )
    tabela["participacao"] = tabela["faturamento"] / tabela["faturamento"].sum()
    if ordenar_por_total:
        tabela = tabela.sort_values("faturamento", ascending=False)
    return tabela.reset_index(drop=True)


def calcular(df: pd.DataFrame) -> dict:
    """Calcula os indicadores e as tabelas agrupadas usadas no relatório."""
    por_produto = _agrupar(df, "produto")
    por_vendedor = _agrupar(df, "vendedor")
    por_mes = _agrupar(df, "mes", ordenar_por_total=False).sort_values("mes").reset_index(drop=True)

    faturamento = float(df["total"].sum())
    pedidos = int(df["pedido"].nunique())
    return {
        "faturamento": faturamento,
        "pedidos": pedidos,
        "unidades": int(df["quantidade"].sum()),
        "ticket_medio": faturamento / pedidos if pedidos else 0.0,
        "inicio": df["data"].min(),
        "fim": df["data"].max(),
        "melhor_produto": por_produto.iloc[0]["produto"],
        "melhor_vendedor": por_vendedor.iloc[0]["vendedor"],
        "melhor_mes": por_mes.sort_values("faturamento", ascending=False).iloc[0]["mes"],
        "por_produto": por_produto,
        "por_vendedor": por_vendedor,
        "por_mes": por_mes,
    }


# --------------------------------------------------------------------------
# Exportação para Excel
# --------------------------------------------------------------------------
def _estilizar_cabecalho(aba, linha: int, n_colunas: int) -> None:
    for col in range(1, n_colunas + 1):
        celula = aba.cell(row=linha, column=col)
        celula.font = Font(bold=True, color="FFFFFF")
        celula.fill = PatternFill("solid", fgColor=COR_CABECALHO)
        celula.alignment = Alignment(horizontal="center", vertical="center")


def _escrever_tabela(wb: Workbook, nome: str, tabela: pd.DataFrame, formatos: dict) -> None:
    aba = wb.create_sheet(nome)
    for linha in dataframe_to_rows(tabela, index=False, header=True):
        aba.append(linha)
    _estilizar_cabecalho(aba, 1, tabela.shape[1])
    for indice, coluna in enumerate(tabela.columns, start=1):
        letra = get_column_letter(indice)
        largura = max(len(str(coluna)), *(len(str(v)) for v in tabela[coluna].head(200))) + 4
        aba.column_dimensions[letra].width = min(max(largura, 12), 28)
        if coluna in formatos:
            for celula in aba[letra][1:]:
                celula.number_format = formatos[coluna]
    aba.freeze_panes = "A2"


def exportar(df: pd.DataFrame, indicadores: dict, qualidade: dict, destino: Path) -> None:
    wb = Workbook()
    resumo = cast(Worksheet, wb.active)
    resumo.title = "Resumo"

    moeda = {"faturamento": FORMATO_MOEDA, "participacao": "0.0%"}
    _escrever_tabela(wb, "Por produto", indicadores["por_produto"], moeda)
    _escrever_tabela(wb, "Por vendedor", indicadores["por_vendedor"], moeda)
    _escrever_tabela(wb, "Por mês", indicadores["por_mes"], moeda)
    dados = df.drop(columns=["mes"]).copy()
    dados["data"] = dados["data"].dt.date
    _escrever_tabela(
        wb, "Dados limpos", dados, {"preco_unitario": FORMATO_MOEDA, "total": FORMATO_MOEDA, "data": "dd/mm/yyyy"}
    )

    # ---- aba Resumo ------------------------------------------------------
    resumo["A1"] = "Relatório de vendas"
    resumo["A1"].font = Font(size=18, bold=True, color=COR_CABECALHO)
    inicio, fim = indicadores["inicio"], indicadores["fim"]
    resumo["A2"] = f"Período: {inicio:%d/%m/%Y} a {fim:%d/%m/%Y}"
    resumo["A2"].font = Font(italic=True, color="595959")

    cartoes = [
        ("Faturamento", indicadores["faturamento"], FORMATO_MOEDA),
        ("Pedidos", indicadores["pedidos"], "#,##0"),
        ("Unidades vendidas", indicadores["unidades"], "#,##0"),
        ("Ticket médio", indicadores["ticket_medio"], FORMATO_MOEDA),
    ]
    for i, (rotulo, valor, formato) in enumerate(cartoes, start=1):
        rotulo_cel = resumo.cell(row=4, column=i, value=rotulo)
        valor_cel = resumo.cell(row=5, column=i, value=valor)
        rotulo_cel.font = Font(bold=True, color="595959")
        rotulo_cel.fill = PatternFill("solid", fgColor=COR_DESTAQUE)
        valor_cel.font = Font(size=16, bold=True, color=COR_CABECALHO)
        valor_cel.fill = PatternFill("solid", fgColor=COR_DESTAQUE)
        valor_cel.number_format = formato
        for celula in (rotulo_cel, valor_cel):
            celula.alignment = Alignment(horizontal="center")

    resumo["A7"] = "Destaques"
    resumo["A7"].font = Font(bold=True, size=12)
    destaques = [
        ("Produto com maior faturamento", indicadores["melhor_produto"]),
        ("Vendedor com maior faturamento", indicadores["melhor_vendedor"]),
        ("Mês com maior faturamento", indicadores["melhor_mes"]),
    ]
    for linha, (rotulo, valor) in enumerate(destaques, start=8):
        resumo.cell(row=linha, column=1, value=rotulo)
        resumo.cell(row=linha, column=3, value=valor).font = Font(bold=True)

    resumo["A12"] = "Qualidade dos dados"
    resumo["A12"].font = Font(bold=True, size=12)
    controle = [
        ("Linhas lidas na planilha", qualidade["linhas_lidas"]),
        ("Duplicadas removidas", qualidade["duplicadas_removidas"]),
        ("Incompletas removidas", qualidade["incompletas_removidas"]),
        ("Linhas usadas no relatório", qualidade["linhas_finais"]),
    ]
    for linha, (rotulo, valor) in enumerate(controle, start=13):
        resumo.cell(row=linha, column=1, value=rotulo)
        resumo.cell(row=linha, column=3, value=valor).font = Font(bold=True)

    for letra in "ABCD":
        resumo.column_dimensions[letra].width = 26

    # ---- gráficos --------------------------------------------------------
    aba_produto, aba_mes = wb["Por produto"], wb["Por mês"]

    barras = BarChart()
    barras.type = "bar"
    barras.title = "Faturamento por produto"
    barras.style = 10
    barras.legend = None
    n = len(indicadores["por_produto"]) + 1
    barras.add_data(Reference(aba_produto, min_col=2, min_row=1, max_row=n), titles_from_data=True)
    barras.set_categories(Reference(aba_produto, min_col=1, min_row=2, max_row=n))
    barras.y_axis.numFmt = "R$ #,##0"
    barras.y_axis.delete = False
    barras.x_axis.delete = False
    barras.x_axis.scaling.orientation = "maxMin"
    barras.height, barras.width = 8, 10
    resumo.add_chart(barras, "A19")

    linhas = LineChart()
    linhas.title = "Faturamento por mês"
    linhas.style = 12
    linhas.legend = None
    m = len(indicadores["por_mes"]) + 1
    linhas.add_data(Reference(aba_mes, min_col=2, min_row=1, max_row=m), titles_from_data=True)
    linhas.set_categories(Reference(aba_mes, min_col=1, min_row=2, max_row=m))
    linhas.y_axis.numFmt = "R$ #,##0"
    linhas.y_axis.delete = False
    linhas.x_axis.delete = False
    for serie in linhas.series:
        serie.smooth = False
    linhas.height, linhas.width = 8, 10
    resumo.add_chart(linhas, "C19")

    # imprime a aba Resumo em uma única página
    resumo.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    resumo.page_setup.fitToWidth = 1
    resumo.page_setup.fitToHeight = 1

    destino.parent.mkdir(parents=True, exist_ok=True)
    wb.save(destino)


# --------------------------------------------------------------------------
# Linha de comando
# --------------------------------------------------------------------------
def principal(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Gera um relatório de vendas em Excel a partir de uma planilha.")
    parser.add_argument("--entrada", required=True, type=Path, help="planilha de vendas (.xlsx ou .csv)")
    parser.add_argument("--saida", type=Path, default=Path("saida/relatorio_vendas.xlsx"), help="arquivo do relatório")
    args = parser.parse_args(argv)

    try:
        bruto = ler_planilha(args.entrada)
        limpo, qualidade = limpar(bruto)
        indicadores = calcular(limpo)
        exportar(limpo, indicadores, qualidade, args.saida)
    except (FileNotFoundError, ValueError) as erro:
        print(f"Erro: {erro}", file=sys.stderr)
        return 1

    print(f"Linhas lidas: {qualidade['linhas_lidas']}")
    print(f"Duplicadas removidas: {qualidade['duplicadas_removidas']}")
    print(f"Incompletas removidas: {qualidade['incompletas_removidas']}")
    print(f"Faturamento: R$ {indicadores['faturamento']:,.2f}")
    print(f"Relatório gravado em {args.saida}")
    return 0


if __name__ == "__main__":
    raise SystemExit(principal())
