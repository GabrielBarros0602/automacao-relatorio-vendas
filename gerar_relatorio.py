"""Transforma uma planilha de vendas bagunçada em um relatório pronto em Excel."""

from __future__ import annotations

import re
import unicodedata
from pathlib import Path

import pandas as pd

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
