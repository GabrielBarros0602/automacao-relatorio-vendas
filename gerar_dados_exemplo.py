"""Gera uma planilha de vendas de exemplo, propositalmente "bagunçada".

Simula o tipo de arquivo que uma loja pequena mantém à mão: nomes escritos de
formas diferentes, preços como texto, datas em formatos mistos, linhas
duplicadas e células vazias. Os dados são fictícios.

Uso:
    python gerar_dados_exemplo.py
"""

from pathlib import Path
from typing import cast

import numpy as np
import pandas as pd
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.worksheet.worksheet import Worksheet

SEMENTE = 42
N_LINHAS = 600
SAIDA = Path("dados/vendas_exemplo.xlsx")

PRODUTOS = {
    # produto: (categoria, preço de tabela)
    "Camiseta Básica": ("Roupas", 59.90),
    "Calça Jeans": ("Roupas", 149.90),
    "Tênis Casual": ("Calçados", 229.90),
    "Mochila Urbana": ("Acessórios", 119.90),
    "Boné Aba Curva": ("Acessórios", 49.90),
    "Jaqueta Corta-Vento": ("Roupas", 199.90),
}
VENDEDORES = ["Ana Souza", "Bruno Lima", "Carla Dias", "Diego Rocha"]
REGIOES = ["Sul", "Sudeste", "Nordeste"]


def gerar() -> pd.DataFrame:
    rng = np.random.default_rng(SEMENTE)

    datas = pd.to_datetime("2026-06-01") + pd.to_timedelta(rng.integers(0, 183, N_LINHAS), unit="D")
    nomes = rng.choice(list(PRODUTOS), N_LINHAS)
    df = pd.DataFrame(
        {
            "Pedido": np.arange(1001, 1001 + N_LINHAS),
            "Data": datas,
            "Produto": nomes,
            "Categoria": [PRODUTOS[p][0] for p in nomes],
            "Vendedor": rng.choice(VENDEDORES, N_LINHAS),
            "Região": rng.choice(REGIOES, N_LINHAS),
            "Quantidade": rng.integers(1, 6, N_LINHAS).astype(float),
            "Preço Unitário": [PRODUTOS[p][1] for p in nomes],
        }
    )

    # --- sujeira típica de planilha feita à mão -------------------------
    # 1) nomes com espaços sobrando e caixa diferente
    ruido = rng.random(N_LINHAS)
    df.loc[ruido < 0.10, "Produto"] = df["Produto"].str.lower() + " "
    df.loc[(ruido >= 0.10) & (ruido < 0.18), "Vendedor"] = " " + df["Vendedor"].str.upper()

    # 2) preços digitados como texto, no formato brasileiro
    texto = rng.random(N_LINHAS) < 0.20
    df["Preço Unitário"] = df["Preço Unitário"].astype(object)
    df.loc[texto, "Preço Unitário"] = df.loc[texto, "Preço Unitário"].map(
        lambda v: f"R$ {v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    )

    # 3) datas como texto dd/mm/aaaa em parte das linhas
    como_texto = rng.random(N_LINHAS) < 0.25
    df["Data"] = df["Data"].astype(object)
    df.loc[como_texto, "Data"] = df.loc[como_texto, "Data"].map(lambda d: d.strftime("%d/%m/%Y"))

    # 4) células vazias (quantidade ou preço faltando)
    vazias = rng.choice(N_LINHAS, 18, replace=False)
    df.loc[vazias[:9], "Quantidade"] = np.nan
    df.loc[vazias[9:], "Preço Unitário"] = np.nan

    # 5) linhas duplicadas (mesmo registro lançado duas vezes)
    duplicadas = df.sample(15, random_state=SEMENTE)
    df = pd.concat([df, duplicadas], ignore_index=True)

    return df.sample(frac=1, random_state=SEMENTE).reset_index(drop=True)


if __name__ == "__main__":
    SAIDA.parent.mkdir(parents=True, exist_ok=True)
    tabela = gerar()
    tabela.to_excel(SAIDA, index=False)

    # larguras de coluna legíveis, como numa planilha de uso real
    from openpyxl import load_workbook

    wb = load_workbook(SAIDA)
    aba = cast(Worksheet, wb.active)
    for letra, largura in zip("ABCDEFGH", [10, 14, 22, 14, 14, 12, 12, 16], strict=True):
        aba.column_dimensions[letra].width = largura
    for celula in aba["B"][1:]:
        if not isinstance(celula.value, str):
            celula.number_format = "dd/mm/yyyy"
    aba.page_setup.orientation = "landscape"
    aba.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    aba.page_setup.fitToWidth, aba.page_setup.fitToHeight = 1, 0
    wb.save(SAIDA)
    print(f"{len(tabela)} linhas gravadas em {SAIDA}")
