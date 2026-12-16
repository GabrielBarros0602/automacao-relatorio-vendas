import math

import pandas as pd
import pytest
from openpyxl import load_workbook

from gerar_dados_exemplo import gerar
from gerar_relatorio import calcular, exportar, ler_planilha, limpar, para_numero, principal


@pytest.mark.parametrize(
    "entrada, esperado",
    [
        ("R$ 1.299,90", 1299.90),
        ("59,90", 59.90),
        ("59.90", 59.90),
        (120, 120.0),
        (" R$ 10,00 ", 10.0),
    ],
)
def test_para_numero_converte_formatos(entrada, esperado):
    assert para_numero(entrada) == pytest.approx(esperado)


@pytest.mark.parametrize("entrada", [None, float("nan"), "", "abc"])
def test_para_numero_devolve_nan_para_invalidos(entrada):
    assert math.isnan(para_numero(entrada))


def _planilha_bagunçada() -> pd.DataFrame:
    return pd.DataFrame(
        {
            "Pedido": [1, 2, 1, 3, 4],
            "Data": ["01/06/2026", pd.Timestamp("2026-06-02"), "01/06/2026", "03/06/2026", "04/06/2026"],
            "Produto": ["Camiseta ", "camiseta", "Camiseta ", "Boné", "Boné"],
            "Categoria": ["Roupas", "Roupas", "Roupas", "Acessórios", "Acessórios"],
            "Vendedor": ["ana", " ANA", "ana", "Bruno", "Bruno"],
            "Região": ["Sul", "Sul", "Sul", "Sudeste", "Sudeste"],
            "Quantidade": [2, 1, 2, 3, None],
            "Preço Unitário": ["R$ 50,00", 50, "R$ 50,00", "10,00", 10],
        }
    )


def test_limpar_padroniza_remove_duplicadas_e_incompletas():
    limpo, qualidade = limpar(_planilha_bagunçada())

    assert qualidade["linhas_lidas"] == 5
    assert qualidade["duplicadas_removidas"] == 1  # linha 3 repete a linha 1
    assert qualidade["incompletas_removidas"] == 1  # última linha sem quantidade
    assert qualidade["linhas_finais"] == 3
    assert set(limpo["produto"]) == {"Camiseta", "Boné"}
    assert set(limpo["vendedor"]) == {"Ana", "Bruno"}
    assert limpo["total"].sum() == pytest.approx(2 * 50 + 1 * 50 + 3 * 10)


def test_calcular_indicadores():
    limpo, _ = limpar(_planilha_bagunçada())
    indicadores = calcular(limpo)

    assert indicadores["faturamento"] == pytest.approx(180.0)
    assert indicadores["pedidos"] == 3
    assert indicadores["unidades"] == 6
    assert indicadores["ticket_medio"] == pytest.approx(60.0)
    assert indicadores["melhor_produto"] == "Camiseta"
    assert indicadores["melhor_vendedor"] == "Ana"


def test_limpar_recusa_planilha_sem_colunas_obrigatorias():
    with pytest.raises(ValueError, match="Colunas ausentes"):
        limpar(pd.DataFrame({"Pedido": [1], "Data": ["01/06/2026"], "Produto": ["x"]}))


def test_vendas_identicas_com_pedidos_diferentes_nao_sao_duplicadas():
    base = _planilha_bagunçada().iloc[[0]]
    duas_vendas_iguais = pd.concat([base, base.assign(Pedido=99)], ignore_index=True)
    limpo, qualidade = limpar(duas_vendas_iguais)

    assert qualidade["duplicadas_removidas"] == 0
    assert len(limpo) == 2


def test_principal_retorna_erro_para_arquivo_inexistente(capsys):
    assert principal(["--entrada", "nao_existe.xlsx"]) == 1
    assert "Arquivo não encontrado" in capsys.readouterr().err


def test_ler_planilha_aceita_csv_com_ponto_e_virgula(tmp_path):
    arquivo = tmp_path / "vendas.csv"
    _planilha_bagunçada().to_csv(arquivo, sep=";", index=False)

    lida = ler_planilha(arquivo)

    assert len(lida) == 5
    assert "Preço Unitário" in lida.columns


def test_ler_planilha_recusa_formato_desconhecido(tmp_path):
    arquivo = tmp_path / "vendas.txt"
    arquivo.write_text("x", encoding="utf-8")
    with pytest.raises(ValueError, match="Formato não suportado"):
        ler_planilha(arquivo)


def test_exportar_gera_as_abas_e_os_numeros_do_resumo(tmp_path):
    limpo, qualidade = limpar(_planilha_bagunçada())
    destino = tmp_path / "relatorio.xlsx"

    exportar(limpo, calcular(limpo), qualidade, destino)

    wb = load_workbook(destino)
    assert wb.sheetnames == ["Resumo", "Por produto", "Por vendedor", "Por mês", "Dados limpos"]
    resumo = wb["Resumo"]
    assert resumo["A2"].value == "Período: 01/06/2026 a 03/06/2026"
    assert [resumo.cell(row=5, column=c).value for c in (1, 2, 3, 4)] == [180.0, 3, 6, 60.0]
    assert wb["Dados limpos"].max_row == 4  # cabeçalho + 3 vendas válidas


def test_principal_gera_o_relatorio_de_ponta_a_ponta(tmp_path, capsys):
    entrada = tmp_path / "vendas.xlsx"
    saida = tmp_path / "saida" / "relatorio.xlsx"
    _planilha_bagunçada().to_excel(entrada, index=False)

    codigo = principal(["--entrada", str(entrada), "--saida", str(saida)])

    texto = capsys.readouterr().out
    assert codigo == 0
    assert saida.exists()
    assert "Duplicadas removidas: 1" in texto
    assert "Incompletas removidas: 1" in texto
    assert "Faturamento: R$ 180.00" in texto


def test_dados_de_exemplo_sao_reproduziveis_e_realmente_bagunçados():
    primeira, segunda = gerar(), gerar()

    pd.testing.assert_frame_equal(primeira, segunda)
    _, qualidade = limpar(primeira)
    assert qualidade["duplicadas_removidas"] == 15
    assert qualidade["incompletas_removidas"] == 18
