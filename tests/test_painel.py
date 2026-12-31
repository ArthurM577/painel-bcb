import pytest
from openpyxl import load_workbook

import painel


def test_limpar_converte_e_ignora_linha_quebrada():
    linhas = [{"data": "31/12/2026", "valor": "13.75"}, {"data": "31/02/2026", "valor": "1"}, {"data": "01/01/2026", "valor": ""}, {}]
    assert painel.limpar(linhas) == [("2026-12-31", 13.75)]


def test_guardar_duas_vezes_atualiza_sem_duplicar():
    con = painel.abrir(":memory:")
    painel.guardar(con, "dolar", [("2026-12-30", 5.0)])
    painel.guardar(con, "dolar", [("2026-12-30", 5.5)])
    assert con.execute("SELECT * FROM indicador").fetchall() == [("dolar", "2026-12-30", 5.5)]


def test_resumo_usa_o_ultimo_dia_do_mes():
    con = painel.abrir(":memory:")
    painel.guardar(con, "dolar", [("2026-11-03", 5.1), ("2026-11-28", 5.4), ("2026-12-01", 5.6)])
    painel.guardar(con, "ipca", [("2026-11-01", 0.36)])
    assert con.execute(painel.RESUMO).fetchall() == [("2026-11", None, 0.36, 5.4), ("2026-12", None, None, 5.6)]


def test_ipca_acumulado_e_produto():
    assert painel.ipca_12_meses([1.0] * 12) == [None] * 11 + [12.68]


def test_ipca_acumulado_nao_inventa_mes_que_falta():
    assert painel.ipca_12_meses([1.0] * 6 + [None] + [1.0] * 6)[-1] is None


def test_baixar_tenta_de_novo_e_depois_desiste(monkeypatch):
    chamadas = []

    def cai(url, timeout):
        chamadas.append(url)
        raise OSError("sem rede")

    monkeypatch.setattr(painel.urllib.request, "urlopen", cai)
    monkeypatch.setattr(painel.time, "sleep", lambda s: None)
    with pytest.raises(OSError):
        painel.baixar(1, painel.date(2026, 1, 1), painel.date(2026, 1, 31))
    assert len(chamadas) == 3
    assert "dataInicial=01/01/2026&dataFinal=31/01/2026" in chamadas[0]


def test_planilha_tem_dados_e_tres_graficos(tmp_path):
    arquivo = tmp_path / "p.xlsx"
    painel.montar_planilha([(f"2026-{m:02}", 13.75, 1.0, 5.5) for m in range(1, 13)], arquivo)
    livro = load_workbook(arquivo)
    assert livro.sheetnames == ["Painel", "Dados"]
    assert len(livro["Painel"]._charts) == 3
    assert livro["Dados"]["E13"].value == 12.68
