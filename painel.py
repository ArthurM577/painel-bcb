"""Baixa Selic, IPCA e dólar do Banco Central, guarda em SQLite e monta uma planilha com gráficos.

Uso: python painel.py [--anos 3] [--banco dados.db] [--saida painel.xlsx]
"""
import argparse
import json
import sqlite3
import time
import urllib.request
from datetime import date, datetime

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

API = "https://api.bcb.gov.br/dados/serie/bcdata.sgs.{codigo}/dados?formato=json&dataInicial={ini:%d/%m/%Y}&dataFinal={fim:%d/%m/%Y}"
SERIES = {"selic": 432, "ipca": 433, "dolar": 1}

# Último valor de cada mês para Selic e dólar. O IPCA já vem mensal.
RESUMO = """
WITH ultimo AS (
    SELECT serie, substr(dia, 1, 7) AS mes, valor,
           row_number() OVER (PARTITION BY serie, substr(dia, 1, 7) ORDER BY dia DESC) AS ordem
    FROM indicador
)
SELECT mes,
       max(CASE WHEN serie = 'selic' THEN valor END) AS selic,
       max(CASE WHEN serie = 'ipca'  THEN valor END) AS ipca,
       max(CASE WHEN serie = 'dolar' THEN valor END) AS dolar
FROM ultimo WHERE ordem = 1
GROUP BY mes ORDER BY mes
"""


def baixar(codigo, ini, fim, tentativas=3):
    """Lê uma série da API pública do Banco Central. Tenta de novo se a rede falhar."""
    url = API.format(codigo=codigo, ini=ini, fim=fim)
    for n in range(tentativas):
        try:
            with urllib.request.urlopen(url, timeout=20) as resposta:
                return json.load(resposta)
        except (OSError, ValueError):
            if n == tentativas - 1:
                raise
            time.sleep(2**n)


def limpar(linhas):
    """'31/12/2026', '13.75' vira ('2026-12-31', 13.75). Linha quebrada é ignorada."""
    boas = []
    for linha in linhas:
        try:
            dia = datetime.strptime(linha["data"], "%d/%m/%Y").date().isoformat()
            boas.append((dia, float(linha["valor"])))
        except (KeyError, TypeError, ValueError):
            continue
    return boas


def abrir(caminho):
    con = sqlite3.connect(caminho)
    con.execute("CREATE TABLE IF NOT EXISTS indicador (serie TEXT, dia TEXT, valor REAL, PRIMARY KEY (serie, dia))")
    return con


def guardar(con, serie, linhas):
    """Rodar duas vezes não duplica: o mesmo dia é atualizado."""
    with con:
        con.executemany(
            "INSERT INTO indicador VALUES (?, ?, ?) ON CONFLICT (serie, dia) DO UPDATE SET valor = excluded.valor",
            [(serie, dia, valor) for dia, valor in linhas],
        )


def ipca_12_meses(meses):
    """Acumulado de 12 meses. É produto, não soma: 1% ao mês dá 12,68% no ano."""
    saida = []
    for i in range(len(meses)):
        janela = meses[max(0, i - 11) : i + 1]
        if len(janela) < 12 or None in janela:
            saida.append(None)
            continue
        fator = 1.0
        for taxa in janela:
            fator *= 1 + taxa / 100
        saida.append(round((fator - 1) * 100, 2))
    return saida


def montar_planilha(linhas, caminho):
    livro = Workbook()
    aba = livro.active
    aba.title = "Dados"
    aba.append(["Mês", "Selic (% ao ano)", "IPCA (% no mês)", "Dólar (R$)", "IPCA em 12 meses (%)"])
    acumulado = ipca_12_meses([linha[2] for linha in linhas])
    for linha, soma in zip(linhas, acumulado):
        aba.append([*linha, soma])
    for celula in aba[1]:
        celula.font = Font(bold=True, color="FFFFFF")
        celula.fill = PatternFill("solid", fgColor="0C5B3F")
    for coluna in range(1, 6):
        aba.column_dimensions[get_column_letter(coluna)].width = 22
    for (celula,) in aba.iter_rows(min_row=2, min_col=4, max_col=4):
        celula.number_format = "0.0000"
    aba.freeze_panes = "A2"
    aba.auto_filter.ref = aba.dimensions

    painel = livro.create_sheet("Painel", 0)
    fim = len(linhas) + 1
    meses = Reference(aba, min_col=1, min_row=2, max_row=fim)
    for ancora, titulo, colunas, Tipo in [
        ("A1", "Selic e IPCA em 12 meses (%)", (2, 5), LineChart),
        ("A19", "Dólar no fim do mês (R$)", (4,), LineChart),
        ("L1", "IPCA de cada mês (%)", (3,), BarChart),
    ]:
        grafico = Tipo()
        grafico.title, grafico.width, grafico.height = titulo, 18, 8.5
        for coluna in colunas:
            grafico.add_data(Reference(aba, min_col=coluna, min_row=1, max_row=fim), titles_from_data=True)
        grafico.set_categories(meses)
        grafico.x_axis.delete = grafico.y_axis.delete = False
        if len(colunas) == 1:
            grafico.legend = None
        painel.add_chart(grafico, ancora)
    livro.save(caminho)


def main():
    p = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    p.add_argument("--anos", type=int, default=3, choices=range(1, 10), metavar="1-9")
    p.add_argument("--banco", default="dados.db")
    p.add_argument("--saida", default="painel.xlsx")
    a = p.parse_args()

    fim = date.today()
    ini = date(fim.year - a.anos, fim.month, 1)
    con = abrir(a.banco)
    for nome, codigo in SERIES.items():
        linhas = limpar(baixar(codigo, ini, fim))
        guardar(con, nome, linhas)
        print(f"{nome}: {len(linhas)} valores")
    resumo = con.execute(RESUMO).fetchall()
    con.close()
    if not resumo:
        raise SystemExit("O Banco Central não devolveu dados para esse período.")
    montar_planilha(resumo, a.saida)
    print(f"Planilha pronta: {a.saida} ({len(resumo)} meses)")


if __name__ == "__main__":
    main()
