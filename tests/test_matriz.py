from openpyxl import load_workbook

from spec2excel import Paragrafo
from spec2excel.matriz import COLUNAS, RESPONSAVEIS, caminho_saida_padrao, gerar_matriz


def _paragrafos():
    return [
        Paragrafo(texto="1 OBJETIVO", pagina=1, tipo="Título", item_spec="1", secao="1 OBJETIVO", id_req="REQ-0001"),
        Paragrafo(texto="=SOMA(A1) não é fórmula", pagina=1, item_spec="1", secao="1 OBJETIVO", id_req="REQ-0002"),
        Paragrafo(texto="Texto com controle\x07 invisível", pagina=2, item_spec="1", secao="1 OBJETIVO", id_req="REQ-0003"),
    ]


def test_matriz_gerada(tmp_path):
    destino = gerar_matriz(_paragrafos(), tmp_path / "m.xlsx", nome_pdf="spec.pdf", total_paginas=2)
    wb = load_workbook(destino)
    assert wb.sheetnames == ["Matriz", "Listas", "Info"]

    ws = wb["Matriz"]
    assert [c.value for c in ws[1]] == [nome for nome, _ in COLUNAS]
    assert ws["A2"].value == "REQ-0001" and ws["A2"].font.bold
    assert ws["E3"].value == "=SOMA(A1) não é fórmula"
    assert ws["E3"].data_type == "s"
    assert ws["E4"].value == "Texto com controle invisível"
    assert ws["D4"].value == 2
    assert ws.freeze_panes == "A2"
    assert ws.auto_filter.ref == "A1:H4"

    formulas = sorted(dv.formula1 for dv in ws.data_validations.dataValidation)
    assert formulas == ["=Listas!$A$2:$A$30", "=Listas!$B$2:$B$30"]
    assert [wb["Listas"].cell(row=i, column=1).value for i in range(2, 2 + len(RESPONSAVEIS))] == RESPONSAVEIS
    assert wb["Info"]["B6"].value == 2  # requisitos (sem contar títulos)


def test_caminho_saida_padrao():
    assert caminho_saida_padrao(r"C:\docs\ET-001.pdf").name == "ET-001_matriz.xlsx"
