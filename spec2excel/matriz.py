"""Geração da matriz de responsabilidade (.xlsx) a partir dos parágrafos extraídos."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from .extrator import TITULO, Paragrafo

COLUNAS = [
    ("ID Req", 11),
    ("Nº Item Spec", 14),
    ("Seção / Título", 34),
    ("Página", 8),
    ("Texto do Requisito (original)", 90),
    ("Responsável", 18),
    ("Status", 20),
    ("Comentários", 40),
]
RESPONSAVEIS = ["Medidor", "Software", "Rede", "Suporte", "Projeto"]
STATUS = ["Atende", "Não atende", "Atende parcialmente", "N.A.", "Em análise", "Desenvolvimento"]

_AZUL = PatternFill("solid", fgColor="1F4E78")
_CINZA = PatternFill("solid", fgColor="D9D9D9")
_BORDA = Border(*(Side(style="thin", color="BFBFBF"),) * 4)
_TOPO = Alignment(vertical="top", wrap_text=True)


def caminho_saida_padrao(caminho_pdf: str | Path) -> Path:
    p = Path(caminho_pdf)
    return p.with_name(f"{p.stem}_matriz.xlsx")


def gerar_matriz(
    paragrafos: list[Paragrafo],
    caminho_xlsx: str | Path,
    nome_pdf: str = "",
    total_paginas: int = 0,
) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "Matriz"

    # Cabeçalho
    for col, (nome, largura) in enumerate(COLUNAS, start=1):
        c = ws.cell(row=1, column=col, value=nome)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = _AZUL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = _BORDA
        ws.column_dimensions[get_column_letter(col)].width = largura
    ws.row_dimensions[1].height = 30

    # Linhas
    for lin, p in enumerate(paragrafos, start=2):
        # Caracteres de controle invisíveis do PDF não são aceitos pelo Excel
        texto = ILLEGAL_CHARACTERS_RE.sub("", p.texto)
        secao = ILLEGAL_CHARACTERS_RE.sub("", p.secao)
        valores = [p.id_req, p.item_spec, secao, p.pagina, texto, None, None, None]
        for col, v in enumerate(valores, start=1):
            c = ws.cell(row=lin, column=col, value=v)
            c.alignment = _TOPO
            c.border = _BORDA
            if col in (3, 5) and isinstance(v, str):
                # Garante que o texto seja gravado como texto (nunca interpretado como fórmula)
                c.data_type = "s"
        ws.cell(row=lin, column=4).alignment = Alignment(horizontal="center", vertical="top")
        if p.tipo == TITULO:
            for col in range(1, len(COLUNAS) + 1):
                ws.cell(row=lin, column=col).font = Font(bold=True)
                ws.cell(row=lin, column=col).fill = _CINZA

    ultima = max(len(paragrafos) + 1, 2)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(COLUNAS))}{ultima}"

    # Aba de listas (editável) + validações
    wl = wb.create_sheet("Listas")
    wl["A1"], wl["B1"] = "Responsável", "Status"
    wl["A1"].font = wl["B1"].font = Font(bold=True)
    for i, v in enumerate(RESPONSAVEIS, start=2):
        wl.cell(row=i, column=1, value=v)
    for i, v in enumerate(STATUS, start=2):
        wl.cell(row=i, column=2, value=v)
    wl.column_dimensions["A"].width = 18
    wl.column_dimensions["B"].width = 22

    # Faixas com folga para a usuária acrescentar opções na aba Listas
    dv_resp = DataValidation(type="list", formula1="=Listas!$A$2:$A$30", allow_blank=True)
    dv_stat = DataValidation(type="list", formula1="=Listas!$B$2:$B$30", allow_blank=True)
    ws.add_data_validation(dv_resp)
    ws.add_data_validation(dv_stat)
    dv_resp.add(f"F2:F{ultima}")
    dv_stat.add(f"G2:G{ultima}")

    # Aba Info
    wi = wb.create_sheet("Info")
    n_req = sum(1 for p in paragrafos if p.tipo != TITULO)
    info = [
        ("Documento de origem", nome_pdf),
        ("Gerado em", datetime.now().strftime("%d/%m/%Y %H:%M")),
        ("Total de páginas", total_paginas),
        ("Total de linhas", len(paragrafos)),
        ("Títulos de seção", len(paragrafos) - n_req),
        ("Requisitos (parágrafos)", n_req),
    ]
    for i, (k, v) in enumerate(info, start=1):
        wi.cell(row=i, column=1, value=k).font = Font(bold=True)
        wi.cell(row=i, column=2, value=v).alignment = Alignment(horizontal="left")
    wi.column_dimensions["A"].width = 26
    wi.column_dimensions["B"].width = 60

    destino = Path(caminho_xlsx)
    wb.save(destino)
    return destino
