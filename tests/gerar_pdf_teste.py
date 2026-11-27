"""Gera um PDF sintético de especificação técnica com o texto esperado conhecido.

Uso direto:  python tests/gerar_pdf_teste.py saida.pdf
"""

from __future__ import annotations

import sys
from pathlib import Path

import pymupdf

CABECALHO = "ESPECIFICAÇÃO TÉCNICA ET-001 - Rev. 0"
RODAPE = "Página {n} de {total}"

# (tipo, item_spec esperado, linhas como aparecem no PDF, texto esperado)
# tipo: "T" título (negrito), "P" parágrafo normal
CONTEUDO = [
    ("T", "1", ["1 OBJETIVO"], "1 OBJETIVO"),
    ("P", "1", [
        "Esta especificação estabelece os requisitos mínimos para o fornecimento de",
        "painéis elétricos de baixa tensão destinados à subestação principal.",
    ], None),
    ("T", "2", ["2 REQUISITOS GERAIS"], "2 REQUISITOS GERAIS"),
    ("T", "2.1", ["2.1 Condições de serviço"], "2.1 Condições de serviço"),
    ("P", "2.1.1", [
        "2.1.1 O fornecedor deve garantir a operação contínua dos equipamentos em",
        "temperatura ambiente de até 40 °C e umidade relativa de 95%.",
    ], None),
    ("P", "2.1.2", [
        "2.1.2 Os painéis devem possuir grau de proteção mínimo IP54, conforme",
        "ABNT NBR IEC 60529.",
    ], None),
    ("P", "2.1.2 a)", ["a) tensão nominal: 380 V;"], None),
    ("P", "2.1.2 b)", ["b) frequência: 60 Hz;"], None),
    ("P", "2.1.2 c)", ["c) corrente de curto-circuito: 50 kA."], None),
    ("T", "2.2", ["2.2 Estrutura"], "2.2 Estrutura"),
    ("P", "2.2", [
        "A estrutura deverá ser auto-",
        "portante, fabricada em chapa de aço com espessura mínima de 2,0 mm.",
    ], "A estrutura deverá ser auto-portante, fabricada em chapa de aço com espessura mínima de 2,0 mm."),
]

# Parágrafo longo que atravessa a quebra de página (vai no fim da página 1)
CONTINUACAO = (
    "P", "2.2.1",
    ["2.2.1 A pintura deverá ser executada em epóxi na cor cinza Munsell N6.5, com"],
    ["espessura mínima de película seca de 120 µm, e o fornecedor apresentará o",
     "plano de pintura para aprovação do cliente."],
)
CONTEUDO_PAG2 = [
    ("T", "3", ["3 DOCUMENTAÇÃO"], "3 DOCUMENTAÇÃO"),
    ("P", "3", [
        "O fornecedor deverá entregar os desenhos dimensionais, diagramas unifilares e",
        "manuais de operação em formato PDF editável.",
    ], None),
    ("P", "3", ["- Data book completo;"], None),
    ("P", "3", ["- Certificados de ensaio de rotina."], None),
]


def _texto_esperado(linhas):
    return " ".join(linhas)


def esperado() -> list[tuple[str, str, int, str]]:
    """Lista (tipo, item, página, texto) na ordem em que deve sair do extrator."""
    saida = []
    for tipo, item, linhas, txt in CONTEUDO:
        saida.append(("Título" if tipo == "T" else "Requisito", item, 1, txt or _texto_esperado(linhas)))
    _, item, l1, l2 = CONTINUACAO
    saida.append(("Requisito", item, 1, _texto_esperado(l1 + l2)))
    for tipo, it, linhas, txt in CONTEUDO_PAG2:
        saida.append(("Título" if tipo == "T" else "Requisito", it, 2, txt or _texto_esperado(linhas)))
    return saida


def criar_pdf(caminho: str | Path) -> Path:
    doc = pymupdf.open()
    total = 2
    entre_linhas, entre_paragrafos = 14, 26

    def nova_pagina(n):
        pg = doc.new_page(width=595, height=842)
        pg.insert_text((60, 40), CABECALHO, fontname="helv", fontsize=8)
        pg.insert_text((260, 815), RODAPE.format(n=n, total=total), fontname="helv", fontsize=8)
        return pg

    def escrever(pg, y, tipo, linhas):
        for ln in linhas:
            if tipo == "T":
                pg.insert_text((60, y), ln, fontname="hebo", fontsize=11)
            else:
                pg.insert_text((60, y), ln, fontname="helv", fontsize=10)
            y += entre_linhas
        return y + (entre_paragrafos - entre_linhas)

    pg = nova_pagina(1)
    y = 110
    for tipo, _, linhas, _ in CONTEUDO:
        y = escrever(pg, y, tipo, linhas)
    # última linha da página 1 = início do parágrafo que continua
    y = max(y, 600)
    escrever(pg, y, "P", CONTINUACAO[2])

    pg = nova_pagina(2)
    y = escrever(pg, 110, "P", CONTINUACAO[3])
    for tipo, _, linhas, _ in CONTEUDO_PAG2:
        y = escrever(pg, y, tipo, linhas)

    destino = Path(caminho)
    doc.save(destino)
    doc.close()
    return destino


FRASE = (
    "O fornecedor deverá apresentar, em até 30 dias após a emissão do pedido de compra, "
    "a lista de documentos técnicos, contendo desenhos, memoriais de cálculo, folhas de dados "
    "e procedimentos de ensaio, os quais serão submetidos à aprovação do cliente."
)


def criar_pdf_quebra_automatica(caminho: str | Path) -> tuple[Path, list[tuple[str, str, str]]]:
    """PDF com texto justificado e quebra automática de linha (como gerado pelo Word).

    Retorna o caminho e a lista esperada (tipo, item, texto).
    """
    esperado_ = [("Título", "1", "1 ESCOPO"), ("Requisito", "1", f"{FRASE} {FRASE}")]
    html = f"<h2>1 ESCOPO</h2><p>{FRASE} {FRASE}</p>"
    for s in range(2, 6):
        html += f"<h2>{s} SEÇÃO {s}</h2>"
        esperado_.append(("Título", str(s), f"{s} SEÇÃO {s}"))
        for k in range(1, 4):
            texto = f"{s}.{k} " + " ".join([FRASE] * (k % 3 + 1))
            html += f"<p>{texto}</p>"
            esperado_.append(("Requisito", f"{s}.{k}", texto))
    html += "<ol>" + "".join(f"<li>item {i} da lista de normas aplicáveis;</li>" for i in range(1, 4)) + "</ol>"
    esperado_ += [("Requisito", f"5.3 {i}.", f"{i}. item {i} da lista de normas aplicáveis;") for i in range(1, 4)]

    story = pymupdf.Story(
        html, user_css="body{font-family:sans-serif;font-size:10pt;text-align:justify} h2{font-weight:bold}"
    )
    destino = Path(caminho)
    escritor = pymupdf.DocumentWriter(str(destino))
    pagina = pymupdf.paper_rect("a4")
    area = pagina + (60, 70, -60, -70)
    mais = 1
    while mais:
        dev = escritor.begin_page(pagina)
        mais, _ = story.place(area)
        story.draw(dev)
        escritor.end_page()
    escritor.close()

    doc = pymupdf.open(str(destino))
    for i, pg in enumerate(doc, 1):
        pg.insert_text((60, 40), "ET-XYZ-001 Rev.B  Especificação de painéis", fontsize=8)
        pg.insert_text((500, 815), f"{i}/{doc.page_count}", fontsize=8)
    doc.saveIncr()
    doc.close()
    return destino, esperado_


if __name__ == "__main__":
    print(criar_pdf(sys.argv[1] if len(sys.argv) > 1 else "exemplo_spec.pdf"))
