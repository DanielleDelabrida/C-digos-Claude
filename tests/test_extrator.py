import sys
from pathlib import Path

import pymupdf
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent))
from gerar_pdf_teste import CABECALHO, criar_pdf, criar_pdf_quebra_automatica, esperado  # noqa: E402

from spec2excel import PdfSemTexto, extrair_paragrafos  # noqa: E402


@pytest.fixture(scope="module")
def resultado(tmp_path_factory):
    pdf = criar_pdf(tmp_path_factory.mktemp("pdf") / "spec.pdf")
    return extrair_paragrafos(pdf)


def test_total_de_paginas(resultado):
    _, paginas = resultado
    assert paginas == 2


def test_texto_identico_ao_original(resultado):
    paragrafos, _ = resultado
    textos = [p.texto for p in paragrafos]
    assert textos == [e[3] for e in esperado()]


def test_tipo_item_e_pagina(resultado):
    paragrafos, _ = resultado
    obtido = [(p.tipo, p.item_spec, p.pagina) for p in paragrafos]
    assert obtido == [(e[0], e[1], e[2]) for e in esperado()]


def test_cabecalho_e_rodape_removidos(resultado):
    paragrafos, _ = resultado
    for p in paragrafos:
        assert CABECALHO not in p.texto
        assert "Página" not in p.texto


def test_secao_atribuida(resultado):
    paragrafos, _ = resultado
    por_texto = {p.texto[:12]: p for p in paragrafos}
    assert por_texto["2.1.1 O forn"].secao == "2.1 Condições de serviço"
    assert por_texto["- Data book "].secao == "3 DOCUMENTAÇÃO"


def test_ids_sequenciais(resultado):
    paragrafos, _ = resultado
    assert [p.id_req for p in paragrafos[:3]] == ["REQ-0001", "REQ-0002", "REQ-0003"]


def test_quebra_automatica_de_linha(tmp_path):
    """Texto justificado em várias linhas e páginas: cada parágrafo idêntico ao original."""
    pdf, esp = criar_pdf_quebra_automatica(tmp_path / "word.pdf")
    paragrafos, paginas = extrair_paragrafos(pdf)
    assert paginas >= 2
    assert [(p.tipo, p.item_spec, p.texto) for p in paragrafos] == esp


def test_pdf_sem_texto(tmp_path):
    doc = pymupdf.open()
    doc.new_page()
    caminho = tmp_path / "vazio.pdf"
    doc.save(caminho)
    doc.close()
    with pytest.raises(PdfSemTexto):
        extrair_paragrafos(caminho)
