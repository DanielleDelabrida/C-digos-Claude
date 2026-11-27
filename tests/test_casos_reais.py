"""Casos encontrados em especificações reais (Word -> PDF)."""

import pymupdf
import pytest

from spec2excel import extrair_paragrafos

CORPO = "O fornecedor deverá apresentar a documentação técnica completa para aprovação da"


@pytest.fixture(scope="module")
def paragrafos(tmp_path_factory):
    caminho = tmp_path_factory.mktemp("real") / "real.pdf"
    doc = pymupdf.open()
    total = 3
    for n in range(1, total + 1):
        pg = doc.new_page(width=595, height=842)
        # Cabeçalho em tabela, terminando a ~12,4% da altura (como no PDF real)
        pg.insert_text((85, 72), "Especificação Técnica Infraestrutura de Medição", fontsize=11)
        pg.insert_text((496, 102), f"Página {n} de {total}", fontsize=8)
    p1, p2, p3 = doc[0], doc[1], doc[2]

    # Sumário
    p1.insert_text((85, 150), "Sumário", fontname="hebo", fontsize=12)
    p1.insert_text((85, 175), "2.2. Equipamentos Configurados " + "." * 60 + " 2", fontsize=10)
    p1.insert_text((85, 190), "ANEXO 1 - COMANDOS " + "." * 70 + " 3", fontsize=10)

    # Número do item e texto em "colunas" separadas, na mesma linha (numeração automática do Word)
    tw = pymupdf.TextWriter(p2.rect)
    tw.append((85, 140), "2.2.", fontsize=10)
    tw.append((121, 140), "Equipamentos Configurados em Fábrica", fontsize=12)
    tw.append((85, 170), "2.2.1.", fontsize=10)
    tw.append((121, 170), "A CONTRATADA deve entregar os equipamentos configurados.", fontsize=10)
    tw.write_text(p2)

    # Parágrafo que continua na linha seguinte começando com maiúscula (nome próprio)
    tw = pymupdf.TextWriter(p2.rect)
    linha1 = "2.2.2. " + CORPO
    tw.append((85, 200), linha1, fontsize=10)
    tw.write_text(p2)
    largura = pymupdf.get_text_length(linha1, fontsize=10)
    p2.insert_text((121, 226), "Cemig, no prazo de 30 dias.", fontsize=10)  # bloco separado

    # Anexo com corpo em fonte 11 (não é título) e tabela de códigos
    p3.insert_text((174, 140), "ANEXO 1 - COMANDOS PARA OS MEDIDORES", fontname="hebo", fontsize=11)
    p3.insert_text((103, 180), "a) Leitura dos totalizadores atuais", fontsize=11)
    p3.insert_text((103, 196), "b) Parametrização de Data e Hora", fontsize=11)
    p3.insert_text((85, 240), "1 Dia, mês e ano atuais", fontsize=11)
    p3.insert_text((85, 262), "2 Hora, minuto e segundo atuais", fontsize=11)
    doc.save(caminho)
    doc.close()
    assert 300 < largura < 595 - 85 - 40  # linha 1 do 2.2.2 larga, mas dentro da página
    return extrair_paragrafos(caminho)[0]


def _por_inicio(paragrafos, inicio):
    return next(p for p in paragrafos if p.texto.startswith(inicio))


def test_cabecalho_removido(paragrafos):
    assert not any("Página" in p.texto or "Infraestrutura de Medição" in p.texto for p in paragrafos)


def test_sumario_descartado(paragrafos):
    assert not any("....." in p.texto or p.texto == "Sumário" for p in paragrafos)


def test_numero_e_titulo_em_colunas(paragrafos):
    t = _por_inicio(paragrafos, "2.2. ")
    assert t.texto == "2.2. Equipamentos Configurados em Fábrica"
    assert t.tipo == "Título" and t.item_spec == "2.2"
    r = _por_inicio(paragrafos, "2.2.1.")
    assert r.texto == "2.2.1. A CONTRATADA deve entregar os equipamentos configurados."
    assert r.tipo == "Requisito" and r.item_spec == "2.2.1"


def test_continuacao_com_maiuscula(paragrafos):
    r = _por_inicio(paragrafos, "2.2.2.")
    assert r.texto == "2.2.2. " + CORPO + " Cemig, no prazo de 30 dias."


def test_anexo(paragrafos):
    anexo = _por_inicio(paragrafos, "ANEXO 1")
    assert anexo.tipo == "Título" and anexo.item_spec == "Anexo 1"
    a = _por_inicio(paragrafos, "a) Leitura")
    assert a.tipo == "Requisito" and a.item_spec == "Anexo 1 a)"
    assert a.secao == "ANEXO 1 - COMANDOS PARA OS MEDIDORES"


def test_linhas_de_tabela_separadas(paragrafos):
    l1 = _por_inicio(paragrafos, "1 Dia")
    l2 = _por_inicio(paragrafos, "2 Hora")
    assert l1.texto == "1 Dia, mês e ano atuais" and l1.tipo == "Requisito"
    assert l2.texto == "2 Hora, minuto e segundo atuais" and l2.tipo == "Requisito"


def test_tabela_uma_linha_por_linha_e_na_posicao_certa(tmp_path):
    """Tabela com bordas: cada linha vira uma linha da matriz, células separadas por ' | ',
    encaixada depois do texto que a precede, mesmo com rodapé gravado antes no PDF."""
    doc = pymupdf.open()
    pg = doc.new_page(width=595, height=842)
    pg.insert_text((85, 800), "Documento controlado", fontsize=8)  # rodapé gravado primeiro
    pg.insert_text((85, 120), "5.3.10.2. Dimensões Máximas", fontname="hebo", fontsize=11)
    pg.insert_text((85, 145), "Conforme Tabela abaixo:", fontsize=10)
    linhas = [("Medidor", "Altura (mm)"), ("Monofásico", "190"), ("Polifásico até 120 A", "280")]
    y0, alt, xs = 160, 20, (85, 300, 500)
    for i, (a, b) in enumerate(linhas):
        y = y0 + i * alt
        pg.insert_text((xs[0] + 4, y + 14), a, fontsize=10)
        pg.insert_text((xs[1] + 4, y + 14), b, fontsize=10)
    for i in range(len(linhas) + 1):
        pg.draw_line((xs[0], y0 + i * alt), (xs[2], y0 + i * alt))
    for x in xs:
        pg.draw_line((x, y0), (x, y0 + len(linhas) * alt))
    pg.insert_text((85, 260), "6. DISPOSIÇÕES FINAIS", fontname="hebo", fontsize=11)
    caminho = tmp_path / "tabela.pdf"
    doc.save(caminho)
    doc.close()

    ps, _ = extrair_paragrafos(caminho)
    textos = [p.texto for p in ps]
    i = textos.index("Conforme Tabela abaixo:")
    assert textos[i + 1 : i + 4] == ["Medidor | Altura (mm)", "Monofásico | 190", "Polifásico até 120 A | 280"]
    assert textos[i + 4] == "6. DISPOSIÇÕES FINAIS"
    for p in ps[i + 1 : i + 4]:
        assert p.tipo == "Requisito" and p.item_spec == "5.3.10.2"


def test_cabecalho_alto_numero_duplicado_e_falsa_tabela(tmp_path):
    """Casos da ES.DT.EPF: quadro de cabeçalho até ~17% da página com a palavra
    'RESERVADA', número do item desenhado duas vezes pelo Word ('1.' sobre
    '1. OBJETIVO') e fundos brancos atrás de cada palavra (falsa tabela)."""
    caminho = tmp_path / "epf.pdf"
    doc = pymupdf.open()
    for n in range(1, 4):
        pg = doc.new_page(width=595, height=842)
        pg.insert_text((85, 60), "ESPECIFICAÇÃO TÉCNICA DE MEDIDORES", fontsize=10)
        pg.insert_text((445, 138), "RESERVADA", fontsize=9)  # 16,4% da altura
        pg.insert_text((492, 810), f"PÁGINA {n} DE 3", fontsize=7)
    p1 = doc[0]
    tw = pymupdf.TextWriter(p1.rect)
    tw.append((57, 180), "1.", font=pymupdf.Font("hebo"), fontsize=10)
    tw.write_text(p1)
    p1.insert_text((57, 180), "1. OBJETIVO", fontname="hebo", fontsize=10)
    p1.insert_text((71, 200), "Neste documento estão estabelecidos os critérios de homologação.", fontsize=10)
    # palavras com fundo branco, uma ao lado da outra (realce do Word)
    x = 71
    for palavra in "Os medidores devem possuir modelo aprovado pelo INMETRO para uso.".split():
        larg = pymupdf.get_text_length(palavra + " ", fontsize=10)
        for y in (220, 232):
            p1.draw_rect(pymupdf.Rect(x, y - 9, x + larg, y + 3), color=None, fill=(1, 1, 1))
        x += larg
    p1.insert_text((71, 229), "Os medidores devem possuir modelo aprovado pelo INMETRO para uso.", fontsize=10)
    doc[1].insert_text((71, 180), "Texto da segunda página.", fontsize=10)
    doc.save(caminho)
    doc.close()

    pars = extrair_paragrafos(caminho)[0]
    textos = [p.texto for p in pars]
    assert not any("RESERVADA" in t or "ESPECIFICAÇÃO" in t for t in textos)
    assert "1." not in textos
    assert textos.count("1. OBJETIVO") == 1
    assert "Os medidores devem possuir modelo aprovado pelo INMETRO para uso." in textos
    assert not any(" | " in t for t in textos)
