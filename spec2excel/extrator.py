"""Extração de parágrafos de especificações técnicas em PDF.

Regra principal: o texto de cada parágrafo é mantido exatamente como está no PDF.
As únicas transformações feitas são:
  * juntar as linhas visuais de um mesmo parágrafo (a quebra de linha vira um espaço;
    se a linha termina em hífen, o hífen é mantido e a junção é feita sem espaço);
  * juntar o número do item ao seu texto quando o PDF os separa em colunas
    ("2.2." + "Equipamentos..." -> "2.2. Equipamentos...");
  * remover cabeçalhos, rodapés e números de página que se repetem nas páginas;
  * descartar as linhas do sumário (entradas com pontilhado até o número da página).
"""

from __future__ import annotations

import re
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path

import pymupdf

TITULO = "Título"
REQUISITO = "Requisito"

# Numeração de seção: 3 | 3. | 3.2 | 3.2.1 | A.2 | A.2.1  (seguida de espaço/tab ou fim)
RE_SECAO = re.compile(r"^(?P<num>(?:\d{1,3}(?:\.\d{1,3})+|\d{1,3}|[A-Z](?:\.\d{1,3})+)\.?)(?:\s+|$)")
# Itens de lista com letra/romano: a) | (a) | a. | iv) | II. | 1)
RE_LISTA_MARCADA = re.compile(r"^(?P<marca>\(?(?:[a-zA-Z]|[ivxlcIVXLC]{1,5})[.)]|\(?\d{1,2}\))(?:\s+|$)")
# Marcadores gráficos; inclui os da fonte Symbol/Wingdings exportados pelo Word (uso privado)
RE_LISTA_SIMBOLO = re.compile(
    r"^(?P<marca>[-–—•·▪●○◦■□►➢✓*])(?:\s+|$)"
)
# Página X de Y, Pág. 3, 12/40, "- 5 -" etc.
RE_NUM_PAGINA = re.compile(
    r"^\s*(?:p[áa]g(?:ina)?\.?\s*)?[-–]?\s*\d{1,4}\s*(?:(?:de|of|/)\s*\d{1,4})?\s*[-–]?\s*$",
    re.IGNORECASE,
)
# Linha de sumário: "2.3. NIC de Comunicação ........ 5"
RE_SUMARIO = re.compile(r"(?:\.{4,}|…{2,}|(?:\. ){4,})\s*\d{1,4}\s*$")
RE_TITULO_SUMARIO = re.compile(r"^\s*(sum[áa]rio|[íi]ndice|conte[úu]do)\s*$", re.IGNORECASE)
# "1/14", "Página 3 de 14", "Pág. 3/14" em qualquer posição (confirmado pelo total de páginas)
# Marcador "o" (fonte Courier, sub-lista do Word): só quando seguido de maiúscula
RE_LISTA_O = re.compile(r"^o\s+[A-ZÀ-Ý]")
RE_PAGINA_DE_TOTAL = re.compile(
    r"^\s*(?:p[áa]g(?:ina)?\.?\s*)?\d{1,4}\s*(?:de|of|/)\s*(?P<total>\d{1,4})\s*$", re.IGNORECASE
)
RE_ANEXO = re.compile(r"^\s*(ANEXO|AP[ÊE]NDICE)\s+([A-Z0-9IVX]+)\b", re.IGNORECASE)

PONTUACAO_FINAL = (".", ":", ";", "!", "?")

MARGEM_CABECALHO_RODAPE = 0.15  # fração da altura da página (topo e base)
# Cabeçalhos altos (quadro com código, versão, classificação): até 20% do topo,
# mas nessa faixa só sai o que se repete com o mesmo texto E na mesma posição
MARGEM_CABECALHO_ESTENDIDA = 0.20
FRACAO_REPETICAO = 0.5  # aparece em >= 50% das páginas -> cabeçalho/rodapé
TAM_MAX_TITULO = 120
FATOR_FONTE_TITULO = 1.15  # fonte >= 15% maior que a do corpo = destaque de título
MAX_COLUNAS_TABELA = 12  # mais colunas que isso, quase todas vazias = falsa tabela (ex.: realce de palavras)


class PdfSemTexto(Exception):
    """O PDF não tem texto selecionável (provavelmente escaneado)."""


@dataclass
class Linha:
    texto: str
    pagina: int
    x0: float
    x1: float
    y0: float
    y1: float
    tamanho: float
    negrito: bool
    tabela: bool = False  # linha de tabela (células unidas por SEPARADOR_CELULAS)


SEPARADOR_CELULAS = " | "


@dataclass
class Paragrafo:
    texto: str
    pagina: int
    tipo: str = REQUISITO
    item_spec: str = ""
    secao: str = ""
    id_req: str = ""
    destaque: bool = field(default=False, repr=False, compare=False)
    # informações internas usadas na montagem (não vão para o Excel)
    _linhas: list[Linha] = field(default_factory=list, repr=False, compare=False)


@dataclass
class _Layout:
    """Medidas do corpo do texto, calculadas no documento todo."""

    tamanho: float  # tamanho de fonte do corpo
    x_esq: float  # margem esquerda típica
    x_dir: float  # margem direita típica

    def linha_cheia(self, ln: Linha) -> bool:
        """A linha vai até (perto de) a margem direita -> o parágrafo provavelmente continua."""
        return ln.x1 >= self.x_dir - 0.08 * max(self.x_dir - self.x_esq, 1)

    def destaque(self, linhas: list[Linha]) -> bool:
        return all(ln.negrito for ln in linhas) or min(ln.tamanho for ln in linhas) >= self.tamanho * FATOR_FONTE_TITULO


# --------------------------------------------------------------------------- leitura


def _mesma_linha_visual(a: Linha, b: Linha) -> bool:
    """b está à direita de a, na mesma altura (ex.: número do item e texto em colunas)."""
    sobreposicao = min(a.y1, b.y1) - max(a.y0, b.y0)
    menor = min(a.y1 - a.y0, b.y1 - b.y0) or 1
    return sobreposicao / menor > 0.5 and b.x0 >= a.x1 - 1


def _duplicada(a: Linha, b: Linha) -> bool:
    """O Word às vezes desenha o número do item duas vezes no mesmo lugar
    ("1." e "1. OBJETIVO" sobrepostos). Uma linha é duplicada se ocupa a mesma
    posição e o texto dela é o começo do texto da outra."""
    if abs(a.y0 - b.y0) > 1.5 or abs(a.y1 - b.y1) > 1.5 or abs(a.x0 - b.x0) > 2:
        return False
    curta, longa = sorted((a.texto.strip(), b.texto.strip()), key=len)
    if not curta or not longa.startswith(curta):
        return False
    # só o número do item repetido ("1.", "5.1.") ou a mesma linha desenhada duas vezes
    m = RE_SECAO.match(curta)
    return curta == longa or bool(m and m.end() >= len(curta))


def _unir_linhas(a: Linha, b: Linha) -> Linha:
    ca, cb = len(a.texto.strip()) or 1, len(b.texto.strip()) or 1
    return Linha(
        texto=a.texto.rstrip() + " " + b.texto.lstrip(),
        pagina=a.pagina,
        x0=a.x0,
        x1=max(a.x1, b.x1),
        y0=min(a.y0, b.y0),
        y1=max(a.y1, b.y1),
        tamanho=round((a.tamanho * ca + b.tamanho * cb) / (ca + cb), 1),
        negrito=a.negrito and b.negrito,
    )


def _ler_tabelas(pagina: pymupdf.Page, num_pag: int) -> tuple[list[pymupdf.Rect], list[list[Linha]]]:
    """Detecta tabelas; cada linha da tabela vira um bloco com uma Linha (células unidas por ' | ')."""
    try:
        tabelas = pagina.find_tables().tables
    except Exception:  # noqa: BLE001 - se a detecção falhar, o texto segue pelo fluxo normal
        return [], []
    areas, blocos = [], []
    altura = pagina.rect.height
    for tab in tabelas:
        x0, y0, x1, y1 = tab.bbox
        if y1 <= altura * MARGEM_CABECALHO_RODAPE or y0 >= altura * (1 - MARGEM_CABECALHO_RODAPE):
            continue  # quadro de cabeçalho/rodapé: tratado pela remoção de cabeçalhos
        if tab.col_count > MAX_COLUNAS_TABELA:
            celulas = [c for r in tab.extract() for c in r]
            if sum(c is None for c in celulas) > 0.5 * len(celulas):
                continue  # grade formada por fundos de palavras, não é tabela de verdade
        areas.append(pymupdf.Rect(tab.bbox))
        for linha_tab, celulas in zip(tab.rows, tab.extract()):
            # quebra de linha dentro da célula vira espaço (mesma regra dos parágrafos)
            textos = [" ".join(c.split()) for c in celulas if c and c.strip()]
            if not textos:
                continue
            x0, y0, x1, y1 = linha_tab.bbox
            blocos.append([Linha(SEPARADOR_CELULAS.join(textos), num_pag, x0, x1, y0, y1, 0.0, False, tabela=True)])
    return areas, blocos


def _dentro(bbox, areas: list[pymupdf.Rect]) -> bool:
    cx, cy = (bbox[0] + bbox[2]) / 2, (bbox[1] + bbox[3]) / 2
    return any(a.x0 <= cx <= a.x1 and a.y0 <= cy <= a.y1 for a in areas)


def _ler_linhas(doc: pymupdf.Document) -> list[list[list[Linha]]]:
    """Retorna, por página, a lista de blocos; cada bloco é uma lista de Linha."""
    paginas = []
    for num_pag, pagina in enumerate(doc, start=1):
        blocos = []
        areas_tabela, blocos_tabela = _ler_tabelas(pagina, num_pag)
        dados = pagina.get_text("dict", flags=pymupdf.TEXT_PRESERVE_WHITESPACE)
        for bloco in dados["blocks"]:
            if bloco.get("type") != 0:
                continue
            linhas: list[Linha] = []
            for ln in bloco["lines"]:
                if _dentro(ln["bbox"], areas_tabela):
                    continue  # já capturado como linha de tabela
                spans = [s for s in ln["spans"] if s["text"]]
                texto = "".join(s["text"] for s in spans)
                if not texto.strip():
                    continue
                visiveis = [s for s in spans if s["text"].strip()]
                chars = sum(len(s["text"].strip()) for s in visiveis) or 1
                tamanho = sum(s["size"] * len(s["text"].strip()) for s in visiveis) / chars
                negrito = all((s["flags"] & 16) or "bold" in s["font"].lower() for s in visiveis)
                x0, y0, x1, y1 = ln["bbox"]
                atual = Linha(texto, num_pag, x0, x1, y0, y1, round(tamanho, 1), negrito)
                if linhas and _duplicada(linhas[-1], atual):
                    if len(atual.texto.strip()) > len(linhas[-1].texto.strip()):
                        linhas[-1] = atual
                    continue
                if linhas and _mesma_linha_visual(linhas[-1], atual):
                    linhas[-1] = _unir_linhas(linhas[-1], atual)
                else:
                    linhas.append(atual)
            if linhas:
                blocos.append(linhas)
        # Encaixa as linhas de tabela na ordem de leitura (pela posição vertical),
        # sem reordenar os demais blocos
        # (logo depois do último bloco que começa acima dela: o PDF pode guardar
        # rodapés/cabeçalhos fora de ordem no início da página)
        for bt in blocos_tabela:
            y = bt[0].y0
            acima = [i for i, b in enumerate(blocos) if b[0].y0 <= y]
            blocos.insert(acima[-1] + 1 if acima else 0, bt)
        paginas.append(blocos)
    return paginas


def _na_margem(ln: Linha, altura: float) -> bool:
    return ln.y1 <= altura * MARGEM_CABECALHO_RODAPE or ln.y0 >= altura * (1 - MARGEM_CABECALHO_RODAPE)


def _na_faixa_estendida(ln: Linha, altura: float) -> bool:
    return not _na_margem(ln, altura) and ln.y1 <= altura * MARGEM_CABECALHO_ESTENDIDA


def _chave_repeticao(ln: Linha, altura: float) -> tuple:
    """Normaliza números para que 'Página 3 de 10' e 'Página 4 de 10' coincidam.
    Na faixa estendida a chave inclui a posição vertical exata."""
    texto = re.sub(r"\d+", "#", " ".join(ln.texto.split())).lower()
    if _na_faixa_estendida(ln, altura):
        return texto, "estendida", round(ln.y0)
    return texto, ln.y0 < altura / 2


def _remover_cabecalhos_rodapes(paginas, alturas) -> list[list[list[Linha]]]:
    n_pag = len(paginas)
    contagem: Counter = Counter()
    for num, blocos in enumerate(paginas):
        vistas = {
            _chave_repeticao(ln, alturas[num])
            for bloco in blocos
            for ln in bloco
            if _na_margem(ln, alturas[num]) or _na_faixa_estendida(ln, alturas[num])
        }
        contagem.update(vistas)

    minimo = max(2, round(n_pag * FRACAO_REPETICAO))
    repetidas = {k for k, c in contagem.items() if c >= minimo} if n_pag >= 2 else set()

    def e_cabecalho(ln: Linha, altura: float, palavras_cab: set[str]) -> bool:
        if ln.tabela:
            # linha de tabela que a detecção juntou ao quadro do cabeçalho: sai se
            # está no topo e só tem palavras do próprio cabeçalho
            palavras = set(ln.texto.replace(SEPARADOR_CELULAS, " ").split())
            return ln.y1 <= altura * MARGEM_CABECALHO_ESTENDIDA and bool(palavras) and palavras <= palavras_cab
        return bool(
            (_na_margem(ln, altura)
             and (_chave_repeticao(ln, altura) in repetidas or RE_NUM_PAGINA.match(ln.texto)))
            or (_na_faixa_estendida(ln, altura) and _chave_repeticao(ln, altura) in repetidas)
        )

    # palavras do cabeçalho do topo, juntando todas as páginas
    palavras_cab = {
        w
        for num, blocos in enumerate(paginas)
        for bloco in blocos
        for ln in bloco
        if not ln.tabela and ln.y0 < alturas[num] / 2 and e_cabecalho(ln, alturas[num], set())
        for w in ln.texto.split()
    }

    resultado = []
    for num, blocos in enumerate(paginas):
        altura = alturas[num]
        novos = []
        for bloco in blocos:
            mantidas = [
                ln
                for ln in bloco
                if not e_cabecalho(ln, altura, palavras_cab)
            ]
            if mantidas:
                novos.append(mantidas)
        resultado.append(novos)
    return resultado


def _remover_numeros_pagina(paginas, total_paginas: int):
    """Remove linhas soltas 'N/TOTAL' ou 'Página N de TOTAL' fora da margem (ex.: capa)."""
    def e_numero(ln: Linha) -> bool:
        m = RE_PAGINA_DE_TOTAL.match(ln.texto)
        return bool(m and not ln.tabela and int(m.group("total")) == total_paginas)

    return [[[ln for ln in b if not e_numero(ln)] for b in blocos if any(not e_numero(ln) for ln in b)]
            for blocos in paginas]


def _medir_layout(paginas) -> _Layout:
    tamanhos: Counter = Counter()
    x0s, x1s = [], []
    for blocos in paginas:
        for bloco in blocos:
            for ln in bloco:
                if ln.tabela:
                    continue
                n = len(ln.texto.strip())
                tamanhos[ln.tamanho] += n
                if n >= 20:
                    x0s.append(ln.x0)
                    x1s.append(ln.x1)
    tamanho = tamanhos.most_common(1)[0][0] if tamanhos else 10.0
    x0s.sort()
    x1s.sort()
    x_esq = x0s[len(x0s) // 20] if x0s else 0.0
    x_dir = x1s[int(len(x1s) * 0.9)] if x1s else 600.0
    return _Layout(tamanho, x_esq, x_dir)


# --------------------------------------------------------------------------- montagem


def _inicia_item(texto: str) -> bool:
    """Começa com numeração de seção, item de lista ou marcador (inclui número simples: '3 ')."""
    t = texto.lstrip()
    return bool(RE_LISTA_MARCADA.match(t) or RE_LISTA_SIMBOLO.match(t) or RE_SECAO.match(t) or RE_LISTA_O.match(t))


def _marcador_forte(texto: str) -> bool:
    """Marcador inequívoco: '3.2', '3.', 'a)', '•'. Um número simples ('30 dias') não conta."""
    t = texto.lstrip()
    if RE_LISTA_MARCADA.match(t) or RE_LISTA_SIMBOLO.match(t):
        return True
    m = RE_SECAO.match(t)
    return bool(m and "." in m.group("num"))


def _juntar(linhas: list[Linha]) -> str:
    texto = ""
    for ln in linhas:
        parte = ln.texto.strip()
        if not texto:
            texto = parte
        elif texto.endswith(("-", "­")):
            texto += parte
        else:
            texto += " " + parte
    return texto


def _dividir_bloco(bloco: list[Linha], layout: _Layout) -> list[list[Linha]]:
    """Divide um bloco do PDF em parágrafos (espaçamento, marcadores de item ou troca de fonte)."""
    grupos: list[list[Linha]] = []
    alturas = sorted(ln.y1 - ln.y0 for ln in bloco)
    altura_linha = alturas[len(alturas) // 2] if alturas else 10
    for ln in bloco:
        if not grupos:
            grupos.append([ln])
            continue
        ant = grupos[-1][-1]
        # A linha anterior "fechou" o parágrafo? (pontuação final ou não chega à margem direita)
        ant_fechou = ant.texto.rstrip().endswith(PONTUACAO_FINAL) or not layout.linha_cheia(ant)
        if (
            ln.y0 - ant.y1 > 0.6 * altura_linha
            or (ant_fechou and _inicia_item(ln.texto))
            or (ant_fechou and (ln.negrito != ant.negrito or abs(ln.tamanho - ant.tamanho) > 0.6))
        ):
            grupos.append([ln])
        else:
            grupos[-1].append(ln)
    return grupos


def _e_titulo(par: Paragrafo) -> bool:
    texto = par.texto
    if par._linhas[0].tabela:
        return False  # linha de tabela nunca é título
    if len(texto) > TAM_MAX_TITULO or len(par._linhas) > 2:
        return False
    if RE_LISTA_MARCADA.match(texto) or RE_LISTA_SIMBOLO.match(texto):
        return False  # item de lista nunca é título
    m = RE_SECAO.match(texto)
    if m:
        resto = texto[m.end():].strip()
        if not resto:
            return False
        num = m.group("num")
        if "." not in num:
            # Número sem ponto ("3 ESCOPO"): só em destaque ou todo em maiúsculas,
            # para não confundir com "3 x 220 V" ou linhas de tabela ("1 Dia, mês e ano").
            return par.destaque or resto.isupper()
        if par.destaque:
            return True
        # "3.2 Requisitos elétricos": curto, começa com maiúscula, sem ponto final
        return not resto.endswith((".", ";", ":", ",")) and resto[:1].isupper() and len(resto) <= 80
    # Título sem numeração: em destaque, curto e sem pontuação de frase no fim
    return par.destaque and len(texto) <= 100 and not texto.endswith((".", ";", ",", ":"))


def _continua(ant: Paragrafo, prox: Paragrafo, layout: _Layout) -> bool:
    """O próximo trecho é continuação do parágrafo anterior (quebra de bloco ou de página)?"""
    if prox.tipo != REQUISITO or ant._linhas[-1].tabela or prox._linhas[0].tabela:
        return False
    if ant.tipo == TITULO and ant.destaque:
        return False
    if ant.texto.rstrip().endswith(PONTUACAO_FINAL):
        return False
    if _marcador_forte(prox.texto):
        return False
    primeiro = prox.texto.lstrip()[:1]
    if primeiro.isalpha() and primeiro.islower():
        return True
    # Começa com maiúscula/número: só se a linha anterior é texto corrido (larga, até a
    # margem direita) e com a mesma fonte. Células de tabela são estreitas e não se juntam.
    ult = ant._linhas[-1]
    larga = (ult.x1 - ult.x0) >= 0.6 * max(layout.x_dir - layout.x_esq, 1)
    return larga and layout.linha_cheia(ult) and ult.tamanho == prox._linhas[0].tamanho


def extrair_paragrafos(caminho_pdf: str | Path) -> tuple[list[Paragrafo], int]:
    """Lê o PDF e devolve (parágrafos, total de páginas)."""
    with pymupdf.open(str(caminho_pdf)) as doc:
        total_paginas = doc.page_count
        alturas = [p.rect.height for p in doc]
        paginas = _ler_linhas(doc)

    if not any(paginas):
        raise PdfSemTexto(
            "O PDF não contém texto selecionável. Ele parece ser escaneado (imagem); "
            "OCR não é suportado nesta versão."
        )

    paginas = _remover_cabecalhos_rodapes(paginas, alturas)
    paginas = _remover_numeros_pagina(paginas, total_paginas)
    layout = _medir_layout(paginas)

    # 1) blocos -> parágrafos brutos
    brutos: list[Paragrafo] = []
    for blocos in paginas:
        for bloco in blocos:
            for grupo in _dividir_bloco(bloco, layout):
                p = Paragrafo(texto=_juntar(grupo), pagina=grupo[0].pagina, _linhas=grupo)
                p.destaque = layout.destaque(grupo)
                p.tipo = TITULO if _e_titulo(p) else REQUISITO
                brutos.append(p)

    # 2) juntar continuações (parágrafo que atravessa blocos ou páginas)
    paragrafos: list[Paragrafo] = []
    for p in brutos:
        if paragrafos and _continua(paragrafos[-1], p, layout):
            ant = paragrafos[-1]
            ant._linhas = ant._linhas + p._linhas
            ant.texto = _juntar(ant._linhas)
            ant.tipo = REQUISITO
        else:
            paragrafos.append(p)

    # 3) descartar o sumário
    paragrafos = [
        p for p in paragrafos if not (RE_SUMARIO.search(p.texto) or RE_TITULO_SUMARIO.match(p.texto))
    ]

    # 4) numeração de item e seção
    secao_atual = ""
    item_atual = ""
    for p in paragrafos:
        if p._linhas[0].tabela:
            p.item_spec, p.secao = item_atual, secao_atual  # linha de tabela herda o item
            continue
        m = RE_SECAO.match(p.texto)
        num = m.group("num").rstrip(".") if m else ""
        if p.tipo == TITULO:
            ma = RE_ANEXO.match(p.texto)
            if num:
                item_atual = num
            elif ma:
                item_atual = f"{ma.group(1).capitalize()} {ma.group(2)}"
            elif p.texto.isupper():
                item_atual = ""
            secao_atual = p.texto
            p.item_spec = item_atual if (num or ma) else ""
            p.secao = secao_atual
            continue
        if num and "." in num:
            # "3.2.1 O fornecedor deve..." -> item próprio
            item_atual = num
            p.item_spec = num
        elif num and m.group("num").endswith("."):
            # "1. texto" fora de título = item de lista numerada do item pai
            p.item_spec = f"{item_atual} {m.group('num')}".strip()
        else:
            ml = RE_LISTA_MARCADA.match(p.texto)
            p.item_spec = f"{item_atual} {ml.group('marca')}".strip() if ml else item_atual
        p.secao = secao_atual

    for i, p in enumerate(paragrafos, start=1):
        p.id_req = f"REQ-{i:04d}"
        p._linhas = []
    return paragrafos, total_paginas
