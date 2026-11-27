"""spec2excel: lê especificações técnicas em PDF e gera a matriz de responsabilidade em Excel."""

from .extrator import Paragrafo, PdfSemTexto, extrair_paragrafos
from .matriz import gerar_matriz

__all__ = ["Paragrafo", "PdfSemTexto", "extrair_paragrafos", "gerar_matriz"]
__version__ = "0.1.0"
