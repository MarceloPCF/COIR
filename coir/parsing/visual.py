"""Texto da página na ordem em que se vê, remontado pela posição de cada letra.

``texto_pdf.paginas`` devolve o texto na ordem em que o programa da corretora o gravou no PDF, e
essa ordem muda de corretora para corretora: numa, os valores vêm antes dos rótulos; noutra, em
blocos separados. O formulário SINACOR impresso, porém, é quase o mesmo em todas. Aqui cada linha
da página é remontada de cima para baixo e da esquerda para a direita, e a gramática "posicao"
(``coir.parsing.posicao``) lê qualquer corretora que imprima o formulário padrão.

O resultado é texto comum: palavras da mesma célula separadas por um espaço, células separadas por
dois ou mais, e cada célula na coluna proporcional à posição dela, para achar o valor impresso
embaixo do rótulo.
"""

import ctypes
import math
from collections.abc import Iterable, Sequence
from dataclasses import dataclass
from pathlib import Path

import pypdfium2 as pdfium
import pypdfium2.raw as pdfium_c

from coir.parsing.texto_pdf import SUFIXO_TEXTO, TRAVA_PDFIUM, PdfError, abrir

COLUNA_MAXIMA = 2000  # coordenada absurda num PDF danificado não vira uma linha sem fim
PONTOS_POR_COLUNA = 2.0  # largura de uma coluna do texto remontado, em pontos do PDF
# frações da altura da letra: o espaço comum tem perto de 0,3; entre duas células, bem mais
VAO_PALAVRA = 0.15
VAO_CELULA = 0.8
SOBREPOSICAO_LINHA = 0.5  # quanto duas letras precisam se cobrir na vertical para ser a mesma linha
# quanto a letra sobe e desce da linha de base, em frações do corpo (as medidas da Arial)
ACIMA_DA_BASE = 0.905
ABAIXO_DA_BASE = 0.212
MESMA_POSICAO = 0.5  # pontos: letra desenhada duas vezes no mesmo lugar (negrito simulado)


@dataclass(frozen=True)
class Letra:
    texto: str
    x0: float
    x1: float
    baixo: float  # o eixo vertical do PDF cresce para cima
    alto: float

    @property
    def altura(self) -> float:
        return self.alto - self.baixo


def _mesma_linha(a: Letra, b: Letra) -> bool:
    comum = min(a.alto, b.alto) - max(a.baixo, b.baixo)
    return comum >= SOBREPOSICAO_LINHA * min(a.altura, b.altura)


def _linhas(letras: Iterable[Letra]) -> list[list[Letra]]:
    """As letras por linha, de cima para baixo. A linha é a da primeira letra dela, e não a da
    última: comparar com a última deixaria a linha escorregar para a de baixo."""
    linhas: list[list[Letra]] = []
    for letra in sorted(letras, key=lambda c: -(c.alto + c.baixo)):
        # só as últimas: letras de tamanhos diferentes alternam entre linhas vizinhas
        dona = next((x for x in reversed(linhas[-3:]) if _mesma_linha(x[0], letra)), None)
        if dona is None:
            linhas.append([letra])
        else:
            dona.append(letra)
    return linhas


def _coluna(letra: Letra, esquerda: float) -> int:
    return round(min(max((letra.x0 - esquerda) / PONTOS_POR_COLUNA, 0), COLUNA_MAXIMA))


def _montar_linha(letras: Sequence[Letra], esquerda: float) -> str:
    texto = ""
    anterior: Letra | None = None
    for c in sorted(letras, key=lambda c: (c.x0, c.x1)):
        if anterior is None:
            texto = " " * _coluna(c, esquerda)
        else:
            if c.texto == anterior.texto and abs(c.x0 - anterior.x0) < MESMA_POSICAO:
                continue
            vao = c.x0 - anterior.x1
            altura = max(c.altura, anterior.altura)
            if vao > VAO_CELULA * altura:
                texto += " " * max(_coluna(c, esquerda) - len(texto), 2)
            elif vao > VAO_PALAVRA * altura:
                texto += " "
        texto += c.texto
        anterior = c
    return texto


def montar(letras: Iterable[Letra]) -> str:
    """O texto da página, linha a linha, com as células nas suas colunas."""
    visiveis = [c for c in letras if c.texto.strip() and c.altura > 0]
    if not visiveis:
        return ""
    esquerda = min(c.x0 for c in visiveis)
    return "\n".join(_montar_linha(linha, esquerda) for linha in _linhas(visiveis))


def _vertical(
    textpage: pdfium.PdfTextPage, i: int, baixo: float, alto: float
) -> tuple[float, float]:
    """O pé e o topo da letra pela linha de base e pelo corpo, que estão no PDF. A caixa do PDFium
    usa a altura declarada pela fonte, e a fonte que não vem embutida é trocada pela do computador:
    a mesma nota teria linhas diferentes em cada um. Letra inclinada ou sem corpo fica na caixa."""
    matriz = pdfium_c.FS_MATRIX()
    x, base = ctypes.c_double(), ctypes.c_double()
    if not (
        pdfium_c.FPDFText_GetMatrix(textpage, i, ctypes.byref(matriz))
        and pdfium_c.FPDFText_GetCharOrigin(textpage, i, ctypes.byref(x), ctypes.byref(base))
    ):
        return baixo, alto
    corpo = pdfium_c.FPDFText_GetFontSize(textpage, i) * matriz.d
    if not (math.isfinite(corpo) and corpo > 0) or abs(matriz.b) > 0.01 * abs(matriz.a):
        return baixo, alto
    return base.value - ABAIXO_DA_BASE * corpo, base.value + ACIMA_DA_BASE * corpo


def _letras(pagina: pdfium.PdfPage) -> list[Letra]:
    textpage = pagina.get_textpage()
    try:
        saida: list[Letra] = []
        for i in range(textpage.count_chars()):
            codigo = pdfium_c.FPDFText_GetUnicode(textpage, i)
            # quebras de linha e espaços que o PDFium acrescenta não têm lugar na página
            if codigo <= 32 or codigo > 0x10FFFF or pdfium_c.FPDFText_IsGenerated(textpage, i) == 1:
                continue
            if 0xD800 <= codigo <= 0xDFFF:  # metade de um caractere: não dá para gravar nem mostrar
                continue
            x0, baixo, x1, alto = textpage.get_charbox(i, loose=True)
            saida.append(Letra(chr(codigo), x0, x1, *_vertical(textpage, i, baixo, alto)))
        return saida
    finally:
        textpage.close()


def paginas(caminho: Path, indices: Sequence[int], senhas: Sequence[str] = ()) -> dict[int, str]:
    """O texto remontado das páginas ``indices`` (a partir de 0). Página girada fica de fora (a
    posição das letras não diz onde estão as linhas), e um ``.txt`` não tem posição nenhuma."""
    if caminho.suffix.lower() == SUFIXO_TEXTO:
        return {}
    saida: dict[int, str] = {}
    with TRAVA_PDFIUM:
        documento = abrir(caminho, senhas)
        try:
            for i in indices:
                pagina = documento[i]
                try:
                    if pagina.get_rotation() == 0:
                        saida[i] = montar(_letras(pagina))
                finally:
                    pagina.close()
        except pdfium.PdfiumError as erro:
            raise PdfError(f"PDF danificado: {caminho.name}: uma das páginas não abre") from erro
        finally:
            documento.close()
    return saida
