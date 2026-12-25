"""As partes da nota (cabeçalho, conta, negócios, resumo) lidas pela gramática da página.

A extração e o diagnóstico chamam por aqui, e não cada gramática: a escolha entre Bovespa, BM&F e a
leitura pela posição (``coir.parsing.posicao``) fica num lugar só.
"""

from typing import Literal

from coir.domain.nota import NegocioBMF, NegocioBovespa, ResumoBMF, ResumoBovespa, Segmento
from coir.erros import ExtracaoError
from coir.parsing import bmf, bovespa, observacoes, posicao
from coir.parsing.paginas import Gramatica


def cabecalho(texto: str, gramatica: Gramatica) -> bovespa.Cabecalho:
    if gramatica == "posicao":
        return posicao.cabecalho(texto)
    return bovespa.cabecalho(texto, gramatica)


def _variante_bmf(gramatica: Gramatica) -> Literal["xp", "btg"]:
    return "btg" if gramatica == "btg" else "xp"


def conta(texto: str, segmento: Segmento, gramatica: Gramatica) -> str:
    if gramatica == "posicao":
        return posicao.conta(texto)
    if segmento is Segmento.BMF:
        return bmf.conta(texto, _variante_bmf(gramatica))
    return bovespa.conta(texto, gramatica)


def negocio_da_linha(
    linha: str, gramatica: Gramatica, marcas: frozenset[str] = frozenset()
) -> NegocioBovespa | None:
    if gramatica == "posicao":
        return posicao.negocio_da_linha(linha, marcas)
    return bovespa.negocio_da_linha(linha, gramatica, marcas)


def negocios_bovespa(texto: str, gramatica: Gramatica) -> list[NegocioBovespa]:
    if gramatica != "posicao":
        return bovespa.negocios(texto, gramatica)
    marcas = observacoes.legenda(texto)
    saida: list[NegocioBovespa] = []
    for linha in texto.splitlines():
        negocio = posicao.negocio_da_linha(linha, marcas)
        if negocio is not None:
            saida.append(negocio)
        elif posicao.RE_PARECE_NEGOCIO.match(linha):
            raise ExtracaoError(f"linha de negócio fora do padrão: {' '.join(linha.split())!r}")
    return saida


def resumo_bovespa(texto: str, gramatica: Gramatica) -> ResumoBovespa:
    if gramatica == "posicao":
        return posicao.resumo(texto)
    return bovespa.resumo(texto, gramatica)


def resumo_bmf(texto: str, gramatica: Gramatica, negocios: list[NegocioBMF]) -> ResumoBMF:
    return bmf.resumo(texto, _variante_bmf(gramatica), negocios)
