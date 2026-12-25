"""Linhas da nota BM&F: tipo do negócio, contrato e câmbio implícito (conferência da nota).

- Tipo: só NORMAL, DAY TRADE, AJUPOS e taxa de permanência; qualquer outro (entrega física,
  exercício de opção sobre futuro) falha alto: a nota não entra calada como ajuste.
- Contrato: raiz de 3 letras + mês e ano (WINM24) ou PPPP (permanência). Opção sobre futuro
  (ex.: ICFK26C300) fica fora do escopo e falha alto (critério do COIR, 19/10/2026).
- Câmbio implícito: na nota, o valor de cada negócio é o ajuste ao preço de ajuste do dia (PA),
  ``valor = (PA - preço) x quantidade x multiplicador x câmbio`` (compra; a venda tem o sinal
  trocado). O PA aparece na linha AJUPOS do mesmo contrato; sem ela, os negócios do dia que se
  fecham (quantidade líquida zero) dispensam o PA. Contrato cotado em R$: o câmbio tem de dar 1, o
  que confere o multiplicador nota a nota; em US$ (café, soja CME): o mesmo câmbio em todas as
  linhas. Diferença acima do arredondamento é erro de conciliação (critério do COIR, 19/10/2026).
- Só na entrada da nota (``conferir_entrada``, critério do COIR, 25/12/2026): negócio com quantidade
  zero é recusado, e o câmbio implícito em US$ tem de ficar entre a metade e o dobro do dólar da
  época. Com um valor só na nota, o câmbio saía dele mesmo e qualquer erro de sinal ou de casa
  decimal passava. Abertura sem a linha AJUPOS continua sem conferência: a nota não traz o PA.
"""

import re
from collections import defaultdict
from datetime import date
from decimal import Decimal
from typing import NamedTuple

from coir.domain.fiscal import CENTAVO, TipoAjuste
from coir.domain.formato import reais
from coir.domain.nota import NegocioBMF, NotaExtraida
from coir.domain.parametros import CotacaoDolar
from coir.domain.referencias import ContratoFuturo, Referencias
from coir.erros import ConciliacaoError, ExtracaoError, ReferenciaError
from coir.parsing.numeros import compactar

RE_CONTRATO = re.compile(r"^[A-Z]{3}(?:[FGHJKMNQUVXZ]\d{2}|PPPP)$")
TIPOS = {"NORMAL": TipoAjuste.NORMAL, "DAYTRADE": TipoAjuste.DAY_TRADE,
         "AJUPOS": TipoAjuste.AJUPOS}  # fmt: skip
UM = Decimal(1)
# até quantas vezes o câmbio da nota pode se afastar da cotação de referência, que é de até um mês
# antes: de um mês para o outro, desde 2008, o dólar andou no máximo 19%
FOLGA_DOLAR = Decimal(2)


def tipo(n: NegocioBMF) -> TipoAjuste:
    """Tipo do negócio impresso; desconhecido falha alto."""
    t = compactar(n.tipo).upper()
    if t in TIPOS:
        return TIPOS[t]
    if "PERMAN" in t:
        return TipoAjuste.OUTRO
    raise ExtracaoError(f"{n.mercadoria}: tipo de negócio BM&F {n.tipo!r} fora do escopo "
                        "(ex.: entrega física, exercício de opção sobre futuro)")  # fmt: skip


def contrato(n: NegocioBMF, refs: Referencias, dia: date) -> ContratoFuturo | None:
    """Contrato da linha; None só para mercadoria sem cadastro (quem chama decide se falha)."""
    if not RE_CONTRATO.match(n.mercadoria):
        raise ExtracaoError(f"{n.mercadoria}: código fora do formato de contrato futuro (opção "
                            "sobre futuro e outros derivativos estão fora do escopo)")  # fmt: skip
    return next((c for c in refs.contratos if c.raiz == n.mercadoria[:3] and c.vigente(dia)), None)


def _assinado(n: NegocioBMF) -> Decimal:
    return n.valor if n.dc == "C" else -n.valor


def _sinal(n: NegocioBMF) -> Decimal:
    return UM if n.cv == "C" else -UM


def cambios(nota: NotaExtraida, refs: Referencias) -> dict[str, Decimal | None]:
    """Câmbio implícito por contrato da nota (None: não dá para calcular). Confere cada linha e
    levanta ConciliacaoError se o valor impresso não fecha com o preço de ajuste."""
    por_contrato: dict[str, list[NegocioBMF]] = defaultdict(list)
    for n in nota.negocios_bmf:
        if tipo(n) in (TipoAjuste.NORMAL, TipoAjuste.DAY_TRADE, TipoAjuste.AJUPOS):
            por_contrato[n.mercadoria].append(n)
    saida: dict[str, Decimal | None] = {}
    for mercadoria, linhas in por_contrato.items():
        c = contrato(linhas[0], refs, nota.data_pregao)
        if c is None:
            raise ReferenciaError(f"contrato futuro {mercadoria} sem cadastro")
        saida[mercadoria] = _cambio(nota, mercadoria, linhas, c)
    return saida


def conferir_entrada(nota: NotaExtraida, refs: Referencias) -> None:
    """O que se exige da nota nova além de ``cambios``: negócio com quantidade e, em contrato em
    US$, ajuste em reais compatível com o dólar da época."""
    por_contrato: dict[str, list[NegocioBMF]] = defaultdict(list)
    for n in nota.negocios_bmf:
        t = tipo(n)
        if t in (TipoAjuste.NORMAL, TipoAjuste.DAY_TRADE) and n.quantidade == 0:
            raise ExtracaoError(f"{n.mercadoria}: negócio com quantidade zero")
        if t is not TipoAjuste.OUTRO:
            por_contrato[n.mercadoria].append(n)
    for mercadoria, linhas in por_contrato.items():
        c = contrato(linhas[0], refs, nota.data_pregao)
        if c is not None and c.moeda == "USD":  # sem cadastro: quem recusa é ``cambios``
            for par in _pares(nota, mercadoria, linhas, c):
                _conferir_dolar(nota, mercadoria, par, refs.dolar_em(nota.data_pregao))


def _conferir_dolar(nota: NotaExtraida, mercadoria: str, par: "_Par",
                    dolar: CotacaoDolar | None) -> None:  # fmt: skip
    """O valor impresso cabe na faixa de câmbio, a menos do arredondamento de cada linha. Compara
    valores, e não o câmbio: em ajuste de centavos o arredondamento o leva a zero ou ao dobro."""
    folga = CENTAVO * par.linhas
    if dolar is None:  # pacote de tabelas antigo: só o sinal
        if par.base * par.valor < 0 and abs(par.valor) > folga:
            raise ConciliacaoError(f"{mercadoria}: sinal do ajuste (sem cotação do dólar)",
                                   "crédito" if par.base > 0 else "débito", reais(par.valor),
                                   f"{nota.arquivo}: ")  # fmt: skip
        return
    menor, maior = sorted((par.base * dolar.compra / FOLGA_DOLAR,
                           par.base * dolar.compra * FOLGA_DOLAR))  # fmt: skip
    if not menor - folga <= par.valor <= maior + folga:
        cotacao = f"{dolar.compra:.4f}".replace(".", ",")
        raise ConciliacaoError(
            f"{mercadoria}: ajuste pelo dólar da época ({cotacao} em {dolar.data:%d/%m/%Y})",
            f"entre {reais(menor)} e {reais(maior)}", reais(par.valor), f"{nota.arquivo}: ",
        )  # fmt: skip


class _Par(NamedTuple):
    base: Decimal  # valor na moeda do contrato, pelos preços da nota
    valor: Decimal  # valor impresso, em reais
    linhas: int  # valores impressos somados (cada um arredondado à parte)


def _pares(nota: NotaExtraida, mercadoria: str, linhas: list[NegocioBMF],
           c: ContratoFuturo) -> list[_Par]:  # fmt: skip
    """O que a nota permite comparar: cada negócio com o preço de ajuste ou, sem ele, os negócios
    que se fecham no dia, juntos."""
    negocios = [n for n in linhas if tipo(n) is not TipoAjuste.AJUPOS]
    ajustes = {n.preco for n in linhas if tipo(n) is TipoAjuste.AJUPOS}
    if len(ajustes) > 1:
        raise ConciliacaoError(f"{mercadoria}: preço de ajuste", "um só", sorted(ajustes),
                               f"{nota.arquivo}: ")  # fmt: skip
    if ajustes:
        pa = next(iter(ajustes))
        return [_Par(_sinal(n) * (pa - n.preco) * abs(n.quantidade) * c.multiplicador,
                     _assinado(n), 1) for n in negocios]  # fmt: skip
    if negocios and sum((_sinal(n) * abs(n.quantidade) for n in negocios), Decimal(0)) == 0:
        base = -sum((_sinal(n) * n.preco * abs(n.quantidade) for n in negocios), Decimal(0))
        valor = sum((_assinado(n) for n in negocios), Decimal(0))
        return [_Par(base * c.multiplicador, valor, len(negocios))]
    return []


def _cambio(nota: NotaExtraida, mercadoria: str, linhas: list[NegocioBMF],
            c: ContratoFuturo) -> Decimal | None:  # fmt: skip
    pares = _pares(nota, mercadoria, linhas, c)
    referencia = max(pares, key=lambda p: abs(p.base), default=None)
    if referencia is None or referencia.base == 0:
        return UM if c.moeda == "BRL" else None
    cambio = UM if c.moeda == "BRL" else referencia.valor / referencia.base
    taxa = f", câmbio {cambio.quantize(Decimal('0.0001'))}" if c.moeda == "USD" else ""
    for base, valor, _ in pares:
        esperado = (base * cambio).quantize(CENTAVO)
        if abs(esperado - valor) > CENTAVO:
            raise ConciliacaoError(
                f"{mercadoria}: valor pelo preço de ajuste (multiplicador {c.multiplicador}{taxa})",
                esperado, valor, f"{nota.arquivo}: ",
            )  # fmt: skip
    return cambio


def conversao_do_volume(nota: NotaExtraida, refs: Referencias) -> dict[str, Decimal]:
    """Fator que leva o volume de cada contrato (preço x quantidade x multiplicador) a reais, para
    ratear os custos da nota. Nota de uma moeda só: tudo 1 (a proporção não muda). Nota que mistura
    contratos em R$ e em US$: o câmbio implícito; sem ele, falha alto."""
    taxas = cambios(nota, refs)
    moedas = {mercadoria: _moeda(mercadoria, refs, nota.data_pregao) for mercadoria in taxas}
    if len(set(moedas.values())) <= 1:
        return dict.fromkeys(taxas, UM)
    saida: dict[str, Decimal] = {}
    for mercadoria, taxa in taxas.items():
        if taxa is None:
            raise ConciliacaoError(f"{mercadoria}: câmbio implícito para ratear os custos",
                                   "calculável (linha de ajuste ou negócios fechados no dia)",
                                   "indisponível", f"{nota.arquivo}: ")  # fmt: skip
        saida[mercadoria] = taxa
    return saida


def _moeda(mercadoria: str, refs: Referencias, dia: date) -> str:
    c = next((c for c in refs.contratos if c.raiz == mercadoria[:3] and c.vigente(dia)), None)
    return c.moeda if c else "BRL"
