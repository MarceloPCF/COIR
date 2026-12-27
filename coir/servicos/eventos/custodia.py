# pyright: reportPrivateUsage=false
"""Custódia inicial (posição em 31/12) de opção, futuro e posição vendida: o que falta no que o
usuário digitou e a posição que as notas já dão (critérios do COIR, parecer do especialista de
27/12/2026)."""

import re
from collections import defaultdict
from collections.abc import Collection, Sequence
from dataclasses import replace
from datetime import date
from decimal import Decimal
from typing import Literal

from coir.domain.fiscal import (
    ZERO,
    AtivoIsolado,
    Evento,
    NotaMotor,
    PosicaoFuturo,
    TipoAtivo,
    TipoEvento,
)
from coir.domain.parametros import ReferenciasFiscais
from coir.domain.referencias import ContratoFuturo, Referencias
from coir.engine.calendario import dia_de_pregao, vencimento_opcao
from coir.engine.futuros import movimentos_futuros
from coir.engine.movimentos import carteira
from coir.engine.movimentos.eventos import VENDIDA_NA_CUSTODIA
from coir.erros import ImportacaoError, MotorError, ReferenciaError
from coir.servicos.apuracao import RE_SEMANAL, contrato_futuro
from coir.servicos.eventos.dados import DadosEvento

RE_SERIE = re.compile(r"^[A-Z0-9]{4}[A-X]\d{1,4}(?:W[1-5])?$")
LETRAS_OPCAO = "ABCDEFGHIJKL"  # compra: A = janeiro; a de venda usa M a X, na mesma ordem
LETRAS_FUTURO = "FGHJKMNQUVXZ"  # F = janeiro
VENDIDA = VENDIDA_NA_CUSTODIA - {TipoAtivo.OPCAO} | {TipoAtivo.SEM_TIPO}  # a do motor


Especie = Literal["acao", "opcao", "futuro", "outro"]


def especie_da_custodia(ticker: str, dia: date, refs: Referencias,
                        fiscais: ReferenciasFiscais) -> Especie:  # fmt: skip
    """O que o código é na custódia de ``dia``: a tela pergunta o vencimento da opção e do futuro e,
    na ação vendida a descoberto, se as vendas ficaram no limite de isenção."""
    ticker = ticker.strip().upper()
    if fiscais.tipos.tabela.get(ticker) is None:
        if RE_SERIE.match(ticker):
            return "opcao"
        contrato = contrato_futuro(ticker, dia, refs)
        if contrato is not None and _mes_do_contrato(contrato, ticker) > (dia.year, dia.month):
            return "futuro"
    return "acao" if fiscais.tipos.tipo_ou_sem(ticker) is TipoAtivo.ACAO else "outro"


def completar(d: DadosEvento, refs: Referencias, fiscais: ReferenciasFiscais) -> DadosEvento:
    """A custódia inicial com o vencimento da série de opção calculado e conferida pelo tipo do
    ativo. Os outros eventos voltam iguais."""
    if d.tipo is not TipoEvento.CUSTODIA_INICIAL:
        return d
    ticker = d.ticker.strip().upper()
    d = replace(d, ticker=ticker)
    especie = especie_da_custodia(ticker, d.data, refs, fiscais)
    if especie == "opcao":
        d = replace(d, vencimento=_vencimento_da_serie(d, fiscais))
        return _so_inteiros(replace(d, vendas_no_limite=None))
    if especie == "futuro":
        contrato = contrato_futuro(ticker, d.data, refs)
        assert contrato is not None  # é o que faz a espécie
        _conferir_vencimento(d, contrato, fiscais)
        return _so_inteiros(replace(d, vendas_no_limite=None))
    tipo = fiscais.tipos.tipo_ou_sem(ticker)
    # final 11 sem tipo conhecido é mais provável fundo do que contrato de 2011
    vencido = not ticker.endswith("11") and contrato_futuro(ticker, d.data, refs) is not None
    if tipo is TipoAtivo.SEM_TIPO and vencido:
        raise ImportacaoError(f"{ticker}: este contrato futuro não estava aberto em "
                              f"{d.data:%d/%m/%Y}: confira o código e o ano")  # fmt: skip
    if d.vencimento is not None:
        raise ImportacaoError(f"{ticker}: o vencimento só vale para opção e contrato futuro")
    if d.cv == "V" and tipo not in VENDIDA:
        raise ImportacaoError(f"{ticker}: não há norma para a posição vendida neste tipo de ativo")
    if d.cv != "V" or tipo is not TipoAtivo.ACAO:
        d = replace(d, vendas_no_limite=None)  # só a ação tem a isenção
    return d


def _so_inteiros(d: DadosEvento) -> DadosEvento:
    if d.quantidade is not None and d.quantidade % 1:
        raise ImportacaoError(f"{d.ticker}: informe a quantidade em número inteiro")
    return d


def _vencimento_da_serie(d: DadosEvento, fiscais: ReferenciasFiscais) -> date:
    """A letra da série diz o mês; o ano é o informado ou, sem ele, o primeiro depois da custódia
    (o mesmo código volta em outros anos)."""
    mes = (ord(d.ticker[4]) - ord("A")) % len(LETRAS_OPCAO) + 1
    if d.vencimento is not None and d.vencimento.month != mes:
        raise ImportacaoError(f"{d.ticker}: a letra {d.ticker[4]} da série é de vencimento em "
                              f"{mes:02d}, e não em {d.vencimento:%m/%Y}")  # fmt: skip
    ano = d.data.year + 1 if d.vencimento is None else d.vencimento.year
    semanal = RE_SEMANAL.search(d.ticker)
    try:
        dia = vencimento_opcao(ano, mes, fiscais.calendario,
                               int(semanal["semana"]) if semanal else None)  # fmt: skip
    except ReferenciaError as erro:
        raise ImportacaoError(f"{d.ticker}: {erro}") from erro
    if dia <= d.data:
        raise ImportacaoError(f"{d.ticker}: a série venceu em {dia:%d/%m/%Y}, antes da custódia de "
                              f"{d.data:%d/%m/%Y}")  # fmt: skip
    return dia


def _mes_do_contrato(contrato: ContratoFuturo, ticker: str) -> tuple[int, int]:
    codigo = ticker[len(contrato.raiz) :]
    return 2000 + int(codigo[1:3]), LETRAS_FUTURO.index(codigo[0]) + 1


def _conferir_vencimento(d: DadosEvento, contrato: ContratoFuturo,
                         fiscais: ReferenciasFiscais) -> None:  # fmt: skip
    """O dia do vencimento muda com a mercadoria: vem da nota ou do extrato, sem palpite."""
    ano, mes = _mes_do_contrato(contrato, d.ticker)
    if d.vencimento is None:
        raise ImportacaoError(f"{d.ticker}: informe o dia do vencimento do contrato (dd/mm/aaaa, "
                              "como está na nota de corretagem)")  # fmt: skip
    if (d.vencimento.year, d.vencimento.month) != (ano, mes):
        raise ImportacaoError(f"{d.ticker}: o contrato vence em {mes:02d}/{ano}, e não em "
                              f"{d.vencimento:%m/%Y}")  # fmt: skip
    if not dia_de_pregao(d.vencimento, fiscais.calendario):
        raise ImportacaoError(f"{d.ticker}: {d.vencimento:%d/%m/%Y} não é dia de pregão: confira o "
                              "vencimento")  # fmt: skip


def conferir_em_dobro(
    novas: Collection[int], notas: Sequence[NotaMotor], eventos: Sequence[Evento],
    fiscais: ReferenciasFiscais,
) -> None:  # fmt: skip
    """A custódia é a posição inteira no fim de 31/12. Se as notas do titular já dão posição no
    mesmo ativo, série ou contrato nessa data, somar as duas dobraria: recusa. Ativo com custódia de
    um ano anterior passa (é uma parte lançada à parte, como a das ações de PME), menos quando a
    quantidade é a mesma que já havia: é a posição lançada de novo. ``novas``: ids dos eventos que
    estão sendo gravados."""
    custodias = [e for e in eventos if e.tipo is TipoEvento.CUSTODIA_INICIAL]
    for dia in sorted({e.data for e in custodias if e.id in novas}):
        outros = [e for e in eventos if e.tipo is not TipoEvento.CUSTODIA_INICIAL or e.data != dia]
        antigas = {e.ativo for e in custodias if e.data < dia}
        ja_tem = {(p.ativo, p.vencimento): p.quantidade for p in
                  carteira(notas, outros, fiscais.parametros, dia, isolados=[])}  # fmt: skip
        futuros: list[PosicaoFuturo] = []
        movimentos_futuros(notas, dia, None, futuros, outros)
        contratos = {p.mercadoria: p.quantidade for p in futuros}
        do_dia = [e for e in custodias if e.id in novas and e.data == dia]
        lancada: dict[tuple[int, date | None], Decimal] = defaultdict(Decimal)
        for e in do_dia:
            lancada[e.ativo, e.vencimento] += (e.quantidade or ZERO) * (1 if e.cv == "C" else -1)
        for e in do_dia:
            quantidade = (contratos.get(e.ticker) if e.custodia_de_futuro
                          else ja_tem.get((e.ativo, e.vencimento)))  # fmt: skip
            if quantidade and (e.ativo not in antigas
                               or quantidade == lancada[e.ativo, e.vencimento]):  # fmt: skip
                raise ImportacaoError(_mensagem_do_dobro(e, quantidade))


def conferir_no_livro(
    novas: Collection[int], notas: Sequence[NotaMotor], eventos: Sequence[Evento],
    fiscais: ReferenciasFiscais,
) -> None:  # fmt: skip
    """O que o motor recusa na própria custódia (comprado e vendido em contas diferentes, tipo sem
    norma). Só ela: o CSV pode trazer aos poucos os eventos que fecham o resto do livro."""
    novos = [e for e in eventos if e.id in novas]
    for dia in sorted({e.data for e in novos}):
        isolados: list[AtivoIsolado] = []
        carteira(notas, eventos, fiscais.parametros, dia, isolados=isolados)
        ativos = {e.ativo for e in novos if e.data == dia}
        for i in isolados:
            if i.ativo in ativos and i.desde == dia:
                raise ImportacaoError(i.motivo)
    if any(e.custodia_de_futuro for e in novos):
        try:
            movimentos_futuros(notas, date.max, eventos=eventos)
        except MotorError as erro:
            raise ImportacaoError(str(erro)) from erro


def _mensagem_do_dobro(e: Evento, quantidade: Decimal) -> str:
    return (
        f"{e.ticker}: as notas importadas já dão a posição de {quantidade.normalize():f} em "
        f"{e.data:%d/%m/%Y}, e a custódia somaria em dobro. Se faltam notas mais antigas, lance a "
        "posição em 31/12 do ano anterior à primeira nota importada"
    )
