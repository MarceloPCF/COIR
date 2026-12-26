"""Números do painel: o ano do titular resumido a partir da apuração do motor e das DARFs, e o
resultado realizado mês a mês com o acumulado (gráfico)."""

from collections.abc import Sequence
from dataclasses import dataclass
from decimal import Decimal

from coir.domain.fiscal import ZERO, Categoria, MesApurado
from coir.servicos.darf import LinhaDarf, Situacao


@dataclass(frozen=True)
class ResumoAno:
    resultado: dict[Categoria, Decimal]  # resultado tributável do ano (sem o isento), antes
    # da compensação de prejuízos
    imposto_devido: Decimal  # depois do IRRF
    darfs_pagas: int
    darfs_emitidas: int  # com vencimento (fora as acumuladas e o mês em apuração)
    prejuizo_a_compensar: dict[Categoria, Decimal]  # saldo no último mês apurado (<= 0)


def resumo(meses: list[MesApurado], darfs: list[LinhaDarf]) -> ResumoAno:
    resultado = {c: ZERO for c in Categoria}
    for m in meses:
        for r in m.categorias:
            resultado[r.categoria] += r.resultado
    ultimo = meses[-1].categorias if meses else ()
    emitidas = [x for x in darfs if x.situacao not in (Situacao.ACUMULADA, Situacao.EM_APURACAO)
                and not x.sem_darf]  # fmt: skip
    return ResumoAno(
        resultado=resultado,
        imposto_devido=sum((m.imposto_devido for m in meses), ZERO),
        darfs_pagas=sum(1 for x in emitidas if x.situacao is Situacao.PAGA),
        darfs_emitidas=len(emitidas),
        prejuizo_a_compensar={r.categoria: r.prejuizo_a_compensar for r in ultimo},
    )


@dataclass(frozen=True)
class MesEvolucao:
    """Resultado realizado de um mês, para o gráfico do painel (só soma o que a apuração já
    calculou; nenhuma regra fiscal nova)."""

    ano: int
    mes: int
    comum: Decimal  # tributável (sem o isento), como na apuração
    isento: Decimal  # ganho isento de ações até o limite + líquido das vendas de PME
    day_trade: Decimal
    fii: Decimal
    total: Decimal  # soma das quatro séries
    acumulado: Decimal  # soma dos totais desde o primeiro mês da lista


def evolucao(meses: Sequence[MesApurado]) -> list[MesEvolucao]:
    """Mês a mês, o resultado realizado por categoria e o acumulado do período. ``meses``: os
    meses apurados de um titular, em ordem. O isento entra à parte para o acumulado mostrar o
    lucro realizado inteiro, e não só a base tributável. O saldo inicial de prejuízo (de antes
    do COIR) não é resultado do período e fica fora."""
    saida: list[MesEvolucao] = []
    acumulado = ZERO
    for m in meses:
        res = {r.categoria: r.resultado for r in m.categorias}
        isento = sum((r.isento for r in m.categorias), ZERO) + m.isento_pme + m.perda_pme
        partes = (res.get(Categoria.COMUM, ZERO), isento, res.get(Categoria.DAY_TRADE, ZERO),
                  res.get(Categoria.FII, ZERO))  # fmt: skip
        total = sum(partes, ZERO)
        acumulado += total
        saida.append(MesEvolucao(m.ano, m.mes, *partes, total=total, acumulado=acumulado))
    return saida


def da_vez(darfs: list[LinhaDarf]) -> LinhaDarf | None:
    """A DARF a mostrar primeiro: a mais antiga em atraso; senão a próxima a vencer."""
    atrasadas = [x for x in darfs if x.situacao is Situacao.EM_ATRASO]
    a_pagar = [x for x in darfs if x.situacao is Situacao.A_PAGAR]
    for grupo in (atrasadas, a_pagar):
        if grupo:
            return min(grupo, key=lambda x: (x.ano, x.mes))
    return None
