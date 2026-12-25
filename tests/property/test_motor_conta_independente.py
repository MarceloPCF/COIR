"""O motor contra uma segunda conta, escrita à parte (``conta_independente``), em livros sorteados
com semente fixa: cada mês, imposto, IRRF, DARF e a carteira do fim têm de sair iguais ao centavo.

Em 24/12/2026 a mesma comparação rodou em mais de 12.000 livros. Aqui fica uma amostra rápida; para
mais, aumente ``LIVROS``."""

import random
from datetime import date, timedelta
from decimal import Decimal
from fractions import Fraction as F
from typing import Literal

import pytest

from coir import referencias
from coir.domain.fiscal import Evento, NotaMotor, OperacaoMotor, TipoAtivo, TipoEvento
from coir.engine.apuracao import apurar
from coir.engine.movimentos import carteira
from tests.property.conta_independente import conta

LIVROS = 400
D = Decimal
REFS = referencias.carregar_fiscais()
ATIVOS = {1: ("PETR4", TipoAtivo.ACAO), 2: ("VALE3", TipoAtivo.ACAO), 3: ("TAEE11", TipoAtivo.UNIT),
          4: ("HGLG11", TipoAtivo.FII), 5: ("BOVA11", TipoAtivo.ETF),
          6: ("AAPL34", TipoAtivo.BDR)}  # fmt: skip
OPCOES = {10: ("PETRA30", "CALL"), 11: ("PETRM30", "PUT")}
CONTAS = {1: "XP", 2: "BTG", 3: "XP"}


LADOS: tuple[Literal["C", "V"], ...] = ("C", "V")


def _operacao(s: random.Random, dia: date, vencimentos: list[date], i: int, ordem: int,
              escala: int) -> OperacaoMotor:  # fmt: skip
    sorte, cv = s.random(), s.choice(LADOS)
    q, preco = D(s.randint(1, 9) * escala), D(s.randint(1, 6000)) / 100
    if sorte >= 0.75:
        ativo = s.choice(list(OPCOES))
        ticker, mercado = OPCOES[ativo]
        preco /= 20
        return OperacaoMotor(
            id=i, ordem=ordem, ativo=ativo, ticker=ticker, tipo=TipoAtivo.OPCAO, mercado=mercado,
            cv=cv, quantidade=q, preco=preco, total=q * preco, objeto_tipo=TipoAtivo.ACAO,
            vencimento=next(v for v in vencimentos if v >= dia))  # fmt: skip
    ativo = s.choice(list(ATIVOS))
    ticker, tipo = ATIVOS[ativo]
    termo = sorte < 0.05
    return OperacaoMotor(
        id=i, ordem=ordem, ativo=ativo, ticker=ticker, tipo=tipo,
        mercado="TERMO" if termo else s.choice(["VISTA", "FRACIONARIO"]),
        cv="C" if termo else cv, quantidade=q, preco=preco, total=q * preco,
        liquidacao_termo=dia + timedelta(days=s.randint(1, 60)) if termo else None)  # fmt: skip


def _livro(semente: int) -> tuple[list[NotaMotor], list[Evento], date]:
    s = random.Random(semente)
    notas: list[NotaMotor] = []
    eventos: list[Evento] = []
    dia = date(s.choice([2019, 2022, 2025]), s.randint(1, 12), 1)
    vencimentos = [dia + timedelta(days=30 * i + 14) for i in range(1, 60)]
    escala, i = s.choice([1, 10, 100]), 0
    for _ in range(s.randint(1, 40)):
        dia += timedelta(days=s.choice([0, 0, 0, 1, 3, 10, 30]))
        i += 10
        if s.random() < 0.06 and dia not in [n.data for n in notas]:  # pode cair numa vendida
            ativo, q = s.choice([1, 2, 4]), D(s.randint(1, 50))
            eventos.append(Evento(
                id=i, data=dia, titular=1, conta=1, corretora="XP", ativo=ativo,
                ticker=ATIVOS[ativo][0], tipo=TipoEvento.CUSTODIA_INICIAL,
                tipo_ativo=ATIVOS[ativo][1], cv="C", quantidade=q, valor=q * 7))  # fmt: skip
            continue
        ops = tuple(_operacao(s, dia, vencimentos, i + k, k, escala)
                    for k in range(s.randint(1, 6)))  # fmt: skip
        total, c = sum((o.total for o in ops), D(0)), s.choice([1, 1, 2, 3])
        notas.append(NotaMotor(
            id=i, titular=1, conta=c, corretora=CONTAS[c], numero=str(len(notas) + 1), data=dia,
            custos=(total * s.randint(0, 100) / 10000).quantize(D("0.01")),
            irrf=(total * D("0.00005")).quantize(D("0.01")),
            irrf_day_trade=D(s.choice([0, 0, 0, 130, 2500])) / 100, operacoes=ops))  # fmt: skip
    notas = _com_exercicios(s, notas, eventos)
    return notas, eventos, dia + timedelta(days=s.randint(0, 200))


def _com_exercicios(s: random.Random, notas: list[NotaMotor],
                    eventos: list[Evento]) -> list[NotaMotor]:  # fmt: skip
    """Em parte dos vencimentos, exerce (ou é exercido em) uma parte da posição da véspera."""
    for n, v in enumerate(sorted({o.vencimento for x in notas for o in x.operacoes
                                  if o.vencimento})):  # fmt: skip
        if s.random() < 0.7 or any(x.data == v for x in notas):
            continue
        abertas = [p for p in carteira(notas, eventos, REFS.parametros, v - timedelta(days=1),
                                       isolados=[]) if p.vencimento == v]  # fmt: skip
        if not abertas:
            continue
        p = abertas[0]
        tipo, q = OPCOES[p.ativo][1], D(s.randint(1, int(abs(p.quantidade))))
        op = OperacaoMotor(
            id=500_000 + n, ordem=0, ativo=1, ticker="PETR4", tipo=TipoAtivo.ACAO,
            mercado=f"EXERC {tipo}", cv="C" if (tipo == "CALL") == (p.quantidade > 0) else "V",
            quantidade=q, preco=D(30), total=q * 30, opcao=p.ativo)  # fmt: skip
        notas = [*notas, NotaMotor(
            id=600_000 + n, titular=1, conta=1, corretora="XP", numero=str(900 + n), data=v,
            custos=D("1.37"), irrf=D(0), irrf_day_trade=D(0), operacoes=(op,))]  # fmt: skip
    return notas


@pytest.mark.parametrize("bloco", range(8))
def test_motor_igual_a_conta_independente(bloco: int) -> None:
    """IN RFB 1.585/2015 arts. 56 a 65 e Lei 11.033/2004 arts. 2º e 3º, refeitos sem o motor."""
    conferidos = 0
    for semente in range(bloco * LIVROS // 8, (bloco + 1) * LIVROS // 8):
        notas, eventos, ate = _livro(semente)
        motor = apurar(notas, eventos, REFS.parametros, REFS.calendario, ate)
        if motor.isolados:  # custódia inicial em cima de posição vendida: o motor recusa
            continue
        meses, posicoes = conta(notas, eventos, ate)
        assert len(motor.meses) == len(meses), semente
        for m in motor.meses:
            certo = meses[m.ano, m.mes]
            onde = f"livro {semente}, {m.mes:02d}/{m.ano}"
            for c in m.categorias:
                assert F(c.resultado) == certo["resultado"][c.categoria], onde
                assert F(c.prejuizo_a_compensar) == certo["prejuizo"][c.categoria], onde
                assert F(c.imposto) == certo["imposto"][c.categoria], onde
                if c.categoria == "COMUM":
                    assert F(c.isento) == certo["isento"], onde
                    assert F(c.vendas_limite) == certo["vendas"], onde
            assert F(m.irrf_deduzido) == certo["deduzido"], onde
            assert F(m.irrf_saldo) == certo["saldo_irrf"], onde
            assert F(m.darf) == certo["darf"], onde
            assert F(m.darf_acumulado) == certo["acumulado"], onde
            conferidos += 1
        abertas = {(p.ativo, p.vencimento): p
                   for p in carteira(notas, eventos, REFS.parametros, ate)}  # fmt: skip
        assert abertas.keys() == posicoes.keys(), semente
        for chave, (q, custo) in posicoes.items():
            assert F(abertas[chave].quantidade) == q, semente
            assert abs(F(abertas[chave].custo) - custo) < F(1, 10**10), semente
    assert conferidos > 150
