"""O custo não aparece nem some: em livros sorteados, com termo (liquidado e vendido no mesmo dia),
exercício de opção, lotes de PME, day trade e eventos, a soma do que entrou, menos o que saiu, mais
o resultado é o custo que resta na posição (IN RFB 1.585/2015 arts. 58, 60, 62 e 69-A §4º). Foi este
sorteio que achou o lote isento fantasma do termo e a venda por lote sem fim (26/12/2026)."""

import random
from collections import defaultdict
from datetime import date, timedelta

from hypothesis import event, example, given, settings
from hypothesis import strategies as st

from coir.domain.fiscal import Movimento, TipoEvento, Visao
from coir.erros import MotorError
from tests.fiscal_cases.apoio import D, Livro

PME_ATE = date(2023, 12, 31)
FIM = date(2024, 6, 1)


def _util(dia: date) -> date:
    while dia.weekday() > 4:
        dia += timedelta(days=1)
    return dia


def _sortear(r: random.Random) -> Livro:
    livro, dia = Livro(), date(2020, 1, 6)
    for _ in range(r.randint(3, 14)):
        dia = _util(dia + timedelta(days=r.choice([0, 1, 1, 2, 5, 20, 40])))
        ticker, q = r.choice(["PRIO3", "BBAS3"]), r.choice([1, 10, 50, 100, 100, 130])
        preco = r.choice(["10", "20.5", "33.33", "7.01"])
        pme = PME_ATE if ticker == "PRIO3" and r.random() < 0.6 else None
        conta = r.choice([1, 1, 2])
        corretora, custos = ("XP" if conta == 1 else "BTG"), r.choice(["0", "1.23"])
        op, sorte = livro.op, r.random()

        def nota(quando: date, *ops: object, conta: int = conta, corretora: str = corretora,
                 custos: str = custos) -> None:  # fmt: skip
            livro.nota(quando, *ops, custos=custos, conta=conta, corretora=corretora)  # type: ignore[arg-type]

        if sorte < 0.30:
            nota(dia, op("C", ticker, q, preco, pme_ate=pme))
        elif sorte < 0.58:
            nota(dia, op("V", ticker, q, preco))
        elif sorte < 0.78:
            liquida = _util(dia + timedelta(days=r.choice([1, 2, 30])))
            nota(dia, op(r.choice("CCCV"), ticker, q, preco, mercado="TERMO", liquidacao=liquida,
                         pme_ate=pme))  # fmt: skip
            serie = f"{ticker[:4]}Q{len(livro.notas)}"
            if exerce := r.random() < 0.4:
                nota(dia, op("C", serie, q, "1", mercado="PUT", vencimento=liquida))
            dia = liquida
            if exerce:
                nota(dia, op("V", ticker, q, "21", mercado="EXERC PUT", opcao=serie))
            nota(dia, op("V", ticker, r.choice([q, q, q // 2 or 1, q + 20]), preco))
        elif sorte < 0.84:
            nota(dia, op("C", ticker, q, preco, pme_ate=pme), op("V", ticker, 10, "21"))
        else:
            tipo, cv, quantidade, valor = r.choice([
                (TipoEvento.DESDOBRAMENTO, "C", str(q), "0"),
                (TipoEvento.BONIFICACAO, "C", str(q), "55.5"),
                (TipoEvento.LEILAO_FRACAO, None, "1", "12"),
                (TipoEvento.REDUCAO_CAPITAL, "V", None, "50"),
            ])  # fmt: skip
            livro.evento(dia, ticker, tipo, cv, quantidade, valor, conta=conta,
                         corretora=corretora)  # fmt: skip
    return livro


def _custo_esperado(movimentos: list[Movimento]) -> object:
    custo = D(0)
    for m in movimentos:
        if m.cv is None and m.origem.startswith("op:"):
            continue  # day trade: não passa pela posição
        if m.origem == "pme:fim" or (m.origem.startswith("evento") and "leilão" not in m.regra):
            custo += m.valor
        else:
            custo += (m.valor if m.cv == "C" else -m.valor) + m.resultado
    return custo


# sorteios em que a baixa do termo leva as últimas ações do lote tributado de PME
@example(semente=12543, visao=Visao.TITULAR)
@example(semente=16153, visao=Visao.TITULAR)
@settings(max_examples=400, deadline=None)
@given(semente=st.integers(0, 10**9), visao=st.sampled_from([Visao.TITULAR, Visao.CONTA]))
def test_custo_do_livro_se_conserva(semente: int, visao: Visao) -> None:
    livro = _sortear(random.Random(semente))
    try:
        movimentos = livro.movimentos(FIM, visao)
    except MotorError:
        event("recusado")
        return  # recusado com motivo (faltam ações para entregar, evento sem posição...)
    event("calculado")
    por_ativo: dict[object, list[Movimento]] = defaultdict(list)
    for m in movimentos:
        assert m.quantidade >= 0 or m.origem.startswith("evento")
        assert m.quantidade_apos * m.custo_apos >= 0
        assert m.quantidade_apos or not m.custo_apos
        if "Q" not in m.ticker:  # a put: o prêmio passa ao ativo-objeto
            por_ativo[m.conta if visao is Visao.CONTA else 0, m.ativo].append(m)
    for lista in por_ativo.values():
        assert abs(_custo_esperado(lista) - lista[-1].custo_apos) < D("0.0001")  # type: ignore[operator]
