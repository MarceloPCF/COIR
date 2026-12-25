"""Desdobramento com o titular comprado em umas contas e vendido a descoberto em outras: o evento
multiplica as pontas e não muda custo, receita nem resultado, em qualquer ordem de lançamento (IN
RFB 1.585/2015 arts. 58 e 76; parecer do especialista de 25/12/2026)."""

from datetime import date

from hypothesis import given
from hypothesis import strategies as st

from coir.domain.fiscal import TipoEvento
from tests.fiscal_cases.apoio import D, Livro

lotes = st.lists(st.integers(-9, 9).filter(bool), min_size=2, max_size=4)


@given(lotes=lotes, fator=st.integers(1, 9), sorte=st.randoms(use_true_random=False))
def test_desdobramento_so_multiplica_a_quantidade(lotes: list[int], fator: int, sorte) -> None:  # type: ignore[no-untyped-def]
    antes, depois = Livro(), Livro()
    for livro in (antes, depois):
        for i, q in enumerate(lotes):
            livro.nota(date(2024, 2, 1 + i), livro.op("C" if q > 0 else "V", "PETR4",
                       abs(q) * 100, str(10 + i)), conta=i, corretora=f"C{i}")  # fmt: skip
    contas = list(enumerate(lotes))
    sorte.shuffle(contas)  # pyright: ignore[reportUnknownMemberType]
    for i, q in contas:
        depois.evento(date(2024, 3, 1), "PETR4", TipoEvento.DESDOBRAMENTO, "C" if q > 0 else "V",
                      str(abs(q) * 100 * fator), conta=i, corretora=f"C{i}")  # fmt: skip
    ate = date(2024, 3, 28)
    a = [(p.quantidade * (1 + fator), p.custo) for p in antes.carteira(ate)]
    assert [(p.quantidade, p.custo) for p in depois.carteira(ate)] == a
    assert sum((m.resultado for m in depois.movimentos(ate)), D(0)) == sum(
        (m.resultado for m in antes.movimentos(ate)), D(0))  # fmt: skip
