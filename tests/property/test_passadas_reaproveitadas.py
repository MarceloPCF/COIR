"""Reaproveitar as passadas do motor (``Passadas``) não muda nenhum resultado: livros gerados ao
acaso dão a mesma apuração, os mesmos movimentos, avisos, ativos isolados e carteiras com e sem o
reaproveitamento, em qualquer ordem de pedidos (o que a Apuração percorreu serve à Carteira)."""

from collections.abc import Callable
from datetime import date
from decimal import Decimal

import pytest
from hypothesis import given, settings
from hypothesis import strategies as st

from coir import referencias
from coir.domain.fiscal import AtivoIsolado, Evento, NotaMotor, TipoAtivo, Visao
from coir.engine.apuracao import apurar
from coir.engine.movimentos import Passadas, carteira, carteiras, movimentar, percurso
from coir.erros import CoirError
from tests.property.test_carteiras_passada_unica import (
    _livros,  # pyright: ignore[reportPrivateUsage]
    _n,  # pyright: ignore[reportPrivateUsage]
    _op,  # pyright: ignore[reportPrivateUsage]
)

FISCAIS = referencias.carregar_fiscais()
PARAMS = FISCAIS.parametros
Livro = tuple[list[NotaMotor], list[Evento], list[date]]


def _pedidos(livro: Livro, visao: Visao) -> list[Callable[[Passadas | None], object]]:
    notas, eventos, datas = livro

    def posicoes(p: Passadas | None) -> object:
        isolados: list[AtivoIsolado] = []
        return carteira(notas, eventos, PARAMS, datas[0], visao, isolados, p), isolados

    def varias(p: Passadas | None) -> object:
        isolados: list[AtivoIsolado] = []
        return carteiras(notas, eventos, PARAMS, datas, visao, isolados, p), isolados

    def movimentos(p: Passadas | None) -> object:
        isolados: list[AtivoIsolado] = []
        avisos: list[str] = []
        return (movimentar(notas, eventos, PARAMS, datas[0], visao, avisos, isolados, p),
                avisos, isolados)  # fmt: skip

    def apuracao(p: Passadas | None) -> object:
        return apurar(notas, eventos, PARAMS, FISCAIS.calendario, datas[0], passadas=p)

    def sem_isolar(p: Passadas | None) -> object:
        return carteira(notas, eventos, PARAMS, datas[0], visao, None, p)

    return [posicoes, varias, movimentos, apuracao, sem_isolar]


def _rodar(f: Callable[[Passadas | None], object], passadas: Passadas | None) -> object:
    try:
        return f(passadas)
    except CoirError as erro:
        return type(erro), str(erro)


@settings(max_examples=150, deadline=None)
@given(_livros(), st.sampled_from(list(Visao)), st.lists(st.integers(0, 4), min_size=2, max_size=6))
def test_mesmo_resultado_com_e_sem_reaproveitar(
    livro: Livro, visao: Visao, ordem: list[int]
) -> None:
    pedidos = _pedidos(livro, visao)
    guardadas = Passadas()
    for i in ordem:
        assert _rodar(pedidos[i], guardadas) == _rodar(pedidos[i], None)


@pytest.fixture
def contagem(monkeypatch: pytest.MonkeyPatch) -> list[date]:
    feitas: list[date] = []
    real = percurso._percorrer  # pyright: ignore[reportPrivateUsage]

    def contado(*args: object, **extra: object) -> object:
        feitas.append(args[4])  # type: ignore[arg-type]
        return real(*args, **extra)  # type: ignore[arg-type]

    monkeypatch.setattr(percurso, "_percorrer", contado)
    return feitas


def _simples() -> list[NotaMotor]:
    return [_n(date(2024, 1, 10), _op(1, "AAAA3", TipoAtivo.ACAO, "C", 100, "10")),
            _n(date(2025, 3, 10), _op(1, "AAAA3", TipoAtivo.ACAO, "V", 40, "12"))]  # fmt: skip


def test_as_telas_percorrem_o_livro_uma_vez(contagem: list[date]) -> None:
    """Apuração, movimentos, carteira e a carteira de 31/12 do ano anterior: uma passada."""
    notas, fim, p = _simples(), date(2025, 12, 31), Passadas()
    apurar(notas, [], PARAMS, FISCAIS.calendario, fim, passadas=p)
    movimentar(notas, [], PARAMS, fim, isolados=[], passadas=p)
    carteira(notas, [], PARAMS, fim, isolados=[], passadas=p)
    duas = carteiras(notas, [], PARAMS, (fim, date(2024, 12, 31)), isolados=[], passadas=p)
    assert contagem == [fim]
    assert [x.quantidade for d in duas.values() for x in d] == [Decimal(60), Decimal(100)]


def test_o_que_muda_o_calculo_pede_outra_passada(contagem: list[date]) -> None:
    notas, fim, p = _simples(), date(2025, 12, 31), Passadas()
    carteira(notas, [], PARAMS, fim, isolados=[], passadas=p)
    outra_venda = notas[1].model_copy(update={"custos": Decimal(5)})
    [mudada] = carteira([notas[0], outra_venda], [], PARAMS, fim, isolados=[], passadas=p)
    assert mudada.quantidade == 60
    carteira(notas, [], PARAMS, fim, Visao.CONTA, isolados=[], passadas=p)
    carteira(notas, [], PARAMS, date(2025, 1, 1), isolados=[], passadas=p)
    assert len(contagem) == 4


def test_quem_recebe_os_movimentos_nao_estraga_os_guardados() -> None:
    notas, fim, p = _simples(), date(2025, 12, 31), Passadas()
    movimentar(notas, [], PARAMS, fim, isolados=[], passadas=p).clear()
    assert len(movimentar(notas, [], PARAMS, fim, isolados=[], passadas=p)) == 2


def test_guarda_so_as_ultimas_passadas(contagem: list[date]) -> None:
    notas, p = _simples(), Passadas()
    datas = [date(2025, 1, 1 + i) for i in range(Passadas.GUARDADAS + 1)]
    for dia in (*datas, datas[-1], datas[0]):
        carteira(notas, [], PARAMS, dia, isolados=[], passadas=p)
    assert contagem == [*datas, datas[0]]  # a última ainda estava guardada; a primeira, não
