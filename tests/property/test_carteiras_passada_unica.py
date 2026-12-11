"""A carteira em várias datas numa passada só do motor (``carteiras``) é a mesma de uma passada
por data (``carteira``): as posições, o ticker e o tipo vistos até cada data, a lista de ativos
isolados (na ordem das datas) e o erro, quando o motor para. Pendência 8 da 3.1.7 (desempenho da
Declaração): o cálculo não muda, só se guarda a fotografia das posições no fim de cada data.

Os livros gerados juntam o que faz o fim do livro mexer no começo: troca de ticker e de tipo do
mesmo ativo (inclusive ativo sem tipo, que o motor isola), termo com liquidação antes do pregão,
fim de isenção de PME vindo de compra posterior, opções que viram pó, eventos, dois titulares e
três contas."""

from collections.abc import Callable, Sequence
from datetime import date, timedelta
from decimal import Decimal
from itertools import count

import pytest
from hypothesis import given, settings
from hypothesis import strategies as st

from coir import referencias
from coir.domain.fiscal import (
    AtivoIsolado,
    Evento,
    NotaMotor,
    OperacaoMotor,
    PosicaoAtivo,
    TipoAtivo,
    TipoEvento,
    Visao,
)
from coir.domain.parametros import ParametrosFiscais
from coir.engine.movimentos import carteira, carteiras, percurso
from coir.erros import CoirError

PARAMS = referencias.carregar_fiscais().parametros
INICIO = date(2023, 1, 2)
DIAS = 3 * 365
VIRADA = date(2024, 6, 1)  # o ativo troca de ticker (e o 4, de tipo) nesta data
CONTAS = {1: (1, "XP"), 2: (1, "BTG"), 3: (2, "XP")}  # conta -> (titular, corretora)
# ativo -> (ticker antes, tipo antes, ticker depois, tipo depois)
ATIVOS: dict[int, tuple[str, TipoAtivo, str, TipoAtivo]] = {
    1: ("AAAA3", TipoAtivo.ACAO, "AAAA3", TipoAtivo.ACAO),
    2: ("BBBB3", TipoAtivo.ACAO, "CCCC3", TipoAtivo.ACAO),  # troca de ticker
    3: ("FFFF11", TipoAtivo.FII, "FFFF11", TipoAtivo.FII),
    4: ("VELH3", TipoAtivo.SEM_TIPO, "NOVO3", TipoAtivo.ACAO),  # sem tipo antes: o motor isola
}
OPCAO, SO_EVENTO = 5, 6  # série de call de AAAA3; ativo que só aparece em evento
TIPOS_EVENTO = [TipoEvento.DESDOBRAMENTO, TipoEvento.BONIFICACAO, TipoEvento.CUSTODIA_INICIAL,
                TipoEvento.TRANSFERENCIA]  # fmt: skip

Resultado = tuple[str, object, list[AtivoIsolado]]


def _dia(n: int) -> date:
    return INICIO + timedelta(days=n)


@st.composite
def _operacao(draw: st.DrawFn, ids: Callable[[], int], dia: date) -> OperacaoMotor:
    tipo_op = draw(st.sampled_from(["vista", "vista", "vista", "termo", "opcao"]))
    quantidade = Decimal(draw(st.integers(1, 400)))
    preco = Decimal(draw(st.integers(100, 9000))) / 100
    cv = draw(st.sampled_from(["C", "V"]))
    if tipo_op == "opcao":
        venc = dia + timedelta(days=draw(st.integers(0, 50)))
        return OperacaoMotor(
            id=ids(), ordem=0, ativo=OPCAO, ticker="AAAAA10", tipo=TipoAtivo.OPCAO,
            mercado="CALL", cv=cv, quantidade=quantidade, preco=preco / 10,  # type: ignore[arg-type]
            total=quantidade * preco / 10, vencimento=venc, objeto_tipo=TipoAtivo.ACAO,
        )  # fmt: skip
    ativo = draw(st.sampled_from(sorted(ATIVOS)))
    antes, tipo_antes, depois, tipo_depois = ATIVOS[ativo]
    ticker, tipo = (antes, tipo_antes) if dia < VIRADA else (depois, tipo_depois)
    pme_ate, media = None, None
    if cv == "C" and ativo == 1 and draw(st.booleans()):
        pme_ate = dia + timedelta(days=draw(st.integers(-20, 300)))  # pode acabar antes de entrar
        media = Decimal(draw(st.integers(100, 9000))) / 100
    liquidacao = None
    if tipo_op == "termo":
        liquidacao = dia + timedelta(days=draw(st.integers(-5, 60)))  # antes do pregão também
    return OperacaoMotor(
        id=ids(), ordem=0, ativo=ativo, ticker=ticker, tipo=tipo,
        mercado="TERMO" if liquidacao else "VISTA", cv=cv,  # type: ignore[arg-type]
        quantidade=quantidade, preco=preco, total=quantidade * preco,
        liquidacao_termo=liquidacao, pme_ate=pme_ate, pme_media_fim=media,
    )  # fmt: skip


@st.composite
def _nota(draw: st.DrawFn, ids: Callable[[], int]) -> NotaMotor:
    dia = _dia(draw(st.integers(0, DIAS)))
    conta = draw(st.sampled_from(sorted(CONTAS)))
    titular, corretora = CONTAS[conta]
    ops = draw(st.lists(_operacao(ids, dia), min_size=1, max_size=3))
    numero = ids()
    return NotaMotor(
        id=numero, titular=titular, conta=conta, corretora=corretora, numero=str(numero),
        data=dia, custos=Decimal(draw(st.integers(0, 3000))) / 100, irrf=Decimal(0),
        irrf_day_trade=Decimal(0),
        operacoes=tuple(o.model_copy(update={"ordem": i}) for i, o in enumerate(ops)),
    )  # fmt: skip


@st.composite
def _evento(draw: st.DrawFn, ids: Callable[[], int]) -> Evento:
    dia = _dia(draw(st.integers(0, DIAS)))
    conta = draw(st.sampled_from(sorted(CONTAS)))
    titular, corretora = CONTAS[conta]
    tipo = draw(st.sampled_from(TIPOS_EVENTO))
    quantidade = Decimal(draw(st.integers(1, 300)))
    if tipo is TipoEvento.CUSTODIA_INICIAL:
        ativo, ticker = draw(st.sampled_from([(1, "AAAA3"), (SO_EVENTO, "EVEN3")]))
        return Evento(id=ids(), data=dia, titular=titular, conta=conta, corretora=corretora,
                      ativo=ativo, ticker=ticker, tipo=tipo, cv="C", quantidade=quantidade,
                      valor=quantidade * 7)  # fmt: skip
    if tipo is TipoEvento.TRANSFERENCIA:
        destino = 2 if conta == 1 else 1
        return Evento(id=ids(), data=dia, titular=1, conta=conta if conta != 3 else 1,
                      corretora=CONTAS[conta if conta != 3 else 1][1], ativo=1, ticker="AAAA3",
                      tipo=tipo, quantidade=draw(st.none() | st.just(quantidade)),
                      conta_destino=destino, corretora_destino=CONTAS[destino][1])  # fmt: skip
    valor = quantidade * 3 if tipo is TipoEvento.BONIFICACAO else Decimal(0)
    return Evento(id=ids(), data=dia, titular=titular, conta=conta, corretora=corretora,
                  ativo=1, ticker="AAAA3", tipo=tipo, cv="C", quantidade=quantidade,
                  valor=valor)  # fmt: skip


@st.composite
def _livros(draw: st.DrawFn) -> tuple[list[NotaMotor], list[Evento], list[date]]:
    contador = count(1)

    def ids() -> int:
        return next(contador)

    notas = draw(st.lists(_nota(ids), min_size=1, max_size=18))
    eventos = draw(st.lists(_evento(ids), max_size=5))
    datas = draw(st.lists(st.integers(-30, DIAS + 30).map(_dia), min_size=1, max_size=4))
    return notas, eventos, datas


def _rodar(f: Callable[[], dict[date, list[PosicaoAtivo]]], isolados: list[AtivoIsolado]
           ) -> Resultado:  # fmt: skip
    try:
        return ("ok", f(), isolados)
    except CoirError as erro:
        return ("erro", (type(erro), str(erro)), isolados)


def _comparar(
    notas: Sequence[NotaMotor], eventos: Sequence[Evento], datas: Sequence[date],
    visao: Visao, com_isolados: bool, params: ParametrosFiscais = PARAMS,
) -> Resultado:  # fmt: skip
    """O resultado da passada única, conferido com o de uma passada por data (na ordem das datas,
    sem repetir data, como os serviços pediam)."""
    velhos: list[AtivoIsolado] | None = [] if com_isolados else None
    novos: list[AtivoIsolado] | None = [] if com_isolados else None

    def uma_por_data() -> dict[date, list[PosicaoAtivo]]:
        return {d: carteira(notas, eventos, params, d, visao, velhos) for d in dict.fromkeys(datas)}

    antes = _rodar(uma_por_data, [] if velhos is None else velhos)
    depois = _rodar(lambda: carteiras(notas, eventos, params, datas, visao, novos),
                    [] if novos is None else novos)  # fmt: skip
    assert depois == antes
    return depois


@settings(max_examples=300)
@given(_livros())
def test_passada_unica_igual_a_uma_passada_por_data(
    livro: tuple[list[NotaMotor], list[Evento], list[date]],
) -> None:
    notas, eventos, datas = livro
    for visao in Visao:
        for com_isolados in (False, True):
            _comparar(notas, eventos, datas, visao, com_isolados)


# ------------------------------------------------------------------- casos de cada salvaguarda
_ids = count(10_000)


def _op(ativo: int, ticker: str, tipo: TipoAtivo, cv: str, quantidade: int, preco: str,
        **extra: object) -> OperacaoMotor:  # fmt: skip
    q, p = Decimal(quantidade), Decimal(preco)
    campos = {"id": next(_ids), "ordem": 0, "ativo": ativo, "ticker": ticker, "tipo": tipo,
              "mercado": "VISTA", "cv": cv, "quantidade": q, "preco": p,
              "total": q * p}  # fmt: skip
    return OperacaoMotor.model_validate(campos | extra)


def _n(dia: date, *ops: OperacaoMotor, conta: int = 1) -> NotaMotor:
    titular, corretora = CONTAS[conta]
    numero = next(_ids)
    return NotaMotor(id=numero, titular=titular, conta=conta, corretora=corretora,
                     numero=str(numero), data=dia, custos=Decimal(0), irrf=Decimal(0),
                     irrf_day_trade=Decimal(0),
                     operacoes=tuple(o.model_copy(update={"ordem": i})
                                     for i, o in enumerate(ops)))  # fmt: skip


def test_troca_de_ticker_a_foto_mostra_o_ticker_da_data() -> None:
    notas = [_n(date(2024, 1, 10), _op(2, "BBBB3", TipoAtivo.ACAO, "C", 100, "10")),
             _n(date(2025, 3, 10), _op(2, "CCCC3", TipoAtivo.ACAO, "C", 100, "12"))]  # fmt: skip
    status, saida, _ = _comparar(notas, [], [date(2025, 12, 31), date(2024, 12, 31)],
                                 Visao.TITULAR, True)  # fmt: skip
    assert status == "ok"
    assert isinstance(saida, dict)
    assert [p.ticker for p in saida[date(2024, 12, 31)]] == ["BBBB3"]
    assert [p.ticker for p in saida[date(2025, 12, 31)]] == ["CCCC3"]


def test_tipo_que_muda_depois_da_data_refaz_a_data_sozinha() -> None:
    """Sem tipo em 2024 (o motor isola o ativo na passada até 2024); com tipo em 2025 (a passada
    longa o vê como ação desde o início): a data de 2024 sai da passada dela."""
    notas = [_n(date(2024, 1, 10), _op(4, "VELH3", TipoAtivo.SEM_TIPO, "C", 100, "10")),
             _n(date(2025, 3, 10), _op(4, "NOVO3", TipoAtivo.ACAO, "V", 50, "12"))]  # fmt: skip
    for com_isolados in (False, True):
        _comparar(notas, [], [date(2025, 12, 31), date(2024, 12, 31)], Visao.TITULAR,
                  com_isolados)  # fmt: skip
    _, _, isolados = _comparar(notas, [], [date(2024, 12, 31)], Visao.TITULAR, True)
    assert [i.ticker for i in isolados] == ["VELH3"]


def test_ativo_isolado_refaz_as_datas_e_mantem_a_ordem_dos_isolados() -> None:
    notas = [_n(date(2024, 1, 10), _op(1, "AAAA3", TipoAtivo.ACAO, "C", 100, "10")),
             _n(date(2024, 5, 10), _op(4, "VELH3", TipoAtivo.SEM_TIPO, "C", 10, "10")),
             _n(date(2025, 5, 10), _op(4, "VELH3", TipoAtivo.SEM_TIPO, "V", 10, "11"))]  # fmt: skip
    datas = [date(2025, 12, 31), date(2023, 12, 31), date(2024, 12, 31)]
    _, saida, isolados = _comparar(notas, [], datas, Visao.TITULAR, True)
    assert isinstance(saida, dict) and len(isolados) == 2  # da passada de 2025 e da de 2024


def test_termo_que_liquida_antes_do_pregao() -> None:
    termo = _op(1, "AAAA3", TipoAtivo.ACAO, "C", 100, "10", mercado="TERMO",
                liquidacao_termo=date(2024, 3, 1))  # fmt: skip
    notas = [_n(date(2024, 3, 10), termo)]
    _, saida, _ = _comparar(notas, [], [date(2024, 12, 31), date(2024, 3, 5)], Visao.TITULAR, True)
    assert isinstance(saida, dict) and saida[date(2024, 3, 5)] == []


def test_fim_da_isencao_de_pme_vindo_de_compra_posterior() -> None:
    """A compra de abril traz um fim de isenção (01/02) anterior a ela: a passada longa processa
    esse dia, a de fevereiro não."""
    notas = [
        _n(date(2024, 1, 10), _op(1, "AAAA3", TipoAtivo.ACAO, "C", 100, "10",
                                  pme_ate=date(2024, 3, 31), pme_media_fim=Decimal("15"))),
        _n(date(2024, 4, 10), _op(1, "AAAA3", TipoAtivo.ACAO, "C", 100, "10",
                                  pme_ate=date(2024, 1, 31), pme_media_fim=Decimal("20"))),
    ]  # fmt: skip
    for visao in Visao:
        _comparar(notas, [], [date(2024, 12, 31), date(2024, 2, 15)], visao, True)


@pytest.mark.parametrize("visao", list(Visao))
def test_datas_sem_dia_no_livro_e_antes_do_primeiro_negocio(visao: Visao) -> None:
    notas = [_n(date(2024, 1, 10), _op(1, "AAAA3", TipoAtivo.ACAO, "C", 100, "10")),
             _n(date(2024, 6, 10), _op(1, "AAAA3", TipoAtivo.ACAO, "V", 40, "12"), conta=2),
             _n(date(2024, 7, 10), _op(3, "FFFF11", TipoAtivo.FII, "C", 5, "100"),
                conta=3)]  # fmt: skip
    datas = [date(2024, 12, 31), date(2023, 12, 31), date(2024, 3, 1), date(2024, 6, 10)]
    _, saida, _ = _comparar(notas, [], datas, visao, True)
    assert isinstance(saida, dict) and list(saida) == datas and saida[date(2023, 12, 31)] == []


def test_erro_do_motor_sai_igual() -> None:
    """Venda a termo sem ações para entregar: o motor para; o erro é o da passada por data."""
    termo = _op(1, "AAAA3", TipoAtivo.ACAO, "V", 100, "10", mercado="TERMO",
                liquidacao_termo=date(2024, 4, 10))  # fmt: skip
    notas = [_n(date(2024, 3, 10), termo)]
    status, _, _ = _comparar(notas, [], [date(2024, 12, 31), date(2024, 2, 1)], Visao.TITULAR,
                             False)  # fmt: skip
    assert status == "erro"


def test_sem_salvaguarda_acionada_e_uma_passada_so(monkeypatch: pytest.MonkeyPatch) -> None:
    """O caminho rápido é o usado: sem isolado, termo cruzado nem PME, nenhuma data é refeita e
    o motor percorre o livro uma vez só."""
    notas = [_n(date(2024, 1, 10), _op(1, "AAAA3", TipoAtivo.ACAO, "C", 100, "10")),
             _n(date(2024, 6, 10), _op(2, "BBBB3", TipoAtivo.ACAO, "C", 50, "20"), conta=2),
             _n(date(2025, 2, 10), _op(1, "AAAA3", TipoAtivo.ACAO, "V", 30, "12"))]  # fmt: skip
    passadas: list[date] = []
    executar = percurso._executar  # pyright: ignore[reportPrivateUsage]

    def contar(*args: object, **kwargs: object) -> object:
        passadas.append(args[3])  # type: ignore[arg-type]
        return executar(*args, **kwargs)  # type: ignore[arg-type]

    monkeypatch.setattr(percurso, "_executar", contar)
    datas = [date(2025, 12, 31), date(2024, 12, 31), date(2023, 12, 31), date(2024, 3, 1)]
    for visao in Visao:
        passadas.clear()
        saida = carteiras(notas, [], PARAMS, datas, visao, [])
        assert passadas == [date(2025, 12, 31)]
        assert list(saida) == datas


def test_oferta_antecipada_com_pme_depois_da_data_refaz_a_data() -> None:
    """Oferta pública com isenção de PME, liquidada depois da data fotografada e antecipada para
    o dia da venda (antes dela): o fim da isenção cai até a data, vindo de evento que entra
    depois. A data é refeita sozinha, e o resultado é o da passada até ela."""
    notas = [_n(date(2024, 2, 20), _op(1, "AAAA3", TipoAtivo.ACAO, "C", 50, "10",
                                       pme_ate=date(2024, 2, 27), pme_media_fim=Decimal("12"))),
             _n(date(2024, 3, 1), _op(1, "AAAA3", TipoAtivo.ACAO, "V", 150, "11"))]  # fmt: skip
    oferta = Evento(id=next(_ids), data=date(2024, 3, 5), titular=1, conta=1, corretora="XP",
                    ativo=1, ticker="AAAA3", tipo=TipoEvento.OFERTA_PUBLICA, cv="C",
                    quantidade=Decimal(100), valor=Decimal(1000),
                    pme_ate=date(2024, 2, 28))  # fmt: skip
    for visao in Visao:
        for com_isolados in (False, True):
            _comparar(notas, [oferta], [date(2024, 12, 31), date(2024, 3, 2)], visao,
                      com_isolados)  # fmt: skip
