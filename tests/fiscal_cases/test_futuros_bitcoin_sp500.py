"""Futuros de criptoativos (BIT em R$; BTC, ETR e SOL em US$) e de S&P 500 (WSP e ISP, em pontos que
valem US$).

Fontes: Ofícios Circulares B3 044/2024-PRE (BIT: 0,1 bitcoin; ajuste = (PA - preço) x tamanho x
contratos), 013/2025-VPC (0,01 desde 16/06/2025; "todas as posições em aberto nestes contratos no
final do dia 13/06/2025 terão sua quantidade multiplicada por 10, para que o volume financeiro
dessas posições seja preservado"), 063 e 064/2025-PRE (ETR e SOL) e 059/2026-VPC (BTC); contratos da
B3 do Futuro Micro de S&P 500 (US$ 2,50 por ponto) e do Futuro de S&P 500 (US$ 50,00), com ajuste em
reais pela taxa de câmbio da B3. Resultado no encerramento: Lei 11.051/2004 art. 32 e IN RFB
1.585/2015 art. 61. Casos fechados à mão."""

import shutil
from datetime import date
from decimal import Decimal
from pathlib import Path

import pytest

from coir import referencias
from coir.domain.fiscal import Categoria, Grupo, NotaMotor, PosicaoFuturo
from coir.domain.nota import NotaExtraida
from coir.engine.futuros import movimentos_futuros
from coir.erros import ConciliacaoError, ConfiguracaoError, ReferenciaError
from coir.parsing.futuros import cambios
from coir.recursos import pasta_data
from coir.servicos.apuracao import _ajustes  # pyright: ignore[reportPrivateUsage]
from coir.servicos.coleta_b3 import raizes
from tests.fiscal_cases.test_futuros_commodities import REFS, neg, nota

D = Decimal
VENC_BIT = date(2025, 6, 27)


def _motor(*notas: NotaExtraida, custos: str = "0") -> list[NotaMotor]:
    return [
        NotaMotor(id=i, titular=1, conta=1, corretora="XP", numero=str(i), data=n.data_pregao,
                  custos=D(custos), irrf=D(0), irrf_day_trade=D(0), ajustes=_ajustes(n, REFS))
        for i, n in enumerate(notas, 1)
    ]  # fmt: skip


def _posicao_na_mudanca() -> list[NotaExtraida]:
    """Compra 2 BIT de 0,1 a 590.000 em 12/06/2025 (PA 592.000: 2.000 x 0,1 x 2 = 400,00 C); em
    13/06 o PA vai a 589.000 (-3.000 x 0,1 x 2 = 600,00 D)."""
    return [
        nota(date(2025, 6, 12),
             neg("C", "BITM25", 2, "590000", "NORMAL", "400.00", VENC_BIT)),
        nota(date(2025, 6, 13),
             neg("C", "BITM25", 2, "589000", "AJUPOS", "-600.00", VENC_BIT)),
    ]  # fmt: skip


def _invertida(n: NotaExtraida) -> NotaExtraida:
    """A mesma nota de quem estava do outro lado: compra vira venda e débito vira crédito."""
    return n.model_copy(update={"negocios_bmf": tuple(
        x.model_copy(update={"cv": "V" if x.cv == "C" else "C", "dc": "D" if x.dc == "C" else "C"})
        for x in n.negocios_bmf
    )})  # fmt: skip


def _notas_da_mudanca() -> list[NotaExtraida]:
    return [
        *_posicao_na_mudanca(),
        nota(date(2025, 6, 16),
             neg("C", "BITM25", 20, "593000", "AJUPOS", "800.00", VENC_BIT),
             neg("V", "BITM25", 5, "594000", "NORMAL", "50.00", VENC_BIT)),
        nota(date(2025, 6, 17),
             neg("C", "BITM25", 15, "591000", "AJUPOS", "-300.00", VENC_BIT),
             neg("V", "BITM25", 15, "592000", "NORMAL", "150.00", VENC_BIT)),
    ]  # fmt: skip


def test_bitcoin_muda_de_tamanho_e_a_posicao_aberta_e_multiplicada_por_10() -> None:
    """Os 2 contratos viram 20 em 16/06/2025, com o acumulado de -202,00 (400 - 2 - 600) intacto.
    PA 593.000: 4.000 x 0,01 x 20 = 800,00 C, acumulado 598,00. Vende 5 a 594.000 (50,00 C, custos
    1,00): 598 x 5/20 + 49 = 198,50. Dia 17: PA 591.000, 300,00 D, e vende 15 a 592.000 (150,00 C,
    custos 1,50): 448,50 - 300 + 148,50 = 297,00. Prova: 0,05 x 4.000 + 0,15 x 2.000 - 4,50 =
    495,50."""
    motor = [
        n.model_copy(update={"custos": D(c)})
        for n, c in zip(_motor(*_notas_da_mudanca()), ("2.00", "0", "1.00", "1.50"), strict=True)
    ]
    abertas: list[PosicaoFuturo] = []
    avisos: list[str] = []
    m = movimentos_futuros(motor, date(2025, 12, 31), avisos, abertas)
    assert [(x.data, x.quantidade, x.resultado) for x in m] == [
        (date(2025, 6, 16), D(5), D("198.50")),
        (date(2025, 6, 17), D(15), D("297.00")),
    ]
    assert {(x.categoria, x.grupo) for x in m} == {(Categoria.COMUM, Grupo.COMMODITY)}
    assert not abertas and not avisos


def test_bitcoin_vendido_tambem_e_convertido() -> None:
    """O outro lado do mesmo caso, sem custos: -200,00 e -300,00."""
    m = movimentos_futuros(_motor(*map(_invertida, _notas_da_mudanca())), date(2025, 12, 31))
    assert [(x.quantidade, x.resultado) for x in m] == [(D(5), D(-200)), (D(15), D(-300))]


@pytest.mark.parametrize(
    ("ate", "contratos"), [(date(2025, 6, 13), 2), (date(2025, 6, 15), 2), (date(2025, 6, 16), 20)]
)
def test_posicao_aberta_mostra_a_quantidade_de_cada_data(ate: date, contratos: int) -> None:
    """Sem nota nova depois da mudança, a posição já aparece convertida; o acumulado não muda e
    nada é realizado (a conversão não é encerramento)."""
    abertas: list[PosicaoFuturo] = []
    assert movimentos_futuros(_motor(*_posicao_na_mudanca()), ate, None, abertas) == []
    assert [(p.quantidade, p.acumulado) for p in abertas] == [(D(contratos), D(-200))]


def test_so_o_que_estava_aberto_na_mudanca_e_multiplicado() -> None:
    """2 contratos de antes viram 20 e, com 3 comprados em 16/06, somam 23. Quem zerou em 13/06 e
    reabriu 3 em 16/06 tem 3."""
    zera = nota(date(2025, 6, 13), neg("V", "BITM25", 2, "589000", "NORMAL", "0", VENC_BIT))
    reabre = nota(date(2025, 6, 16), neg("C", "BITM25", 3, "584000", "NORMAL", "30.00", VENC_BIT))
    for notas, contratos in (([], 23), ([zera], 3)):
        abertas: list[PosicaoFuturo] = []
        movimentos_futuros(_motor(*_posicao_na_mudanca(), *notas, reabre), date(2025, 6, 20), None,
                           abertas)  # fmt: skip
        assert [p.quantidade for p in abertas] == [D(contratos)]


def test_posicao_aberta_depois_da_mudanca_nao_e_multiplicada() -> None:
    """Aberta já em 16/06/2025, com o contrato de 0,01: 3 contratos continuam 3."""
    n = nota(date(2025, 6, 16), neg("C", "BITM25", 3, "584000", "NORMAL", "30.00", VENC_BIT))
    abertas: list[PosicaoFuturo] = []
    movimentos_futuros(_motor(n), date(2025, 6, 20), None, abertas)
    assert [p.quantidade for p in abertas] == [D(3)]


@pytest.mark.parametrize(
    ("dia", "compra", "venda"),
    [(date(2025, 6, 13), "0", "100.00"), (date(2025, 6, 16), "0", "10.00")],
)
def test_day_trade_de_bitcoin_confere_o_tamanho_de_cada_epoca(
    dia: date, compra: str, venda: str
) -> None:
    """1 contrato, 1.000 de diferença: R$ 100,00 com 0,1 bitcoin e R$ 10,00 com 0,01. O valor da
    outra época não fecha e a nota não entra."""

    def do_dia(d: date) -> NotaExtraida:
        return nota(d, neg("C", "BITM25", 1, "580000", "DAY TRADE", compra, VENC_BIT),
                    neg("V", "BITM25", 1, "581000", "DAY TRADE", venda, VENC_BIT))  # fmt: skip

    m = movimentos_futuros(_motor(do_dia(dia), custos="1.00"), dia)
    assert sum(x.resultado for x in m) == D(venda) - 1
    assert {x.categoria for x in m} == {Categoria.DAY_TRADE}
    outra = date(2025, 6, 16) if dia.day == 13 else date(2025, 6, 13)
    with pytest.raises(ConciliacaoError):
        cambios(do_dia(outra), REFS)


def test_bitcoin_antes_do_lancamento_continua_sem_cadastro() -> None:
    with pytest.raises(ReferenciaError, match="sem cadastro"):
        cambios(nota(date(2024, 4, 16), neg("C", "BITK24", 1, "300000", "NORMAL", "0")), REFS)


@pytest.mark.parametrize(("contrato", "valor"), [("WSPZ18", "250.00"), ("ISPZ18", "5000.00")])
def test_sp500_day_trade_em_dolar_com_ajuste_em_reais(contrato: str, valor: str) -> None:
    """Exemplo do folheto da B3: vende 5 a 2.915,00 e compra 5 a 2.910,00, câmbio 4,00: 5 pontos x
    US$ 2,50 x 4,00 x 5 = R$ 250,00 (o folheto imprime 750,00, que não sai da própria fórmula).
    No contrato cheio, 5 x 50 x 4 x 5 = 5.000,00."""
    n = nota(date(2018, 12, 18), neg("V", contrato, 5, "2915.00", "DAY TRADE", valor),
             neg("C", contrato, 5, "2910.00", "DAY TRADE", "0"))  # fmt: skip
    assert cambios(n, REFS) == {contrato: D(4)}
    m = movimentos_futuros(_motor(n), date(2018, 12, 31))
    assert sum(x.resultado for x in m) == D(valor)
    assert {(x.categoria, x.grupo) for x in m} == {(Categoria.DAY_TRADE, Grupo.INDICE)}


def test_sp500_comum_soma_os_ajustes_em_reais() -> None:
    """Compra 4 WSP a 6.900 (PA 6.910, câmbio 5,10: 510,00 C); ajustes de 1.050,00 D (PA 6.890,
    5,25) e 2.120,00 C (PA 6.930, 5,30). Em 12/02 vende 1 a 6.935 (66,25 C): 1.580 / 4 + 66,25 =
    461,25. Em 02/03 (5,28), PA 6.900, 1.188,00 D, e vende 3 a 6.880 (792,00 D): 1.185 - 1.188 - 792
    = -795,00, que não volta para fevereiro. Pelo preço em US$ com o câmbio final, fevereiro daria
    35 x 2,50 x 5,30 = 463,75: o resultado é o dos ajustes em reais, sem ganho de câmbio à parte."""
    venc = date(2026, 3, 20)
    notas = [
        nota(date(2026, 2, 10), neg("C", "WSPH26", 4, "6900.00", "NORMAL", "510.00", venc)),
        nota(date(2026, 2, 11), neg("C", "WSPH26", 4, "6890.00", "AJUPOS", "-1050.00", venc)),
        nota(date(2026, 2, 12),
             neg("C", "WSPH26", 4, "6930.00", "AJUPOS", "2120.00", venc),
             neg("V", "WSPH26", 1, "6935.00", "NORMAL", "66.25", venc)),
        nota(date(2026, 3, 2),
             neg("C", "WSPH26", 3, "6900.00", "AJUPOS", "-1188.00", venc),
             neg("V", "WSPH26", 3, "6880.00", "NORMAL", "-792.00", venc)),
    ]  # fmt: skip
    assert [cambios(n, REFS)["WSPH26"] for n in notas[2:]] == [D("5.3"), D("5.28")]
    m = movimentos_futuros(_motor(*notas), date(2026, 3, 31))
    assert [(x.data.month, x.resultado, x.categoria, x.grupo) for x in m] == [
        (2, D("461.25"), Categoria.COMUM, Grupo.INDICE),
        (3, D("-795.00"), Categoria.COMUM, Grupo.INDICE),
    ]


@pytest.mark.parametrize(
    ("contrato", "dia", "compra", "venda", "valor"),
    [
        ("ETRN25", date(2025, 7, 1), "2500.00", "2510.00", "27.50"),  # 10 x 0,25 x 2 x 5,50
        ("SOLN25", date(2025, 7, 1), "150.00", "152.00", "110.00"),  # 2 x 5 x 2 x 5,50
        ("BTCV26", date(2026, 10, 1), "100000.00", "100500.00", "55.00"),  # 500 x 0,01 x 2 x 5,50
    ],
)
def test_cripto_em_dolar(contrato: str, dia: date, compra: str, venda: str, valor: str) -> None:
    """2 contratos no day trade, câmbio 5,50; linha "outros" da ficha (critério do COIR)."""
    n = nota(dia, neg("C", contrato, 2, compra, "DAY TRADE", "0"),
             neg("V", contrato, 2, venda, "DAY TRADE", valor))  # fmt: skip
    assert cambios(n, REFS) == {contrato: D("5.5")}
    m = movimentos_futuros(_motor(n), dia)
    assert sum(x.resultado for x in m) == D(valor)
    assert {x.grupo for x in m} == {Grupo.COMMODITY}


def test_fundo_que_comeca_como_contrato_continua_na_coleta_da_b3() -> None:
    """BITH11 e SOLH11 têm a forma de contrato de março de 2011, antes de existirem os futuros."""
    codigos = {"BITH11", "SOLH11", "BTCI11", "PETR4", "BITM25", "SOLN25", "WINZ24", "WSPH26"}
    assert raizes(codigos, REFS.contratos) == {"BITH", "SOLH", "BTCI", "PETR"}


@pytest.mark.parametrize("linha", ["2025-06-16,,100", "2025-06-16,,dez", ",,10"])
def test_mudanca_que_nao_combina_com_o_contrato_falha_alto(tmp_path: Path, linha: str) -> None:
    """O fator tem de levar um tamanho ao outro (0,01 x 10 = 0,1): erro de digitação não passa."""
    pasta = tmp_path / "data"
    shutil.copytree(pasta_data(), pasta)
    tabela = pasta / "contratos_futuros_cripto.csv"
    tabela.write_text(tabela.read_text("utf-8").replace("2025-06-16,,10\n", linha + "\n"), "utf-8")
    with pytest.raises(ConfiguracaoError, match="mudança de BIT"):
        referencias.carregar(pasta)


def test_pacote_antigo_sem_o_arquivo_de_cripto_continua_abrindo(tmp_path: Path) -> None:
    pasta = tmp_path / "data"
    shutil.copytree(pasta_data(), pasta)
    (pasta / "contratos_futuros_cripto.csv").unlink()
    assert "BIT" not in {c.raiz for c in referencias.carregar(pasta).contratos}
