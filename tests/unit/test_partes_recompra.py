"""Partes da recompra de venda a descoberto na memória de cálculo da Apuração: o mês de cada
venda, a quantidade e o resultado de cada parte, as vendas de ações do mês da venda e se a parte
saiu isenta. O motor reparte (critério proporcional, decisão do usuário de 01/12/2026; limite do
mês da venda, leitura A1 do COIR); o serviço só junta o que a apuração decidiu. Dados fictícios,
números conferidos à mão, sem custos. Carteira base: 10.000 XXXX3 a 10,00 (05/10/2026)."""

from datetime import date

from coir.domain.fiscal import Movimento, TipoEvento, partes_da_recompra
from coir.servicos.apuracao import ParteDaRecompra, partes_das_recompras
from tests.fiscal_cases.apoio import REFS, D, Livro, parametros

NOV, DEZ = date(2026, 11, 10), date(2026, 12, 15)
JAN = date(2027, 1, 18)
M_NOV, M_DEZ = date(2026, 11, 1), date(2026, 12, 1)


def _livro() -> Livro:
    livro = Livro()
    livro.nota(date(2026, 10, 5), livro.op("C", "XXXX3", 10000, "10"))
    return livro


def _partes(livro: Livro, ano: int, mes: int) -> list[ParteDaRecompra]:
    ap = livro.apurar(date(ano, mes, 28))
    return partes_das_recompras(ap, 1, ano, mes, REFS.parametros)


def _recompra(livro: Livro, ate: date) -> Movimento:
    [m] = [x for x in livro.apurar(ate).movimentos if x.ticker == "YYYY3" and x.cv == "C"]
    return m


def test_duas_partes_uma_isenta_outra_tributavel() -> None:
    """Novembro: 1.000 YYYY3 a 15,00 a descoberto (15.000,00 no mês). Dezembro: mais 1.000 a
    15,00 e 500 XXXX3 a 12,00 (21.000,00, acima do limite). Janeiro: recompra de 2.000 a 12,00,
    ganho 6.000,00: 1.000 e 3.000,00 de novembro (isento), 1.000 e 3.000,00 de dezembro."""
    livro = _livro()
    livro.nota(NOV, livro.op("V", "YYYY3", 1000, "15"))
    livro.nota(DEZ, livro.op("V", "YYYY3", 1000, "15"), livro.op("V", "XXXX3", 500, "12"))
    livro.nota(JAN, livro.op("C", "YYYY3", 2000, "12"))
    assert _partes(livro, 2027, 1) == [
        ParteDaRecompra(JAN, "YYYY3", M_NOV, D(1000), D(3000), D(15000), isento=True),
        ParteDaRecompra(JAN, "YYYY3", M_DEZ, D(1000), D(3000), D(21000), isento=False),
    ]


def test_recompra_parcial_reparte_a_quantidade_na_proporcao() -> None:
    """1.000 vendidas em novembro e 2.000 em dezembro, todas a 15,00; recompra de 1.000 a 12,00
    (ganho 3.000,00): um terço de novembro e dois terços de dezembro. A quantidade fica em 8 casas
    e a última parte leva o resto: as somas batem com a recompra."""
    livro = _livro()
    livro.nota(NOV, livro.op("V", "YYYY3", 1000, "15"))
    livro.nota(DEZ, livro.op("V", "YYYY3", 2000, "15"))
    livro.nota(JAN, livro.op("C", "YYYY3", 1000, "12"))
    partes = _partes(livro, 2027, 1)
    assert [(p.mes_venda, p.quantidade, p.resultado) for p in partes] == [
        (M_NOV, D("333.33333333"), D("1000.00")),
        (M_DEZ, D("666.66666667"), D("2000.00")),
    ]
    # vendas de 15.000,00 em novembro (no limite) e 30.000,00 em dezembro (acima)
    assert [(p.vendas_do_mes, p.isento) for p in partes] == [(D(15000), True), (D(30000), False)]


def test_recompra_que_passa_do_zero_so_reparte_a_parte_coberta() -> None:
    """1.000 vendidas em novembro e 1.000 em dezembro; compra de 3.000 a 12,00 em janeiro: 2.000
    cobrem a posição vendida (1.000 de cada mês) e 1.000 ficam compradas, sem resultado."""
    livro = _livro()
    livro.nota(NOV, livro.op("V", "YYYY3", 1000, "15"))
    livro.nota(DEZ, livro.op("V", "YYYY3", 1000, "15"))
    livro.nota(JAN, livro.op("C", "YYYY3", 3000, "12"))
    m = _recompra(livro, date(2027, 1, 31))
    assert [(p.mes, p.quantidade, p.resultado) for p in m.limites] == [
        (M_NOV, D(1000), D("3000.00")),
        (M_DEZ, D(1000), D("3000.00")),
    ]


def test_venda_num_mes_so_e_recompra_no_seguinte() -> None:
    """Novembro: 1.000 YYYY3 a 15,00 a descoberto e 500 XXXX3 a 12,00 (21.000,00, acima do
    limite). Dezembro: compra de 1.500 a 12,00: 1.000 cobrem a venda (ganho 3.000,00, tributável
    pelo limite de novembro) e 500 ficam compradas. Uma parte só, com a quantidade coberta."""
    livro = _livro()
    livro.nota(NOV, livro.op("V", "YYYY3", 1000, "15"), livro.op("V", "XXXX3", 500, "12"))
    livro.nota(DEZ, livro.op("C", "YYYY3", 1500, "12"))
    m = _recompra(livro, date(2026, 12, 31))
    assert m.limites == () and len(partes_da_recompra(m)) == 1
    assert _partes(livro, 2026, 12) == [
        ParteDaRecompra(DEZ, "YYYY3", M_NOV, D(1000), D(3000), D(21000), isento=False),
    ]


def test_venda_e_recompra_no_mesmo_mes_fica_de_fora() -> None:
    """Venda a descoberto e recompra em novembro: o limite é o do próprio mês, como no resto da
    memória; nada a mostrar à parte."""
    livro = _livro()
    livro.nota(NOV, livro.op("V", "YYYY3", 1000, "15"))
    livro.nota(date(2026, 11, 20), livro.op("C", "YYYY3", 1000, "12"))
    assert _partes(livro, 2026, 11) == []


def test_compra_comum_e_opcao_lancada_ficam_de_fora() -> None:
    """Compra que não cobre venda a descoberto não tem partes; a recompra de opção lançada em
    outro mês também não (opção nunca é isenta: fora da isenção)."""
    livro = _livro()
    venc = date(2027, 1, 15)
    livro.nota(NOV, livro.op("V", "XXXXK150", 1000, "1", mercado="CALL", vencimento=venc))
    livro.nota(DEZ, livro.op("C", "XXXXK150", 1000, "0.5", mercado="CALL", vencimento=venc),
               livro.op("C", "XXXX3", 100, "10"))  # fmt: skip
    ap = livro.apurar(date(2026, 12, 31))
    opcao = next(x for x in ap.movimentos if x.ticker == "XXXXK150" and x.data == DEZ)
    assert opcao.mes_limite == NOV and opcao.resultado == D(500)  # tem mês da venda, mas não isenta
    compra = next(x for x in ap.movimentos if x.ticker == "XXXX3" and x.data == DEZ)
    assert partes_da_recompra(compra) == ()
    assert partes_das_recompras(ap, 1, 2026, 12, REFS.parametros) == []


def test_grupamento_entre_a_venda_e_a_recompra_mantem_a_proporcao() -> None:
    """1.000 vendidas a 15,00 em novembro e 3.000 em dezembro (4.000 vendidas, 60.000,00 de
    receita); grupamento 2:1 em dezembro: 2.000 vendidas, a 30,00. Recompra de 1.000 a 24,00
    em janeiro: ganho 6.000,00, um quarto de novembro (250 e 1.500,00) e três quartos de
    dezembro (750 e 4.500,00)."""
    livro = _livro()
    livro.nota(NOV, livro.op("V", "YYYY3", 1000, "15"))
    livro.nota(DEZ, livro.op("V", "YYYY3", 3000, "15"))
    livro.evento(date(2026, 12, 20), "YYYY3", TipoEvento.GRUPAMENTO, "C", "2000")
    livro.nota(JAN, livro.op("C", "YYYY3", 1000, "24"))
    assert [(p.mes_venda, p.quantidade, p.resultado) for p in _partes(livro, 2027, 1)] == [
        (M_NOV, D(250), D("1500.00")),
        (M_DEZ, D(750), D("4500.00")),
    ]


def test_units_so_com_o_parametro_units_na_isencao() -> None:
    """Unit vendida a descoberto em novembro e recomprada em dezembro: fora da isenção por
    padrão (sem partes a mostrar); com units_na_isencao ligado, uma parte de novembro."""
    livro = _livro()
    livro.nota(NOV, livro.op("V", "TAEE11", 100, "50"))
    livro.nota(DEZ, livro.op("C", "TAEE11", 100, "40"))
    assert _partes(livro, 2026, 12) == []
    com = parametros(units_na_isencao="true")
    ap = livro.apurar(date(2026, 12, 31), com)
    assert partes_das_recompras(ap, 1, 2026, 12, com) == [
        ParteDaRecompra(DEZ, "TAEE11", M_NOV, D(100), D(1000), D(5000), isento=True),
    ]
