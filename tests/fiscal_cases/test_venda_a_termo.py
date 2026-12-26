"""Venda a termo de ações, reconhecida na liquidação (item B7 do parecer do especialista de
13/11/2026).

- A alienação se dá na liquidação do contrato, no vencimento ou antecipada (IN RFB 1.585/2015 art.
  59 §2º IV), e não no pregão da venda.
- Ganho do vendedor descoberto: preço a termo - preço da compra à vista para a liquidação (art.
  62 II); do coberto: preço a termo - custo médio (art. 62 III; art. 58). O COIR usa o custo
  médio da posição no dia da liquidação: as compras feitas entre o contrato e a
  liquidação entram nele, e as duas leituras coincidem.
- Valor da alienação = preço a termo x quantidade - custos da nota da venda. Categoria comum, 15%,
  linha "Mercado a termo"; nunca isento (art. 59 §2º IV); o valor bruto entra na soma do limite
  de R$ 20 mil do mês da liquidação (leitura literal do art. 59 I, a mesma do exercício e do day
  trade).
- Compra à vista e venda a termo no mesmo pregão e corretora: possível operação conjugada (renda
  fixa, art. 47 I b): apurada como venda a termo, com aviso.

Casos T7-1 a T7-5 do parecer, conferidos à mão; sem IRRF, para simplificar. DARF 6015."""

from datetime import date
from decimal import Decimal

import pytest

from coir.domain.fiscal import Categoria, Grupo, Visao
from coir.erros import MotorError
from tests.fiscal_cases.apoio import D, Livro, categoria

TERMO = "TERMO"


def _coberta(liquidacao: date) -> Livro:
    """1.000 VALE3 a 60,00 (60.000,00). 02/03/2026: venda a termo de 1.000 a 66,00, prazo 30
    dias, custos 25,00."""
    livro = Livro()
    livro.nota(date(2026, 1, 5), livro.op("C", "VALE3", 1000, "60"))
    livro.nota(date(2026, 3, 2), livro.op("V", "VALE3", 1000, "66", mercado=TERMO,
                                          liquidacao=liquidacao), custos="25")  # fmt: skip
    return livro


def test_t7_1_venda_a_termo_coberta_e_apurada_no_mes_da_liquidacao() -> None:
    """Liquidação em 01/04/2026. Abril: 66.000,00 - 25,00 - 60.000,00 = 5.975,00, linha do termo,
    não isento; soma do limite de abril: 66.000,00. Imposto 896,25 (vence 29/05/2026). Março
    fica sem resultado, e até a liquidação as ações continuam na carteira."""
    livro = _coberta(date(2026, 4, 1))
    [p] = livro.carteira(date(2026, 3, 31))
    assert (p.ticker, p.quantidade, p.custo) == ("VALE3", D(1000), D(60000))
    ap = livro.apurar(date(2026, 4, 30))
    marco, abril = (categoria(ap, 2026, m, Categoria.COMUM) for m in (3, 4))
    assert (marco.resultado, marco.vendas_limite) == (D(0), D(0))
    assert (abril.resultado, abril.isento, abril.imposto) == (D(5975), D(0), D("896.25"))
    assert abril.por_grupo[Grupo.TERMO] == D(5975) and abril.vendas_limite == D(66000)
    assert livro.carteira(date(2026, 4, 1)) == []


def test_t7_1_variante_com_venda_de_acoes_no_mes_da_liquidacao() -> None:
    """Mais uma venda de 100 ITSA4 a 12,00 (1.200,00, ganho 200,00) em abril: a soma passa de
    20.000,00 e os 200,00 são tributados. Imposto: 15% de 6.175,00 = 926,25."""
    livro = _coberta(date(2026, 4, 1))
    livro.nota(date(2026, 1, 6), livro.op("C", "ITSA4", 100, "10"))
    livro.nota(date(2026, 4, 10), livro.op("V", "ITSA4", 100, "12"))
    abril = categoria(livro.apurar(date(2026, 4, 30)), 2026, 4, Categoria.COMUM)
    assert (abril.resultado, abril.isento, abril.imposto) == (D(6175), D(0), D("926.25"))


def test_t7_2_liquidacao_antecipada_leva_o_ganho_para_a_data_dela() -> None:
    """Liquidada antes do vencimento, em 16/03/2026: ganho de 5.975,00 em março, imposto 896,25
    (vence 30/04/2026)."""
    marco = categoria(_coberta(date(2026, 3, 16)).apurar(date(2026, 3, 31)), 2026, 3,
                      Categoria.COMUM)  # fmt: skip
    assert (marco.resultado, marco.imposto) == (D(5975), D("896.25"))


def test_t7_3_venda_a_termo_descoberta_com_compra_antes_da_liquidacao() -> None:
    """02/03/2026: venda a termo de 500 a 66,00, prazo 60 dias, custos 15,00; 01/05 é feriado,
    a liquidação fica em 04/05. 29/04: compra à vista de 500 a 61,00 + 10,00 = 30.510,00.
    Maio: 32.985,00 - 30.510,00 = 2.475,00; imposto 371,25 (vence 30/06/2026)."""
    livro = Livro()
    livro.nota(date(2026, 3, 2), livro.op("V", "VALE3", 500, "66", mercado=TERMO,
                                          liquidacao=date(2026, 5, 4)), custos="15")  # fmt: skip
    livro.nota(date(2026, 4, 29), livro.op("C", "VALE3", 500, "61"), custos="10")
    ap = livro.apurar(date(2026, 5, 31))
    abril, maio = (categoria(ap, 2026, m, Categoria.COMUM) for m in (4, 5))
    assert abril.resultado == D(0)
    assert (maio.resultado, maio.imposto) == (D(2475), D("371.25"))


def test_t7_4_compra_no_meio_do_contrato_entra_no_custo_medio() -> None:
    """Como o T7-1, mais uma compra em 20/03 de 500 a 64,00: posição 1.500 por 92.000,00. Na
    liquidação o custo das 1.000 é 61.333,33; ganho 65.975,00 - 61.333,33 = 4.641,67 (com o PM
    em 8 casas, 4.641,666...); imposto 696,25. Sobram 500 por 30.666,67."""
    livro = _coberta(date(2026, 4, 1))
    livro.nota(date(2026, 3, 20), livro.op("C", "VALE3", 500, "64"))
    ap = livro.apurar(date(2026, 4, 30))
    abril = categoria(ap, 2026, 4, Categoria.COMUM)
    assert abril.resultado.quantize(D("0.01")) == D("4641.67")
    assert abril.imposto == D("696.25")
    [p] = livro.carteira(date(2026, 4, 30))
    assert (p.quantidade, p.custo.quantize(D("0.01"))) == (D(500), D("30666.67"))


def test_t7_5_possivel_operacao_conjugada_e_apurada_com_aviso() -> None:
    """02/03/2026: compra à vista de 1.000 ITUB4 a 30,00 e venda a termo de 1.000 a 30,60, prazo
    30 dias, na mesma corretora. Apurada pelo art. 62 III: ganho de 600,00 em abril, imposto
    90,00, com aviso de possível operação conjugada (art. 47 I b)."""
    livro = Livro()
    livro.nota(date(2026, 3, 2), livro.op("C", "ITUB4", 1000, "30"),
               livro.op("V", "ITUB4", 1000, "30.60", mercado=TERMO,
                        liquidacao=date(2026, 4, 1)))  # fmt: skip
    ap = livro.apurar(date(2026, 4, 30))
    abril = categoria(ap, 2026, 4, Categoria.COMUM)
    assert (abril.resultado, abril.imposto) == (D(600), D("90.00"))
    [aviso] = [a for a in ap.avisos if "operação conjugada" in a]
    assert "ITUB4" in aviso and "art. 47 I b" in aviso


def test_t7_5_conjugada_em_varios_negocios_avisa_uma_vez() -> None:
    """A mesma operação com a compra e a venda a termo em dois negócios cada: um aviso só; o ganho
    é a soma, 600 x 0,60 + 400 x 0,60 = 600,00."""
    livro = Livro()
    livro.nota(date(2026, 3, 2), *(livro.op("C", "ITUB4", q, "30") for q in (600, 400)),
               *(livro.op("V", "ITUB4", q, "30.60", mercado=TERMO, liquidacao=date(2026, 4, 1))
                 for q in (600, 400)))  # fmt: skip
    ap = livro.apurar(date(2026, 4, 30))
    assert categoria(ap, 2026, 4, Categoria.COMUM).resultado == D(600)
    assert len([a for a in ap.avisos if "operação conjugada" in a]) == 1


def test_compra_e_venda_a_termo_liquidadas_no_mesmo_dia() -> None:
    """A compra a termo liquida antes da venda a termo do mesmo dia: as ações recebidas podem ser
    entregues. Compra a termo de 100 a 50,00 e venda a termo de 100 a 55,00, ambas liquidando em
    01/04/2026: ganho 500,00, não isento."""
    livro = Livro()
    livro.nota(date(2026, 3, 2), livro.op("C", "VALE3", 100, "50", mercado=TERMO,
                                          liquidacao=date(2026, 4, 1)))  # fmt: skip
    livro.nota(date(2026, 3, 3), livro.op("V", "VALE3", 100, "55", mercado=TERMO,
                                          liquidacao=date(2026, 4, 1)))  # fmt: skip
    abril = categoria(livro.apurar(date(2026, 4, 30)), 2026, 4, Categoria.COMUM)
    assert (abril.resultado, abril.isento, abril.imposto) == (D(500), D(0), D("75.00"))


def test_venda_a_termo_de_lote_isento_de_pme_para_o_motor() -> None:
    """Sem norma para a isenção de PME (Lei 13.043/2014 art. 16) na entrega do termo e sem caso
    real: o motor para, sem palpite (regra 5)."""
    livro = Livro()
    livro.nota(date(2019, 1, 7), livro.op("C", "PMEE3", 100, "10", pme_ate=date(2023, 12, 31)))
    livro.nota(date(2019, 3, 1), livro.op("V", "PMEE3", 100, "12", mercado=TERMO,
                                          liquidacao=date(2019, 4, 1)))  # fmt: skip
    with pytest.raises(MotorError, match="lote isento de PME"):
        livro.movimentos(date(2019, 4, 30))


def test_compra_e_venda_a_termo_e_venda_a_vista_no_dia_da_liquidacao() -> None:
    """1.000 VALE3 a 60,00. Compra a termo de 100 a 50,00 e venda a termo de 100 a 55,00, ambas
    liquidando em 01/04/2026, e venda à vista de 100 a 70,00 nesse dia. A compra a termo entra
    primeiro (1.100 por 65.000,00). A venda a termo sai pelo custo médio (art. 62 III): 5.500,00
    - 5.909,09 = -409,09. A venda à vista do dia consome o lote do termo pelo preço a termo (art.
    62 I): 7.000,00 - 5.000,00 = 2.000,00. Nada é isento (art. 59 §2º IV): resultado 1.590,91,
    imposto 238,63. Ficam 900 ações por 54.090,91."""
    livro = Livro()
    livro.nota(date(2026, 1, 5), livro.op("C", "VALE3", 1000, "60"))
    livro.nota(date(2026, 3, 2), livro.op("C", "VALE3", 100, "50", mercado=TERMO,
                                          liquidacao=date(2026, 4, 1)))  # fmt: skip
    livro.nota(date(2026, 3, 3), livro.op("V", "VALE3", 100, "55", mercado=TERMO,
                                          liquidacao=date(2026, 4, 1)))  # fmt: skip
    livro.nota(date(2026, 4, 1), livro.op("V", "VALE3", 100, "70"))
    abril = categoria(livro.apurar(date(2026, 4, 30)), 2026, 4, Categoria.COMUM)
    assert abril.resultado.quantize(D("0.01")) == D("1590.91")
    assert (abril.isento, abril.imposto) == (D(0), D("238.63"))
    [p] = livro.carteira(date(2026, 4, 1))
    assert (p.quantidade, p.custo.quantize(D("0.01"))) == (D(900), D("54090.91"))


def test_venda_a_termo_na_visao_por_conta() -> None:
    """A visão operacional (por conta) também liquida a venda a termo, na conta da nota."""
    livro = _coberta(date(2026, 4, 1))
    [termo] = [m for m in livro.movimentos(date(2026, 4, 30), Visao.CONTA)
               if m.origem.startswith("termo:")]  # fmt: skip
    assert (termo.data, termo.conta, termo.resultado) == (date(2026, 4, 1), 1, D(5975))


# ------------------------------------------- outra saída no dia em que a compra a termo liquida
LIQUIDA = date(2020, 5, 4)
# O exercício de opção e a venda a termo do dia saem pelo custo médio (IN 1.585 arts. 58, 60 II e
# 62 III), que já inclui a compra a termo liquidada; a venda à vista do dia consome o lote do termo
# pelo preço do contrato (art. 62 I; critério do COIR de 21/10/2026). O mesmo custo não pode ser
# baixado duas vezes nem sumir: a baixa do termo se limita à quantidade e ao custo que restam na
# posição (parecer do especialista de 26/12/2026).


def _termo_e_exercicio(em_carteira: int, pm: str, termo: str, *vistas: int) -> Livro:
    """BBAS3: carteira, compra a termo de 100 que liquida em 04/05/2020 e, nesse dia, exercício de
    uma put (venda de 100 a 12, prêmio zero) e as vendas à vista (a 12)."""
    livro = Livro()
    if em_carteira:
        livro.nota(date(2020, 3, 2), livro.op("C", "BBAS3", em_carteira, pm))
    livro.nota(date(2020, 4, 1),
               livro.op("C", "BBAS3", 100, termo, mercado=TERMO, liquidacao=LIQUIDA),
               livro.op("C", "BBASQ12", 100, "0", mercado="PUT", vencimento=date(2020, 5, 18)),
               )  # fmt: skip
    livro.nota(LIQUIDA, livro.op("V", "BBAS3", 100, "12", mercado="EXERC PUT", opcao="BBASQ12"),
               *(livro.op("V", "BBAS3", q, "12") for q in vistas))  # fmt: skip
    return livro


def _saidas(livro: Livro) -> list[tuple[Decimal, Decimal, Decimal, Grupo | None]]:
    ate = date(2020, 5, 29)
    return [(m.quantidade, m.custo_baixa, m.resultado, m.grupo) for m in livro.movimentos(ate)
            if m.ticker == "BBAS3" and m.cv == "V"]  # fmt: skip


@pytest.mark.parametrize(("pm", "termo"), [("9", "10"), ("10", "9")])
def test_exercicio_antes_da_venda_a_vista_no_dia_da_liquidacao(pm: str, termo: str) -> None:
    """100 em carteira e 100 do termo, a 9 e a 10 (ou o inverso): 200 por 1.900 (PM 9,50). O
    exercício baixa 950 (ganho 1.200 - 950 = 250) e restam 100 por 950. A venda à vista baixa os
    950 que restam, e não 1.000 (50 de custo que ninguém pagou) nem 900 (50 pagos sumiriam): 250.
    Total 500 (2.400 - 1.900), imposto 75,00 (15%): nada é isento (art. 59 §2º IV)."""
    livro = _termo_e_exercicio(100, pm, termo, 100)
    assert _saidas(livro) == [(D(100), D(950), D(250), Grupo.A_VISTA),
                              (D(100), D(950), D(250), Grupo.TERMO)]  # fmt: skip
    assert [p for p in livro.carteira(LIQUIDA) if p.ticker == "BBAS3"] == []
    maio = categoria(livro.apurar(date(2020, 5, 31)), 2020, 5, Categoria.COMUM)
    assert (maio.resultado, maio.isento, maio.imposto) == (D(500), D(0), D("75.00"))


def test_venda_a_termo_antes_da_venda_a_vista_no_dia_da_liquidacao() -> None:
    """O mesmo com a venda a termo (art. 62 III) no lugar do exercício: 950 + 950 = 1.900."""
    livro = Livro()
    livro.nota(date(2020, 3, 2), livro.op("C", "BBAS3", 100, "9"))
    for cv, preco in (("C", "10"), ("V", "12")):
        livro.nota(date(2020, 4, 1), livro.op(cv, "BBAS3", 100, preco, mercado=TERMO,
                                              liquidacao=LIQUIDA))  # fmt: skip
    livro.nota(LIQUIDA, livro.op("V", "BBAS3", 100, "12"))
    assert _saidas(livro) == [(D(100), D(950), D(250), Grupo.TERMO)] * 2


def test_exercicio_que_consumiu_as_acoes_do_termo_deixa_a_venda_descoberta() -> None:
    """Sem carteira anterior, o exercício entrega as 100 do termo (custo 1.000, ganho 200). A venda
    à vista seguinte é a descoberto, com o resultado na recompra (art. 76); antes o motor parava."""
    livro = _termo_e_exercicio(0, "0", "10", 100)
    assert [x[:3] for x in _saidas(livro)] == [(D(100), D(1000), D(200)), (D(100), D(0), D(0))]
    [p] = livro.carteira(LIQUIDA)
    assert (p.quantidade, p.custo) == (D(-100), D(-1200))


def test_venda_parcial_depois_do_exercicio_soma_o_custo_pago() -> None:
    """Restam 100 por 950. V 60: custo 600 (60 x 10, o preço a termo) e sobram 40 por 350: 950 +
    600 + 350 = 1.900. Com a carteira a 1 e o termo a 100 (200 por 10.100, PM 50,50), restam 100
    por 5.050 depois do exercício; V 80 custaria 8.000, mas só há 5.050: sobram 20 por zero, e não
    20 por -2.950."""
    livro = _termo_e_exercicio(100, "9", "10", 60)
    assert _saidas(livro)[1][1] == D(600)
    [p] = livro.carteira(LIQUIDA)
    assert (p.quantidade, p.custo) == (D(40), D(350))
    livro = _termo_e_exercicio(100, "1", "100", 80)
    assert _saidas(livro)[1][1] == D(5050)
    [p] = livro.carteira(LIQUIDA)
    assert (p.quantidade, p.custo) == (D(20), D(0))
