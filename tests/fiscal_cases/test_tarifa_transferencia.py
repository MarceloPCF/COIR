"""Tarifa de Transferência de Ativos (TTA) da B3 só nas operações comuns (parecer do especialista
fiscal de 08/12/2026; números conferidos à mão).

Fontes:
- Ofício Circular B3 025/2025-VPC: a TTA, cobrada a partir de 01/08/2025 "em contraprestação ao
  serviço de transferência de ativos entre comprador e vendedor", não incide nas operações day
  trade; a página de tarifas da B3 dá 0,0026% sobre o valor de cada operação, de compra e de venda;
- IN RFB 1.585/2015 art. 56 §3º: dedução dos custos necessários à realização das operações (a TTA
  nasce de cada negócio, ao contrário da custódia, SC Cosit 227/2018 §§17-18);
- IN RFB 1.585/2015 art. 56 §4º: rateio proporcional ao valor financeiro de cada operação.

Parâmetro tta_fora_do_day_trade: true desde 01/08/2025; antes, a taxa de transferência impressa
(layout antigo da Clear) segue no rateio da nota inteira.
"""

from datetime import date
from decimal import Decimal

from coir.domain.fiscal import Categoria, OperacaoMotor
from tests.fiscal_cases.apoio import Livro, categoria, parametros

D = Decimal


def _d(o: OperacaoMotor) -> OperacaoMotor:
    return o.model_copy(update={"marcada_dt": True})


def _nota_mista(dia: date) -> Livro:
    """BBBB3: 1.000 a 9,00 (9.000,00) comprados antes, sem custos. Na nota do dia: compra 500 AAAA3
    a 10,00 (5.000,00, D), venda 200 AAAA3 a 10,50 (2.100,00, D) e venda 400 BBBB3 a 12,50
    (5.000,00, comum). Custos 12,31, dos quais 0,21 de TTA (0,0026% x 8.000,00 da parte comum)."""
    livro = Livro()
    livro.nota(date(2025, 2, 3), livro.op("C", "BBBB3", 1000, "9"))
    livro.nota(dia, _d(livro.op("C", "AAAA3", 500, "10")), _d(livro.op("V", "AAAA3", 200, "10.50")),
               livro.op("V", "BBBB3", 400, "12.50"), custos="12.31", tta="0.21")  # fmt: skip
    return livro


def test_tta_vai_so_as_partes_comuns_da_nota() -> None:
    """Custos sem a TTA: o rateio da nota inteira pelo valor de 12.100,00 (5,09, 2,13 e 5,09, ver
    o teste de 07/2025) menos a parte da TTA de cada operação (0,21 pelo mesmo valor: 0,0868,
    0,0364 e 0,0868 -> 0,08 + 0,03 + 0,08 e os 2 centavos à 1ª e à 3ª: 0,09, 0,03 e 0,09) = 5,00,
    2,10 e 5,00.
    Day trade de 200 AAAA3 sem TTA: compra 200 -> (5.000,00 + 5,00) x 200/500 = 2.002,00; venda
    2.100,00 - 2,10 = 2.097,90; resultado 95,90, imposto 20% = 19,18.
    TTA 0,21 pelas partes comuns (compra de 300 AAAA3, 3.000,00; venda BBBB3, 5.000,00): 0,07875 e
    0,13125 -> 0,07 + 0,13 e o centavo que falta ao maior resto: 0,08 e 0,13.
    Carteira AAAA3: 300 com 3.000,00 + 3,00 + 0,08 = 3.003,08.
    Venda BBBB3: 5.000,00 - 5,00 - 0,13 = 4.994,87 - 3.600,00 = 1.394,87, isento (vendas de ações
    5.000,00 + 2.100,00 do day trade = 7.100,00 <= R$ 20 mil)."""
    livro = _nota_mista(date(2026, 3, 10))
    ap = livro.apurar(date(2026, 3, 31))
    day_trade = categoria(ap, 2026, 3, Categoria.DAY_TRADE)
    assert (day_trade.resultado, day_trade.imposto) == (D("95.90"), D("19.18"))
    assert categoria(ap, 2026, 3, Categoria.COMUM).isento == D("1394.87")
    aaaa = next(p for p in livro.carteira(date(2026, 3, 31)) if p.ticker == "AAAA3")
    assert (aaaa.quantidade, aaaa.custo) == (D(300), D("3003.08"))
    assert not ap.avisos


def test_antes_da_tta_a_taxa_de_transferencia_segue_no_rateio_da_nota_inteira() -> None:
    """Mesma nota em 10/07/2025 (antes de 01/08/2025): 12,31 pelo valor de 12.100,00 -> 5,0868,
    2,1364 e 5,0868 -> 5,08 + 2,13 + 5,08 = 12,29 e os 2 centavos aos maiores restos (empate: a
    1ª e a 3ª): 5,09, 2,13 e 5,09.
    Carteira AAAA3: 3.000,00 + 5,09 x 300/500 = 3.003,054. Venda BBBB3: 5.000,00 - 5,09 - 3.600,00
    = 1.394,91, isento."""
    livro = _nota_mista(date(2025, 7, 10))
    ap = livro.apurar(date(2025, 7, 31))
    assert categoria(ap, 2025, 7, Categoria.COMUM).isento == D("1394.91")
    aaaa = next(p for p in livro.carteira(date(2025, 7, 31)) if p.ticker == "AAAA3")
    assert aaaa.custo == D("3003.054")


def test_parametro_desligado_volta_ao_rateio_da_nota_inteira() -> None:
    """Com tta_fora_do_day_trade = false, a nota de 10/03/2026 rateia os 12,31 como a de 07/2025:
    venda BBBB3 1.394,91."""
    livro = _nota_mista(date(2026, 3, 10))
    ap = livro.apurar(date(2026, 3, 31), parametros(tta_fora_do_day_trade="false"))
    assert categoria(ap, 2026, 3, Categoria.COMUM).isento == D("1394.91")


def test_tta_do_exercicio_vai_para_a_venda_por_exercicio() -> None:
    """Lançador de call: vendeu 1.000 AAAAX30 a 1,00 (prêmio 1.000,00, sem custos) e tem 1.000
    AAAA3 a 25,00. No vencimento (20/02/2026) a nota traz a venda por exercício de 1.000 AAAA3 a
    30,00 (30.000,00) e um day trade de 100 BBBB3 (compra a 20,00 = 2.000,00, venda a 21,00 =
    2.100,00). Custos 34,88, dos quais 0,78 de TTA (0,0026% x 30.000,00).
    Rateio da nota inteira pelo valor de 34.100,00: 30,6862, 2,0457 e 2,1480 -> 30,68 + 2,04 +
    2,14 e os 2 centavos aos maiores restos (3ª e 1ª): 30,69, 2,04 e 2,15. Parte da TTA: 0,6862,
    0,0457 e 0,0480 -> 0,68 + 0,04 + 0,04 e os 2 centavos à 3ª e à 1ª: 0,69, 0,04 e 0,05. Sem a
    TTA: 30,00, 2,00 e 2,10. A TTA toda (0,78) vai ao exercício, a única parte comum: custos
    30,78.
    Alienação: 30.000,00 - 30,78 + 1.000,00 de prêmio = 30.969,22; ganho 30.969,22 - 25.000,00 =
    5.969,22 (comum; exercício nunca é isento nem day trade).
    Day trade: 2.100,00 - 2,10 - 2.002,00 = 95,90."""
    livro = Livro()
    livro.nota(date(2026, 1, 5), livro.op("C", "AAAA3", 1000, "25"))
    livro.nota(date(2026, 1, 10), livro.op("V", "AAAAX30", 1000, "1", mercado="CALL",
                                           vencimento=date(2026, 2, 20)))  # fmt: skip
    livro.nota(date(2026, 2, 20),
               livro.op("V", "AAAA3", 1000, "30", mercado="EXERC CALL", opcao="AAAAX30"),
               _d(livro.op("C", "BBBB3", 100, "20")), _d(livro.op("V", "BBBB3", 100, "21")),
               custos="34.88", tta="0.78")  # fmt: skip
    venda = [m for m in livro.movimentos(date(2026, 2, 28)) if m.ticker == "AAAA3"][-1]
    assert (venda.custos, venda.valor, venda.resultado) == (
        D("30.78"), D("30969.22"), D("5969.22"))  # fmt: skip
    ap = livro.apurar(date(2026, 2, 28))
    assert categoria(ap, 2026, 2, Categoria.DAY_TRADE).resultado == D("95.90")


def test_nota_so_com_day_trade_e_tta_avisa_e_deixa_a_tarifa_fora() -> None:
    """A B3 não cobra a TTA no day trade: nota com a tarifa e sem parte comum é estranha. A tarifa
    (0,05) fica fora dos custos, com aviso. Rateio da nota inteira (2,05) pelo valor de 2.050,00:
    1,00 e 1,05; parte da TTA: 0,0244 e 0,0256 -> 0,02 + 0,02 e o centavo à venda: 0,02 e 0,03.
    Sem a TTA: 0,98 e 1,02.
    Day trade: 1.050,00 - 1,02 - 1.000,98 = 48,00."""
    livro = Livro()
    livro.nota(date(2026, 3, 10), _d(livro.op("C", "AAAA3", 100, "10")),
               _d(livro.op("V", "AAAA3", 100, "10.50")), custos="2.05", tta="0.05")  # fmt: skip
    ap = livro.apurar(date(2026, 3, 31))
    assert categoria(ap, 2026, 3, Categoria.DAY_TRADE).resultado == D("48.00")
    assert any("tarifa de transferência de ativos de R$ 0,05" in a for a in ap.avisos)
