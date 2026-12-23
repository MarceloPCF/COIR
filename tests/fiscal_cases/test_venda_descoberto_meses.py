"""Vendas a descoberto em meses diferentes antes da recompra: o resultado da recompra se reparte
entre os meses das vendas na proporção da quantidade vendida a descoberto em cada mês, e cada
parte é isenta ou tributada pelo limite de R$ 20.000,00 do seu mês (critério proporcional,
parecer do especialista de 19/11/2026, escolhido pelo usuário em 01/12/2026). Antes, a recompra
inteira usava só o mês da primeira venda. Números conferidos à mão, sem custos.

Fontes: resultado na recompra, pela receita média da posição vendida (IN RFB 1.585/2015 art. 76;
Lei 15.265/2025 art. 29 §§1º, 2º e 4º); valor das alienações de ações no mês para o limite (Lei
11.033/2004 art. 3º I; IN RFB 1.585/2015 art. 59 I); limite do mês da venda (leitura A1, critério
do COIR de 15/10/2026, sem norma específica sobre o mês); 15% sobre o ganho tributável (Lei
11.033/2004 art. 2º II). Carteira base: 10.000 XXXX3 a 10,00, compradas em 05/10/2026.
"""

from datetime import date

from coir.domain.fiscal import Categoria
from tests.fiscal_cases.apoio import D, Livro, categoria

NOV, DEZ = date(2026, 11, 10), date(2026, 12, 15)
JAN, FEV = date(2027, 1, 18), date(2027, 2, 17)


def _livro() -> Livro:
    livro = Livro()
    livro.nota(date(2026, 10, 5), livro.op("C", "XXXX3", 10000, "10"))
    return livro


def _vendas(livro: Livro, preco_dez: str = "15") -> None:
    """Novembro: 1.000 YYYY3 a 15,00 a descoberto (15.000,00, dentro do limite). Dezembro: mais
    1.000 YYYY3 a descoberto e 500 XXXX3 a 12,00 (ganho 1.000,00): o mês passa do limite."""
    livro.nota(NOV, livro.op("V", "YYYY3", 1000, "15"))
    livro.nota(DEZ, livro.op("V", "YYYY3", 1000, preco_dez), livro.op("V", "XXXX3", 500, "12"))


def test_recompra_reparte_o_ganho_entre_os_meses_das_vendas() -> None:
    """Dezembro: 21.000,00 de vendas, XXXX3 tributável: 150,00. Janeiro: recompra de 2.000 a
    12,00, ganho 30.000,00 - 24.000,00 = 6.000,00: 3.000,00 do mês de novembro (isento) e
    3.000,00 do mês de dezembro (tributável): 450,00. Pelo critério antigo, os 6.000,00 sairiam
    isentos (450,00 de imposto a menos)."""
    livro = _livro()
    _vendas(livro)
    livro.nota(JAN, livro.op("C", "YYYY3", 2000, "12"))
    ap = livro.apurar(date(2027, 1, 31))
    dezembro = categoria(ap, 2026, 12, Categoria.COMUM)
    janeiro = categoria(ap, 2027, 1, Categoria.COMUM)
    assert (dezembro.vendas_limite, dezembro.imposto) == (D(21000), D("150.00"))
    assert (janeiro.isento, janeiro.resultado, janeiro.imposto) == (D(3000), D(3000), D("450.00"))


def test_precos_diferentes_reparte_pela_quantidade_com_a_receita_media() -> None:
    """Novembro a 15,00 e dezembro a 17,00 (dezembro com 23.000,00 de vendas): receita média
    16,00. Recompra de 2.000 a 12,00: ganho 32.000,00 - 24.000,00 = 8.000,00, metade de cada mês
    pela quantidade: 4.000,00 isentos e 4.000,00 tributáveis (600,00)."""
    livro = _livro()
    _vendas(livro, preco_dez="17")
    livro.nota(JAN, livro.op("C", "YYYY3", 2000, "12"))
    janeiro = categoria(livro.apurar(date(2027, 1, 31)), 2027, 1, Categoria.COMUM)
    assert (janeiro.isento, janeiro.resultado, janeiro.imposto) == (D(4000), D(4000), D("600.00"))


def test_recompra_parcial_mantem_a_proporcao_do_que_resta() -> None:
    """Janeiro: recompra de 1.000 a 12,00 (ganho 3.000,00): 1.500,00 isentos (novembro) e
    1.500,00 tributáveis (dezembro): 225,00. Restam 500 de cada mês. Fevereiro: recompra de 1.000
    a 13,00 (ganho 15.000,00 - 13.000,00 = 2.000,00): 1.000,00 isentos e 1.000,00 tributáveis:
    150,00."""
    livro = _livro()
    _vendas(livro)
    livro.nota(JAN, livro.op("C", "YYYY3", 1000, "12"))
    livro.nota(FEV, livro.op("C", "YYYY3", 1000, "13"))
    ap = livro.apurar(date(2027, 2, 28))
    janeiro, fevereiro = (categoria(ap, 2027, m, Categoria.COMUM) for m in (1, 2))
    assert (janeiro.isento, janeiro.resultado, janeiro.imposto) == (D(1500), D(1500), D("225.00"))
    assert (fevereiro.isento, fevereiro.resultado, fevereiro.imposto) == (
        D(1000), D(1000), D("150.00"))  # fmt: skip


def test_venda_que_cruza_o_zero_e_completa_em_outro_mes() -> None:
    """Novembro: venda de 10.500 XXXX3 a 11,00: 10.000 pelo PM (ganho 10.000,00, tributável com
    115.500,00 de vendas: 1.500,00) e 500 a descoberto. Dezembro: mais 500 a 11,00 (5.500,00,
    dentro do limite). Janeiro: recompra de 1.000 a 10,00, ganho 11.000,00 - 10.000,00 =
    1.000,00: 500,00 tributáveis (novembro) e 500,00 isentos (dezembro): 75,00."""
    livro = _livro()
    livro.nota(NOV, livro.op("V", "XXXX3", 10500, "11"))
    livro.nota(DEZ, livro.op("V", "XXXX3", 500, "11"))
    livro.nota(JAN, livro.op("C", "XXXX3", 1000, "10"))
    ap = livro.apurar(date(2027, 1, 31))
    novembro = categoria(ap, 2026, 11, Categoria.COMUM)
    janeiro = categoria(ap, 2027, 1, Categoria.COMUM)
    assert novembro.imposto == D("1500.00")
    assert (janeiro.isento, janeiro.resultado, janeiro.imposto) == (D(500), D(500), D("75.00"))


def test_nova_venda_a_descoberto_depois_de_zerar_comeca_do_zero() -> None:
    """Novembro: 1.000 YYYY3 a 15,00 a descoberto, recompra a 14,00 em 24/11 (ganho 1.000,00,
    isento). Dezembro: nova venda de 1.000 a 15,00 com o mês acima do limite (21.000,00) e recompra
    em janeiro a 12,00: os 3.000,00 são só de dezembro, tributáveis (450,00)."""
    livro = _livro()
    livro.nota(NOV, livro.op("V", "YYYY3", 1000, "15"))
    livro.nota(date(2026, 11, 24), livro.op("C", "YYYY3", 1000, "14"))
    livro.nota(DEZ, livro.op("V", "YYYY3", 1000, "15"), livro.op("V", "XXXX3", 500, "12"))
    livro.nota(JAN, livro.op("C", "YYYY3", 1000, "12"))
    ap = livro.apurar(date(2027, 1, 31))
    assert categoria(ap, 2026, 11, Categoria.COMUM).isento == D(1000)
    janeiro = categoria(ap, 2027, 1, Categoria.COMUM)
    assert (janeiro.isento, janeiro.imposto) == (0, D("450.00"))


def test_tres_meses_com_mes_sem_venda_e_centavos() -> None:
    """1.000 YYYY3 a 15,00 a descoberto em novembro (dentro do limite), nada em dezembro, mais
    1.000 em janeiro/2027 com 500 XXXX3 a 12,00 (21.000,00, acima do limite) e mais 1.000 em
    fevereiro (dentro do limite). Março: recompra de 3.000 a 14,66 com R$ 20,00 de custos (custo
    44.000,00): ganho 1.000,00 em três partes iguais, em centavos com o resto na última: 333,33
    (novembro, isento), 333,33 (janeiro, tributável) e 333,34 (fevereiro, isento). Isento 666,67;
    imposto 15% de 333,33 = 49,9995, truncado no centavo: 49,99. Dezembro não entra nas partes."""
    livro = _livro()
    livro.nota(NOV, livro.op("V", "YYYY3", 1000, "15"))
    livro.nota(JAN, livro.op("V", "YYYY3", 1000, "15"), livro.op("V", "XXXX3", 500, "12"))
    livro.nota(FEV, livro.op("V", "YYYY3", 1000, "15"))
    livro.nota(date(2027, 3, 15), livro.op("C", "YYYY3", 3000, "14.66"), custos="20")
    marco = categoria(livro.apurar(date(2027, 3, 31)), 2027, 3, Categoria.COMUM)
    assert (marco.isento, marco.resultado, marco.imposto) == (
        D("666.67"), D("333.33"), D("49.99"))  # fmt: skip


def test_nova_venda_depois_de_recompra_parcial_entra_na_proporcao() -> None:
    """Como na recompra parcial: em janeiro restam 500 de novembro e 500 de dezembro (receita
    15.000,00). Fevereiro: mais 1.000 a 16,00 a descoberto (16.000,00, dentro do limite): partes
    de 25%, 25% e 50%, receita 31.000,00. Março: recompra de 2.000 a 13,00 (26.000,00), ganho
    5.000,00: 1.250,00 (novembro, isento), 1.250,00 (dezembro, tributável) e 2.500,00 (fevereiro,
    isento). Isento 3.750,00; imposto 187,50."""
    livro = _livro()
    _vendas(livro)
    livro.nota(JAN, livro.op("C", "YYYY3", 1000, "12"))
    livro.nota(FEV, livro.op("V", "YYYY3", 1000, "16"))
    livro.nota(date(2027, 3, 15), livro.op("C", "YYYY3", 2000, "13"))
    marco = categoria(livro.apurar(date(2027, 3, 31)), 2027, 3, Categoria.COMUM)
    assert (marco.isento, marco.resultado, marco.imposto) == (
        D(3750), D(1250), D("187.50"))  # fmt: skip


def test_perda_na_recompra_tambem_se_reparte() -> None:
    """Como no primeiro caso, com a recompra de 2.000 a 16,00 (32.000,00): perda de 2.000,00,
    1.000,00 de cada mês. A perda do mês dentro do limite continua compensável (parâmetro
    prejuizo_mes_isento_compensavel, Lei 8.981/1995 art. 72 §4º): prejuízo de 2.000,00 em
    janeiro, sem imposto."""
    livro = _livro()
    _vendas(livro)
    livro.nota(JAN, livro.op("C", "YYYY3", 2000, "16"))
    janeiro = categoria(livro.apurar(date(2027, 1, 31)), 2027, 1, Categoria.COMUM)
    assert (janeiro.isento, janeiro.resultado, janeiro.imposto) == (0, D(-2000), 0)
