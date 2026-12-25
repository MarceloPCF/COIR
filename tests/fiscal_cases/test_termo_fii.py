"""Termo de cota de FII: 20%, e a perda só se compensa com FII (Lei 8.668/1993 art. 18 II; IN RFB
1.585/2015 art. 37 caput e §2º; parecer do especialista de 24/12/2026). O art. 62 diz como se mede o
ganho do termo, não a alíquota. Até a 3.2.1 o resultado saía em operações comuns, a 15%."""

from datetime import date

from coir.domain.fiscal import Categoria, TipoAtivo
from tests.fiscal_cases.apoio import D, Livro, categoria


def test_termo_de_fii_que_cobre_venda_a_descoberto() -> None:
    """V 100 a 110,00 em 05/03; termo de 100 a 100,00 liquida em 10/04: ganho de 1.000,00, imposto
    de 200,00 em FII. O prejuízo comum de 5.000,00 de fevereiro não compensa."""
    livro = Livro()
    livro.nota(date(2024, 2, 1), livro.op("C", "PETR4", 1000, "40"))
    livro.nota(date(2024, 2, 8), livro.op("V", "PETR4", 1000, "35"))
    livro.nota(date(2024, 3, 5), livro.op("V", "HGLG11", 100, "110", tipo=TipoAtivo.FII))
    livro.nota(date(2024, 3, 11), livro.op("C", "HGLG11", 100, "100", tipo=TipoAtivo.FII,
                                           mercado="TERMO",
                                           liquidacao=date(2024, 4, 10)))  # fmt: skip
    ap = livro.apurar(date(2024, 4, 30))
    fii, comum = (categoria(ap, 2024, 4, c) for c in (Categoria.FII, Categoria.COMUM))
    assert (fii.resultado, fii.imposto) == (D("1000.00"), D("200.00"))
    assert (comum.resultado, comum.prejuizo_a_compensar) == (0, D("-5000.00"))


def test_venda_a_termo_de_fii() -> None:
    """C 100 a 90,00; venda a termo de 100 a 100,00 liquidada em abril: 1.000,00 em FII."""
    livro = Livro()
    livro.nota(date(2024, 2, 1), livro.op("C", "HGLG11", 100, "90", tipo=TipoAtivo.FII))
    livro.nota(date(2024, 3, 11), livro.op("V", "HGLG11", 100, "100", tipo=TipoAtivo.FII,
                                           mercado="TERMO",
                                           liquidacao=date(2024, 4, 10)))  # fmt: skip
    fii = categoria(livro.apurar(date(2024, 4, 30)), 2024, 4, Categoria.FII)
    assert (fii.resultado, fii.imposto) == (D("1000.00"), D("200.00"))
