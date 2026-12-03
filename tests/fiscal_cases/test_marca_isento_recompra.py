"""Marca "isento" da recompra de venda a descoberto (coluna Obs. de Operações finalizadas e
memória de cálculo da Apuração): segue o limite do mês de cada venda, não o da recompra. Com
vendas em meses diferentes, o resultado se reparte pela quantidade vendida em cada mês (critério
proporcional, decisão do usuário de 01/12/2026) e a marca é "isento" só se todas as partes saíram
isentas, "isento em parte" se só algumas (parecer do especialista de 02/12/2026). Números como em
test_venda_descoberto_meses.py, conferidos à mão, sem custos.

Fontes: resultado na recompra (IN RFB 1.585/2015 art. 76; Lei 15.265/2025 art. 29); limite de R$
20.000,00 das alienações de ações no mês (Lei 11.033/2004 art. 3º I); mês da venda (leitura A1,
critério do COIR de 15/10/2026). Carteira base: 10.000 XXXX3 a 10,00, compradas em 05/10/2026.
"""

from datetime import date, datetime

from coir.domain.fiscal import Categoria, Movimento, Visao, isencao_do_movimento
from coir.domain.relatorio import DadosRelatorio
from coir.reports.fiscais import TODOS
from tests.apoio import cpf_de_teste
from tests.fiscal_cases.apoio import D, Livro, categoria

NOV, DEZ = date(2026, 11, 10), date(2026, 12, 15)
JAN = date(2027, 1, 18)


def _livro() -> Livro:
    livro = Livro()
    livro.nota(date(2026, 10, 5), livro.op("C", "XXXX3", 10000, "10"))
    return livro


def _recompra(livro: Livro, ate: date) -> tuple[Movimento, str]:
    """A recompra de YYYY3 e a situação de isenção dela no mês da recompra."""
    ap = livro.apurar(ate)
    [m] = [x for x in ap.movimentos if x.ticker == "YYYY3" and x.cv == "C"]
    comum = categoria(ap, m.data.year, m.data.month, Categoria.COMUM)
    return m, isencao_do_movimento(m, comum)


def _obs(livro: Livro, ano: int) -> dict[tuple[date, str], str]:
    """Coluna Obs. de Operações finalizadas do ano, por data e ativo."""
    fim = date(ano, 12, 31)
    d = DadosRelatorio(
        titular=1, nome="Titular de Teste", cpf=cpf_de_teste(), ano=ano,
        gerado_em=datetime(2027, 2, 1, 9, 0), codigo_darf="6015", apuracao=livro.apurar(fim),
        ate=fim, data_carteira=fim, visao=Visao.TITULAR, carteira=(), carteira_fiscal=(),
        contas={1: "1234"}, notas=(),
    )  # fmt: skip
    rel = TODOS["operacoes-finalizadas"](d)
    saida: dict[tuple[date, str], str] = {}
    for s in rel.secoes:
        if s.titulo.endswith("por ativo"):
            continue
        nomes = [c.nome for c in s.colunas]
        for x in s.linhas:
            dia, ticker, obs = x[0], x[1], x[nomes.index("Obs.")]
            assert isinstance(dia, date)
            saida[(dia, str(ticker))] = str(obs)
    return saida


def test_recompra_repartida_meio_isenta_meio_tributada() -> None:
    """Novembro: 1.000 YYYY3 a 15,00 a descoberto (15.000,00, dentro do limite). Dezembro: mais
    1.000 a 15,00 e 500 XXXX3 a 12,00 (21.000,00, acima do limite). Janeiro: recompra de 2.000 a
    12,00, ganho 6.000,00: 3.000,00 de novembro (isento) e 3.000,00 de dezembro (tributável). A
    marca é "isento em parte", junto com "recompra"."""
    livro = _livro()
    livro.nota(NOV, livro.op("V", "YYYY3", 1000, "15"))
    livro.nota(DEZ, livro.op("V", "YYYY3", 1000, "15"), livro.op("V", "XXXX3", 500, "12"))
    livro.nota(JAN, livro.op("C", "YYYY3", 2000, "12"))
    m, situacao = _recompra(livro, date(2027, 1, 31))
    assert [p.resultado for p in m.limites] == [D(3000), D(3000)] and situacao == "parcial"
    assert categoria(livro.apurar(date(2027, 1, 31)), 2027, 1, Categoria.COMUM).meses_isentos == (
        date(2026, 11, 1),)  # fmt: skip
    assert _obs(livro, 2027)[(JAN, "YYYY3")] == "isento em parte, recompra"


def test_recompra_repartida_toda_isenta() -> None:
    """Novembro e dezembro: 1.000 YYYY3 a 15,00 a descoberto em cada mês, os dois dentro do
    limite. Janeiro: recompra de 2.000 a 12,00, ganho 6.000,00 em duas partes isentas: "isento"."""
    livro = _livro()
    livro.nota(NOV, livro.op("V", "YYYY3", 1000, "15"))
    livro.nota(DEZ, livro.op("V", "YYYY3", 1000, "15"))
    livro.nota(JAN, livro.op("C", "YYYY3", 2000, "12"))
    assert _recompra(livro, date(2027, 1, 31))[1] == "total"
    assert _obs(livro, 2027)[(JAN, "YYYY3")] == "isento, recompra"


def test_venda_num_mes_so_isenta_com_recompra_em_mes_tributado() -> None:
    """Novembro: 1.000 YYYY3 a 15,00 a descoberto (dentro do limite). Dezembro: recompra a 12,00
    (ganho 3.000,00, isento pelo limite de novembro) e venda de 2.000 XXXX3 a 12,00 (24.000,00,
    acima do limite: ganho 4.000,00 tributável). A recompra fica "isento"; a venda comum de
    dezembro, sem marca. Antes, a marca vinha do mês da recompra."""
    livro = _livro()
    livro.nota(NOV, livro.op("V", "YYYY3", 1000, "15"))
    livro.nota(DEZ, livro.op("C", "YYYY3", 1000, "12"), livro.op("V", "XXXX3", 2000, "12"))
    dezembro = categoria(livro.apurar(date(2026, 12, 31)), 2026, 12, Categoria.COMUM)
    assert (dezembro.isento, dezembro.resultado) == (D(3000), D(4000))
    assert _recompra(livro, date(2026, 12, 31))[1] == "total"
    obs = _obs(livro, 2026)
    assert obs[(DEZ, "YYYY3")] == "isento, recompra" and obs[(DEZ, "XXXX3")] == ""


def test_venda_num_mes_so_tributada_com_recompra_em_mes_isento() -> None:
    """Novembro: 1.000 YYYY3 a 15,00 a descoberto e 500 XXXX3 a 12,00 (21.000,00, acima do
    limite). Dezembro: recompra a 12,00 (ganho 3.000,00, tributável pelo limite de novembro) e
    venda de 500 XXXX3 a 12,00 (6.000,00, dentro do limite: ganho 1.000,00 isento). Dezembro tem
    ganho isento, mas a recompra fica sem marca: antes saía "isento" por engano."""
    livro = _livro()
    livro.nota(NOV, livro.op("V", "YYYY3", 1000, "15"), livro.op("V", "XXXX3", 500, "12"))
    livro.nota(DEZ, livro.op("C", "YYYY3", 1000, "12"), livro.op("V", "XXXX3", 500, "12"))
    dezembro = categoria(livro.apurar(date(2026, 12, 31)), 2026, 12, Categoria.COMUM)
    assert (dezembro.isento, dezembro.resultado, dezembro.imposto) == (
        D(1000), D(3000), D("450.00"))  # fmt: skip
    assert _recompra(livro, date(2026, 12, 31))[1] == ""
    obs = _obs(livro, 2026)
    assert obs[(DEZ, "YYYY3")] == "recompra" and obs[(DEZ, "XXXX3")] == "isento"
