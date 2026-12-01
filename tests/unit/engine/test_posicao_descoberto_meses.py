"""Quantidade vendida a descoberto por mês na posição: a proporção entre os meses é o que vale,
reescalada pela posição vendida real (evento ou transferência mudam a quantidade sem passar pela
venda ou pela recompra). Critério proporcional, decisão do usuário de 01/12/2026."""

from datetime import date
from decimal import Decimal

from coir.engine.posicao import Posicao

D = Decimal
NOV, DEZ = date(2026, 11, 10), date(2026, 12, 15)


def _vendida() -> Posicao:
    """1.000 vendidas em novembro e 3.000 em dezembro."""
    pos = Posicao()
    for dia, q in ((NOV, 1000), (DEZ, 3000)):
        antes = pos.quantidade
        pos.vender(D(q), D(q) * 10)
        pos.abrir_descoberto(dia, antes)
    return pos


def test_partes_e_restante_na_proporcao() -> None:
    pos = _vendida()
    partes = pos.cobrir_descoberto(D(2000))
    assert partes == {date(2026, 11, 1): D("0.25"), date(2026, 12, 1): D("0.75")}
    assert pos.descoberto_meses == {date(2026, 11, 1): D(500), date(2026, 12, 1): D(1500)}


def test_evento_que_muda_a_quantidade_mantem_a_proporcao() -> None:
    """Desdobramento 1 para 2 na posição vendida (-4.000 para -8.000): a recompra de 4.000 ainda
    se reparte 25% e 75%, e restam 1.000 e 3.000."""
    pos = _vendida()
    pos.ajustar(D(-4000), D(0))
    partes = pos.cobrir_descoberto(D(4000))
    assert partes == {date(2026, 11, 1): D("0.25"), date(2026, 12, 1): D("0.75")}
    assert pos.descoberto_meses == {date(2026, 11, 1): D(1000), date(2026, 12, 1): D(3000)}


def test_nova_venda_depois_de_evento_pesa_pela_posicao_real() -> None:
    """Depois do desdobramento (-8.000, 2.000 e 6.000 por mês), mais 8.000 em janeiro: metade da
    posição vendida é de janeiro."""
    pos = _vendida()
    pos.ajustar(D(-4000), D(0))
    antes = pos.quantidade
    pos.vender(D(8000), D(40000))
    pos.abrir_descoberto(date(2027, 1, 18), antes)
    partes = pos.cobrir_descoberto(D(16000))
    assert partes[date(2027, 1, 1)] == D("0.5") and partes[date(2026, 11, 1)] == D("0.125")
    assert pos.descoberto_meses == {}


def test_posicao_vendida_nova_nao_herda_meses() -> None:
    pos = _vendida()
    pos.quantidade, pos.custo = D(0), D(0)  # zerada por outro caminho (ex.: vencimento)
    antes = pos.quantidade
    pos.vender(D(100), D(1000))
    pos.abrir_descoberto(date(2027, 2, 17), antes)
    assert pos.descoberto_meses == {date(2027, 2, 1): D(100)}
