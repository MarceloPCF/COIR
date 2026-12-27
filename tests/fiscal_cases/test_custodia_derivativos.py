"""Custódia inicial de opção, posição vendida e futuro, e termo com a data informada: casos com os
números conferidos à mão no parecer do especialista de 27/12/2026.

Fontes: opção, IN RFB 1.585/2015 arts. 56 §3º e 60 (o prêmio só vira resultado no encerramento, no
exercício ou no vencimento); venda a descoberto, art. 76 e Lei 15.265/2025 art. 29 (resultado na
recompra); futuros, Lei 11.051/2004 art. 32 e IN 1.585 art. 61 (soma dos ajustes, no encerramento);
termo, arts. 59 §2º IV e 62 (a data é a da liquidação); custo médio único por CPF, art. 58.
"""

from datetime import date
from decimal import Decimal

import pytest

from coir.domain.fiscal import (
    Apuracao,
    Categoria,
    Grupo,
    PosicaoFuturo,
    TipoAjuste,
    TipoAtivo,
    TipoEvento,
    Visao,
)
from coir.domain.fiscal import isencao_do_movimento as isencao
from coir.engine.futuros import movimentos_futuros
from coir.erros import MotorError
from tests.fiscal_cases.apoio import Livro, ajuste, categoria, mes

D = Decimal
FIM = date(2025, 12, 31)
VENC = date(2026, 1, 16)
CUSTODIA = TipoEvento.CUSTODIA_INICIAL
OPCAO, AJUPOS = TipoAtivo.OPCAO, TipoAjuste.AJUPOS


def _comum(ap: Apuracao, m: int, ano: int = 2026) -> tuple[Decimal, Decimal, Decimal]:
    """(resultado tributável, isento, imposto) do mês na categoria comum."""
    c = categoria(ap, ano, m, Categoria.COMUM)
    return c.resultado, c.isento, c.imposto


def _limite(ap: Apuracao, m: int) -> Decimal:
    return categoria(ap, 2026, m, Categoria.COMUM).vendas_limite


# --------------------------------------------------------------------------------------- opções
def _opcao(cv: str, valor: str) -> Livro:
    livro = Livro()
    livro.evento(FIM, "PETRA300", CUSTODIA, cv, "1000", valor, tipo_ativo=OPCAO, vencimento=VENC,
                 objeto=TipoAtivo.ACAO)  # fmt: skip
    return livro


def test_opcao_comprada_vendida_depois() -> None:
    """1.000 opções com custo de 520,00; venda a 0,90 com custos de 10,00:
    900 - 10 - 520 = 370,00; 15% = 55,50. Sem isenção (art. 59 §2º)."""
    livro = _opcao("C", "520")
    venda = livro.op("V", "PETRA300", 1000, "0.90", mercado="CALL", vencimento=VENC,
                     objeto=TipoAtivo.ACAO)  # fmt: skip
    livro.nota(date(2026, 1, 12), venda, custos="10")
    ap = livro.apurar(date(2026, 1, 31))
    assert _comum(ap, 1) == (D("370.00"), 0, D("55.50"))
    assert ap.avisos == ()


def test_opcao_comprada_vira_po() -> None:
    """Sem nenhuma nota depois: o prêmio de 520,00 é perda no vencimento (art. 60 §3º), a
    compensar."""
    livro = _opcao("C", "520")
    ap = livro.apurar(date(2026, 1, 31))
    assert _comum(ap, 1)[0] == D("-520.00")
    [po] = [m for m in ap.movimentos if m.resultado]
    assert po.data == VENC and livro.carteira(VENC) == []


def test_opcao_comprada_exercida_leva_o_premio_para_a_acao() -> None:
    """Exercício a 30,00 com custos de 15,00: 30.000 + 15 + 520 = 30.535,00 (art. 60 §1º)."""
    livro = _opcao("C", "520")
    livro.nota(VENC, livro.op("C", "PETR4", 1000, "30", mercado="EXERC CALL", opcao="PETRA300"),
               custos="15")  # fmt: skip
    [pos] = livro.carteira(date(2026, 1, 31))
    assert (pos.ticker, pos.quantidade, pos.custo) == ("PETR4", 1000, D("30535.00"))


def test_opcao_lancada_recomprada_ou_vencida() -> None:
    """Prêmio recebido de 795,00. Recompra a 0,30 com custos de 5,00: 795 - 305 = 490,00 (73,50).
    Sem recompra, os 795,00 são ganho no vencimento (119,25). Nada em dezembro."""
    livro = _opcao("V", "795")
    livro.nota(date(2026, 1, 12), livro.op("C", "PETRA300", 1000, "0.30", mercado="CALL",
                                           vencimento=VENC), custos="5")  # fmt: skip
    ap = livro.apurar(date(2026, 1, 31))
    assert _comum(ap, 1) == (D("490.00"), 0, D("73.50"))
    assert [m.resultado for m in ap.movimentos if m.data == FIM] == [0]
    ap = _opcao("V", "795").apurar(date(2026, 1, 31))
    assert _comum(ap, 1) == (D("795.00"), 0, D("119.25"))


def test_opcao_lancada_exercida_soma_o_premio_a_venda() -> None:
    """Custódia também de 1.000 ações por 25.000,00. Exercida a 30,00 com custos de 20,00:
    30.000 - 20 + 795 - 25.000 = 5.775,00; 866,25. Os 30.000,00 entram na soma do limite."""
    livro = _opcao("V", "795")
    livro.evento(FIM, "PETR4", CUSTODIA, "C", "1000", "25000")
    livro.nota(VENC, livro.op("V", "PETR4", 1000, "30", mercado="EXERC CALL", opcao="PETRA300"),
               custos="20")  # fmt: skip
    ap = livro.apurar(date(2026, 1, 31))
    assert _comum(ap, 1) == (D("5775.00"), 0, D("866.25"))
    assert _limite(ap, 1) == D("30000")
    assert livro.carteira(date(2026, 1, 31)) == []


def test_opcao_sem_vencimento_ou_ja_vencida_fica_isolada() -> None:
    for vencimento in (None, FIM):
        livro = Livro()
        livro.evento(FIM, "PETRA300", CUSTODIA, "C", "100", "50", tipo_ativo=OPCAO,
                     vencimento=vencimento)  # fmt: skip
        with pytest.raises(MotorError, match="vencimento"):
            livro.movimentos(date(2026, 1, 31))


# ------------------------------------------------------------------------------ posição vendida
def _vendida(no_limite: bool | None = None) -> Livro:
    livro = Livro()
    livro.evento(FIM, "PETR4", CUSTODIA, "V", "1000", "15000", no_limite=no_limite)
    return livro


@pytest.mark.parametrize(
    ("resposta", "esperado", "rotulo"),
    [
        (None, (D("3000.00"), 0, D("450.00")), ""),
        (False, (D("3000.00"), 0, D("450.00")), ""),
        (True, (0, D("3000.00"), 0), "total"),
    ],
)
def test_acao_vendida_a_descoberto(
    resposta: bool | None, esperado: tuple[Decimal, Decimal, Decimal], rotulo: str
) -> None:
    """Venda a descoberto de 1.000 por 15.000,00 líquidos; recompra a 12,00: 3.000,00. O limite de
    R$ 20 mil é o do mês da venda, que o COIR não tem: vale a resposta do usuário e, sem ela,
    tributa, com aviso."""
    livro = _vendida(resposta)
    livro.nota(date(2026, 1, 12), livro.op("C", "PETR4", 1000, "12"))
    ap = livro.apurar(date(2026, 1, 31))
    assert _comum(ap, 1) == esperado
    assert [("limite de isenção" in a) for a in ap.avisos] == ([True] if resposta is None else [])
    [recompra] = [m for m in ap.movimentos if m.resultado]
    comum = categoria(ap, 2026, 1, Categoria.COMUM)
    assert isencao(recompra, comum) == rotulo
    assert "o limite de isenção é o que você informou" in recompra.regra


@pytest.mark.parametrize("resposta", [None, True])
def test_perda_na_recompra_compensa_nas_duas_respostas(resposta: bool | None) -> None:
    """Recompra a 16,00: perda de 1.000,00, compensável (prejuizo_mes_isento_compensavel)."""
    livro = _vendida(resposta)
    livro.nota(date(2026, 1, 12), livro.op("C", "PETR4", 1000, "16"))
    comum = categoria(livro.apurar(date(2026, 1, 31)), 2026, 1, Categoria.COMUM)
    assert (comum.isento, comum.prejuizo_a_compensar) == (0, D("-1000.00"))


def test_vendida_da_custodia_misturada_com_venda_nova() -> None:
    """Custódia vendida de 1.000 por 15.000,00 (não sabe) e mais 1.000 vendidas a 17,00 em
    10/02/2026 (17.000,00, dentro do limite). Recompra de 2.000 a 12,00 em 10/03: 32.000 - 24.000 =
    8.000,00; metade tributada (600,00 de imposto) e metade isenta."""
    livro = _vendida()
    livro.nota(date(2026, 2, 10), livro.op("V", "PETR4", 1000, "17"))
    livro.nota(date(2026, 3, 10), livro.op("C", "PETR4", 2000, "12"))
    ap = livro.apurar(date(2026, 3, 31))
    assert _comum(ap, 3) == (D("4000.00"), D("4000.00"), D("600.00"))
    recompra = ap.movimentos[-1]
    assert [(p.mes, p.quantidade, p.declarado) for p in recompra.limites] == [
        (date(2025, 12, 1), 1000, False), (date(2026, 2, 1), 1000, None),
    ]  # fmt: skip
    assert isencao(recompra, categoria(ap, 2026, 3, Categoria.COMUM)) == "parcial"


def test_recompra_em_partes_e_nova_descoberta_depois() -> None:
    """A resposta vale só para a posição da custódia: recomprada em duas vezes, sai isenta nas duas
    (1.500 + 1.500). A venda a descoberto feita depois segue a soma do próprio mês: 30.000,00 em
    fevereiro passam do limite, e os 5.000,00 são tributados."""
    livro = _vendida(True)
    for dia in (12, 13):
        livro.nota(date(2026, 1, dia), livro.op("C", "PETR4", 500, "12"))
    livro.nota(date(2026, 2, 10), livro.op("V", "PETR4", 1000, "30"))
    livro.nota(date(2026, 3, 10), livro.op("C", "PETR4", 1000, "25"))
    ap = livro.apurar(date(2026, 3, 31))
    assert _comum(ap, 1) == (0, D("3000.00"), 0)
    assert _comum(ap, 3) == (D("5000.00"), 0, D("750.00"))


def test_duas_contas_vendidas_com_respostas_diferentes_seguem_a_conservadora() -> None:
    livro = _vendida(True)
    livro.evento(FIM, "PETR4", CUSTODIA, "V", "1000", "15000", conta=2, no_limite=False)
    livro.nota(date(2026, 1, 12), livro.op("C", "PETR4", 2000, "12"))
    assert _comum(livro.apurar(date(2026, 1, 31)), 1)[:2] == (D("6000.00"), 0)


def test_fii_vendido_a_descoberto() -> None:
    """100 cotas vendidas por 10.000,00; recompra por 9.500,00: 500,00 a 20% = 100,00, fora da soma
    do limite de ações."""
    livro = Livro()
    livro.evento(FIM, "HGLG11", CUSTODIA, "V", "100", "10000", tipo_ativo=TipoAtivo.FII,
                 no_limite=True)  # fmt: skip
    livro.nota(date(2026, 1, 12), livro.op("C", "HGLG11", 100, "95", tipo=TipoAtivo.FII))
    ap = livro.apurar(date(2026, 1, 31))
    fii = categoria(ap, 2026, 1, Categoria.FII)
    assert (fii.resultado, fii.imposto, fii.isento) == (D("500.00"), D("100.00"), 0)
    assert _limite(ap, 1) == 0


@pytest.mark.parametrize("tipo", [TipoAtivo.DIREITO, TipoAtivo.FIDC, TipoAtivo.ETF_RF])
def test_vendida_sem_norma_fica_isolada(tipo: TipoAtivo) -> None:
    livro = Livro()
    livro.evento(FIM, "XPTO11", CUSTODIA, "V", "100", "1000", tipo_ativo=tipo)
    [isolado] = livro.apurar(date(2026, 1, 31)).isolados
    assert "não há norma" in isolado.motivo


def test_comprado_numa_conta_e_vendido_em_outra_pede_o_liquido() -> None:
    """+1.000 por 20.000,00 e -400 por 10.000,00: o custo médio é um só por CPF. O líquido certo é
    600 a 20,00 = 12.000,00, e a venda deles a 26,00 dá 3.600,00 (isentos: 15.600,00 no mês)."""
    livro = Livro()
    livro.evento(FIM, "PETR4", CUSTODIA, "C", "1000", "20000")
    livro.evento(FIM, "PETR4", CUSTODIA, "V", "400", "10000", conta=2)
    with pytest.raises(MotorError, match="lance só o líquido"):
        livro.movimentos(date(2026, 1, 31))
    livro = Livro()
    livro.evento(FIM, "PETR4", CUSTODIA, "C", "600", "12000")
    livro.nota(date(2026, 1, 12), livro.op("V", "PETR4", 600, "26"))
    assert _comum(livro.apurar(date(2026, 1, 31)), 1) == (0, D("3600.00"), 0)


def test_custodia_somada_a_posicao_das_notas_avisa() -> None:
    """Nota de 10/11/2025 com 100 ações e custódia de 300 em 31/12: soma (a gravação pela tela já
    recusa), com aviso de que pode estar em dobro."""
    livro = Livro()
    livro.nota(date(2025, 11, 10), livro.op("C", "PETR4", 100, "10"))
    livro.evento(FIM, "PETR4", CUSTODIA, "C", "300", "3000")
    ap = livro.apurar(date(2026, 1, 31))
    assert len([a for a in ap.avisos if "em dobro" in a]) == 1
    assert livro.carteira(FIM)[0].quantidade == 400


# -------------------------------------------------------------------------------------- futuros
WIN_VENC = date(2026, 4, 15)


def _futuro(livro: Livro, valor: str, cv: str = "C", quantidade: str = "2", conta: int = 1) -> None:
    livro.evento(FIM, "WINJ26", CUSTODIA, cv, quantidade, valor, tipo_ativo=TipoAtivo.FUTURO,
                 vencimento=WIN_VENC, grupo=Grupo.INDICE, conta=conta)  # fmt: skip


def test_futuro_aberto_traz_os_ajustes_acumulados() -> None:
    """+2 WINJ26 com -150,00 acumulados. 05/01: ajuste de +300,00 (saldo 150,00). 12/01: vende 1 com
    ajuste do dia de +40,00 e custos de 2,00: metade de 150,00 + 40 - 2 = 113,00 (16,95). 15/04:
    +20,00 sobre os 75,00 que sobraram = 95,00 no vencimento (14,25)."""
    livro = Livro()
    _futuro(livro, "-150")
    livro.nota(date(2026, 1, 5), ajustes=[ajuste("WINJ26", "300", tipo=AJUPOS)])
    venda = ajuste("WINJ26", "40", cv="V", quantidade="1", volume="100", vencimento=WIN_VENC)
    livro.nota(date(2026, 1, 12), custos="2", ajustes=[venda])
    livro.nota(WIN_VENC, ajustes=[ajuste("WINJ26", "20", tipo=AJUPOS)])
    ap = livro.apurar(date(2026, 4, 30))
    assert _comum(ap, 1) == (D("113.00"), 0, D("16.95"))
    assert _comum(ap, 4) == (D("95.00"), 0, D("14.25"))
    assert ap.isolados == () and ap.avisos == ()


def test_futuro_so_com_a_custodia_encerra_no_vencimento() -> None:
    livro = Livro()
    _futuro(livro, "500", "V")
    assert movimentos_futuros([], date(2026, 4, 14), eventos=livro.eventos) == []
    ap = livro.apurar(date(2026, 4, 30))
    assert _comum(ap, 4)[0] == D("500.00")
    assert livro.movimentos(date(2026, 4, 30)) == []  # não é posição do livro


def test_futuro_em_duas_contas_soma_e_em_sentidos_contrarios_falha() -> None:
    livro = Livro()
    _futuro(livro, "100")
    _futuro(livro, "50", conta=2)
    assert _comum(livro.apurar(date(2026, 4, 30)), 4)[0] == D("150.00")
    _futuro(livro, "50", "V", conta=3)
    with pytest.raises(MotorError, match="só a posição líquida"):
        movimentos_futuros([], FIM, eventos=livro.eventos)


def test_futuro_da_custodia_segue_a_mudanca_do_tamanho_do_contrato() -> None:
    """31/12/2024: 1 BIT com 500,00 acumulados. Em 16/06/2025 a bolsa troca por 10. 20/06: vende 4
    com ajuste de +30,00: 4/10 de 500 + 30 = 230,00 (34,50); sobram 6 com 300,00."""
    livro, venc = Livro(), date(2025, 6, 27)
    livro.evento(date(2024, 12, 31), "BITM25", CUSTODIA, "C", "1", "500",
                 tipo_ativo=TipoAtivo.FUTURO, vencimento=venc, grupo=Grupo.COMMODITY,
                 conversoes=((date(2025, 6, 16), D(10)),))  # fmt: skip
    livro.nota(date(2025, 6, 20), ajustes=[
        ajuste("BITM25", "30", cv="V", quantidade="4", volume="100", grupo=Grupo.COMMODITY,
               vencimento=venc)])  # fmt: skip
    ap = livro.apurar(date(2025, 6, 26))
    assert _comum(ap, 6, 2025) == (D("230.00"), 0, D("34.50"))
    abertas: list[PosicaoFuturo] = []
    movimentos_futuros(livro.notas, date(2025, 6, 26), None, abertas, livro.eventos)
    assert [(p.quantidade, p.acumulado) for p in abertas] == [(6, D("300.00"))]


# ---------------------------------------------------------------------------- termo, data informada
def test_termo_antecipado_informado() -> None:
    """1.000 a 30,00 e termo de 1.000 a 28,00 (custos 30,00) liquidado em 14/04: PM 29,015. Venda de
    1.000 a 35,00 (custos 20,00) em 20/04: 34.980 - 29.015 = 5.965,00; 894,75."""
    livro = Livro()
    livro.nota(date(2026, 1, 5), livro.op("C", "PETR4", 1000, "30"))
    livro.nota(date(2026, 3, 2), livro.op("C", "PETR4", 1000, "28", mercado="TERMO",
                                          liquidacao=date(2026, 4, 14), informada=True),
               custos="30")  # fmt: skip
    livro.nota(date(2026, 4, 20), livro.op("V", "PETR4", 1000, "35"), custos="20")
    ap = livro.apurar(date(2026, 4, 30))
    assert _comum(ap, 4) == (D("5965.00"), 0, D("894.75"))
    [liquidacao] = [m for m in ap.movimentos if m.origem.startswith("termo:")]
    assert "data da liquidação informada por você" in liquidacao.regra  # regra 12
    assert ap.avisos == ()


def test_venda_a_termo_antecipada_informada() -> None:
    """Venda a termo de 1.000 a 66,00 (custos 25,00) sobre custo de 60.000,00, liquidada em 30/03:
    5.975,00. Com 100 ITSA4 (ganho 200,00): 6.175,00, 926,25; o limite soma 66.000 + 1.200."""
    livro = Livro()
    livro.nota(date(2026, 1, 5), livro.op("C", "VALE3", 1000, "60"),
               livro.op("C", "ITSA4", 100, "10"))  # fmt: skip
    livro.nota(date(2026, 3, 2), livro.op("V", "VALE3", 1000, "66", mercado="TERMO",
                                          liquidacao=date(2026, 3, 30), informada=True),
               custos="25")  # fmt: skip
    livro.nota(date(2026, 3, 10), livro.op("V", "ITSA4", 100, "12"))
    ap = livro.apurar(date(2026, 5, 31))
    assert _comum(ap, 3) == (D("6175.00"), 0, D("926.25"))
    assert _limite(ap, 3) == D("67200")
    assert all(m.resultado == 0 for m in ap.movimentos if m.data.month == 5)


def test_venda_a_termo_na_virada_do_ano_com_custodia() -> None:
    """As ações da venda a termo ainda aberta em 31/12 entram na custódia (60.000,00): o resultado,
    5.975,00 (896,25), é de janeiro, na liquidação."""
    livro = Livro()
    livro.nota(date(2025, 12, 1), livro.op("V", "VALE3", 1000, "66", mercado="TERMO",
                                           liquidacao=date(2026, 1, 30)), custos="25")  # fmt: skip
    livro.evento(FIM, "VALE3", CUSTODIA, "C", "1000", "60000")
    assert [p.custo for p in livro.carteira(FIM)] == [D("60000")]
    ap = livro.apurar(date(2026, 1, 31))
    assert _comum(ap, 1) == (D("5975.00"), 0, D("896.25"))
    assert _limite(ap, 1) == D("66000") and ap.avisos == ()


@pytest.mark.parametrize("visao", list(Visao))
def test_custodia_vendida_nas_tres_visoes(visao: Visao) -> None:
    [pos] = _vendida().carteira(FIM, visao)
    assert (pos.quantidade, pos.custo) == (-1000, D("-15000"))


def test_termo_de_dois_negocios_antecipado_em_parte() -> None:
    """600 a 10,00 e 400 a 10,50, custos de 20,40. Liquidadas 500 em 10/03, na proporção: 300 e 200,
    com custo 3.000 + 2.100 + 10,20 = 5.110,20. Venda das 500 a 12,00: ganho de 889,80, isento
    (IN RFB 1.585/2015 arts. 56 §4º, 58 e 59 I)."""
    livro = Livro()
    cedo, fim = date(2026, 3, 10), date(2026, 5, 4)
    livro.nota(date(2026, 3, 2), *(
        livro.op("C", "GGBR4", q, preco, mercado="TERMO", liquidacao=dia, informada=dia == cedo)
        for q, preco, dia in ((300, "10", cedo), (300, "10", fim),
                              (200, "10.50", cedo), (200, "10.50", fim))
    ), custos="20.40")  # fmt: skip
    assert [(p.quantidade, p.custo) for p in livro.carteira(cedo)] == [(500, D("5110.20"))]
    livro.nota(date(2026, 3, 20), livro.op("V", "GGBR4", 500, "12"))
    assert _comum(livro.apurar(date(2026, 3, 31)), 3) == (0, D("889.80"), 0)


def test_termo_de_pme_antecipado_em_parte_dentro_do_prazo() -> None:
    """PRIO3, compras isentas até 29/01/2021: termo de 1.000 a 70,00, com 400 liquidadas em 20/01 e
    o resto depois do prazo. Venda de 1.000 a 80,00: 4.000,00 isentos e 6.000,00 tributados, 900,00
    (Lei 13.043/2014 art. 16; IN RFB 1.585/2015 arts. 66 e 67)."""
    livro = Livro()
    livro.nota(date(2021, 1, 4),
               livro.op("C", "PRIO3", 400, "70", mercado="TERMO", liquidacao=date(2021, 1, 20),
                        informada=True, pme_ate=date(2023, 12, 31)),
               livro.op("C", "PRIO3", 600, "70", mercado="TERMO", liquidacao=date(2021, 2, 18)),
               )  # fmt: skip
    livro.nota(date(2021, 3, 10), livro.op("V", "PRIO3", 1000, "80"))
    ap = livro.apurar(date(2021, 3, 31))
    assert _comum(ap, 3, 2021) == (D("6000.00"), 0, D("900.00"))
    assert mes(ap, 2021, 3).isento_pme == D("4000.00")


# ------------------------------------------------------------------ depois da custódia vendida
def test_recompra_em_partes_da_custodia_somada_a_venda_nova() -> None:
    """Vendida de 1.000 a 15,00 (sem resposta) e venda de 500 a 16,00 em janeiro (8.000,00, no
    limite). Receita média 23.000 / 1.500 = 15,3333. Recompra de 300 a 12,00 em fevereiro: ganho de
    1.000,00, 2/3 da custódia (666,67 tributados) e 1/3 de janeiro (333,33 isentos). O resto,
    1.200 a 12,00 em março: 4.000,00, com 2.666,67 tributados e 1.333,33 isentos."""
    livro = _vendida()
    livro.nota(date(2026, 1, 12), livro.op("V", "PETR4", 500, "16"))
    livro.nota(date(2026, 2, 10), livro.op("C", "PETR4", 300, "12"))
    livro.nota(date(2026, 3, 10), livro.op("C", "PETR4", 1200, "12"))
    ap = livro.apurar(date(2026, 3, 31))
    centavo = D("0.01")
    assert [(r.quantize(centavo), i.quantize(centavo)) for r, i, _ in (_comum(ap, 2), _comum(ap, 3))
            ] == [(D("666.67"), D("333.33")), (D("2666.67"), D("1333.33"))]  # fmt: skip


def test_troca_de_codigo_por_incorporacao_com_vendida_da_custodia_para_o_motor() -> None:
    """Sem norma para a incorporação na posição vendida: o motor para, em vez de dar resultado."""
    livro = _vendida()
    livro.evento(date(2026, 2, 2), "PETR4", TipoEvento.INCORPORACAO, None, "1000", "0",
                 para="VALE3", quantidade_destino="500")  # fmt: skip
    with pytest.raises(MotorError):
        livro.movimentos(date(2026, 2, 28))
