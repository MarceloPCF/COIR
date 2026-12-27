"""Venda a descoberto na tela Simulação: apurada como nas notas reais, na posição do titular, com
avisos próprios (parecer do especialista de 19/11/2026). Números conferidos à mão, sem custos e
sem IRRF nas ordens. Carteira base: 10.000 XXXX3 a PM 10,00; nenhuma YYYY3.

Fontes: resultado na recompra (IN RFB 1.585/2015 art. 76; Lei 15.265/2025 art. 29 §§1º, 2º e 4º);
valor da venda na soma do limite do mês da venda (Lei 11.033/2004 art. 3º I), que decide a isenção
do ganho da recompra (critério do COIR de 15/10/2026, leitura A1, sem norma específica sobre o
mês); day trade na mesma instituição, pela ordem dos negócios, 20% e IRRF de 1% (IN RFB 1.585/2015
art. 65 caput e §§1º I, 2º, 3º e 15; Lei 11.033/2004 art. 2º §1º); IRRF de 0,005% na venda, com
dispensa até R$ 1,00 por corretora e mês (Lei 11.033/2004 art. 2º §§1º IV, 4º e 5º); parte coberta
pelo custo médio (IN RFB 1.585/2015 art. 58); DARF de novembro em 30/12/2026 e de dezembro em
29/01/2027 (RIR/2018 art. 915).
"""

from datetime import date

import pytest

from coir.domain.fiscal import Categoria, TipoAtivo, TipoEvento
from coir.erros import SimulacaoError
from tests.fiscal_cases.test_simulacao import (
    FIM_DEZ,
    FIM_NOV,
    D,
    _comum,
    _livro,
    _mes,
    _ordem,
    _simular,
)

DIA_10 = date(2026, 11, 10)
DIA_12 = date(2026, 11, 12)
DIA_24 = date(2026, 11, 24)
DIA_15_12 = date(2026, 12, 15)
VENCE_NOV, VENCE_DEZ = date(2026, 12, 30), date(2027, 1, 29)


def test_a1_ativo_sem_posicao_recompra_isenta_pelo_limite_do_mes_da_venda() -> None:
    """10/11: venda a descoberto de 1.000 YYYY3 a 15,00 (15.000,00): posição -1.000, resultado 0
    em novembro. 15/12: recompra a 12,00: ganho 3.000,00 em dezembro, isento porque novembro ficou
    em 15.000,00 (abaixo do limite). IRRF estimado: 0,75, dispensado."""
    livro = _livro()
    r = _simular(livro, [_ordem(livro, 1, "YYYY3", 1000, "15", DIA_10),
                         _ordem(livro, 2, "YYYY3", 1000, "12", DIA_15_12, cv="C")],
                 FIM_DEZ)  # fmt: skip
    novembro, dezembro = _comum(r, 2026, 11), _comum(r, 2026, 12)
    assert (novembro.vendas_limite, novembro.resultado) == (D(15000), 0)
    assert (dezembro.isento, dezembro.imposto) == (D(3000), 0)
    venda, recompra = r.ordens
    assert (venda.resultado, venda.quantidade_apos, venda.pm_apos) == (0, D(-1000), D(15))
    assert (recompra.resultado, recompra.quantidade_apos) == (D(3000), 0)
    assert r.irrf_alienacao == 0
    assert r.posicoes[0].quantidade == 0
    assert r.avisos == (
        "Ordem 2 (YYYY3): o ganho da recompra em 12/2026 é isento ou tributado pelo limite de "
        "11/2026, mês da venda a descoberto (critério do COIR).",
    )


def test_a2_ativo_sem_posicao_acima_do_limite() -> None:
    """10/11: venda a descoberto de 2.000 YYYY3 a 15,00 (30.000,00). 15/12: recompra a 12,00:
    ganho 6.000,00, tributável porque novembro passou do limite: 900,00, vence em 29/01/2027.
    IRRF estimado: 30.000,00 x 0,005% = 1,50 (não deduzido)."""
    livro = _livro()
    r = _simular(livro, [_ordem(livro, 1, "YYYY3", 2000, "15", DIA_10),
                         _ordem(livro, 2, "YYYY3", 2000, "12", DIA_15_12, cv="C")],
                 FIM_DEZ)  # fmt: skip
    assert _mes(r, 2026, 11) == (0, 0, None)
    assert _mes(r, 2026, 12) == (D("900.00"), D("900.00"), VENCE_DEZ)
    assert r.irrf_alienacao == D("1.50")


def test_a3_venda_a_descoberto_torna_tributavel_outra_venda_do_mes() -> None:
    """10/11: venda a descoberto de 1.000 YYYY3 a 15,00; 12/11: venda de 500 XXXX3 a 12,00 (ganho
    1.000,00). Soma de novembro 21.000,00 > 20.000,00: 150,00, vence em 30/12/2026 (sem a venda a
    descoberto, 6.000,00 e os 1.000,00 isentos). 15/12: recompra de YYYY3 a 12,00, ganho
    3.000,00 tributável pelo limite de novembro: 450,00. IRRF estimado 21.000,00 x 0,005% = 1,05."""
    livro = _livro()
    r = _simular(livro, [_ordem(livro, 1, "YYYY3", 1000, "15", DIA_10),
                         _ordem(livro, 2, "XXXX3", 500, "12", DIA_12),
                         _ordem(livro, 3, "YYYY3", 1000, "12", DIA_15_12, cv="C")],
                 FIM_DEZ)  # fmt: skip
    assert _comum(r, 2026, 11).vendas_limite == D(21000)
    assert _mes(r, 2026, 11) == (D("150.00"), D("150.00"), VENCE_NOV)
    assert _mes(r, 2026, 12) == (D("450.00"), D("450.00"), VENCE_DEZ)
    xxxx = next(p for p in r.posicoes if p.ticker == "XXXX3")
    assert (xxxx.quantidade, xxxx.custo) == (D(9500), D(95000))
    assert r.irrf_alienacao == D("1.05")


def test_b1_comprado_para_vendido_com_recompra_no_mesmo_mes() -> None:
    """10/11: venda de 12.000 XXXX3 a 11,00 (132.000,00): 10.000 pelo PM (ganho 10.000,00) e
    2.000 a descoberto. 24/11: recompra de 2.000 a 10,50: ganho 1.000,00. Novembro: 11.000,00
    tributáveis, 1.650,00, vence em 30/12/2026. Posição zero no fim do mês: sem aviso."""
    livro = _livro()
    r = _simular(livro, [_ordem(livro, 1, "XXXX3", 12000, "11", DIA_10),
                         _ordem(livro, 2, "XXXX3", 2000, "10.50", DIA_24, cv="C")])  # fmt: skip
    assert _comum(r, 2026, 11).resultado == D(11000)
    assert _mes(r, 2026, 11) == (D("1650.00"), D("1650.00"), VENCE_NOV)
    assert r.ordens[0].quantidade_apos == D(-2000) and r.ordens[0].pm_apos == D(11)
    assert r.irrf_alienacao == D("6.60")
    assert r.avisos == ()


def test_b2_posicao_vendida_no_fim_do_mes_troca_o_aviso_de_dado_incompleto() -> None:
    """Igual a B1, com a recompra em 15/12: novembro 10.000,00 tributáveis (1.500,00) e dezembro
    1.000,00 tributáveis pelo limite de novembro (150,00). O mesmo total de 1.650,00. Até
    novembro, o titular fica vendido em 2.000: o aviso é o da venda a descoberto, não o de nota
    faltando."""
    livro = _livro()
    venda = _ordem(livro, 1, "XXXX3", 12000, "11", DIA_10)
    r = _simular(livro, [venda, _ordem(livro, 2, "XXXX3", 2000, "10.50", DIA_15_12, cv="C")],
                 FIM_DEZ)  # fmt: skip
    assert _mes(r, 2026, 11) == (D("1500.00"), D("1500.00"), VENCE_NOV)
    assert _mes(r, 2026, 12) == (D("150.00"), D("150.00"), VENCE_DEZ)
    so_nov = _simular(livro, [venda])
    assert len(so_nov.avisos) == 1
    aviso = so_nov.avisos[0]
    assert aviso.startswith("Ordem 1 (XXXX3): a venda passa a posição do titular e deixa 2000 "
                            "vendidas (venda a descoberto, com ações alugadas).")  # fmt: skip
    assert "limite de isenção de 11/2026" in aviso and "SC Cosit 42/2020" in aviso
    assert "Pode faltar uma nota" not in aviso


def test_c1_venda_a_descoberto_e_recompra_no_mesmo_dia_e_day_trade() -> None:
    """10/11, mesma corretora: venda de 1.000 YYYY3 a 15,00 e compra a 14,00: day trade de
    1.000,00, 20% = 200,00, vence em 30/12/2026. A venda entra na soma do limite (15.000,00).
    IRRF estimado: 1% de 1.000,00 = 10,00, sem 0,005%. Sem aviso de venda a descoberto."""
    livro = _livro()
    r = _simular(livro, [_ordem(livro, 1, "YYYY3", 1000, "15", DIA_10),
                         _ordem(livro, 2, "YYYY3", 1000, "14", DIA_10, cv="C")])  # fmt: skip
    assert _comum(r, 2026, 11, Categoria.DAY_TRADE).resultado == D(1000)
    assert _mes(r, 2026, 11) == (D("200.00"), D("200.00"), VENCE_NOV)
    assert _comum(r, 2026, 11).vendas_limite == D(15000)
    assert (r.irrf_day_trade, r.irrf_alienacao) == (D("10.00"), 0)
    assert all(o.quantidade_day_trade == D(1000) for o in r.ordens)
    assert r.avisos == ()


def test_c2_mesmo_dia_em_corretoras_diferentes_nao_e_day_trade() -> None:
    """Venda a descoberto na XP e recompra no mesmo dia na BTG: operação comum (IN RFB 1.585/2015
    art. 65 §1º I), ganho de 1.000,00 isento (novembro com 15.000,00). IRRF 0,75, dispensado."""
    livro = _livro()
    r = _simular(livro, [_ordem(livro, 1, "YYYY3", 1000, "15", DIA_10),
                         _ordem(livro, 2, "YYYY3", 1000, "14", DIA_10, cv="C", corretora="BTG",
                                conta=2)])  # fmt: skip
    assert _comum(r, 2026, 11, Categoria.DAY_TRADE).resultado == 0
    assert _comum(r, 2026, 11).isento == D(1000)
    assert _mes(r, 2026, 11) == (0, 0, None)
    assert r.irrf_alienacao == 0


def test_venda_coberta_por_outra_conta_do_titular_e_venda_comum_com_aviso() -> None:
    """500 XXXX3 vendidas na BTG, onde o titular não tem ações: pelo preço médio do titular
    (IN RFB 1.585/2015 art. 58), ganho de 500 x 2,00 = 1.000,00, isento; não é venda a descoberto.
    O aviso lembra que a entrega exige as ações na corretora da venda (Lei 15.265/2025 art. 29
    §3º)."""
    livro = _livro()
    r = _simular(livro, [_ordem(livro, 1, "XXXX3", 500, "12", DIA_10, corretora="BTG", conta=2)])
    assert r.ordens[0].resultado == D(1000) and r.ordens[0].quantidade_apos == D(9500)
    assert _comum(r, 2026, 11).isento == D(1000)
    assert len(r.avisos) == 1
    assert r.avisos[0].startswith("Ordem 1: a conta da BTG tem 0 XXXX3; o COIR apura pelo preço "
                                  "médio do titular")  # fmt: skip


def test_fii_vendido_no_fim_do_horizonte_sem_isencao_e_em_31_12() -> None:
    """FII vendido a descoberto em 15/12 e não recomprado: resultado 0 até a recompra; FII não
    entra no limite e não tem isenção; vendido em 31/12, vai para Dívidas e ônus reais."""
    livro = _livro()
    r = _simular(livro, [_ordem(livro, 1, "ZZZZ11", 100, "100", DIA_15_12, tipo=TipoAtivo.FII)],
                 FIM_DEZ)  # fmt: skip
    assert _mes(r, 2026, 12)[0] == 0
    (aviso,) = r.avisos
    assert "FII não tem isenção." in aviso and "limite de isenção" not in aviso
    assert aviso.endswith("Vendida em 31/12, vai para Dívidas e ônus reais, código 16, pelo valor "
                          "recebido (critério do COIR).")  # fmt: skip


def test_vendas_a_descoberto_em_meses_diferentes_repartem_o_limite() -> None:
    """1.000 YYYY3 a 15,00 a descoberto em 10/11 (novembro dentro do limite) e mais 1.000 a 15,00
    em 15/12, com 500 XXXX3 a 12,00 (dezembro com 21.000,00: o ganho de 1.000,00 de XXXX3 paga
    150,00). Recompra de 2.000 a 12,00 em 18/01/2027: ganho 6.000,00, metade de cada mês pela
    quantidade: 3.000,00 isentos (novembro) e 3.000,00 tributáveis (dezembro): 450,00 (critério
    proporcional, decisão do usuário de 01/12/2026). Vendida em 31/12; até dezembro, o aviso cita
    os dois meses."""
    livro = _livro()
    janeiro = date(2027, 1, 18)
    vendas = [_ordem(livro, 1, "YYYY3", 1000, "15", DIA_10),
              _ordem(livro, 2, "YYYY3", 1000, "15", DIA_15_12),
              _ordem(livro, 3, "XXXX3", 500, "12", DIA_15_12)]  # fmt: skip
    r = _simular(livro, [*vendas, _ordem(livro, 4, "YYYY3", 2000, "12", janeiro, cv="C")],
                 date(2027, 1, 31))  # fmt: skip
    assert _mes(r, 2026, 12)[0] == D("150.00")
    jan = _comum(r, 2027, 1)
    assert (jan.isento, jan.resultado, jan.imposto) == (D(3000), D(3000), D("450.00"))
    assert r.avisos == (
        "Ordem 4 (YYYY3): o ganho da recompra em 01/2027 se reparte entre 11/2026 e 12/2026 na "
        "proporção da quantidade vendida a descoberto em cada mês, e cada parte é isenta ou "
        "tributada pelo limite do seu mês (critério do COIR). Vendida em 31/12, vai para Dívidas "
        "e ônus reais, código 16, pelo valor recebido (critério do COIR).",
    )
    (aviso,) = _simular(livro, vendas, FIM_DEZ).avisos
    assert "deixa 2000 vendidas" in aviso
    assert "limite de isenção do mês dela (11/2026 e 12/2026)" in aviso


def test_so_ate_novembro_o_horizonte_mostra_a_venda_sem_resultado() -> None:
    """Sem a recompra no horizonte, o quadro mostra a venda no limite e nenhum resultado."""
    livro = _livro()
    r = _simular(livro, [_ordem(livro, 1, "YYYY3", 1000, "15", DIA_10)], FIM_NOV)
    assert _comum(r, 2026, 11).vendas_limite == D(15000)
    assert r.total("imposto") == 0
    assert (r.posicoes[0].quantidade, r.posicoes[0].custo) == (D(-1000), D(-15000))


def test_recompra_parcial_mantem_a_posicao_vendida_no_aviso() -> None:
    """Venda a descoberto de 1.000 YYYY3 a 15,00 em 10/11 e recompra de 400 a 12,00 em 24/11:
    ganho de 400 x 3,00 = 1.200,00, isento (novembro com 15.000,00); ficam 600 vendidas."""
    livro = _livro()
    r = _simular(livro, [_ordem(livro, 1, "YYYY3", 1000, "15", DIA_10),
                         _ordem(livro, 2, "YYYY3", 400, "12", DIA_24, cv="C")])  # fmt: skip
    assert r.ordens[1].resultado == D(1200) and r.ordens[1].quantidade_apos == D(-600)
    assert _comum(r, 2026, 11).isento == D(1200)
    (aviso,) = r.avisos
    assert aviso.startswith("Ordem 1 (YYYY3): a venda passa a posição do titular e deixa 600 ")


def test_venda_a_descoberto_real_zerada_por_ordem_em_outro_mes() -> None:
    """Venda a descoberto real de 1.000 YYYY3 a 15,00 em 03/11 (nota) e recompra simulada a
    12,00 em 15/12: ganho 3.000,00 isento pelo limite de novembro (15.000,00); o aviso diz que o
    limite da recompra é o do mês da venda."""
    livro = _livro()
    livro.nota(date(2026, 11, 3), livro.op("V", "YYYY3", 1000, "15"))
    r = _simular(livro, [_ordem(livro, 1, "YYYY3", 1000, "12", DIA_15_12, cv="C")], FIM_DEZ)
    assert _comum(r, 2026, 12).isento == D(3000)
    assert r.avisos == (
        "Ordem 1 (YYYY3): o ganho da recompra em 12/2026 é isento ou tributado pelo limite de "
        "11/2026, mês da venda a descoberto (critério do COIR).",
    )


def test_evento_sobre_a_posicao_vendida_fica_fora() -> None:
    """Desdobramento de XXXX3 (1 para 2) em 01/12, com o titular vendido em 2.000 desde 10/11: a
    recompra deixaria de ser a da venda. O cálculo isola o ativo, e a simulação recusa."""
    livro = _livro()
    livro.evento(date(2026, 12, 1), "XXXX3", TipoEvento.DESDOBRAMENTO, "C", "10000")
    with pytest.raises(SimulacaoError, match="XXXX3: com as ordens, o ativo sai do cálculo"):
        _simular(livro, [_ordem(livro, 1, "XXXX3", 12000, "11", DIA_10),
                         _ordem(livro, 2, "XXXX3", 4000, "5", DIA_15_12, cv="C")],
                 FIM_DEZ)  # fmt: skip


def test_o_aviso_trocado_ainda_e_o_que_o_calculo_emite() -> None:
    """O filtro da simulação depende do texto do aviso de venda que passa da posição: a mesma
    venda numa nota real ainda gera esse aviso (se o texto mudar, este teste avisa)."""
    livro = _livro()
    livro.nota(DIA_10, livro.op("V", "XXXX3", 12000, "11"))
    ap = livro.apurar(FIM_NOV)
    assert any(a.startswith(f"{DIA_10}: venda de 12000 XXXX3 maior que a posição")
               for a in ap.avisos)  # fmt: skip


def test_venda_real_em_um_mes_e_ordem_em_outro_repartem_o_limite() -> None:
    """Venda a descoberto real de 1.000 YYYY3 a 15,00 em 03/11 (nota); ordens: mais 1.000 a 15,00
    e 500 XXXX3 a 12,00 em 15/12 (dezembro com 21.000,00) e recompra de 2.000 a 12,00 em
    18/01/2027. Ganho 6.000,00: 3.000,00 isentos (novembro) e 3.000,00 tributáveis: 450,00."""
    livro = _livro()
    livro.nota(date(2026, 11, 3), livro.op("V", "YYYY3", 1000, "15"))
    r = _simular(livro, [_ordem(livro, 1, "YYYY3", 1000, "15", DIA_15_12),
                         _ordem(livro, 2, "XXXX3", 500, "12", DIA_15_12),
                         _ordem(livro, 3, "YYYY3", 2000, "12", date(2027, 1, 18), cv="C")],
                 date(2027, 1, 31))  # fmt: skip
    jan = _comum(r, 2027, 1)
    assert (jan.isento, jan.imposto) == (D(3000), D("450.00"))
    (aviso,) = r.avisos
    assert aviso.startswith("Ordem 3 (YYYY3): o ganho da recompra em 01/2027 se reparte entre "
                            "11/2026 e 12/2026")  # fmt: skip


@pytest.mark.parametrize(("resposta", "isento"), [(True, "3000.00"), (None, "0")])
def test_recompra_da_vendida_da_custodia_segue_a_resposta_do_usuario(
    resposta: bool | None, isento: str
) -> None:
    """Vendida de 1.000 YYYY3 por 15.000,00 em 31/12/2025; compra simulada a 12,00 em 10/11: ganho
    de 3.000,00. O mês da venda não se sabe: o aviso fala da resposta, e não do limite de
    dezembro."""
    livro = _livro()
    livro.evento(date(2025, 12, 31), "YYYY3", TipoEvento.CUSTODIA_INICIAL, "V", "1000", "15000",
                 no_limite=resposta)  # fmt: skip
    r = _simular(livro, [_ordem(livro, 1, "YYYY3", 1000, "12", DIA_10, cv="C")])
    assert _comum(r, 2026, 11).isento == D(isento)
    [aviso] = [a for a in r.avisos if a.startswith("Ordem")]
    assert "vem da custódia inicial de 31/12/2025" in aviso and "limite" not in aviso
