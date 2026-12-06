"""Carnê-leão do dividendo de BDR (casos do parecer de 06/12/2026, conferidos à mão; dados
fictícios, cotações PTAX reais do BCB). Os casos estão em ``bdr_carne_leao_casos.yaml``.

Fontes: AD SRF 25/2000 item 2 I e Lei 7.713/1988 arts. 3º e 8º (rendimento do exterior, bruto, no
carnê-leão); IN RFB 1.500/2014 art. 53 II e §1º; RIR/2018 arts. 115, 119 (dólar de compra do
último dia útil da 1ª quinzena do mês anterior) e 123 (vencimento); Lei 11.482/2007 art. 1º
(tabelas mensais); Lei 9.250/1995 art. 4º §2º (desconto simplificado mensal, desde 05/2023) e
art. 3º-A (redução da Lei 15.270/2025, desde 2026); IN SRF 208/2002 art. 16 §§6º e 8º
(compensação até a diferença com/sem o rendimento; sobra para os meses seguintes e a DAA);
AD SRF 28/2000 (reciprocidade com os EUA); Lei 9.430/1996 arts. 61 e 68 (mora e mínimo da DARF).
"""

from datetime import date
from decimal import Decimal

from coir.domain.carne_leao import InformeBdr, MesCarneLeao, RecebimentoExterior
from coir.domain.parametros import CotacaoDolar, ReferenciasFiscais
from coir.engine.carne_leao import carne_leao, reducao_mensal
from coir.engine.darf import juros_mora, multa_mora
from tests.fiscal_cases.apoio import REFS, parametros

D = Decimal


def bdr(dia: date, bruto: str | None, imposto: str = "0", compensa: bool = True,
        codigo: str = "AAPL34", i: int = 1, titular: int = 1) -> RecebimentoExterior:  # fmt: skip
    informe = None if bruto is None else InformeBdr(bruto_usd=D(bruto), imposto_usd=D(imposto),
                                                    compensa=compensa)  # fmt: skip
    return RecebimentoExterior(data=dia, titular=titular, codigo=codigo, liquido=D("1"),
                               origem=f"mov:{i}", informe=informe)  # fmt: skip


def calcular(*recebimentos: RecebimentoExterior,
             outros: dict[tuple[int, int, int], Decimal] | None = None,
             fiscais: ReferenciasFiscais = REFS) -> list[MesCarneLeao]:  # fmt: skip
    return carne_leao(recebimentos, outros or {}, fiscais)


def test_cotacoes_da_tabela_conferem_com_os_casos() -> None:
    """PTAX de compra do último dia útil até o dia 15 do mês anterior (RIR/2018 art. 119)."""
    assert REFS.dolar[(2021, 6)] == CotacaoDolar(data=date(2021, 5, 14), compra=D("5.2695"))
    assert REFS.dolar[(2021, 9)] == CotacaoDolar(data=date(2021, 8, 13), compra=D("5.2468"))
    assert REFS.dolar[(2024, 3)] == CotacaoDolar(data=date(2024, 2, 15), compra=D("4.9704"))
    assert REFS.dolar[(2025, 10)] == CotacaoDolar(data=date(2025, 9, 15), compra=D("5.3202"))
    assert REFS.dolar[(2026, 2)] == CotacaoDolar(data=date(2026, 1, 15), compra=D("5.3840"))


def test_cl01_dois_dividendos_dos_eua_compensados_sem_darf() -> None:
    """BDR-CL-01 (06/2021): US$ 800 brutos, US$ 240 retidos nos EUA; 800 x 5,2695 = 4.215,60;
    imposto 240 x 5,2695 = 1.264,68. Tabela IX (sem desconto simplificado antes de 05/2023):
    4.215,60 x 22,5% - 636,13 = 312,38. Compensa min(1.264,68; 312,38); sobram 952,30 para os
    meses seguintes e a DAA (IN SRF 208/2002 art. 16 §§6º e 8º; AD SRF 28/2000)."""
    [m] = calcular(bdr(date(2021, 6, 15), "560.00", "168.00", i=1),
                   bdr(date(2021, 6, 28), "240.00", "72.00", codigo="MSFT34", i=2))  # fmt: skip
    assert (m.rendimento, m.imposto_exterior, m.desconto) == (D("4215.60"), D("1264.68"), 0)
    assert (m.carne_leao, m.compensado, m.devido, m.darf) == (D("312.38"), D("312.38"), 0, 0)
    assert m.saldo == D("952.30") and m.vencimento is None and m.calculado


def test_cl01b_saldo_de_junho_compensa_setembro() -> None:
    """BDR-CL-01b (09/2021): US$ 1.000 sem retenção; 1.000 x 5,2468 = 5.246,80; x 27,5% -
    869,36 = 573,51, compensados pelo saldo de junho (952,30); sobram 378,79 para a DAA."""
    meses = calcular(bdr(date(2021, 6, 15), "560.00", "168.00", i=1),
                     bdr(date(2021, 6, 28), "240.00", "72.00", codigo="MSFT34", i=2),
                     bdr(date(2021, 9, 20), "1000.00", codigo="KO34", i=3))  # fmt: skip
    setembro = meses[1]
    assert setembro.rendimento == D("5246.80") and setembro.saldo_anterior == D("952.30")
    assert (setembro.carne_leao, setembro.compensado, setembro.devido) == (
        D("573.51"),
        D("573.51"),
        0,
    )
    assert setembro.saldo == D("378.79") and setembro.darf == 0


def test_cl02_darf_a_pagar_e_pago_em_atraso() -> None:
    """BDR-CL-02 (10/2025): US$ 2.000 x 5,3202 = 10.640,40; desconto 25% x 2.428,80 = 607,20;
    base 10.033,20 x 27,5% - 908,73 = 1.850,40; DARF 0190 até 28/11/2025 (RIR art. 123). Pago em
    15/12/2025: multa 4,95% = 91,59 e juros 1% = 18,50 (Lei 9.430/1996 art. 61)."""
    [m] = calcular(bdr(date(2025, 10, 20), "2000.00"))
    assert (m.rendimento, m.desconto, m.base) == (D("10640.40"), D("607.20"), D("10033.20"))
    assert (m.carne_leao, m.darf, m.vencimento) == (D("1850.40"), D("1850.40"),
                                                    date(2025, 11, 28))  # fmt: skip
    competencia = date(2025, 10, 1)
    multa = multa_mora(m.darf, competencia, date(2025, 11, 28), date(2025, 12, 15),
                       REFS.parametros, REFS.calendario)  # fmt: skip
    juros = juros_mora(m.darf, competencia, date(2025, 11, 28), date(2025, 12, 15),
                       REFS.parametros, REFS.calendario, REFS.selic)  # fmt: skip
    assert (multa.valor, juros.valor) == (D("91.59"), D("18.50"))
    assert m.darf + multa.valor + juros.valor == D("1960.49")


def test_cl03_abaixo_do_desconto_imposto_do_exterior_fica_para_a_daa() -> None:
    """BDR-CL-03 (03/2024): US$ 100 com US$ 30 retidos; 100 x 4,9704 = 497,04; imposto 149,112 ->
    149,11. Desconto 25% x 2.259,20 = 564,80 > 497,04: base zero, carnê-leão zero; os 149,11
    seguem para os meses seguintes e a DAA."""
    [m] = calcular(bdr(date(2024, 3, 15), "100.00", "30.00"))
    assert (m.rendimento, m.imposto_exterior, m.desconto, m.base) == (
        D("497.04"),
        D("149.11"),
        D("564.80"),
        0,
    )
    assert (m.carne_leao, m.compensado, m.saldo, m.darf) == (0, 0, D("149.11"), 0)


def test_cl04_reducao_da_lei_15270_em_2026() -> None:
    """BDR-CL-04 (02/2026): US$ 1.100 x 5,3840 = 5.922,40; base 5.315,20 x 27,5% - 908,73 =
    552,95; redução 978,62 - 0,133145 x 5.922,40 = 190,08 (Lei 9.250 art. 3º-A II); carnê-leão
    362,87, DARF até 31/03/2026."""
    [m] = calcular(bdr(date(2026, 2, 10), "1100.00"))
    assert (m.rendimento, m.base, m.imposto_tabela) == (D("5922.40"), D("5315.20"), D("552.95"))
    assert (m.reducao, m.carne_leao, m.darf) == (D("190.08"), D("362.87"), D("362.87"))
    assert m.vencimento == date(2026, 3, 31)


def test_cl04_variante_ate_5000_imposto_zero() -> None:
    """Variante: US$ 900 x 5,3840 = 4.845,60; base 4.238,40 x 22,5% - 675,49 = 278,15; redução
    de até 312,89 limitada ao imposto (art. 3º-A I e §1º): carnê-leão zero."""
    [m] = calcular(bdr(date(2026, 2, 10), "900.00"))
    assert (m.imposto_tabela, m.reducao, m.carne_leao, m.darf) == (D("278.15"), D("278.15"), 0, 0)


def test_reducao_so_desde_2026_e_nada_acima_de_7350() -> None:
    p = REFS.parametros
    assert reducao_mensal(D("4000"), D("100"), p, date(2025, 12, 1)) == 0
    assert reducao_mensal(D("7350.01"), D("900"), p, date(2026, 1, 1)) == 0
    assert reducao_mensal(D("7350.00"), D("900"), p, date(2026, 1, 1)) == D(
        "0.00"
    )  # 978,62 - 978,62


def test_cl05_sem_informe_nao_calcula() -> None:
    """BDR-CL-05: só o líquido da B3; estimar o bruto (líquido / 0,70) seria palpite: o mês fica
    sem cálculo, com o motivo."""
    [m] = calcular(bdr(date(2021, 6, 15), None))
    assert not m.calculado and m.darf == 0 and m.sem_informe == ("AAPL34",)
    assert "informe do banco depositário" in m.pendencia


def test_mes_com_um_informe_faltando_nao_calcula_e_deixa_o_ano_provisorio() -> None:
    """Calcular só parte do mês daria carnê-leão menor; o mês seguinte do ano fica provisório
    (o saldo do imposto do exterior a compensar depende do mês sem cálculo)."""
    junho, setembro = calcular(bdr(date(2021, 6, 15), "560.00", "168.00", i=1),
                               bdr(date(2021, 6, 28), None, codigo="MSFT34", i=2),
                               bdr(date(2021, 9, 20), "1000.00", codigo="KO34", i=3))  # fmt: skip
    assert not junho.calculado and junho.sem_informe == ("MSFT34",)
    assert setembro.calculado and setembro.darf == D("573.51")
    assert "06/2021" in setembro.pendencia


def test_pais_sem_acordo_nao_compensa() -> None:
    """Imposto de país sem acordo nem reciprocidade não se compensa (Lei 9.250/1995 art. 12 VI;
    Lei 4.862/1965 art. 5º; IN SRF 208/2002 art. 16 §1º):
    o carnê-leão de 06/2021 (312,38) vai inteiro para a DARF."""
    [m] = calcular(bdr(date(2021, 6, 15), "800.00", "240.00", compensa=False))
    assert (m.imposto_exterior, m.imposto_nao_compensavel) == (0, D("1264.68"))
    assert (m.compensado, m.darf) == (0, D("312.38"))


def test_outros_rendimentos_entram_na_base_e_limitam_a_compensacao() -> None:
    """Com R$ 3.000 de outros rendimentos do carnê-leão em 06/2021: com o BDR, 7.215,60 x 27,5%
    - 869,36 = 1.114,93; sem, 3.000 x 15% - 354,80 = 95,20. Limite da compensação 1.019,73
    (IN SRF 208/2002 art. 16 §6º): do imposto do exterior (1.264,68) compensa 1.019,73 e sobram
    244,95; DARF 1.114,93 - 1.019,73 = 95,20."""
    [m] = calcular(bdr(date(2021, 6, 15), "800.00", "240.00"),
                   outros={(1, 2021, 6): D("3000.00")})  # fmt: skip
    assert (m.carne_leao, m.carne_leao_sem) == (D("1114.93"), D("95.20"))
    assert (m.compensado, m.darf, m.saldo) == (D("1019.73"), D("95.20"), D("244.95"))


def test_darf_abaixo_do_minimo_acumula_para_o_proximo_mes() -> None:
    """Lei 9.430/1996 art. 68: 06/2021, US$ 365 x 5,2695 = 1.923,37; x 7,5% - 142,80 = 1,45
    (abaixo de R$ 10, acumula); 09/2021, US$ 380 x 5,2468 = 1.993,78 x 7,5% - 142,80 = 6,73;
    total 8,18 ainda abaixo; 10/2021, US$ 400 x 5,2570 = 2.102,80 x 7,5% - 142,80 = 14,91;
    DARF 23,09 até 30/11/2021."""
    jun, set_, out = calcular(bdr(date(2021, 6, 15), "365.00", i=1),
                              bdr(date(2021, 9, 15), "380.00", i=2),
                              bdr(date(2021, 10, 15), "400.00", i=3))  # fmt: skip
    assert (jun.devido, jun.darf, jun.darf_acumulado) == (D("1.45"), 0, D("1.45"))
    assert (set_.devido, set_.darf_acumulado) == (D("6.73"), D("8.18"))
    assert (out.devido, out.darf, out.vencimento) == (D("14.91"), D("23.09"), date(2021, 11, 30))


def test_darf_abaixo_do_minimo_acumula_na_virada_do_ano() -> None:
    """Lei 9.430/1996 art. 68 §1º (soma aos períodos seguintes, sem limite de ano): 12/2021,
    US$ 360 x 5,4193 = 1.950,95; x 7,5% - 142,80 = 3,52 (acumula); 01/2022, US$ 350 x 5,7121 =
    1.999,24; x 7,5% - 142,80 = 7,14; DARF 0190 de 01/2022 com 3,52 + 7,14 = 10,66."""
    dez, jan = calcular(bdr(date(2021, 12, 15), "360.00", i=1),
                        bdr(date(2022, 1, 14), "350.00", i=2))  # fmt: skip
    assert (dez.rendimento, dez.devido, dez.darf, dez.darf_acumulado) == (
        D("1950.95"), D("3.52"), 0, D("3.52"))  # fmt: skip
    assert (jan.rendimento, jan.devido, jan.darf_acumulado_anterior, jan.darf) == (
        D("1999.24"), D("7.14"), D("3.52"), D("10.66"))  # fmt: skip


def test_mes_pendente_em_dezembro_deixa_o_ano_seguinte_provisorio() -> None:
    """Sem o informe de 12/2021, a DARF abaixo do mínimo que ele acumularia é desconhecida: o mês
    calculado de 2022 sai como valor provisório."""
    dez, jan = calcular(bdr(date(2021, 12, 15), None, i=1),
                        bdr(date(2022, 1, 14), "350.00", i=2))  # fmt: skip
    assert not dez.calculado and jan.calculado
    assert "Valor provisório: 12/2021" in jan.pendencia


def test_dois_informes_no_mes_um_sem_acordo() -> None:
    """06/2021: US$ 800 dos EUA (retido 240, compensa) + US$ 200 de país sem acordo (retido 60,
    não compensa; Lei 9.250/1995 art. 12 VI e Lei 4.862/1965 art. 5º). Rendimento 1.000 x
    5,2695 = 5.269,50; x 27,5% - 869,36 = 579,75. Exterior compensável 240 x 5,2695 = 1.264,68,
    compensado 579,75, sobra 684,93; não compensável 60 x 5,2695 = 316,17. Sem DARF."""
    [m] = calcular(bdr(date(2021, 6, 15), "800.00", "240.00", i=1),
                   bdr(date(2021, 6, 20), "200.00", "60.00", compensa=False, codigo="XPTO34",
                       i=2))  # fmt: skip
    assert (m.rendimento, m.carne_leao) == (D("5269.50"), D("579.75"))
    assert (m.imposto_exterior, m.imposto_nao_compensavel) == (D("1264.68"), D("316.17"))
    assert (m.compensado, m.saldo, m.darf) == (D("579.75"), D("684.93"), 0)


def test_saldo_do_exterior_nao_passa_para_outro_ano() -> None:
    """A sobra de 2021 vai para a DAA de 2021; 2022 começa sem saldo (IN SRF 208 art. 16 §8º)."""
    _, jan = calcular(bdr(date(2021, 6, 15), "800.00", "240.00", i=1),
                      bdr(date(2022, 1, 14), "1000.00", i=2))  # fmt: skip
    assert jan.saldo_anterior == 0 and jan.darf > 0


def test_regime_alternativo_nao_calcula() -> None:
    """Parâmetro ``bdr_dividendo_regime`` diferente de carne_leao (ex.: a leitura da Lei 14.754):
    o COIR não calcula o carnê-leão."""
    fiscais = REFS.model_copy(update={"parametros": parametros(bdr_dividendo_regime="lei_14754")})
    [m] = calcular(bdr(date(2025, 10, 20), "2000.00"), fiscais=fiscais)
    assert not m.calculado and m.darf == 0


def test_sem_cotacao_nao_calcula() -> None:
    fiscais = REFS.model_copy(update={"dolar": {}})
    [m] = calcular(bdr(date(2025, 10, 20), "2000.00"), fiscais=fiscais)
    assert not m.calculado and "dólar da quinzena" in m.pendencia


def test_passos_explicam_o_calculo() -> None:
    [m] = calcular(bdr(date(2025, 10, 20), "2000.00"))
    texto = "\n".join(m.passos)
    assert "dólar de compra de 15/09/2025" in texto and "5,3202" in texto
    assert "R$ 10.640,40" in texto and "R$ 607,20" in texto and "R$ 1.850,40" in texto
    assert "vencimento 28/11/2025" in texto
    assert "x 27,5% - R$ 908,73" in texto  # alíquota sem zeros à direita
