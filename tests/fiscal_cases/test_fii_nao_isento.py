"""Rendimento de FII ou Fiagro sem a isenção (R16; pergunta 14 da revisão de 10/11/2026; parecer
do especialista e decisões do usuário de 01/12/2026).

A isenção dos rendimentos (Lei 11.033/2004 art. 3º III e §1º) depende de requisitos que só o
titular ou o administrador conhecem (cotistas, 10% das cotas ou dos rendimentos, 30% das pessoas
ligadas desde 2024, cotas só em bolsa): o usuário marca o fundo, o período (pela data do
pagamento) e o motivo. Sem a isenção, IRRF de 20% na fonte, exclusivo para a pessoa física (Lei
8.668/1993 arts. 17, 19 II, 20-C e 20-F; IN RFB 1.585/2015 art. 35 §1º): ficha de tributação
exclusiva, código 06, pelo valor líquido, com o CNPJ do fundo (Manual MIR, rendimentos de
aplicações financeiras); o IRRF não vai para outra ficha. A retenção vista na linha da B3 leva o
rendimento à exclusiva mesmo sem marcação (decisão P1). Fundo marcado e pago sem retenção: só
aviso, sem DARF; a responsabilidade é da fonte (PN Cosit 1/2002; decisão P2). O Fiagro só é
isento desde 11/06/2021 (Lei 14.130/2021, veto derrubado no DOU de 11/06/2021). Bruto = quantidade
x preço (o preço é o valor por cota anunciado), nunca abaixo do líquido. Números conferidos à
mão (casos do parecer)."""

from datetime import date

import pytest

from coir.domain.fiscal import TipoAtivo
from coir.domain.parametros import TiposAtivo
from coir.domain.proventos import (
    FundoNaoIsento,
    LinhaB3,
    MotivoNaoIsento,
    Provento,
    TipoProvento,
)
from coir.engine.proventos import proventos
from coir.referencias import carregar_irpf
from tests.fiscal_cases.apoio import REFS, D, Livro
from tests.fiscal_cases.test_proventos import mov

# FII e Fiagro de exemplo (códigos fictícios)
TIPOS = TiposAtivo(tabela={**REFS.tipos.tabela, "FIIA11": TipoAtivo.FII,
                           "XPTO11": TipoAtivo.FII, "FUND11": TipoAtivo.FII,
                           "AGRO11": TipoAtivo.FII})  # fmt: skip
TRIBUTADO, ISENTO = TipoProvento.RENDIMENTO_FII_TRIBUTADO, TipoProvento.RENDIMENTO_FII


Marcados = tuple[FundoNaoIsento, ...]


def _proventos(
    *linhas: LinhaB3, marcados: Marcados = (), fiagro: frozenset[str] = frozenset()
) -> tuple[list[Provento], list[str]]:
    avisos: list[str] = []
    return proventos(linhas, TIPOS, REFS.parametros, avisos, None, marcados, fiagro), avisos


def test_caso_a_retencao_de_20_na_b3_vai_para_a_exclusiva_sem_marcacao() -> None:
    """FIIA11 em 14/03/2025: 1.000 cotas a 0,85 = bruto 850,00; líquido 680,00; IRRF 170,00;
    alíquota 1 - 680/850 = 0,200. Exclusiva 06 pelo líquido, com aviso de retenção."""
    [p], avisos = _proventos(mov(date(2025, 3, 14), "Rendimento", "FIIA11 - FII A", "1000",
                                 "0.85", "680"))  # fmt: skip
    assert p.tipo is TRIBUTADO
    assert (p.liquido, p.bruto, p.irrf, p.aliquota) == (D(680), D("850.00"), D("170.00"),
                                                        D("0.200"))  # fmt: skip
    assert len(avisos) == 1 and "retenção de 20% na B3" in avisos[0]


def test_caso_b_marcado_sem_retencao_so_avisa_o_ir_que_devia_ser_retido() -> None:
    """XPTO11 marcado desde 01/01/2025 (10% ou mais das cotas). 15/04/2025: 10.000 x 1,10 =
    11.000,00; 15/05/2025: 10.000 x 1,00 = 10.000,00, sem retenção. Exclusiva 06 por 21.000,00;
    IR não retido de 2.200,00 e 2.000,00 (20% do bruto), só no aviso: sem DARF."""
    marcado = FundoNaoIsento(titular=1, codigo="XPTO11", desde=date(2025, 1, 1),
                             motivo=MotivoNaoIsento.DEZ_POR_CENTO)  # fmt: skip
    lista, avisos = _proventos(
        mov(date(2025, 4, 15), "Rendimento", "XPTO11 - FII X", "10000", "1.10", "11000"),
        mov(date(2025, 5, 15), "Rendimento", "XPTO11 - FII X", "10000", "1.00", "10000", i=2),
        marcados=(marcado,),
    )
    assert all(p.tipo is TRIBUTADO and p.irrf == 0 and p.bruto == p.liquido for p in lista)
    assert sum(p.liquido for p in lista) == D(21000)
    assert ["R$ 2.200,00" in avisos[0], "R$ 2.000,00" in avisos[1]] == [True, True]
    assert all("PN Cosit 1/2002" in a and "não recolhe DARF" in a for a in avisos)


def test_caso_c_periodo_da_marcacao_pela_data_do_pagamento() -> None:
    """FUND11 marcado de 01/07/2025 a 31/12/2025; 500 cotas a 1,00 por mês. 15/06/2025 (antes,
    500,00): isento. 15/07/2025 (400,00, retido 100,00): exclusiva. 15/08/2025 (500,00, sem
    retenção): exclusiva, com aviso de 100,00 não retidos. 15/01/2026 (500,00, depois): isento."""
    marcado = FundoNaoIsento(titular=1, codigo="FUND11", desde=date(2025, 7, 1),
                             ate=date(2025, 12, 31), motivo=MotivoNaoIsento.COTISTAS)  # fmt: skip
    junho, julho, agosto, janeiro = _proventos(
        mov(date(2025, 6, 15), "Rendimento", "FUND11 - FII F", "500", "1.00", "500"),
        mov(date(2025, 7, 15), "Rendimento", "FUND11 - FII F", "500", "1.00", "400", i=2),
        mov(date(2025, 8, 15), "Rendimento", "FUND11 - FII F", "500", "1.00", "500", i=3),
        mov(date(2026, 1, 15), "Rendimento", "FUND11 - FII F", "500", "1.00", "500", i=4),
        marcados=(marcado,),
    )[0]
    assert junho.tipo is janeiro.tipo is ISENTO
    assert (julho.tipo, julho.liquido, julho.irrf) == (TRIBUTADO, D(400), D("100.00"))
    assert (agosto.tipo, agosto.liquido, agosto.irrf) == (TRIBUTADO, D(500), D(0))
    assert "R$ 100,00" in agosto.observacao
    # a marcação de outro titular não alcança este
    outro = marcado.model_copy(update={"titular": 2})
    [p], _ = _proventos(mov(date(2025, 8, 15), "Rendimento", "FUND11 - FII F", "500", "1.00",
                            "500"), marcados=(outro,))  # fmt: skip
    assert p.tipo is ISENTO


def test_caso_d_fiagro_antes_de_11_06_2021_nao_e_isento() -> None:
    """AGRO11 (Fiagro) em 14/05/2021: 100 x 1,00 = bruto 100,00; líquido 80,00; IRRF 20,00:
    exclusiva, sem marcação. Em 14/07/2021 (100,00, sem retenção): isento."""
    [maio, julho], _ = _proventos(
        mov(date(2021, 5, 14), "Rendimento", "AGRO11 - FIAGRO X", "100", "1.00", "80"),
        mov(date(2021, 7, 14), "Rendimento", "AGRO11 - FIAGRO X", "100", "1.00", "100", i=2),
        fiagro=frozenset({"AGRO11"}),
    )
    assert maio.tipo is TRIBUTADO and (maio.bruto, maio.irrf) == (D("100.00"), D("20.00"))
    assert "Fiagro antes da isenção" in maio.observacao
    assert julho.tipo is ISENTO


def test_caso_e_retencao_diferente_de_20_avisa() -> None:
    """FIIA11 em 14/09/2025: 1.000 x 0,85 = bruto 850,00; líquido 700,00; alíquota 1 - 700/850
    = 0,176. Exclusiva 06 por 700,00, com aviso para conferir o informe."""
    [p], avisos = _proventos(mov(date(2025, 9, 14), "Rendimento", "FIIA11 - FII A", "1000",
                                 "0.85", "700"))  # fmt: skip
    assert (p.tipo, p.liquido, p.irrf, p.aliquota) == (TRIBUTADO, D(700), D("150.00"),
                                                       D("0.176"))  # fmt: skip
    assert "retenção de 17.6%, diferente de 20%" in avisos[0]


def test_caso_f_preco_com_poucas_casas_nao_vira_retencao() -> None:
    """333 cotas a 0,09 (anúncio de 0,0912) = 29,97, abaixo do líquido de 30,37: bruto = líquido
    e IRRF zero; sem marcação, isento."""
    [p], avisos = _proventos(mov(date(2025, 10, 14), "Rendimento", "FIIA11 - FII A", "333",
                                 "0.09", "30.37"))  # fmt: skip
    assert (p.tipo, p.liquido, p.bruto, p.irrf) == (ISENTO, D("30.37"), D("30.37"), D(0))
    assert not avisos


def test_declaracao_exclusiva_06_pelo_liquido_com_o_cnpj_do_fundo_e_fora_dos_isentos() -> None:
    """Exercício 2026 (AC 2025): XPML11 com 680,00 sem isenção (caso A) e 100,00 isento. Exclusiva
    06 (rendimento_fii_nao_isento) com 680,00 e o CNPJ do fundo; isentos 99 só com os 100,00; o
    IRRF de 170,00 não aparece em Imposto pago/retido."""
    from coir.reports.irpf import fichas
    from tests.fiscal_cases.test_irpf_declaracao import _dados, _provento

    tributado = _provento(date(2025, 3, 14), "XPML11", TRIBUTADO, "680").model_copy(
        update={"bruto": D("850.00"), "irrf": D("170.00"), "aliquota": D("0.200")}
    )
    isento = _provento(date(2025, 4, 14), "XPML11", ISENTO, "100")
    f = fichas(_dados(Livro(), 2025, (tributado, isento)))
    assert f is not None
    por = {(r.ficha, r.chave): (r.codigo, r.cnpj, r.valor) for r in f.rendimentos}
    assert por[("exclusivos", "rendimento_fii_nao_isento")] == ("06", "28757546000100", D(680))
    assert por[("isentos", "rendimento_fii")] == ("99", "28757546000100", D(100))
    assert not [r for r in f.rendimentos if r.ficha == "imposto_pago"]


@pytest.mark.parametrize("ano_calendario", [2024, 2025, 2026])
def test_linha_da_exclusiva_06_nos_exercicios_montados(ano_calendario: int) -> None:
    linha = carregar_irpf(ano_calendario).exclusivos.linha("rendimento_fii_nao_isento")
    assert linha.codigo == "06"


def test_fiagro_com_rendimento_antes_da_lei_14130_continua_isento() -> None:
    """Código hoje de Fiagro que pagou rendimento em 2020, quando ainda era FII (isento): sem
    vigência do parâmetro fiagro_rendimento_isento (que começa com a Lei 14.130/2021), o
    rendimento fica isento e o cálculo não falha."""
    [p], avisos = _proventos(mov(date(2020, 8, 14), "Rendimento", "AGRO11 - FIAGRO X", "100",
                                 "1.00", "100"), fiagro=frozenset({"AGRO11"}))  # fmt: skip
    assert p.tipo is ISENTO and not avisos


def test_preco_arredondado_para_cima_nao_vira_retencao() -> None:
    """100.000 cotas a 0,096 (3 casas; anúncio de 0,0958) = 9.600,00 contra 9.580,00 creditados:
    20,00 de diferença, abaixo de meio milésimo por cota (50,00). Isento, bruto = líquido."""
    [p], avisos = _proventos(mov(date(2025, 10, 14), "Rendimento", "FIIA11 - FII A", "100000",
                                 "0.096", "9580"))  # fmt: skip
    assert (p.tipo, p.bruto, p.irrf) == (ISENTO, D(9580), D(0)) and not avisos
