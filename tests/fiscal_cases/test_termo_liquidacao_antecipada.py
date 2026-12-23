"""Termo liquidado antes do vencimento (parecer do especialista de 17/11/2026, casos TA-1 a TA-3;
de 16/12/2026, TA-5 e TA-6).

- A alienação a termo se dá "no vencimento ou liquidação antecipada" (IN RFB 1.585/2015 art. 59
  §2º IV); na compra a termo, o custo é o preço a termo e a data de aquisição é a da liquidação
  (art. 62 I e §1º). Na liquidação antecipada o comprador paga o valor contratado: não há
  desconto de juros, e o custo continua sendo o preço a termo mais os custos da nota.
- A data que vale é a da liquidação (entrega das ações), não a do pedido: a da linha
  "Liquidação Termo" da movimentação da B3, que o serviço lê (`coir/servicos/termo.py`).
- Liquidação antecipada parcial: cada parte é uma liquidação própria, pelo preço a termo vezes a
  quantidade liquidada; os custos da nota se repartem na proporção (art. 56 §4º, por analogia).
  O serviço entrega ao motor uma operação por parte, como aqui.

Números conferidos à mão no parecer; sem IRRF; imposto truncado; DARF 6015."""

from datetime import date

from coir.domain.fiscal import Categoria, Grupo, TipoEvento
from coir.engine.movimentos import termos_em_aberto
from coir.servicos.apuracao import _partes_do_termo  # pyright: ignore[reportPrivateUsage]
from coir.servicos.termo import Contrato, LinhaLiquidacao, liquidacoes
from tests.fiscal_cases.apoio import D, Livro, categoria

TERMO = "TERMO"


def test_ta_1_compra_a_termo_antecipada_entra_no_pm_na_data_da_liquidacao() -> None:
    """05/01/2026: 1.000 PETR4 a 30,00. 02/03: compra a termo de 1.000 a 28,00, prazo 90 dias
    (vencimento 01/06), custos 30,00; liquidada antes, em 14/04. 20/04: venda à vista de 1.000 a
    35,00, custos 20,00. Em 14/04: 2.000 ações por 58.030,00 (PM 29,015). Abril: 34.980,00 -
    29.015,00 = 5.965,00; IR 894,75 (vence 29/05/2026). Sobram 1.000 por 29.015,00. Com a data do
    vencimento, a venda de abril sairia só das ações antigas (ganho 4.980,00, IR 747,00)."""
    livro = Livro()
    livro.nota(date(2026, 1, 5), livro.op("C", "PETR4", 1000, "30"))
    livro.nota(date(2026, 3, 2), livro.op("C", "PETR4", 1000, "28", mercado=TERMO,
                                          liquidacao=date(2026, 4, 14)), custos="30")  # fmt: skip
    livro.nota(date(2026, 4, 20), livro.op("V", "PETR4", 1000, "35"), custos="20")
    [p] = livro.carteira(date(2026, 4, 14))
    assert (p.quantidade, p.custo) == (D(2000), D(58030))
    abril = categoria(livro.apurar(date(2026, 4, 30)), 2026, 4, Categoria.COMUM)
    assert (abril.resultado, abril.imposto) == (D(5965), D("894.75"))
    [p] = livro.carteira(date(2026, 4, 30))
    assert (p.quantidade, p.custo) == (D(1000), D(29015))


def test_ta_2_venda_a_termo_antecipada_vai_para_o_mes_e_o_limite_da_liquidacao() -> None:
    """1.000 VALE3 a 60,00 e 100 ITSA4 a 10,00. 02/03/2026: venda a termo de 1.000 VALE3 a
    66,00, prazo 60 dias (vencimento 04/05, 01/05 é feriado), custos 25,00; liquidada em 30/03.
    10/03: venda de 100 ITSA4 a 12,00. Março: soma do limite 66.000,00 + 1.200,00 = 67.200,00,
    a ITSA4 é tributada; resultado 5.975,00 + 200,00 = 6.175,00, IR 926,25 (vence 30/04/2026).
    Maio fica sem nada."""
    livro = Livro()
    livro.nota(date(2026, 1, 5), livro.op("C", "VALE3", 1000, "60"),
               livro.op("C", "ITSA4", 100, "10"))  # fmt: skip
    livro.nota(date(2026, 3, 2), livro.op("V", "VALE3", 1000, "66", mercado=TERMO,
                                          liquidacao=date(2026, 3, 30)), custos="25")  # fmt: skip
    livro.nota(date(2026, 3, 10), livro.op("V", "ITSA4", 100, "12"))
    ap = livro.apurar(date(2026, 5, 31))
    marco, maio = (categoria(ap, 2026, m, Categoria.COMUM) for m in (3, 5))
    assert (marco.vendas_limite, marco.isento) == (D(67200), D(0))
    assert (marco.resultado, marco.imposto) == (D(6175), D("926.25"))
    assert marco.por_grupo[Grupo.TERMO] == D(5975)
    assert (maio.resultado, maio.vendas_limite) == (D(0), D(0))


def _parcial(*partes: tuple[int, date]) -> Livro:
    """04/05/2026: compra a termo de 1.000 BBAS3 a 25,00, prazo 60 dias (vencimento 03/07),
    custos 40,00, liquidada nas partes dadas (uma operação por parte, como o serviço monta)."""
    livro = Livro()
    livro.nota(date(2026, 5, 4), *(livro.op("C", "BBAS3", q, "25", mercado=TERMO, liquidacao=dia)
                                   for q, dia in partes), custos="40")  # fmt: skip
    return livro


def test_ta_3_antecipada_parcial_cada_parte_na_sua_data() -> None:
    """400 ações liquidadas em 16/06 (10.000,00 + 16,00 de custos) e vendidas à vista no mesmo
    dia a 27,00, custos 10,00: 10.790,00 - 10.016,00 = 774,00 na linha do termo, sem isenção
    mesmo com vendas de 10.800,00 (art. 59 §2º IV); IR 116,10 em junho (vence 31/07/2026). As
    outras 600 entram em 03/07 por 15.024,00."""
    livro = _parcial((400, date(2026, 6, 16)), (600, date(2026, 7, 3)))
    livro.nota(date(2026, 6, 16), livro.op("V", "BBAS3", 400, "27"), custos="10")
    junho = categoria(livro.apurar(date(2026, 6, 30)), 2026, 6, Categoria.COMUM)
    assert (junho.resultado, junho.isento, junho.imposto) == (D(774), D(0), D("116.10"))
    assert junho.por_grupo[Grupo.TERMO] == D(774)
    assert livro.carteira(date(2026, 7, 2)) == []
    [aberto] = termos_em_aberto(livro.notas, date(2026, 7, 2))
    assert (aberto.quantidade, aberto.custo, aberto.liquidacao) == (D(600), D(15024),
                                                                    date(2026, 7, 3))  # fmt: skip
    [p] = livro.carteira(date(2026, 7, 3))
    assert (p.quantidade, p.custo) == (D(600), D(15024))


def test_ta_3_variante_tres_partes_custos_pela_proporcao() -> None:
    """Três liquidações (333, 333 e 334 ações): custos de 13,32, 13,32 e 13,36, que fecham os
    40,00 da nota; ao fim, 1.000 ações por 25.040,00."""
    livro = _parcial((333, date(2026, 5, 18)), (333, date(2026, 6, 1)), (334, date(2026, 7, 3)))
    custos = [t.custo - t.quantidade * 25 for t in termos_em_aberto(livro.notas, date(2026, 5, 4))]
    assert custos == [D("13.32"), D("13.32"), D("13.36")]
    [p] = livro.carteira(date(2026, 6, 1))
    assert (p.quantidade, p.custo) == (D(666), D("16676.64"))
    [p] = livro.carteira(date(2026, 7, 3))
    assert (p.quantidade, p.custo) == (D(1000), D(25040))


def test_ta_3_variante_custo_nao_divisivel_fecha_com_a_nota() -> None:
    """Custos de 40,01 em duas partes de 500: o motor rateia os centavos pelo maior resto (20,01 e
    20,00, empate para a primeira), e a soma fecha com a nota: 1.000 ações por 25.040,01."""
    livro = Livro()
    livro.nota(date(2026, 5, 4),
               livro.op("C", "BBAS3", 500, "25", mercado=TERMO, liquidacao=date(2026, 6, 16)),
               livro.op("C", "BBAS3", 500, "25", mercado=TERMO, liquidacao=date(2026, 7, 3)),
               custos="40.01")  # fmt: skip
    [p] = livro.carteira(date(2026, 6, 16))
    assert (p.quantidade, p.custo) == (D(500), D("12520.01"))
    [p] = livro.carteira(date(2026, 7, 3))
    assert (p.quantidade, p.custo) == (D(1000), D("25040.01"))


def _ta_5(venda: date, preco_b3: str | None = None) -> Livro:
    """TA-5 (parecer de 16/12/2026): 02/03/2026, compra a termo de 1.000 AAAA3 em dois negócios,
    600 a 10,00 e 400 a 10,50, vencimento 04/05, custos 20,40 (0,2%: 12,00 e 8,40). A B3 mostra
    500 liquidadas em 10/03. Venda à vista de 500 a 12,00, sem custos, em `venda`."""
    livro = Livro()
    vencimento = date(2026, 5, 4)
    ops = [livro.op("C", "AAAA3", q, p, mercado=TERMO) for q, p in ((600, "10"), (400, "10.5"))]
    pregao = date(2026, 3, 2)
    contratos = [Contrato(o.id, 1, "XP", o.ativo, "AAAA3", "C", pregao, vencimento, o.quantidade,
                          o.preco) for o in ops]  # fmt: skip
    linhas = [LinhaLiquidacao(1, "XP", ops[0].ativo, True, dia, D(500), preco)
              for dia, preco in ((date(2026, 3, 10), D(preco_b3) if preco_b3 else None),
                                 (vencimento, None))]  # fmt: skip
    liq = liquidacoes(contratos, linhas, {}, {(1, ops[0].ativo): [venda]})
    partes = [p for o in ops for p in _partes_do_termo(o, liq[o.id])]
    livro.nota(pregao, *partes, custos="20.40")
    livro.nota(venda, livro.op("V", "AAAA3", 500, "12"))
    return livro


def test_ta_5_antecipada_parcial_em_dois_negocios_entra_na_proporcao() -> None:
    """Nenhuma norma diz qual negócio liquidou primeiro: proporção da quantidade, por analogia com
    a IN RFB 1.585/2015 arts. 56 §4º e 58. 10/03: 300 x 10,00 + 6,00 e 200 x 10,50 + 4,20 =
    5.110,20. Venda em 11/03: 6.000,00 - 5.110,20 = 889,80, isento (venda depois da liquidação,
    até R$ 20 mil, art. 59 I). 04/05: entram as outras 500 por 5.110,20; a soma fecha em
    10.220,40. Como a venda muda com a repartição, sai um aviso."""
    livro = _ta_5(date(2026, 3, 11))
    [p] = livro.carteira(date(2026, 3, 10))
    assert (p.quantidade, p.custo) == (D(500), D("5110.20"))
    ap = livro.apurar(date(2026, 5, 31))
    marco = categoria(ap, 2026, 3, Categoria.COMUM)
    assert (marco.isento, marco.resultado, marco.imposto) == (D("889.80"), D(0), D(0))
    [p] = livro.carteira(date(2026, 5, 4))
    assert (p.quantidade, p.custo) == (D(500), D("5110.20"))
    [aviso] = [a for a in ap.avisos if a.startswith("Termo:")]
    assert "500 das 1000 ações" in aviso and "na proporção de cada negócio" in aviso


def test_ta_5_venda_no_dia_da_parte_antecipada_e_mercado_a_termo() -> None:
    """Variante A: venda no próprio 10/03, o mesmo ganho de 889,80 na linha do termo, nunca isento
    (arts. 59 §2º IV e 62 I): IR 133,47, que vence em 30/04/2026."""
    ap = _ta_5(date(2026, 3, 10)).apurar(date(2026, 3, 31))
    marco = categoria(ap, 2026, 3, Categoria.COMUM)
    assert (marco.isento, marco.resultado, marco.imposto) == (D(0), D("889.80"), D("133.47"))
    assert marco.por_grupo[Grupo.TERMO] == D("889.80")


def test_ta_5_preco_da_linha_da_b3_diz_qual_negocio_liquidou() -> None:
    """Variante B: a linha de 10/03 vem com o preço 10,00, o do negócio de 600. Custo 5.000,00 +
    10,00 = 5.010,00; ganho de 990,00, isento. 04/05: 100 a 10,00 + 400 a 10,50 + 10,40 =
    5.210,40. Nada foi presumido: sem aviso."""
    livro = _ta_5(date(2026, 3, 11), preco_b3="10.00")
    ap = livro.apurar(date(2026, 5, 31))
    assert categoria(ap, 2026, 3, Categoria.COMUM).isento == D(990)
    [p] = livro.carteira(date(2026, 5, 4))
    assert (p.quantidade, p.custo) == (D(500), D("5210.40"))
    assert [a for a in ap.avisos if a.startswith("Termo:")] == []


AVISO_SEM_B3 = "Termo: houve venda à vista (aviso do serviço, sem a movimentação da B3)"
SEM_B3 = {"sem_b3": True, "aviso": AVISO_SEM_B3}  # o que o serviço põe na operação


def _ta_4a(venda: date, quantidade: int = 500, antes: int = 0) -> Livro:
    """TA-4a: 05/01/2026, compra a termo de 500 AAAA3 a 31,00, prazo 60 dias (vencimento 06/03),
    custos 20,00, sem a liquidação na movimentação da B3 (o serviço manda o aviso na operação);
    venda à vista de `quantidade` a 35,00 em `venda`, com `antes` ações compradas em 02/01."""
    livro = Livro()
    if antes:
        livro.nota(date(2026, 1, 2), livro.op("C", "AAAA3", antes, "30"))
    termo = livro.op("C", "AAAA3", 500, "31", mercado=TERMO, liquidacao=date(2026, 3, 6))
    livro.nota(date(2026, 1, 5), termo.model_copy(update=SEM_B3), custos="20")
    livro.nota(venda, livro.op("V", "AAAA3", quantidade, "35"))
    return livro


def test_ta_4a_venda_a_descoberto_coberta_pelo_termo_sem_b3_fica_no_vencimento_com_aviso() -> None:
    """Sem a movimentação da B3, o COIR mantém o vencimento (opção (a) do parecer de 17/11/2026,
    escolhida pelo usuário em 18/11/2026): 17.500,00 - 15.520,00 = 1.980,00 em 03/2026, IR
    297,00. A venda de 09/02 deixou a posição vendida: a entrega exigiu a liquidação antecipada
    (1 a 3 dias úteis: 10 a 12/02), e o aviso forte troca o do serviço, com o resultado em jogo e
    o mês provável (IN RFB 1.585/2015 art. 59 §2º IV e art. 62 I)."""
    ap = _ta_4a(date(2026, 2, 9)).apurar(date(2026, 3, 31))
    marco = categoria(ap, 2026, 3, Categoria.COMUM)
    assert (marco.resultado, marco.imposto) == (D(1980), D("297.00"))
    assert AVISO_SEM_B3 not in ap.avisos
    [aviso] = [a for a in ap.avisos if a.startswith("Termo:")]
    assert "venda de AAAA3 em 09/02/2026 deixou a posição vendida (-500)" in aviso
    assert "resultado de R$ 1.980,00 que o COIR pôs em 03/2026" in aviso
    assert "provavelmente é de 02/2026," in aviso


def test_ta_4a_contrato_em_dois_negocios_tem_um_aviso_forte_com_o_resultado_somado() -> None:
    """O mesmo contrato do TA-4a executado em dois negócios, 300 a 31,00 e 200 a 31,10: total
    9.300,00 + 6.220,00 + 20,00 = 15.540,00; venda de 500 a 35,00 = 17.500,00. Resultado de
    1.960,00 em 03/2026, IR 294,00. Um aviso só, com a soma (IN RFB 1.585/2015 art. 62 I)."""
    livro = Livro()
    negocios = [livro.op("C", "AAAA3", q, p, mercado=TERMO, liquidacao=date(2026, 3, 6))
                for q, p in ((300, "31"), (200, "31.10"))]  # fmt: skip
    livro.nota(date(2026, 1, 5), *(o.model_copy(update=SEM_B3) for o in negocios),
               custos="20")  # fmt: skip
    livro.nota(date(2026, 2, 9), livro.op("V", "AAAA3", 500, "35"))
    ap = livro.apurar(date(2026, 3, 31))
    marco = categoria(ap, 2026, 3, Categoria.COMUM)
    assert (marco.resultado, marco.imposto) == (D(1960), D("294.00"))
    [aviso] = [a for a in ap.avisos if a.startswith("Termo:")]
    assert "resultado de R$ 1.960,00 que o COIR pôs em 03/2026" in aviso


def test_ta_4a_com_parte_antecipada_na_b3_o_aviso_forte_so_soma_o_mes_que_cita() -> None:
    """TA-4a com 200 das 500 ações liquidadas em 12/02/2026 pela B3 e 300 sem a linha (vencimento
    06/03): custos de 20,00 em 8,00 e 12,00. Fevereiro: 7.000,00 - 6.208,00 = 792,00. Março:
    10.500,00 - 9.312,00 = 1.188,00, o valor do aviso, que só fala de 03/2026 (IN RFB 1.585/2015
    art. 62 I). As duas partes têm a mesma operação de origem."""
    livro = Livro()
    parte = livro.op("C", "AAAA3", 200, "31", mercado=TERMO, liquidacao=date(2026, 2, 12))
    resto = parte.model_copy(update={"quantidade": D(300), "total": D(9300), **SEM_B3,
                                     "liquidacao_termo": date(2026, 3, 6)})  # fmt: skip
    livro.nota(date(2026, 1, 5), parte, resto, custos="20")
    livro.nota(date(2026, 2, 9), livro.op("V", "AAAA3", 500, "35"))
    ap = livro.apurar(date(2026, 3, 31))
    assert [categoria(ap, 2026, m, Categoria.COMUM).resultado for m in (2, 3)] == [D(792), D(1188)]
    [aviso] = [a for a in ap.avisos if a.startswith("Termo:")]
    assert "resultado de R$ 1.188,00 que o COIR pôs em 03/2026" in aviso


def test_ta_4a_venda_na_virada_do_mes_da_os_dois_meses_provaveis() -> None:
    """Venda em 26/02/2026 (quinta): a liquidação antecipada cai entre 27/02 e 03/03, no mesmo
    mês ou no seguinte. O ganho da liquidação vai para a data dela (decisão de 18/11/2026,
    seguindo o especialista: art. 62 I, "data da liquidação")."""
    ap = _ta_4a(date(2026, 2, 26)).apurar(date(2026, 3, 31))
    [aviso] = [a for a in ap.avisos if a.startswith("Termo:")]
    assert "provavelmente é de 02/2026 ou 03/2026," in aviso


def test_ta_4a_venda_com_acoes_em_custodia_fica_com_o_aviso_simples() -> None:
    """Com 500 ações compradas antes, a venda não deixa a posição vendida: a liquidação antecipada
    não era necessária e fica o aviso do serviço (o PM da venda pode mudar)."""
    ap = _ta_4a(date(2026, 2, 9), antes=500).apurar(date(2026, 3, 31))
    assert [a for a in ap.avisos if a.startswith("Termo:")] == [AVISO_SEM_B3]


def _ta_6(*partes: tuple[int, str], venda: date = date(2026, 2, 2),
          vencimento: date = date(2026, 4, 13), marca: dict[str, object] | None = None,
          ) -> Livro:  # fmt: skip
    """TA-6: venda a descoberto de 500 AAAA3 a 35,00 em `venda` (17.500,00, sem custos) e, em
    10/02/2026, compra a termo de 500 a 31,00, custos 20,00, prazo 60 dias (11/04 é sábado:
    vencimento em 13/04/2026), sem a liquidação na B3."""
    livro = Livro()
    livro.nota(venda, livro.op("V", "AAAA3", 500, "35"))
    negocios = [livro.op("C", "AAAA3", q, p, mercado=TERMO, liquidacao=vencimento)
                for q, p in partes or ((500, "31"),)]  # fmt: skip
    livro.nota(date(2026, 2, 10),
               *(o.model_copy(update={"sem_b3": True} if marca is None else marca)
                 for o in negocios), custos="20")  # fmt: skip
    return livro


def _do_termo(livro: Livro, ate: date = date(2026, 4, 30)) -> list[str]:
    return [a for a in livro.apurar(ate).avisos if a.startswith("Termo:")]


def test_ta_6a_compra_a_termo_que_fecha_posicao_ja_vendida_avisa_o_mes_do_resultado() -> None:
    """A liquidação fecha a posição vendida antes do contrato e realiza o resultado na data dela
    (IN RFB 1.585/2015 arts. 56 §§3º e 5º e 62): 17.500,00 - 15.520,00 = 1.980,00 em 04/2026, IR
    297,00 (vence 29/05/2026). Liquidado em fevereiro, o mesmo resultado venceria em 31/03/2026.
    Nada indica a antecipação: o aviso pede para conferir, sem mês provável."""
    livro = _ta_6()
    abril = categoria(livro.apurar(date(2026, 4, 30)), 2026, 4, Categoria.COMUM)
    assert (abril.resultado, abril.imposto) == (D(1980), D("297.00"))
    [aviso] = _do_termo(livro)
    assert (
        "AAAA3 já estava vendida (-500) no fim do pregão da compra a termo de 10/02/2026" in aviso
    )
    assert "o resultado de R$ 1.980,00 ficou em 04/2026" in aviso
    assert "provavelmente" not in aviso


def test_ta_6b_com_recompra_a_vista_no_prazo_muda_o_que_fechou_a_posicao() -> None:
    """Recompra à vista de 500 a 33,00 em 10/03: fecha a posição com 17.500,00 - 16.500,00 =
    1.000,00, isento (vendas de 17.500,00 no mês da venda, art. 59 I), e o termo só entra na
    carteira, por 15.520,00. Liquidado antes de 10/03, o termo é que teria fechado a posição, com
    1.980,00 tributados (art. 59 §2º IV)."""
    livro = _ta_6()
    livro.nota(date(2026, 3, 10), livro.op("C", "AAAA3", 500, "33"))
    ap = livro.apurar(date(2026, 4, 30))
    marco, abril = (categoria(ap, 2026, m, Categoria.COMUM) for m in (3, 4))
    assert (marco.resultado, marco.isento, marco.imposto) == (D(0), D(1000), D(0))
    assert abril.resultado == D(0)
    [p] = livro.carteira(date(2026, 4, 30))
    assert (p.quantidade, p.custo) == (D(500), D(15520))
    [aviso] = _do_termo(livro)
    assert "Houve outra compra antes da liquidação" in aviso and "R$" not in aviso


def test_ta_6c_no_mesmo_mes_so_avisa_com_recompra_no_prazo() -> None:
    """Venda em 02/02, contrato de 10/02 que vence em 27/02/2026: todas as datas possíveis ficam em
    fevereiro e o resultado não muda. Com recompra à vista de 200 no prazo, muda o que a recompra
    fechou (a isenção vale para ela e não para o termo): avisa."""
    livro = _ta_6(vencimento=date(2026, 2, 27))
    assert _do_termo(livro, date(2026, 2, 28)) == []
    livro.nota(date(2026, 2, 20), livro.op("C", "AAAA3", 200, "33"))
    assert len(_do_termo(livro, date(2026, 2, 28))) == 1


def test_ta_6d_sem_posicao_vendida_no_fim_do_pregao_ou_com_a_data_da_b3_nao_avisa() -> None:
    """O termo liquida, no mínimo, no dia seguinte: a recompra à vista no próprio pregão já fechou a
    posição. Com a liquidação na B3 a data é certa. Antes do vencimento não há data usada."""
    recomprada = _ta_6()
    recomprada.nota(date(2026, 2, 10), recomprada.op("C", "AAAA3", 500, "33"))
    assert _do_termo(recomprada) == []
    assert _do_termo(_ta_6(marca={})) == []
    assert _do_termo(_ta_6(), date(2026, 4, 12)) == []
    comprada = _ta_6()
    comprada.nota(date(2026, 1, 5), comprada.op("C", "AAAA3", 500, "30"))
    assert _do_termo(comprada) == []


def test_ta_6e_um_aviso_por_contrato_com_o_do_servico_e_com_varios_negocios() -> None:
    """Dois negócios (300 a 31,00 e 200 a 31,10): 17.500,00 - 15.540,00 = 1.960,00, um aviso. Se o
    serviço já avisou, a consequência entra no mesmo aviso. Com venda à vista no prazo do contrato
    que deixa a posição vendida, vale só o aviso mais forte."""
    [aviso] = _do_termo(_ta_6((300, "31"), (200, "31.10")))
    assert "o resultado de R$ 1.960,00 ficou em 04/2026" in aviso
    nao_achou = "Termo: o COIR não encontrou (aviso do serviço)."
    [aviso] = _do_termo(_ta_6(marca={"sem_b3": True, "aviso": nao_achou}))
    assert aviso.startswith("Termo: o COIR não encontrou (aviso do serviço). A posição já estava")
    assert "R$ 1.980,00 ficou em 04/2026" in aviso
    livro = _ta_6(marca=SEM_B3)
    livro.nota(date(2026, 3, 10), livro.op("V", "AAAA3", 100, "36"))
    [aviso] = _do_termo(livro)
    assert "a venda de AAAA3 em 10/03/2026 deixou a posição vendida (-600)" in aviso


def test_ta_6f_so_avisa_o_contrato_que_fechou_a_posicao_ou_que_viria_antes_de_outra_compra() -> (
    None
):
    """Dois contratos de 500: o de 10/02 (vence em 13/04) fecha a posição, e o resultado é dele; o
    de 11/02 (vence em 04/05) só entra na carteira, mas, se tivesse liquidado antes, fecharia ele a
    posição. São dois contratos e dois avisos, e nenhum diz que o resultado foi de R$ 0,00."""
    livro = _ta_6()
    outro = livro.op("C", "AAAA3", 500, "32", mercado=TERMO, liquidacao=date(2026, 5, 4))
    livro.nota(date(2026, 2, 11), outro.model_copy(update={"sem_b3": True}))
    primeiro, segundo = _do_termo(livro, date(2026, 5, 31))
    assert "10/02/2026" in primeiro and "R$ 1.980,00 ficou em 04/2026" in primeiro
    assert "11/02/2026" in segundo and "Houve outra compra antes da liquidação" in segundo


def test_ta_6g_parte_que_a_b3_mostra_ja_fechou_a_posicao_nao_avisa() -> None:
    """Contrato de 800: a B3 mostra 500 em 10/03, que fecham a posição vendida. A data das outras
    300, sem a linha da B3, não muda resultado nenhum."""
    livro = Livro()
    livro.nota(date(2026, 2, 2), livro.op("V", "AAAA3", 500, "35"))
    parte = livro.op("C", "AAAA3", 500, "31", mercado=TERMO, liquidacao=date(2026, 3, 10))
    resto = parte.model_copy(update={"quantidade": D(300), "total": D(9300), "sem_b3": True,
                                     "liquidacao_termo": date(2026, 4, 13)})  # fmt: skip
    livro.nota(date(2026, 2, 10), parte, resto)
    ap = livro.apurar(date(2026, 4, 30))
    assert categoria(ap, 2026, 3, Categoria.COMUM).resultado == D(2000)
    assert _do_termo(livro) == []


def test_ta_6h_grupamento_no_prazo_nao_e_compra() -> None:
    """Grupamento de 10 para 1 no prazo do contrato: a posição vendida passa de -500 para -50. O
    evento não fechou nada; quem fecha é o termo, e o aviso é o simples."""
    livro = _ta_6((50, "310"))
    livro.evento(date(2026, 3, 10), "AAAA3", TipoEvento.GRUPAMENTO, "C", "450")
    [aviso] = _do_termo(livro)
    assert "Houve outra compra" not in aviso and "ficou em 04/2026" in aviso


def test_ta_6i_primeira_data_possivel_e_o_dia_util_seguinte() -> None:
    """Pregão na sexta-feira 30/01/2026 e vencimento em 19/02: a liquidação mais cedo possível é
    segunda-feira, 02/02. Todas as datas são de fevereiro: não avisa. De quinta-feira, 29/01, a
    liquidação podia ser de janeiro: avisa."""
    for pregao, avisos in ((date(2026, 1, 30), 0), (date(2026, 1, 29), 1)):
        livro = Livro()
        livro.nota(date(2026, 1, 5), livro.op("V", "AAAA3", 500, "35"))
        termo = livro.op("C", "AAAA3", 500, "31", mercado=TERMO, liquidacao=date(2026, 2, 19))
        livro.nota(pregao, termo.model_copy(update={"sem_b3": True}))
        assert len(_do_termo(livro, date(2026, 2, 28))) == avisos
