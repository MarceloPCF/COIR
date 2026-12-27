"""Carteira a valor de mercado na data do relatório da B3 e painel de FIIs. Só somam o que a B3
imprimiu e o que o motor calculou: nenhuma regra fiscal. Números conferidos à mão."""

from datetime import date, datetime
from decimal import Decimal as D
from pathlib import Path
from typing import Literal

import pytest
from sqlalchemy import select

from coir.db.modelos import NotaCorretagem, Operacao
from coir.db.sessao import conectar
from coir.domain.b3 import LinhaPosicao
from coir.domain.fiscal import Apuracao, PosicaoAtivo, TipoAtivo, Visao
from coir.domain.parametros import TiposAtivo
from coir.domain.proventos import Provento, TipoProvento
from coir.servicos import fiis, valor_mercado
from coir.servicos.b3 import importar_planilhas
from coir.servicos.cadastros import adicionar_titular
from coir.servicos.estado import Estado
from coir.servicos.valor_mercado import Situacao
from tests.apoio import cpf_de_teste
from tests.unit.test_importador_b3 import CAB_ACOES, CAB_FUNDOS, CAB_OPCOES, PRECO, planilha
from tools.banco_demo import criar

DIA = date(2025, 12, 31)
AGORA = datetime(2026, 10, 19, 12, 0, 0)
TIPOS = TiposAtivo(
    tabela={"KNRI11": TipoAtivo.FII, "HGLG11": TipoAtivo.FII, "TAEE11": TipoAtivo.UNIT}
)
Origem = Literal["acao", "emprestimo", "opcao", "futuro"]


def _b3(codigo: str, qtd: str, preco: str | None, valor: str | None,
        origem: Origem = "acao") -> LinhaPosicao:  # fmt: skip
    return LinhaPosicao(data=DIA, instituicao="XP", conta="", codigo=codigo, isin="",
                        quantidade=D(qtd), origem=origem, preco=None if preco is None else D(preco),
                        valor=None if valor is None else D(valor))  # fmt: skip


def _pos(ticker: str, qtd: str, custo: str, tipo: TipoAtivo = TipoAtivo.ACAO) -> PosicaoAtivo:
    return PosicaoAtivo(titular=1, corretora=None, conta=None, ativo=1, ticker=ticker, tipo=tipo,
                        vencimento=None, quantidade=D(qtd), custo=D(custo))  # fmt: skip


def _montar(b3: list[LinhaPosicao], coir: list[PosicaoAtivo],
            a_liquidar: dict[str, D] | None = None) -> valor_mercado.CarteiraMercado:  # fmt: skip
    return valor_mercado.montar(DIA, b3, coir, a_liquidar or {}, lambda t: t, TIPOS)


def test_valor_e_a_soma_do_relatorio_e_o_resultado_compara_com_o_custo() -> None:
    """ITSA4: 1.500 + 500 emprestadas a 10,25 = 15.375 + 5.125 = 20.500; custo 18.000 -> +2.500
    (13,888...%). ITSAL110 lançada: recebeu 600, recomprar custa 350 -> +250 (41,666...%).
    Comprado 20.500, vendido -350; resultado 2.750."""
    c = _montar(
        [_b3("ITSA4", "1500", "10.25", "15375"),
         _b3("ITSA4", "500", "10.25", "5125", "emprestimo"),
         _b3("ITSAL110", "-1000", None, "-350", "opcao"),
         _b3("WINZ25", "2", None, None, "futuro")],
        [_pos("ITSA4", "2000", "18000"), _pos("ITSAL110", "-1000", "-600", TipoAtivo.OPCAO)],
    )  # fmt: skip
    itsa, opcao = c.linhas
    assert (itsa.valor, itsa.preco, itsa.resultado) == (D(20500), D("10.25"), D(2500))
    assert itsa.variacao == D(2500) / D(18000) and itsa.situacao is Situacao.CONFERE
    assert (opcao.preco, opcao.valor, opcao.resultado) == (D("0.35"), D(-350), D(250))
    assert opcao.variacao == D(250) / D(600)
    assert (c.comprado, c.vendido, c.resultado, c.futuros) == (D(20500), D(-350), D(2750), 1)
    assert c.participacao(itsa) == 1 and c.participacao(opcao) is None


def test_sem_preco_nunca_vira_zero() -> None:
    """Uma das duas linhas do ativo sem valor: o ativo todo fica sem valor, e não com metade."""
    c = _montar([_b3("VALE3", "100", "60", "6000"), _b3("VALE3", "50", None, None),
                 _b3("ITSA4", "10", "10", "100")],
                [_pos("VALE3", "150", "7000"), _pos("ITSA4", "10", "90"),
                 _pos("PETR4", "100", "3000")])  # fmt: skip
    por = {x.ticker: x for x in c.linhas}
    assert por["VALE3"].valor is None and por["VALE3"].resultado is None
    assert por["PETR4"].situacao is Situacao.SO_COIR and por["PETR4"].valor is None
    assert c.comprado == D(100) and c.resultado == D(10) and not c.sem_precos
    assert [x.ticker for x in c.linhas] == ["ITSA4", "PETR4", "VALE3"]  # sem valor por último


def test_quantidade_diferente_nao_compara_com_o_custo() -> None:
    """VALE3: 300 no COIR, 200 na B3, 100 compradas na véspera -> a liquidar. ITSA4: vendida na
    véspera, ainda na B3. PETR4: 100 x 300 sem explicação. BBAS3 só na B3."""
    c = _montar(
        [_b3("VALE3", "200", "60", "12000"), _b3("ITSA4", "50", "10", "500"),
         _b3("PETR4", "300", "30", "9000"), _b3("BBAS3", "10", "20", "200"),
         _b3("221005547", "1", None, "1000")],
        [_pos("VALE3", "300", "15000"), _pos("PETR4", "100", "2500")],
        {"VALE3": D(100), "ITSA4": D(-50)},
    )  # fmt: skip
    assert {x.ticker: x.situacao for x in c.linhas} == {
        "VALE3": Situacao.A_LIQUIDAR, "ITSA4": Situacao.A_LIQUIDAR, "PETR4": Situacao.DIFERENTE,
        "BBAS3": Situacao.SO_B3}  # fmt: skip
    assert c.comparaveis == () and c.resultado == 0
    assert c.comprado == D(21700) and c.fora == (("221005547", D(1000)),)
    assert {x.tipo for x in c.linhas} == {"Ação"}


def test_relatorio_importado_antes_dos_precos_e_reconhecido() -> None:
    assert _montar([_b3("ITSA4", "10", None, None)], [_pos("ITSA4", "10", "90")]).sem_precos
    assert not _montar([], [_pos("ITSA4", "10", "90")]).sem_precos


def test_valor_no_banco_igual_ao_do_relatorio(tmp_path: Path) -> None:
    """Banco de demonstração em 31/01/2024 (GGBR4 300, IRBRE35 600, IRBRI258 300)."""
    banco = criar(tmp_path / "demo")
    caminho = planilha(tmp_path / "relatorio-consolidado-mensal-2024-janeiro.xlsx", {
        "Posição - Ações": [[*CAB_ACOES, *PRECO],
                            ["GGBR4 - GERDAU", "Ágora Corretora de Títulos", "1", "GGBR4", "-",
                             "BRGGBRACNPR8", "PN", "ITAU", 300, 21.37, 6411]],
        "Posição - Opções": [[*CAB_OPCOES, "Valor Atualizado"],
                             ["Opção", "BANCO BTG PACTUAL S/A.", "Compra", "Opção", "IRBRE35",
                              "E35", "Comprador", 600, 1842]],
    })  # fmt: skip
    importar_planilhas(banco, [caminho], 1, AGORA)
    estado = Estado(banco)
    estado.preparar(AGORA)
    estado.titular = 1
    dia = date(2024, 1, 31)
    assert estado.datas_valor_mercado() == [dia]
    assert estado.carteira_mercado(date(2024, 1, 30)) is None
    c = estado.carteira_mercado(dia)
    assert c is not None and c.comprado == D(6411 + 1842)
    por = {x.ticker: x for x in c.linhas}
    assert por["GGBR4"].valor == D(6411) and por["GGBR4"].situacao is Situacao.CONFERE
    assert por["GGBR4"].resultado == D(6411) - por["GGBR4"].custo
    assert por["IRBRE35"].preco == D("3.07") and por["IRBRI258"].situacao is Situacao.SO_COIR
    painel = estado.painel_fiis(dia)
    assert painel is not None and len(painel.linhas) == 3 and not painel.pelo_mercado
    fundos = [p for p in estado.carteira(dia, Visao.TITULAR)[0] if p.tipo is TipoAtivo.FII]
    assert painel.custo == sum((p.custo for p in fundos), D(0)) and painel.rendimento == 0


# ----------------------------------------------------------------------------------- FIIs
def _provento(codigo: str, dia: date, liquido: str,
              tipo: TipoProvento = TipoProvento.RENDIMENTO_FII) -> Provento:  # fmt: skip
    return Provento(data=dia, titular=1, codigo=codigo, empresa=codigo, instituicao="XP", tipo=tipo,
                    quantidade=D(1), liquido=D(liquido), bruto=D(liquido), irrf=D(0), aliquota=D(0),
                    ano_declaracao=dia.year, origem="mov:1")  # fmt: skip


def _carteiras(
    custos: dict[str, list[str]], hoje: list[PosicaoAtivo]
) -> dict[date, list[PosicaoAtivo]]:
    """Custos dos fundos no fim de cada um dos 12 meses anteriores (0: fora da carteira)."""
    datas = fiis.datas(DIA)
    saida = {
        d: [_pos(t, "10", c[i], TipoAtivo.FII) for t, c in custos.items() if c[i] != "0"]
        for i, d in enumerate(datas[:-1])
    }
    return {**saida, DIA: hoje}


def test_periodo_e_datas_do_painel() -> None:
    assert fiis.periodo(date(2026, 2, 10), 3) == [(2025, 12), (2026, 1), (2026, 2)]
    assert fiis.datas(date(2026, 2, 10), 3) == [
        date(2025, 11, 30), date(2025, 12, 31), date(2026, 1, 31), date(2026, 2, 10)]  # fmt: skip


def test_rendimento_sobre_o_custo_medio() -> None:
    """KNRI11: custo 1.000 por 6 meses e 2.000 por 6 -> média 1.500; 12 x 10 = 120 -> 8%.
    HGLG11: vendido, custo 500 em 3 meses; 3 x 5 = 15 -> 3%, sem projetar para o ano. Fora: a
    amortização, o provento de unit e o pago antes do período. Peso: só o KNRI11 na carteira."""
    pagos = [_provento("KNRI11", date(2025, m, 14), "10") for m in range(1, 13)]
    pagos += [_provento("HGLG11", date(2025, m, 14), "5") for m in (1, 2, 3)]
    pagos += [_provento("KNRI11", date(2025, 5, 20), "99", TipoProvento.RESTITUICAO_CAPITAL),
              _provento("TAEE11", date(2025, 5, 20), "99", TipoProvento.DIVIDENDO),
              _provento("KNRI11", date(2024, 12, 14), "99")]  # fmt: skip
    carteiras = _carteiras(
        {"KNRI11": ["1000"] * 6 + ["2000"] * 6, "HGLG11": ["500"] * 3 + ["0"] * 9},
        [_pos("KNRI11", "20", "2000", TipoAtivo.FII), _pos("ITSA4", "10", "6000")],
    )
    p = fiis.painel(DIA, carteiras, pagos, TIPOS, lambda t: t)
    knri, hglg = p.linhas
    assert (knri.recebido, knri.custo_medio, knri.rendimento) == (D(120), D(1500), D("0.08"))
    assert (hglg.quantidade, hglg.peso, hglg.rendimento, hglg.meses_pagos) == (
        0, None, D("0.03"), 3)  # fmt: skip
    assert knri.peso == 1 and not p.pelo_mercado and p.parte_da_carteira == D("0.25")
    assert [m.custo for m in p.meses] == [D(1500)] * 3 + [D(1000)] * 3 + [D(2000)] * 6
    assert p.meses[0].recebido == D(15) and p.meses[0].rendimento == D("0.01")
    # custo médio do conjunto: (3 x 1.500 + 3 x 1.000 + 6 x 2.000) / 12 = 1.625
    assert (p.recebido, p.custo_medio) == (D(135), D(1625))


@pytest.mark.parametrize(
    ("qtd_b3", "pelo_mercado", "peso", "parte"),
    [("10", True, "0.6", "0.5"), ("9", False, "0.5", "0.2")],
)
def test_peso_pelo_mercado_so_com_todos_os_fundos_na_mesma_quantidade(
    qtd_b3: str, pelo_mercado: bool, peso: str, parte: str
) -> None:
    """Mercado: KNRI11 1.500 e HGLG11 1.000 de 5.000 -> 60% e 40%; metade da carteira. Com a B3 a
    mostrar outra quantidade, vale o custo: 1.000 e 1.000 de 10.000."""
    hoje = [_pos("KNRI11", "10", "1000", TipoAtivo.FII),
            _pos("HGLG11", "10", "1000", TipoAtivo.FII), _pos("ITSA4", "10", "8000")]  # fmt: skip
    mercado = _montar([_b3("KNRI11", qtd_b3, "150", "1500"), _b3("HGLG11", "10", "100", "1000"),
                       _b3("ITSA4", "10", "250", "2500")], hoje)  # fmt: skip
    p = fiis.painel(DIA, _carteiras({}, hoje), [], TIPOS, lambda t: t, mercado)
    por = {x.ticker: x for x in p.linhas}
    assert p.pelo_mercado is pelo_mercado and por["KNRI11"].peso == D(peso)
    assert p.parte_da_carteira == D(parte) and p.rendimento is None


def test_fundo_sem_custo_nao_infla_o_rendimento_do_conjunto() -> None:
    """KNRI11 custa 1.000 e pagou 10 (1%). HGLG11 está fora do cálculo e pagou 90: entra no
    recebido (100), não no rendimento, que daria 10%."""
    pagos = [_provento("KNRI11", date(2025, 12, 14), "10"),
             _provento("HGLG11", date(2025, 12, 14), "90")]  # fmt: skip
    hoje = [_pos("KNRI11", "10", "1000", TipoAtivo.FII)]
    carteiras = _carteiras({"KNRI11": ["1000"] * 12}, hoje)
    p = fiis.painel(DIA, carteiras, pagos, TIPOS, lambda t: t, isolados={"HGLG11"})
    assert (p.recebido, p.rendimento) == (D(100), D("0.01"))
    assert (p.meses[-1].recebido, p.meses[-1].rendimento) == (D(100), D("0.01"))
    [fora] = p.sem_custo
    assert (fora.ticker, fora.isolado, fora.quantidade, fora.rendimento) == (
        "HGLG11",
        True,
        0,
        None,
    )
    assert not p.linhas[0].isolado


def test_relatorio_sem_o_ativo_nao_pede_para_importar_de_novo() -> None:
    """Só um futuro no relatório e uma compra da véspera: nada do relatório tem preço a buscar."""
    c = _montar([_b3("WINZ25", "2", None, None, "futuro")], [_pos("VALE3", "100", "6000")],
                {"VALE3": D(100)})  # fmt: skip
    assert c.linhas[0].situacao is Situacao.A_LIQUIDAR and not c.sem_precos


def test_mesmo_codigo_em_dois_ativos_soma() -> None:
    """100 por 1.000 e 50 por 700 no mesmo código: 150 por 1.700; a B3 tem 150 a 12 = 1.800."""
    a, b = _pos("ITSA4", "100", "1000"), _pos("ITSA4", "50", "700").model_copy(update={"ativo": 2})
    [x] = _montar([_b3("ITSA4", "150", "12", "1800")], [a, b]).linhas
    assert (x.quantidade, x.custo, x.resultado) == (D(150), D(1700), D(100))


def test_no_banco_a_liquidar_outro_titular_e_fundo_pelo_mercado(tmp_path: Path) -> None:
    """No dia do pregão nada liquidou: a compra do dia fica a liquidar. O relatório do titular 2
    não aparece para o 1. Com os fundos conferindo, o peso passa a ser pelo mercado."""
    banco = criar(tmp_path / "demo")
    estado = Estado(banco)
    estado.preparar(AGORA)
    estado.titular = 1
    dia = date(2024, 1, 31)
    fundos = [p for p in estado.carteira(dia, Visao.TITULAR)[0] if p.tipo is TipoAtivo.FII]
    assert len(fundos) == 3
    with conectar(banco) as fabrica, fabrica() as s:
        pregao, comprado = s.execute(
            select(NotaCorretagem.data_pregao, Operacao.papel)
            .join(Operacao, NotaCorretagem.id == Operacao.nota_id)
            .where(Operacao.papel.in_({p.ticker for p in fundos}), Operacao.cv == "C")
            .order_by(NotaCorretagem.data_pregao).limit(1)).one()  # fmt: skip
    outro = adicionar_titular(banco, cpf_de_teste("111444777"), "Outro")
    linhas = [[p.ticker, "XP", "1", p.ticker, "-", "-", "Cotas", "X", int(p.quantidade), 100,
               int(p.quantidade) * 100] for p in fundos]  # fmt: skip
    arquivo = planilha(tmp_path / "relatorio-consolidado-mensal-2024-janeiro.xlsx",
                       {"Posição - Fundos": [CAB_FUNDOS, *linhas]})  # fmt: skip
    alheio = planilha(tmp_path / "relatorio-consolidado-anual-2023.xlsx",
                      {"Posição - Fundos": [CAB_FUNDOS, linhas[0]]})  # fmt: skip
    importar_planilhas(banco, [arquivo], 1, AGORA)
    importar_planilhas(banco, [alheio], outro, AGORA)
    estado.invalidar()
    assert estado.datas_valor_mercado() == [dia]
    painel = estado.painel_fiis(dia)
    total = sum((p.quantidade for p in fundos), D(0)) * 100
    assert painel is not None and painel.pelo_mercado and painel.valor == total
    assert {x.ticker: x.peso for x in painel.linhas} == {
        p.ticker: p.quantidade * 100 / total for p in fundos}  # fmt: skip
    c = valor_mercado.do_banco(banco, estado.refs, estado.fiscais, 1, pregao,
                               estado.carteira(pregao, Visao.TITULAR)[0])  # fmt: skip
    [linha] = [x for x in c.linhas if x.ticker == comprado]  # a primeira compra do fundo
    assert (linha.situacao, linha.quantidade_b3) == (Situacao.A_LIQUIDAR, 0)


def test_variacao_da_carteira_e_partes_da_rosca() -> None:
    """ITSA4 +2.500 sobre 18.000 e a opção lançada +250 sobre 600: 2.750 / 18.600. O ativo com
    quantidade diferente entra no valor (9.000 de 29.500), mas não na variação."""
    c = _montar(
        [_b3("ITSA4", "2000", "10.25", "20500"), _b3("ITSAL110", "-1000", None, "-350", "opcao"),
         _b3("PETR4", "300", "30", "9000"), _b3("VALE3", "10", None, None)],
        [_pos("ITSA4", "2000", "18000"), _pos("ITSAL110", "-1000", "-600", TipoAtivo.OPCAO),
         _pos("PETR4", "100", "2500"), _pos("VALE3", "10", "600")],
    )  # fmt: skip
    assert c.variacao == D(2750) / D(18600)
    d = c.distribuicao
    assert [(f.nome, f.valor, f.fracao) for f in d.fatias] == [
        ("ITSA4", D(20500), D(20500) / D(29500)),
        ("PETR4", D(9000), D(9000) / D(29500)),
    ]  # fmt: skip
    assert d.total == D(29500)
    vazia = _montar([], [_pos("VALE3", "10", "600")])
    assert vazia.variacao is None and vazia.distribuicao.fatias == []
    # o custo do rodapé é o dos ativos somados no valor: sem VALE3 (sem preço) nem a vendida
    assert c.custo_comprado == D(20500) and c.tem_valor and not vazia.tem_valor


def test_total_com_ativo_que_vale_zero_e_com_so_a_vendida_com_preco() -> None:
    """Opção comprada por 300 que vale 0,00 é perda de 300, e o custo dela entra no total. Com
    preço só na vendida, o total das compradas é desconhecido."""
    acao, opcao = _pos("ITSA4", "100", "1000"), _pos("ITSAA100", "100", "300")
    c = _montar([_b3("ITSA4", "100", "12", "1200"), _b3("ITSAA100", "100", "0", "0")],
                [acao, opcao])  # fmt: skip
    assert (c.comprado, c.custo_comprado, c.resultado) == (D(1200), D(1300), D(-100))
    vendida, sem_preco = _pos("ITSAA100", "-100", "-300"), _b3("ITSA4", "100", None, None)
    b3 = _b3("ITSAA100", "-100", "2", "-200")
    assert not _montar([sem_preco, b3], [acao, vendida]).tem_valor
    assert _montar([b3], [vendida]).tem_valor


def test_so_fundo_isolado_nao_tem_custo_zero() -> None:
    p = fiis.painel(DIA, _carteiras({}, []), [], TIPOS, lambda t: t, isolados={"HGLG11"})
    assert [x.ticker for x in p.linhas] == ["HGLG11"] and not p.tem_custo


def test_fundo_isolado_aparece_mesmo_sem_ter_pago() -> None:
    """HGLG11 falta evento e não pagou: some da carteira, mas não da lista. A ação isolada não é da
    aba. Com relatório sem preço, o painel diz que há relatório."""
    hoje = [_pos("KNRI11", "10", "1000", TipoAtivo.FII)]
    carteiras = _carteiras({"KNRI11": ["1000"] * 12}, hoje)
    mercado = _montar([_b3("KNRI11", "10", None, None)], hoje)
    p = fiis.painel(DIA, carteiras, [], TIPOS, lambda t: t, mercado, isolados={"HGLG11", "VALE3"})
    assert [(x.ticker, x.isolado, x.quantidade) for x in p.linhas] == [
        ("KNRI11", False, D(10)), ("HGLG11", True, D(0))]  # fmt: skip
    assert p.com_relatorio and not p.pelo_mercado and p.sem_custo == ()


def test_trocar_o_titular_no_meio_do_calculo_nao_mistura_cpfs(tmp_path: Path) -> None:
    """O titular 2 tem o relatório de 31/01/2024 e o 1 não: trocar para o 2 durante o cálculo do 1
    deixava, guardado, o painel do 1 com o mercado do 2."""
    banco = criar(tmp_path / "demo")
    outro = adicionar_titular(banco, cpf_de_teste("111444777"), "Outro")
    dia = date(2024, 1, 31)
    linhas = [[t, "XP", "1", t, "-", "-", "Cotas", "X", q, 100, q * 100]
              for t, q in (("BCFF11", 10), ("BRCR11", 3), ("HGBS11", 4))]  # fmt: skip
    arquivo = planilha(tmp_path / "relatorio-consolidado-mensal-2024-janeiro.xlsx",
                       {"Posição - Fundos": [CAB_FUNDOS, *linhas]})  # fmt: skip
    importar_planilhas(banco, [arquivo], outro, AGORA)
    estado = Estado(banco)
    estado.preparar(AGORA)
    estado.titular = 1
    apuracao = estado.apuracao

    def troca_no_meio(ate: date) -> Apuracao:
        estado.titular = outro
        return apuracao(ate)

    estado.apuracao = troca_no_meio  # type: ignore[method-assign]
    p = estado.painel_fiis(dia)
    assert estado.titular == outro and p is not None
    assert len(p.linhas) == 3 and not p.com_relatorio and p.valor is None
