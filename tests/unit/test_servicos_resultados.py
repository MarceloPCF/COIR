"""Tela Resultados: só soma o que a apuração já calculou (nenhuma regra fiscal nova). Números
conferidos à mão; a igualdade com a Apuração mensal é testada com o motor de verdade."""

from datetime import date, datetime
from decimal import Decimal as D
from pathlib import Path

import pytest

from coir.domain.fiscal import (
    Apuracao,
    AtivoIsolado,
    Categoria,
    Grupo,
    MesApurado,
    Movimento,
    ResultadoCategoria,
    TipoAtivo,
)
from coir.servicos import resultados as r
from coir.servicos.estado import Estado
from tools.banco_demo import criar

Z = D(0)
COMUM, DT, FII = Categoria.COMUM, Categoria.DAY_TRADE, Categoria.FII


def _mov(dia: date, ticker: str, resultado: str, *, categoria: Categoria = COMUM,
         grupo: Grupo = Grupo.A_VISTA, tipo: TipoAtivo = TipoAtivo.ACAO, custos: str = "0",
         origem: str = "op:1", corretora: str | None = "XP",
         titular: int = 1) -> Movimento:  # fmt: skip
    return Movimento(
        data=dia, titular=titular, conta=1, corretora=corretora, ativo=1, ticker=ticker,
        origem=origem, regra="", categoria=categoria, grupo=grupo, tipo=tipo, cv="V",
        quantidade=D(100), valor=Z, custos=D(custos), resultado=D(resultado), quantidade_apos=Z,
        custo_apos=Z,
    )  # fmt: skip


def _mes(ano: int, mes: int, comum: str, isento: str = "0", dt: str = "0") -> MesApurado:
    def cat(c: Categoria, valor: str, isento: str = "0") -> ResultadoCategoria:
        return ResultadoCategoria(categoria=c, por_grupo={}, resultado=D(valor), isento=D(isento),
                                  aliquota=D("0.15"))  # fmt: skip

    return MesApurado(
        titular=1, ano=ano, mes=mes, categorias=(cat(COMUM, comum, isento), cat(DT, dt)), imposto=Z,
        irrf_mes=Z, irrf_saldo_anterior=Z, irrf_deduzido=Z, irrf_saldo=Z, imposto_devido=Z,
        darf_acumulado_anterior=Z, darf=Z, darf_acumulado=Z, vencimento=None,
    )  # fmt: skip


JAN, FEV, MAR = date(2026, 1, 14), date(2026, 2, 5), date(2026, 3, 18)  # quarta, quinta, quarta


def _apuracao() -> Apuracao:
    """2026: ALFA3 ganha 800,00 em janeiro (isento) e perde 300,00 em março; em 05/02, day trade de
    ALFA3 em dois negócios (-100,00 e +40,00); WINZ26 ganha 250,00 em day trade e WING26 perde 50,00
    na comum em março; ETF de renda fixa, 70,00 fora da apuração; custo lançado de 45,00 em março.
    2025: BETA4 ganha 10,00. DELT3 isolado em março/2026."""
    movimentos = (
        _mov(date(2025, 12, 1), "BETA4", "10.00"),
        _mov(JAN, "ALFA3", "800.00"),
        _mov(FEV, "ALFA3", "-100.00", categoria=DT, origem="op:2"),
        _mov(FEV, "ALFA3", "40.00", categoria=DT, origem="op:3"),
        _mov(MAR, "ALFA3", "-300.00", corretora=None),
        _mov(MAR, "WINZ26", "250.00", categoria=DT, grupo=Grupo.INDICE, tipo=TipoAtivo.FUTURO,
             custos="6.10"),
        _mov(MAR, "WING26", "-50.00", grupo=Grupo.INDICE, tipo=TipoAtivo.FUTURO, custos="4.00"),
        _mov(MAR, "RFIX11", "70.00", tipo=TipoAtivo.ETF_RF),
        _mov(date(2026, 3, 31), "", "-45.00", origem="custo:1"),
        _mov(JAN, "OUTRO3", "999.00", titular=2),
    )  # fmt: skip
    meses = (_mes(2025, 12, "10.00"), _mes(2026, 1, "0", isento="800.00"),
             _mes(2026, 2, "0", dt="-60.00"), _mes(2026, 3, "-395.00", dt="250.00"))  # fmt: skip
    isolado = AtivoIsolado(titular=1, ativo=9, ticker="DELT3", desde=MAR, motivo="falta evento",
                           meses=((2026, 3),))  # fmt: skip
    return Apuracao(movimentos=movimentos, meses=meses, exclusiva=(), irrf_anual=(),
                    isolados=(isolado,))  # fmt: skip


def test_matriz_do_ano_por_ativo_e_categoria_fecha_com_a_apuracao() -> None:
    """Total: 800 - 60 - 300 + 250 - 50 + 70 - 45 = 665,00. A Apuração soma 595,00 (800 - 60 - 395
    + 250): a diferença são os 70,00 do ETF de renda fixa, que não passam por ela."""
    res = r.periodo(_apuracao(), 1, 2026, {})
    m = r.matriz(res.itens, res.custos, por_ano=False, por_empresa=False, separar=True)
    assert m.colunas == tuple(range(1, 13))
    assert [(x.nome, x.categoria, x.valores, x.total) for x in m.linhas] == [
        ("ALFA3", "Comum", {1: D(800), 3: D(-300)}, D(500)),
        ("ALFA3", "Day trade", {2: D(-60)}, D(-60)),
        ("RFIX11", r.FORA, {3: D(70)}, D(70)),
        ("WING26", "Comum", {3: D(-50)}, D(-50)),
        ("WINZ26", "Day trade", {3: D(250)}, D(250)),
    ]
    assert m.custos is not None and m.custos.valores == {3: D(-45)}
    assert m.total.valores == {1: D(800), 2: D(-60), 3: D(-75)} and m.total.total == D(665)
    assert m.maior == D(800)
    assert (res.apurado, res.diferenca, res.confere) == (D(595), Z, True)
    assert res.pendentes == (r.Pendente("DELT3", frozenset({3})),)


def test_categorias_somadas_dao_uma_linha_por_ativo_com_o_mesmo_total() -> None:
    """ALFA3: 800 em janeiro, -60 (day trade) em fevereiro e -300 em março = 440,00."""
    res = r.periodo(_apuracao(), 1, 2026, {})
    m = r.matriz(res.itens, res.custos, por_ano=False, por_empresa=False, separar=False)
    assert [(x.nome, x.categoria, x.total) for x in m.linhas] == [
        ("ALFA3", "", D(440)), ("RFIX11", "", D(70)), ("WING26", "", D(-50)),
        ("WINZ26", "", D(250))]  # fmt: skip
    assert m.linhas[0].valores == {1: D(800), 2: D(-60), 3: D(-300)} and m.total.total == D(665)


def test_diferenca_maior_que_o_arredondamento_nao_confere() -> None:
    """Três meses: até 0,075 é arredondamento da apuração; 0,08 já não é."""
    base = _apuracao()

    def com(sobra: str) -> bool:
        extra = _mov(MAR, "ALFA3", sobra, origem="op:9")
        novo = base.model_copy(update={"movimentos": (*base.movimentos, extra)})
        return r.periodo(novo, 1, 2026, {}).confere

    assert com("0.07") and not com("0.08") and not com("-0.08")


def test_desde_o_inicio_uma_coluna_por_ano_e_por_empresa() -> None:
    """Por empresa, comum e day trade se somam (ALFA: 500 - 60 = 440) e o futuro vai pela
    mercadoria (WIN: 250 - 50 = 200)."""
    res = r.periodo(_apuracao(), 1, None, {"ALFA3": "Alfa S.A.", "BETA4": ""})
    m = r.matriz(res.itens, res.custos, por_ano=True, por_empresa=True, separar=False)
    assert m.colunas == (2025, 2026)
    assert {x.nome: x.total for x in m.linhas} == {
        "Alfa S.A.": D(440), "BETA4": D(10), "Mini-índice (WIN)": D(200),
        "RFIX11": D(70)}  # fmt: skip
    assert m.total.valores == {2025: D(10), 2026: D(665)}
    assert res.confere and res.meses == 4
    assert res.pendentes == (r.Pendente("DELT3", frozenset({2026})),)


def test_custo_lancado_antes_do_primeiro_mes_apurado_fica_fora_do_total() -> None:
    """A apuração começa na primeira nota (12/2025): o custo de 50,00 de 11/2025 não entra nela."""
    base = _apuracao()
    custo = _mov(date(2025, 11, 10), "", "-50.00", origem="custo:2")
    novo = base.model_copy(update={"movimentos": (custo, *base.movimentos)})
    for ano in (2025, None):
        res = r.periodo(novo, 1, ano, {})
        assert (res.custos_sem_mes, res.diferenca, res.confere) == (D(-50), Z, True)
    assert r.periodo(novo, 1, 2026, {}).custos_sem_mes == Z


def test_taxa_de_futuro_entra_no_valor_mas_nao_na_contagem() -> None:
    """Encerramento de +100,00 e, noutro dia, taxa de permanência de 8,00, que não conta. O
    vencimento de -30,00 conta: duas operações, uma com lucro."""
    futuro = {"grupo": Grupo.COMMODITY, "tipo": TipoAtivo.FUTURO}
    fecha = _mov(JAN, "CCMF26", "100.00", origem="nota:1", **futuro)
    taxa = _mov(FEV, "CCMPPPP", "-8.00", origem="nota:2", **futuro)
    taxa = taxa.model_copy(update={"quantidade": Z})
    po = _mov(MAR, "CCMH26", "-30.00", origem="vencimento", **futuro)
    po = po.model_copy(update={"quantidade": Z})  # vencimento conta, mesmo sem quantidade
    base = _apuracao().model_copy(update={"movimentos": (fecha, taxa, po)})
    total = r.ganhos_e_perdas(r.periodo(base, 1, 2026, {}).itens).total
    assert (total.quantos, total.com_lucro, total.liquido) == (2, 1, D(62))


def test_ano_so_com_ativo_pendente_ganha_coluna() -> None:
    res = r.periodo(_apuracao(), 1, None, {})
    pendente = r.Pendente("DELT3", frozenset({2023}))
    m = r.matriz(res.itens, (), por_ano=True, por_empresa=False, separar=False,
                 pendentes=(pendente,))  # fmt: skip
    assert m.colunas == (2023, 2024, 2025, 2026)


def test_periodo_sem_nada_nao_tem_coluna_de_ano_nem_erro() -> None:
    res = r.periodo(_apuracao(), 3, None, {})
    m = r.matriz(res.itens, res.custos, por_ano=True, por_empresa=False, separar=False)
    assert (m.colunas, m.linhas, m.custos, m.total.total, m.maior) == ((), (), None, Z, Z)
    assert res.confere and r.ganhos_e_perdas(res.itens).total.acerto == Z


def test_ganhos_e_perdas_contam_a_venda_em_varios_negocios_uma_vez() -> None:
    """Seis encerramentos em 2026 (o day trade em dois negócios é um só, de -60,00): três com lucro
    (800, 250 e 70 = 1.120,00) e três com perda (60, 300 e 50 = 410,00)."""
    g = r.ganhos_e_perdas(r.periodo(_apuracao(), 1, 2026, {}).itens)
    assert (g.total.ganhos, g.total.perdas, g.total.liquido) == (D(1120), D(-410), D(710))
    assert (g.total.quantos, g.total.com_lucro, g.total.acerto) == (6, 3, D("0.5"))
    assert [(p.nome, p.ganhos, p.perdas) for p in g.por_mercado] == [
        ("À vista", D(870), D(-360)), ("Futuros", D(250), D(-50))]  # fmt: skip
    assert [(p.nome, p.liquido) for p in g.por_dia] == [("Quarta", D(770)), ("Quinta", D(-60))]
    assert [(p.nome, p.liquido) for p in g.por_tipo] == [
        ("Ação", D(440)), ("Futuro", D(200)), ("ETF de renda fixa", D(70))]  # fmt: skip
    assert [p.nome for p in g.maiores_ganhos] == ["ALFA3", "WINZ26", "RFIX11"]
    assert [p.nome for p in g.maiores_perdas] == ["WING26"]


def test_filtros_se_somam_e_a_corretora_e_a_do_encerramento() -> None:
    itens = r.periodo(_apuracao(), 1, 2026, {}).itens
    assert {x.ativo for x in r.filtrar(itens, corretora=r.VARIAS)} == {"ALFA3"}
    assert [x.ativo for x in r.filtrar(itens, "XP", "Day trade", "Futuros")] == ["WINZ26"]
    assert r.filtrar(itens) == list(itens)


def test_futuros_somam_os_contratos_da_mercadoria() -> None:
    [win] = r.mercadorias(r.periodo(_apuracao(), 1, None, {}).itens)
    assert win.nome == "Mini-índice (WIN)"
    assert (win.day_trade, win.comum, win.custos, win.resultado) == (
        D(250), D(-50), D("10.10"), D(200))  # fmt: skip
    assert [c.nome for c in win.contratos] == ["WING26", "WINZ26"]
    assert r.nome_da_mercadoria("XYZ") == "XYZ"  # raiz sem nome cadastrado


@pytest.mark.parametrize("todos", [False, True])
def test_com_o_motor_o_total_confere_com_a_apuracao_em_todos_os_anos(
    tmp_path: Path, todos: bool
) -> None:
    estado = Estado(criar(tmp_path))
    estado.agora = lambda: datetime(2026, 10, 16, 12)
    estado.escolher_padrao(date(2026, 10, 16))
    com_resultado = 0
    for ano in estado.anos(date(2026, 10, 16)):
        estado.ano = ano
        res = estado.resultados(todos)
        assert res is not None and res.confere, (ano, res and res.diferenca)
        com_resultado += bool(res.itens)
    assert com_resultado


def test_todo_nome_e_de_mercadoria_cadastrada_e_todo_grupo_tem_mercado() -> None:
    from coir.referencias import carregar

    # contrato novo do pacote semanal aparece pela raiz até ganhar nome: não derruba o teste
    assert set(r.MERCADORIAS) <= {c.raiz for c in carregar().contratos}
    assert set(r.MERCADOS) == set(Grupo)
