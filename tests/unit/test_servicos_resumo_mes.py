"""Resumo do mês e proventos por ativo: só somam o que está nas notas, nos proventos e na apuração
(nenhuma regra fiscal nova). Números conferidos à mão."""

from dataclasses import replace
from datetime import date, datetime
from decimal import Decimal as D
from pathlib import Path

import pytest
from sqlalchemy import select

from coir import referencias
from coir.db.modelos import NotaCusto
from coir.db.sessao import conectar
from coir.domain.fiscal import Categoria, OutroCusto
from coir.domain.nota import ROTULO_AJUSTE, CategoriaCusto, Segmento
from coir.domain.proventos import Provento, TipoProvento
from coir.servicos import nota_manual as nm
from coir.servicos import notas, outros_custos, painel, resumo_mes
from coir.servicos.b3 import importar_planilhas
from coir.servicos.cadastros import adicionar_titular
from coir.servicos.estado import Estado
from coir.servicos.proventos_por_ativo import por_ativo
from tests.apoio import cpf_de_teste
from tests.unit.test_importador_b3 import CAB_MOV, XP, planilha
from tools.banco_demo import criar

AGORA = datetime(2026, 10, 16, 12)
REFS = referencias.carregar(None)
FISCAIS = referencias.carregar_fiscais(None)
C = CategoriaCusto
Z = D(0)


@pytest.fixture(scope="module")
def demo(tmp_path_factory: pytest.TempPathFactory) -> Path:
    return criar(tmp_path_factory.mktemp("demo-resumo-mes"))


def _estado(banco: Path) -> Estado:
    estado = Estado(banco)
    estado.agora = lambda: AGORA
    estado.escolher_padrao(AGORA.date())
    return estado


def test_custos_do_mes_sao_a_soma_das_notas(demo: Path) -> None:
    """Critério da sessão: em cada mês, as taxas somam os custos das notas (Bovespa e BM&F), e a
    conta fecha com o líquido impresso; a diferença é só o IRRF que a corretora não descontou."""
    estado = _estado(demo)
    meses = estado.resumo_meses(todos_os_anos=True)
    todas = notas.listar(demo, estado.titular, None)
    assert {n.segmento for n in todas} == {"bovespa", "bmf"}
    com_notas = {(m.ano, m.mes) for m in meses if m.notas.notas}
    assert com_notas == {(n.data.year, n.data.month) for n in todas}
    for m in meses:
        assert sum((valor for _, valor in m.parcelas), Z) == m.liquido
        do_mes = [n for n in todas if (n.data.year, n.data.month) == (m.ano, m.mes)]
        x = m.notas
        assert x.notas == len(do_mes)
        assert x.total_custos == sum((n.custos for n in do_mes), Z)
        assert x.irrf + x.irrf_day_trade == sum((n.irrf for n in do_mes), Z)
        assert x.liquido == sum((n.liquido for n in do_mes), Z)
        assert 0 <= x.irrf_fora <= x.irrf + x.irrf_day_trade
    apurados = [m for m in estado.apuracao(AGORA.date()).meses if m.titular == estado.titular]
    total = sum((m.total for m in painel.evolucao(apurados)), Z)
    assert sum((m.resultado or Z for m in meses), Z) == total


def test_o_ano_e_o_trecho_dele_no_periodo_inteiro(demo: Path) -> None:
    """E a soma dos anos é a dos meses, inclusive taxa por taxa."""
    estado = _estado(demo)
    estado.ano = 2024
    do_ano = estado.resumo_meses()
    todos = estado.resumo_meses(todos_os_anos=True)
    assert do_ano and do_ano == [m for m in todos if m.ano == 2024]
    anos = resumo_mes.por_ano(todos)
    assert [x.ano for x in anos] == sorted({m.ano for m in todos})
    assert replace(resumo_mes.somar(anos), ano=0) == resumo_mes.somar(todos)
    [de_2024] = [x for x in anos if x.ano == 2024]
    assert de_2024.liquido == sum((m.liquido for m in do_ano), Z)
    assert de_2024.notas.total_custos == sum((m.notas.total_custos for m in do_ano), Z)
    assert de_2024.notas.irrf_fora == sum((m.notas.irrf_fora for m in do_ano), Z)


def _gravar(banco: Path, nota: nm.NotaManual) -> None:
    nm.gravar(banco, 1, nota, REFS, FISCAIS, AGORA)


def test_resumo_do_mes_conferido_a_mao(tmp_path: Path) -> None:
    """Janeiro de 2026, em três notas:

    - 14/01: compra de 100 PETR4 a 30,00 = 3.000,00; custos 0,75 + 0,15 + 4,90 + 0,25 (ISS) = 6,05;
      líquido -3.006,05.
    - 20/01: venda de 50 PETR4 a 32,00 = 1.600,00 e compra a termo de 100 VALE3 a 60,00 = 6.000,00,
      que não entra no líquido; custos 0,40 + 4,90 = 5,30; líquido 1.594,70.
    - 21/01: mini-índice em day trade, 60,00 + 40,00 = 100,00; custos 0,50 e ISS 0,10; IRRF de day
      trade 0,99; líquido 98,41.

    Custos: 6,05 + 5,30 + 0,60 = 11,95. Líquido das notas: -3.006,05 + 1.594,70 + 98,41 = -1.312,94.
    Com o dividendo de 50,00 e os 12,00 de custo lançado à mão: -1.274,94."""
    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    estado.escolher_padrao(AGORA.date())
    conta = {"conta_id": None, "corretora": "XP", "conta": "123"}
    _gravar(estado.banco, nm.NotaManual(
        data=date(2026, 1, 14), numero="1", segmento=Segmento.BOVESPA,
        bovespa=(nm.LinhaBovespa("C", "VISTA", "PETR4", D(100), D(30)),),
        custos={C.LIQUIDACAO: D("0.75"), C.EMOLUMENTOS: D("0.15"), C.CORRETAGEM: D("4.90"),
                C.IMPOSTOS: D("0.25")}, **conta))  # fmt: skip
    _gravar(estado.banco, nm.NotaManual(
        data=date(2026, 1, 20), numero="2", segmento=Segmento.BOVESPA,
        bovespa=(nm.LinhaBovespa("V", "VISTA", "PETR4", D(50), D(32)),
                 nm.LinhaBovespa("C", "TERMO", "VALE3", D(100), D(60), "30")),
        custos={C.LIQUIDACAO: D("0.40"), C.CORRETAGEM: D("4.90")}, **conta))  # fmt: skip
    venc = date(2026, 2, 18)
    _gravar(estado.banco, nm.NotaManual(
        data=date(2026, 1, 21), numero="3", segmento=Segmento.BMF,
        bmf=(nm.LinhaBMF("C", "WING26", venc, D(1), D(130000), D(60), "DAY TRADE"),
             nm.LinhaBMF("V", "WING26", venc, D(1), D(130500), D(40), "DAY TRADE")),
        custos={C.TAXAS_BMF: D("0.50"), C.IMPOSTOS: D("0.10")}, irrf_day_trade=D("0.99"),
        **conta))  # fmt: skip
    outros_custos.gravar(estado.banco, 1, 2026, 1, Categoria.COMUM, D(12), "aluguel")
    arquivo = planilha(tmp_path / "movimentacao-2026.xlsx", {"Movimentação": [
        CAB_MOV,
        ["Credito", "15/01/2026", "Dividendo", "PETR4 - PETROLEO", XP, 100, "0,5", "50,00"],
        ["Credito", "10/03/2026", "Dividendo", "PETR4 - PETROLEO", XP, 50, "0,2", "10,00"],
    ]})  # fmt: skip
    importar_planilhas(estado.banco, [arquivo], 1, AGORA)
    estado.ano = 2026

    janeiro, marco = [m for m in estado.resumo_meses() if m.notas.notas or m.proventos]
    n = janeiro.notas
    assert (n.notas, n.compras, n.vendas, n.termo_compras, n.termo_vendas, n.futuros) == (
        3, D(3000), D(1600), D(6000), Z, D(100))  # fmt: skip
    assert dict(n.custos) == {
        "Taxa de liquidação": D("1.15"), "Emolumentos": D("0.15"), "Corretagem": D("9.80"),
        "Impostos (ISS)": D("0.35"), "Taxas BM&F (emol + f.gar)": D("0.50")}  # fmt: skip
    assert (n.total_custos, n.irrf, n.irrf_day_trade, n.irrf_fora) == (D("11.95"), Z, D("0.99"), Z)
    assert (n.liquido, janeiro.liquido) == (D("-1312.94"), D("-1274.94"))
    assert janeiro.parcelas == [
        ("Vendas", D(1600)), ("Compras", D(-3000)), ("Futuros (ajustes e day trade)", D(100)),
        ("Custos das notas", D("-11.95")), ("IRRF das notas", D("-0.99")),
        ("Outros custos lançados", D(-12)), ("Proventos", D(50)),
    ]  # fmt: skip
    assert janeiro.volume == D(10600)
    assert janeiro.proventos == {TipoProvento.DIVIDENDO: D(50)}
    # março só tem o provento, e não some por não ter nota
    assert (marco.mes, marco.notas.notas, marco.liquido) == (3, 0, D(10))

    # o que se grava depois aparece na leitura seguinte (nada fica guardado do cálculo anterior)
    outros_custos.gravar(estado.banco, 1, 2026, 3, Categoria.COMUM, D(4), "aluguel")
    assert estado.resumo_meses()[-1].liquido == D(6)
    # e o segundo titular não vê nada do primeiro
    outro = adicionar_titular(estado.banco, cpf_de_teste("111444777"), "Outro")
    assert resumo_mes.das_notas(estado.banco, outro) == {}
    estado.titular = outro
    assert estado.resumo_meses(todos_os_anos=True) == []
    assert estado.proventos_por_ativo(todos_os_anos=True).linhas == ()


def test_irrf_que_a_corretora_nao_desconta_aparece_a_parte() -> None:
    """Vendas de 20.000,00 com custos de 10,00 e IRRF de 1,00 fora do líquido: 19.990,00."""
    n = resumo_mes.NotasDoMes(1, Z, D(20000), Z, Z, Z, {"Corretagem": D(10)}, D(1), Z, D(19990))
    assert n.irrf_fora == D(1)
    mes = resumo_mes.ResumoMes(2026, 1, n, Z, {}, Z, None, False)
    assert mes.parcelas == [("Vendas", D(20000)), ("Compras", Z), ("Custos das notas", D(-10)),
                            ("IRRF das notas", D(-1)),
                            ("IRRF que a corretora não descontou", D(1))]  # fmt: skip
    assert mes.liquido == D(19990)


def _prov(codigo: str, ano: int, liquido: str, tipo: TipoProvento = TipoProvento.DIVIDENDO,
          dia: date | None = None, origem: str = "mov:1") -> Provento:  # fmt: skip
    return Provento(
        data=dia or date(ano, 5, 10), titular=1, codigo=codigo, empresa=codigo, instituicao="XP",
        tipo=tipo, quantidade=D(1), liquido=D(liquido), bruto=D(liquido), irrf=Z, aliquota=Z,
        ano_declaracao=ano, origem=origem,
    )  # fmt: skip


def test_capital_devolvido_e_dividendo_em_bens_no_mes() -> None:
    """Devolução de capital é dinheiro, mas não provento; dividendo em ações não é dinheiro."""
    dia = date(2026, 5, 10)
    lista = [_prov("AAAA3", 2026, "30.00"), _prov("BBBB3", 2026, "7.00", origem="evento:4"),
             _prov("AAAA3", 2026, "100.00", TipoProvento.RESTITUICAO_CAPITAL),
             _prov("AAAA3", 2026, "9.00", dia=date(2026, 5, 20))]  # fmt: skip
    [maio] = resumo_mes.meses({}, lista, [], [], dia)  # o de 20/05 ainda não foi pago
    assert (maio.total_proventos, maio.capital, maio.liquido) == (D(30), D(100), D(130))
    assert sum((valor for _, valor in maio.parcelas), Z) == maio.liquido
    assert maio.resultado is None and maio.notas is resumo_mes.SEM_NOTAS


def test_proventos_por_ativo_em_varios_anos() -> None:
    """AAAA3 virou NOVA3: 60 + 40 = 100 (80%); BBBB4: 25 (20%). O JCP pago em janeiro de 2026 e
    creditado em 2025 conta em 2025. A devolução de capital fica de fora."""
    jcp = _prov("AAAA3", 2025, "60.00", TipoProvento.JCP, date(2026, 1, 8))
    lista = [
        jcp, _prov("NOVA3", 2026, "40.00"), _prov("BBBB4", 2023, "25.00"),
        _prov("BBBB4", 2026, "500.00", TipoProvento.RESTITUICAO_CAPITAL),
    ]  # fmt: skip
    r = por_ativo(lista, lambda c: "NOVA3" if c == "AAAA3" else c)
    assert r.anos == (2023, 2024, 2025, 2026) and r.total == D(125)
    assert [(x.ativo, x.pagamentos, x.total, x.participacao) for x in r.linhas] == [
        ("NOVA3", 2, D(100), D("0.8")), ("BBBB4", 1, D(25), D("0.2"))]  # fmt: skip
    assert r.linhas[0].por_ano == {2025: D(60), 2026: D(40)}
    assert r.linhas[0].por_tipo == {TipoProvento.JCP: D(60), TipoProvento.DIVIDENDO: D(40)}
    assert r.por_ano == {2023: D(25), 2025: D(60), 2026: D(40)}
    so_2026 = por_ativo(lista, lambda c: c, 2026)
    assert [(x.ativo, x.total) for x in so_2026.linhas] == [("NOVA3", D(40))]
    assert por_ativo([], lambda c: c).linhas == ()


def test_lista_de_notas_traz_os_ativos_inclusive_o_futuro_so_com_ajuste(tmp_path: Path) -> None:
    """A nota de futuros só com o ajuste do dia não tem operação: sem os contratos dela, o filtro
    por ativo a esconderia calado."""
    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    venc = date(2026, 2, 18)
    for numero, dia, linha in (
        ("1", 14, nm.LinhaBMF("C", "WING26", venc, D(1), D(130000), D(20))),
        ("2", 15, nm.LinhaBMF("C", "WING26", venc, D(1), D(130200), D(20), "AJUPOS")),
    ):
        _gravar(estado.banco, nm.NotaManual(
            conta_id=None, corretora="XP", conta="123", data=date(2026, 1, dia), numero=numero,
            segmento=Segmento.BMF, bmf=(linha,)))  # fmt: skip
    lista = notas.listar(estado.banco, 1, 2026)
    assert [(n.numero, n.ativos) for n in lista] == [
        ("2", frozenset({"WING26"})), ("1", frozenset({"WING26"}))]  # fmt: skip
    # no resumo, o ajuste das duas: 20,00 + 20,00
    assert resumo_mes.das_notas(estado.banco, 1)[2026, 1].futuros == D(40)


def test_lista_de_notas_acha_a_opcao_pelo_codigo_atual_da_acao(demo: Path) -> None:
    """Quem negociou só opções de uma ação que depois trocou de código acha a nota pelos dois."""
    novo = {"BBAS3": "NOVA3"}
    lista = notas.listar(demo, 1, 2023, lambda c: novo.get(c, c))
    [nota] = [n for n in lista if "BBASN380" in n.ativos]
    assert {"BBAS3", "NOVA3"} <= nota.ativos


def test_ajuste_de_arredondamento_tem_linha_propria_nos_custos(tmp_path: Path) -> None:
    """Compra de 1.000,00 com taxas de 0,40 e ajuste de -0,01: custos de 0,39."""
    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    _gravar(estado.banco, nm.NotaManual(
        conta_id=None, corretora="XP", conta="123", data=date(2026, 1, 14), numero="1",
        segmento=Segmento.BOVESPA, custos={C.LIQUIDACAO: D("0.39")},
        bovespa=(nm.LinhaBovespa("C", "VISTA", "PETR4", D(100), D(10)),)))  # fmt: skip
    with conectar(estado.banco) as fabrica, fabrica.begin() as s:
        taxa = s.scalars(select(NotaCusto)).one()
        taxa.valor = D("0.40")
        s.add(NotaCusto(nota_id=taxa.nota_id, ordem=9, categoria=C.OUTROS.value, grupo="",
                        rotulo=ROTULO_AJUSTE, valor=D("-0.01")))  # fmt: skip
    n = resumo_mes.das_notas(estado.banco, 1)[2026, 1]
    assert dict(n.custos) == {"Taxa de liquidação": D("0.40"), ROTULO_AJUSTE: D("-0.01")}
    assert n.total_custos == D("0.39") and n.irrf_fora == Z


def test_mes_com_ativo_fora_do_calculo_fica_provisorio(demo: Path) -> None:
    """As notas do ativo isolado entram na soma, mas o resultado dele não: a tela precisa avisar."""
    estado = _estado(demo)
    mes = next(m for m in estado.apuracao(AGORA.date()).meses if m.titular == estado.titular
               and (m.ano, m.mes) == (2024, 1))  # fmt: skip
    lancado = [OutroCusto(id=1, titular=1, ano=2024, mes=1, categoria=Categoria.COMUM, valor=D(1))]
    for incompletos in ((), ("AAAA3",)):
        apurado = mes.model_copy(update={"incompletos": incompletos, "dependentes": ()})
        [r] = resumo_mes.meses({}, [], lancado, [apurado], AGORA.date(), 2024)
        assert r.provisorio is bool(incompletos)
