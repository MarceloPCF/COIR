"""Dados dos gráficos: o resultado realizado mês a mês com o acumulado (Painel) e a distribuição
da carteira pelo custo de aquisição (Carteira). Só somam o que a apuração e a carteira já
calcularam: nenhuma regra fiscal nova, e nada de cotação de mercado. Números conferidos à mão."""

from datetime import date
from decimal import Decimal as D

from coir.domain.fiscal import Categoria, MesApurado, ResultadoCategoria
from coir.servicos import painel
from coir.servicos.carteira import Agrupamento, LinhaPosicao, distribuicao, tickers_com_setor

Z = D(0)


def _cat(c: Categoria, resultado: str, isento: str = "0") -> ResultadoCategoria:
    return ResultadoCategoria(categoria=c, por_grupo={}, resultado=D(resultado), isento=D(isento),
                              aliquota=D("0.15"))  # fmt: skip


def _mes(ano: int, mes: int, *cats: ResultadoCategoria, pme: str = "0") -> MesApurado:
    liquido = D(pme)
    return MesApurado(
        titular=1, ano=ano, mes=mes, categorias=cats, imposto=Z, irrf_mes=Z,
        irrf_saldo_anterior=Z, irrf_deduzido=Z, irrf_saldo=Z, imposto_devido=Z,
        darf_acumulado_anterior=Z, darf=Z, darf_acumulado=Z, vencimento=None,
        isento_pme=max(liquido, Z), perda_pme=min(liquido, Z),
    )  # fmt: skip


def test_evolucao_soma_categorias_isento_e_acumula() -> None:
    """Dezembro/2025: comum -500,00 (prejuízo), isento 1.200,00, DT 300,00, FII 0 -> 1.000,00.
    Janeiro/2026: só o mês sem categorias (nada operado) -> 0, acumulado segue 1.000,00.
    Fevereiro/2026: comum 250,00, DT -400,00, FII 80,50, PME com perda de 30,00 (não compensa
    nada, mas é resultado realizado) -> 250 - 30 - 400 + 80,50 = -99,50; acumulado 900,50."""
    meses = [
        _mes(
            2025,
            12,
            _cat(Categoria.COMUM, "-500.00", isento="1200.00"),
            _cat(Categoria.DAY_TRADE, "300.00"),
            _cat(Categoria.FII, "0"),
        ),
        _mes(2026, 1),
        _mes(
            2026,
            2,
            _cat(Categoria.COMUM, "250.00"),
            _cat(Categoria.DAY_TRADE, "-400.00"),
            _cat(Categoria.FII, "80.50"),
            pme="-30.00",
        ),
    ]
    dez, jan, fev = painel.evolucao(meses)
    assert (dez.ano, dez.mes) == (2025, 12)
    assert (dez.comum, dez.isento, dez.day_trade, dez.fii) == (D("-500"), D("1200"), D(300), Z)
    assert dez.total == dez.acumulado == D("1000.00")
    assert (jan.total, jan.acumulado) == (Z, D("1000.00"))
    assert (fev.comum, fev.isento, fev.day_trade, fev.fii) == (D(250), D(-30), D(-400), D("80.5"))
    assert fev.total == D("-99.50") and fev.acumulado == D("900.50")


def test_evolucao_isento_de_pme_entra_no_isento() -> None:
    """Ganho isento de ações 100,00 + ganho de PME 45,25 = isento 145,25 no mês."""
    [m] = painel.evolucao([_mes(2026, 3, _cat(Categoria.COMUM, "0", isento="100.00"),
                                pme="45.25")])  # fmt: skip
    assert m.isento == D("145.25") and m.total == m.acumulado == D("145.25")
    assert painel.evolucao([]) == []


def _pos(ticker: str, tipo: str, qtd: str, custo: str, corretora: str = "",
         liquidacao: date | None = None) -> LinhaPosicao:  # fmt: skip
    return LinhaPosicao(ativo=0, ticker=ticker, tipo=tipo, corretora=corretora, conta=None,
                        numero_conta="", vencimento=None, quantidade=D(qtd), pm=Z, custo=D(custo),
                        liquidacao=liquidacao)  # fmt: skip


CARTEIRA = [
    _pos("PETR4", "Ação", "100", "3000.00", "XP"),
    _pos("PETR4", "Ação", "50", "1500.00", "BTG"),  # visão por corretora: soma no ativo
    _pos("MXRF11", "FII/Fiagro", "500", "5000.00", "XP"),
    _pos("BOVA11", "ETF", "10", "500.00", "BTG"),
    _pos("VALEQ550", "Opção", "-1000", "-250.00", "XP"),  # lançada: receita, fica fora
    _pos("ITUB4", "Ação", "-100", "-3000.00", "XP"),  # vendida a descoberto: fica fora
    _pos(
        "BBAS3",
        "Termo · liquida em 05/01/2027",
        "100",
        "2500.00",
        "XP",
        liquidacao=date(2027, 1, 5),
    ),  # termo a liquidar: fica fora
]


def test_distribuicao_por_ativo_tipo_e_corretora() -> None:
    """Entram PETR4 4.500,00 (3.000 + 1.500), MXRF11 5.000,00 e BOVA11 500,00 = 10.000,00."""
    d = distribuicao(CARTEIRA, Agrupamento.ATIVO)
    assert [(f.nome, f.custo, f.fracao) for f in d.fatias] == [
        ("MXRF11", D("5000.00"), D("0.5")),
        ("PETR4", D("4500.00"), D("0.45")),
        ("BOVA11", D("500.00"), D("0.05")),
    ]
    assert (d.total, d.vendidas, d.termos) == (D("10000.00"), 2, 1)
    por_tipo = distribuicao(CARTEIRA, Agrupamento.TIPO)
    assert [(f.nome, f.custo) for f in por_tipo.fatias] == [
        ("FII/Fiagro", D("5000.00")), ("Ação", D("4500.00")), ("ETF", D("500.00"))]  # fmt: skip
    # XP: 3.000 + 5.000 = 8.000,00 (80%); BTG: 1.500 + 500 = 2.000,00 (20%)
    por_corretora = distribuicao(CARTEIRA, Agrupamento.CORRETORA)
    assert [(f.nome, f.custo, f.fracao) for f in por_corretora.fatias] == [
        ("XP", D("8000.00"), D("0.8")), ("BTG", D("2000.00"), D("0.2"))]  # fmt: skip


def test_distribuicao_junta_os_menores_em_outros() -> None:
    """Quatro ativos com máximo de 2: A 400 e B 300 ficam; C 200 e D 100 viram "Outros (2)" com
    300,00. Empate de custo: ordem alfabética."""
    linhas = [_pos(t, "Ação", "1", c) for t, c in (("D", "100"), ("B", "300"), ("C", "200"),
                                                    ("A", "400"))]  # fmt: skip
    d = distribuicao(linhas, Agrupamento.ATIVO, maximo=2)
    assert [(f.nome, f.custo) for f in d.fatias] == [("A", D(400)), ("B", D(300)),
                                                     ("Outros (2)", D(300))]  # fmt: skip
    assert d.total == D(1000) and d.fatias[-1].fracao == D("0.3")
    empate = distribuicao([_pos("Y", "Ação", "1", "10"), _pos("X", "Ação", "1", "10")],
                          Agrupamento.ATIVO)  # fmt: skip
    assert [f.nome for f in empate.fatias] == ["X", "Y"]


def test_distribuicao_vazia_e_sem_corretora() -> None:
    vazia = distribuicao([_pos("ITUB4", "Ação", "-1", "-10")], Agrupamento.ATIVO)
    assert (vazia.fatias, vazia.total, vazia.vendidas) == ([], Z, 1)
    [f] = distribuicao([_pos("PETR4", "Ação", "1", "10")], Agrupamento.CORRETORA).fatias
    assert f.nome == "Sem corretora"


def test_distribuicao_conta_a_parte_as_posicoes_com_custo_zero() -> None:
    """Direito recebido sem custo (IN RFB 1.585/2015 art. 58 §7º, por analogia) ou bonificação sem
    valor atribuído: quantidade positiva e custo zero não têm fatia. Ficam fora da rosca, contadas
    à parte, como as vendidas e os termos; o total e as frações não mudam."""
    linhas = [*CARTEIRA, _pos("PETR12", "Direito/recibo/bônus de subscrição", "10", "0", "XP"),
              _pos("BBSE3", "Ação", "5", "0.00", "BTG")]  # fmt: skip
    d = distribuicao(linhas, Agrupamento.ATIVO)
    assert (d.total, d.vendidas, d.termos, d.custo_zero) == (D("10000.00"), 2, 1, 2)
    assert [f.nome for f in d.fatias] == ["MXRF11", "PETR4", "BOVA11"]
    assert distribuicao(CARTEIRA, Agrupamento.TIPO).custo_zero == 0
    so_sem_custo = distribuicao([_pos("BBSE3", "Ação", "5", "0")], Agrupamento.CORRETORA)
    assert (so_sem_custo.fatias, so_sem_custo.total, so_sem_custo.custo_zero) == ([], Z, 1)


def test_distribuicao_por_setor_acao_e_unit_pelo_setor_e_o_resto_pelo_tipo() -> None:
    """Por setor (ticker -> setor da CVM, no grupo do COIR):
    - PETR4 4.500,00 (3.000 na XP + 1.500 na BTG) e UNIP6 1.000,00 em "Petróleo, gás e química":
      5.500,00;
    - TAEE11 (unit) 2.000,00 em "Energia elétrica";
    - MXRF11 5.000,00 pelo tipo, "FII/Fiagro"; BOVA11 500,00, "ETF";
    - opção comprada PETRA10 300,00 pelo tipo, "Opção" (prêmio, não a ação);
    - FICT3 700,00 e XPTO4 250,00, ações sem setor encontrado: "Sem setor" 950,00, 2 contadas.
    Total 14.250,00. Vendidas, termo e custo zero continuam fora, como nos outros agrupamentos."""
    linhas = [
        *CARTEIRA,
        _pos("UNIP6", "Ação", "20", "1000.00", "XP"),
        _pos("TAEE11", "Unit", "50", "2000.00", "XP"),
        _pos("PETRA10", "Opção", "1000", "300.00", "XP"),
        _pos("FICT3", "Ação", "10", "700.00", "XP"),
        _pos("XPTO4", "Ação", "5", "250.00", "BTG"),
        _pos("BBSE3", "Ação", "5", "0", "BTG"),  # custo zero: fora, não conta como sem setor
    ]
    setores = {"PETR4": "Petróleo, gás e química", "UNIP6": "Petróleo, gás e química",
               "TAEE11": "Energia elétrica", "MXRF11": "não usado: FII vai pelo tipo"}  # fmt: skip
    d = distribuicao(linhas, Agrupamento.SETOR, setores=setores)
    assert [(f.nome, f.custo) for f in d.fatias] == [
        ("Petróleo, gás e química", D("5500.00")),
        ("FII/Fiagro", D("5000.00")),
        ("Energia elétrica", D("2000.00")),
        ("Sem setor", D("950.00")),
        ("ETF", D("500.00")),
        ("Opção", D("300.00")),
    ]
    assert d.total == D("14250.00") and sum(f.custo for f in d.fatias) == d.total
    assert (d.sem_setor, d.vendidas, d.termos, d.custo_zero) == (2, 2, 1, 1)
    # 5.500 / 14.250 = 0,385964...
    assert d.fatias[0].fracao.quantize(D("0.0001")) == D("0.3860")
    # sem a tabela de setores (pacote antigo): toda ação e unit em "Sem setor"
    sem_tabela = distribuicao(linhas, Agrupamento.SETOR)
    assert sem_tabela.sem_setor == 6  # as duas linhas de PETR4 (XP e BTG) contam cada uma
    assert ("Sem setor", D("8450.00")) in [(f.nome, f.custo) for f in sem_tabela.fatias]
    # nos outros agrupamentos não se conta "sem setor"
    assert distribuicao(linhas, Agrupamento.ATIVO, setores=setores).sem_setor == 0


def test_tickers_com_setor_so_acao_e_unit_compradas() -> None:
    linhas = [*CARTEIRA, _pos("TAEE11", "Unit", "1", "10"), _pos("PETRA10", "Opção", "1", "1")]
    # ITUB4 vendida e BBAS3 a termo ficam de fora; MXRF11, BOVA11 e a opção não têm setor
    assert tickers_com_setor(linhas) == frozenset({"PETR4", "TAEE11"})


def test_setor_do_ticker_pelo_cnpj_do_bens_e_direitos() -> None:
    """O CNPJ é o do Bens e Direitos (o mesmo do Relatório da Declaração) e o setor, o do cadastro
    de companhias abertas da CVM: PETR4 (Petrobras, "Petróleo e Gás"), ITUB4 (Itaú Unibanco
    Holding, "Bancos"), TAEE11 (Taesa, "Energia Elétrica"). Ticker desconhecido fica de fora."""
    from coir import referencias
    from coir.recursos import pasta_data
    from coir.servicos.carteira import setores

    pasta = pasta_data()
    refs, fiscais = referencias.carregar(pasta), referencias.carregar_fiscais(pasta)
    assert setores(["PETR4", "ITUB4", "TAEE11", "QQQQ3"], refs, fiscais, pasta) == {
        "PETR4": "Petróleo, gás e química",
        "ITUB4": "Finanças e seguros",
        "TAEE11": "Energia elétrica",
    }
