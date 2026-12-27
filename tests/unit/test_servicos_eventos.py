"""F7a, tela 7: eventos lançados pela tela (conferidos pelo motor antes de gravar) e propostas
vindas da movimentação da B3, sobre o banco de demonstração (sem dados reais)."""

from dataclasses import replace
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

import pytest

from coir import referencias
from coir.domain.fiscal import NaturezaEvento, TipoAtivo, TipoEvento, Visao
from coir.erros import ImportacaoError, MotorError
from coir.servicos import eventos
from coir.servicos.apuracao import carteira_banco
from coir.servicos.b3 import importar_planilhas
from coir.servicos.eventos import DadosEvento, lancamento, pacote
from tests.unit.test_importador_b3 import CAB_MOV, planilha
from tools.banco_demo import criar

AGORA = datetime(2026, 10, 19, 12, 0, 0)
HOJE = AGORA.date()
REFS, FISCAIS = referencias.carregar(), referencias.carregar_fiscais()
AGORA_B3 = "AGORA CORRETORA DE TITULOS E VALORES MOBILIARIOS S/A"
AGORA_CONTA = 1  # GGBR4: 300 ações (custo 18.687) de 2022 em diante
D = Decimal


@pytest.fixture
def demo(tmp_path: Path) -> Path:
    return criar(tmp_path / "demo")


def _carteira(banco: Path, dia: date) -> dict[str, tuple[Decimal, Decimal]]:
    pos, _ = carteira_banco(banco, REFS, FISCAIS, dia, Visao.TITULAR)
    return {p.ticker: (p.quantidade, p.custo.quantize(D(1))) for p in pos}


def _incorporacao(quantidade: str = "300") -> DadosEvento:
    return DadosEvento(
        tipo=TipoEvento.INCORPORACAO,
        data=date(2023, 3, 1),
        conta=AGORA_CONTA,
        ticker="ggbr4",
        quantidade=D(quantidade),
        ticker_destino="GOAU4",
        quantidade_destino=D(150),
        natureza=NaturezaEvento.INCORPORACAO_SOCIEDADE,
    )


def test_incorporacao_pela_tela_cadastra_o_ativo_recebido_e_leva_o_custo(demo: Path) -> None:
    """GOAU4 nunca foi negociado: o evento o cadastra (o motor recebe B com o custo de A)."""
    assert _carteira(demo, date(2023, 3, 1))["GGBR4"] == (300, D(18687))
    evento_id = eventos.salvar(demo, 1, _incorporacao(), REFS, FISCAIS)
    posicoes = _carteira(demo, date(2023, 3, 1))
    assert "GGBR4" not in posicoes and posicoes["GOAU4"] == (150, D(18687))
    [lancado] = [e for e in eventos.listar(demo, 1) if e.id == evento_id]
    assert (lancado.dados.ticker, lancado.dados.ticker_destino, lancado.conta_nome) == (
        "GGBR4",
        "GOAU4",
        "AGORA 0",
    )
    with pytest.raises(ImportacaoError, match="igual já lançado"):
        eventos.salvar(demo, 1, _incorporacao(), REFS, FISCAIS)


def test_evento_que_nao_fecha_com_as_operacoes_nao_e_gravado(demo: Path) -> None:
    antes = eventos.listar(demo, 1)
    with pytest.raises(ImportacaoError, match=r"não fecha com as operações.*posição 300"):
        eventos.salvar(demo, 1, _incorporacao("400"), REFS, FISCAIS)
    assert eventos.listar(demo, 1) == antes


def test_cisao_sem_percentual_nao_e_aceita(demo: Path) -> None:
    """Critério do COIR (P4, 19/10/2026): sem o percentual divulgado, bloqueia."""
    d = DadosEvento(tipo=TipoEvento.CISAO, data=date(2023, 3, 1), conta=AGORA_CONTA,
                    ticker="GGBR4", quantidade=D(300), ticker_destino="GOAU4",
                    quantidade_destino=D(30))  # fmt: skip
    with pytest.raises(ImportacaoError, match="percentual do custo"):
        eventos.salvar(demo, 1, d, REFS, FISCAIS)
    com = eventos.salvar(demo, 1, DadosEvento(**{**d.__dict__, "percentual_custo": D("0.25")}),
                         REFS, FISCAIS)  # fmt: skip
    assert com > 0
    posicoes = _carteira(demo, date(2023, 3, 1))
    assert posicoes["GGBR4"] == (300, D(14015)) and posicoes["GOAU4"] == (30, D(4672))


def test_editar_e_excluir(demo: Path) -> None:
    evento_id = eventos.salvar(demo, 1, _incorporacao(), REFS, FISCAIS)
    eventos.salvar(demo, 1, DadosEvento(**{**_incorporacao().__dict__, "quantidade": D(100),
                                           "quantidade_destino": D(50)}),
                   REFS, FISCAIS, evento_id)  # fmt: skip
    assert _carteira(demo, date(2023, 3, 1))["GGBR4"] == (200, D(12458))
    eventos.excluir(demo, 1, evento_id, REFS, FISCAIS)
    assert _carteira(demo, date(2023, 3, 1))["GGBR4"] == (300, D(18687))
    with pytest.raises(ImportacaoError, match="não encontrado"):
        eventos.excluir(demo, 1, evento_id, REFS, FISCAIS)


def test_propostas_da_movimentacao_lancadas_pendentes_e_ignoradas(demo: Path) -> None:
    arquivo = planilha(demo.parent / "movimentacao-2023.xlsx", {"Movimentação": [
        CAB_MOV,
        ["Credito", "03/03/2023", "Desdobro", "GGBR4 - GERDAU S.A.", AGORA_B3, 300, "-", "-"],
        ["Credito", "10/04/2023", "Bonificação em Ativos", "GGBR4 - GERDAU S.A.", AGORA_B3, 30,
         "-", "-"],
        ["Credito", "10/04/2023", "Dividendo", "GGBR4 - GERDAU S.A.", AGORA_B3, 300, 0.5, 150],
    ]})  # fmt: skip
    importar_planilhas(demo, [arquivo], 1, AGORA)
    desdobro, bonificacao = sorted(eventos.propostas(demo, 1, REFS), key=lambda p: p.data)
    assert [p.situacao for p in (desdobro, bonificacao)] == ["pendente", "pendente"]
    assert (
        desdobro.dados.tipo,
        desdobro.dados.cv,
        desdobro.dados.quantidade,
        desdobro.dados.conta,
    ) == (TipoEvento.DESDOBRAMENTO, "C", 300, AGORA_CONTA)
    assert "data ex" in desdobro.nota and "custo atribuído" in bonificacao.nota
    # lançado com a data ex (dois dias antes do crédito): a proposta passa a "lançado"
    eventos.salvar(
        demo, 1, DadosEvento(**{**desdobro.dados.__dict__, "data": date(2023, 3, 1)}), REFS, FISCAIS
    )
    eventos.ignorar(demo, 1, bonificacao.chave, AGORA)
    situacoes = {p.movimentacao: p.situacao for p in eventos.propostas(demo, 1, REFS)}
    assert situacoes == {"Desdobro": "lançado", "Bonificação em Ativos": "ignorada"}
    eventos.ignorar(demo, 1, bonificacao.chave, AGORA, sim=False)
    assert {p.situacao for p in eventos.propostas(demo, 1, REFS)} == {"lançado", "pendente"}
    assert _carteira(demo, date(2023, 3, 1))["GGBR4"] == (600, D(18687))


def test_csv_com_incorporacao_e_codigo_antigo_do_ativo(demo: Path) -> None:
    """Colunas opcionais do CSV (ticker_destino, quantidade_destino, natureza); linhas antigas
    sem elas continuam com a mesma chave."""
    from coir.db.sessao import conectar

    linha = {"data": "2023-03-01", "corretora": "AGORA", "conta": "0", "ticker": "GGBR4",
             "tipo": "INCORPORACAO", "cv": "", "quantidade": "300", "valor": "",
             "corretora_destino": "", "conta_destino": "", "observacao": "", "origem": "",
             "ticker_destino": "GOAU4", "quantidade_destino": "150",
             "natureza": "incorporacao_sociedade", "percentual_custo": ""}  # fmt: skip
    sem_extras = {k: v for k, v in linha.items() if k not in eventos.EXTRAS}
    assert eventos._chave(sem_extras, 2) == eventos._chave(  # pyright: ignore[reportPrivateUsage]
        {**sem_extras, "natureza": ""}, 2
    )
    with conectar(demo) as fabrica, fabrica() as s:
        rel = eventos.importar_eventos(s, [linha], REFS, FISCAIS)
    assert rel.novos == 1
    assert _carteira(demo, date(2023, 3, 1))["GOAU4"] == (150, D(18687))


def test_serie_convertida_e_um_ciclo_so_e_o_custo_levado_nao_e_premio() -> None:
    """Tela 8: XXXXA180 -> XXXXA17 (ajuste de série da B3) é o mesmo ciclo; prêmio = 800 - 502
    (sem contar o custo levado pelo evento como compra e venda de prêmio)."""
    from coir.servicos.derivativos import ciclos_opcoes
    from tests.fiscal_cases.apoio import Livro

    livro = Livro()
    venc = date(2025, 1, 17)
    livro.nota(date(2024, 12, 2), livro.op("C", "XXXXA180", 1000, "0.50", mercado="CALL",
                                           vencimento=venc), custos="2.00")  # fmt: skip
    livro.evento(date(2024, 12, 16), "XXXXA180", TipoEvento.INCORPORACAO, quantidade="1000",
                 para="XXXXA17", quantidade_destino="1000", natureza=NaturezaEvento.AJUSTE_SERIE,
                 tipo_ativo=TipoAtivo.OPCAO)  # fmt: skip
    livro.nota(date(2025, 1, 10), livro.op("V", "XXXXA17", 1000, "0.80", mercado="CALL",
                                           vencimento=venc), custos="1.50")  # fmt: skip
    fim = date(2025, 1, 31)
    [ciclo] = ciclos_opcoes(livro.movimentos(fim), livro.carteira(fim), 1, {}, REFS)
    assert (ciclo.ticker, ciclo.abertura, ciclo.situacao) == ("XXXXA17", date(2024, 12, 2),
                                                               "encerrada")  # fmt: skip
    assert (ciclo.premio, ciclo.resultado) == (D("296.50"), D("296.50"))


def _desdobro(**troca: object) -> DadosEvento:
    base = DadosEvento(tipo=TipoEvento.DESDOBRAMENTO, data=date(2023, 3, 1), conta=AGORA_CONTA,
                       ticker="GGBR4", cv="C", quantidade=D(300))  # fmt: skip
    return DadosEvento(**{**base.__dict__, **troca})


def test_cisao_em_duas_contas_so_grava_em_lote(demo: Path) -> None:
    """Revisão F7a A1: a cisão de uma posição em duas contas fecha só com os dois eventos."""
    transferencia = DadosEvento(tipo=TipoEvento.TRANSFERENCIA, data=date(2023, 2, 1),
                                conta=AGORA_CONTA, ticker="GGBR4", quantidade=D(100),
                                conta_destino=2)  # fmt: skip
    eventos.salvar(demo, 1, transferencia, REFS, FISCAIS)
    cisao = DadosEvento(tipo=TipoEvento.CISAO, data=date(2023, 3, 1), conta=AGORA_CONTA,
                        ticker="GGBR4", quantidade=D(200), ticker_destino="GOAU4",
                        quantidade_destino=D(20), percentual_custo=D("0.25"))  # fmt: skip
    with pytest.raises(ImportacaoError, match="lance o evento de cada conta"):
        eventos.salvar(demo, 1, cisao, REFS, FISCAIS)
    outra = DadosEvento(**{**cisao.__dict__, "conta": 2, "quantidade": D(100),
                           "quantidade_destino": D(10)})  # fmt: skip
    assert len(eventos.salvar_lote(demo, 1, [(cisao, None), (outra, None)], REFS, FISCAIS)) == 2
    assert _carteira(demo, date(2023, 3, 1))["GOAU4"] == (30, D(4672))


def test_gravacao_simultanea_do_mesmo_evento_vira_erro_de_duplicado(
    demo: Path, monkeypatch: pytest.MonkeyPatch
) -> None:  # fmt: skip
    """Clique duplo em Gravar (07/12/2026): as duas gravações passam pela conferência de
    duplicidade antes de a primeira terminar; a segunda bate na chave única do banco e volta
    como EventoJaGravado (a tela trata como gravado), não como IntegrityError do SQLite."""
    preencher = lancamento._preencher  # pyright: ignore[reportPrivateUsage]
    outra_primeiro = [True]

    def com_outra_gravacao(*args: object, **kwargs: object) -> None:
        if outra_primeiro:
            outra_primeiro.clear()
            eventos.salvar(demo, 1, _desdobro(), REFS, FISCAIS)  # a outra gravação termina antes
        preencher(*args, **kwargs)  # pyright: ignore[reportArgumentType]

    monkeypatch.setattr(lancamento, "_preencher", com_outra_gravacao)
    with pytest.raises(eventos.EventoJaGravado):
        eventos.salvar(demo, 1, _desdobro(), REFS, FISCAIS)
    assert len(eventos.listar(demo, 1)) == 1


def test_excluir_evento_de_que_outro_depende_e_recusado(demo: Path) -> None:
    desdobro = eventos.salvar(demo, 1, _desdobro(), REFS, FISCAIS)
    eventos.salvar(demo, 1, _incorporacao("600"), REFS, FISCAIS)
    with pytest.raises(ImportacaoError, match="sem este evento o livro não fecha"):
        eventos.excluir(demo, 1, desdobro, REFS, FISCAIS)
    assert len(eventos.listar(demo, 1)) == 2


def test_mesmo_evento_na_tela_e_no_csv_nao_duplica(demo: Path) -> None:
    """Revisão F7a M5/M6: valor 0 na tela = valor vazio no CSV; --substituir não apaga o que
    foi lançado na tela."""
    from coir.db.sessao import conectar

    eventos.salvar(demo, 1, _desdobro(), REFS, FISCAIS)
    linha = {"data": "2023-03-01", "corretora": "AGORA", "conta": "0", "ticker": "GGBR4",
             "tipo": "DESDOBRAMENTO", "cv": "C", "quantidade": "300", "valor": "",
             "corretora_destino": "", "conta_destino": "", "observacao": "",
             "origem": ""}  # fmt: skip
    with conectar(demo) as fabrica, fabrica() as s:
        rel = eventos.importar_eventos(s, [linha], REFS, FISCAIS)
    assert (rel.novos, rel.ja_no_banco) == (0, 1)
    with conectar(demo) as fabrica, fabrica() as s:
        rel = eventos.importar_eventos(s, [], REFS, FISCAIS, substituir=True)
    assert rel.removidos == 0 and len(eventos.listar(demo, 1)) == 1


def _pacote_eventos(tmp: Path, linhas: list[str]) -> Path:
    """data/ com eventos e instrumentos de teste (ISINs fictícios) no lugar dos da B3."""
    import shutil

    from coir.recursos import pasta_data

    pasta = tmp / "pacote"
    shutil.copytree(pasta_data(), pasta)
    (pasta / "instrumentos_b3.csv").write_text(
        "ticker,isin,categoria,especificacao,emissor,nome,visto_desde,visto_ate\n"
        "GGBR4,BRGGBRTESTE1,SHARES,PN N1,GGBR,GERDAU,2026-10-20,2026-10-20\n"
        "GOAU4,BRGOAUTESTE1,SHARES,PN N1,GOAU,METALURGICA GERDAU,2026-10-20,2026-10-20\n"
        "IRBR3,BRIRBRTESTE1,SHARES,ON NM,IRBR,IRB,2026-10-20,2026-10-20\n",
        encoding="utf-8",
    )  # fmt: skip
    (pasta / "eventos_b3.csv").write_text(
        "emissor,isin,tipo,fator,data_com,aprovado_em,isin_emitido,preco,periodo,data_subscricao\n"
        + "".join(f"{x}\n" for x in linhas), encoding="utf-8")  # fmt: skip
    # só os eventos do teste: os reais da CVM achariam o ticker pela estrutura do ISIN
    (pasta / "eventos_cvm.csv").unlink()
    referencias.definir_fonte_b3("local", pasta)  # as tabelas da bolsa do teste (ADR 0006)
    return pasta


def test_propostas_do_pacote_com_data_ex_e_quantidade_pela_posicao(demo: Path) -> None:
    """GGBR4: 300 na conta Ágora. Data com 28/02/2023 (terça) -> data ex 01/03/2023."""
    pasta = _pacote_eventos(demo.parent, [
        "GGBR,BRGGBRTESTE1,DESDOBRAMENTO,100,2023-02-28,2023-02-01,BRGGBRTESTE1,,,",
        "GGBR,BRGGBRTESTE1,BONIFICACAO,5,2023-05-31,2023-05-01,BRGGBRTESTE1,,,",
        "GGBR,BRGGBRTESTE1,GRUPAMENTO,0.33,2023-08-31,2023-08-01,BRGGBRTESTE1,,,",
        "GGBR,BRGGBRTESTE1,CIS RED CAP,28.29,2023-10-31,2023-10-01,BRGOAUTESTE1,,,",
        "GGBR,BRGGBRTESTE1,DESDOBRAMENTO,100,2008-01-31,2008-01-01,BRGGBRTESTE1,,,",  # sem posição
    ])  # fmt: skip
    lista = eventos.propostas(demo, 1, REFS, FISCAIS, pasta)
    do_pacote = {p.dados.tipo: p for p in lista if "eventos da B3" in p.movimentacao
                 and p.codigo == "GGBR4"}  # fmt: skip
    desdobro = do_pacote[TipoEvento.DESDOBRAMENTO]
    assert (desdobro.data, desdobro.dados.cv, desdobro.dados.quantidade, desdobro.dados.conta) == (
        date(2023, 3, 1),
        "C",
        300,
        AGORA_CONTA,
    )
    assert do_pacote[TipoEvento.BONIFICACAO].dados.quantidade == 15
    assert "custo atribuído" in do_pacote[TipoEvento.BONIFICACAO].nota
    grupamento = do_pacote[TipoEvento.GRUPAMENTO]  # 300 x 0,33 = 99: saem 201
    assert (grupamento.dados.cv, grupamento.dados.quantidade) == ("V", 201)
    # 300 x 28,29% = 84,87 GOAU4, sem percentual; a fração 0,87 fica na posição até o leilão
    cisao = do_pacote[TipoEvento.CISAO]
    assert (cisao.dados.ticker_destino, cisao.dados.quantidade_destino) == ("GOAU4", D("84.87"))
    assert cisao.dados.percentual_custo is None and "percentual" in cisao.nota
    assert len([p for p in lista if p.codigo == "GGBR4"]) == 4  # o de 2008 não atinge a posição
    eventos.salvar(demo, 1, desdobro.dados, REFS, FISCAIS)
    [lancado] = [
        p
        for p in eventos.propostas(demo, 1, REFS, FISCAIS, pasta)
        if p.dados.tipo is TipoEvento.DESDOBRAMENTO and p.codigo == "GGBR4"
    ]
    assert lancado.situacao == "lançado"


def test_restituicao_de_capital_do_historico_vira_proposta_so_com_o_valor(demo: Path) -> None:
    """A restituição de capital em dinheiro do histórico da B3 (empresa e classe, sem ISIN) vira
    redução de capital na data ex, com 300 x 0,123456 = 37,03 (truncado) e sem quantidade: a
    posição continua com 300. A mesma restituição no pacote recente (com ISIN) não repete."""
    pasta = _pacote_eventos(demo.parent, [
        "GGBR,BRGGBRTESTE1,DESDOBRAMENTO,100,2008-01-31,2008-01-01,BRGGBRTESTE1,,,",
    ])  # fmt: skip
    (pasta / "proventos_historico_b3.csv").write_text(
        "emissor,classe,tipo,valor,aprovado_em,data_com\n"
        "GGBR,PN,REST CAP DIN,0.123456,2023-04-10,2023-04-28\n"
        "GGBR,PN,JRS CAP PROPRIO,0.5,2023-04-10,2023-04-28\n", encoding="utf-8")  # fmt: skip
    (pasta / "proventos_b3.csv").write_text(
        "emissor,isin,tipo,valor,aprovado_em,data_com,pagamento,referente\n"
        "GGBR,BRGGBRTESTE1,REST CAP DIN,0.123456,2023-04-10,2023-04-28,2023-05-15,\n",
        encoding="utf-8")  # fmt: skip
    [p] = [p for p in eventos.propostas(demo, 1, REFS, FISCAIS, pasta)
           if p.dados.tipo is TipoEvento.REDUCAO_CAPITAL]  # fmt: skip
    assert (p.data, p.codigo, p.dados.cv, p.dados.quantidade, p.dados.valor, p.segura) == (
        date(2023, 5, 2),
        "GGBR4",
        "V",
        None,
        D("37.03"),
        False,
    )
    assert "restituição de capital" in p.nota
    eventos.salvar(demo, 1, p.dados, REFS, FISCAIS)
    assert _carteira(demo, date(2023, 5, 2))["GGBR4"] == (300, D(18650))  # 18.687 - 37,03


def test_evento_do_objeto_propoe_ajuste_das_series_abertas(demo: Path) -> None:
    """Demonstração: IRBRE35 (600, vence em maio) aberta em fev/2023 na BTG; desdobramento 1:2 de
    IRBR3 -> a série recebe mais 600 (a B3 ajusta a quantidade)."""
    pasta = _pacote_eventos(demo.parent, [
        "IRBR,BRIRBRTESTE1,DESDOBRAMENTO,100,2023-02-28,2023-02-01,BRIRBRTESTE1,,,",
    ])  # fmt: skip
    series = {p.codigo: p for p in eventos.propostas(demo, 1, REFS, FISCAIS, pasta)
              if "eventos da B3" in p.movimentacao}  # fmt: skip
    assert "IRBRE35" in series
    ajuste = series["IRBRE35"]
    assert (ajuste.dados.tipo, ajuste.dados.cv, ajuste.dados.quantidade) == (
        TipoEvento.DESDOBRAMENTO,
        "C",
        600,
    )
    assert "código" in ajuste.nota


def test_ignorar_a_proposta_da_movimentacao_ignora_a_do_pacote(demo: Path) -> None:
    """Revisão F7b: o mesmo desdobramento vem da movimentação (crédito em 03/03/2023) e do pacote
    (data ex 01/03/2023); ignorado numa fonte, não volta pela outra."""
    arquivo = planilha(demo.parent / "movimentacao-2023.xlsx", {"Movimentação": [
        CAB_MOV,
        ["Credito", "03/03/2023", "Desdobro", "GGBR4 - GERDAU S.A.", AGORA_B3, 300, "-", "-"],
    ]})  # fmt: skip
    importar_planilhas(demo, [arquivo], 1, AGORA)
    pasta = _pacote_eventos(
        demo.parent, ["GGBR,BRGGBRTESTE1,DESDOBRAMENTO,100,2023-02-28,2023-02-01,BRGGBRTESTE1,,,"]
    )
    [da_movimentacao] = eventos.propostas(demo, 1, REFS)
    eventos.ignorar(demo, 1, da_movimentacao.chave, AGORA)
    [unica] = eventos.propostas(demo, 1, REFS, FISCAIS, pasta)
    assert ("eventos da B3" in unica.movimentacao, unica.situacao) == (True, "ignorada")


def test_custodia_inicial_de_ativo_sem_nota_cadastra_o_ativo(demo: Path) -> None:
    """Quem começa sem as notas antigas lança ativos que ainda não têm negócio no banco (rodada
    do beta, 26/10/2026); código fora do formato de negociação é recusado."""
    d = DadosEvento(tipo=TipoEvento.CUSTODIA_INICIAL, data=date(2023, 12, 31), conta=AGORA_CONTA,
                    ticker="itub4", cv="C", quantidade=D(100), valor=D(3000))  # fmt: skip
    eventos.salvar_lote(demo, 1, [(d, None)], REFS, FISCAIS)
    assert _carteira(demo, date(2024, 1, 31))["ITUB4"] == (D(100), D(3000))
    with pytest.raises(ImportacaoError, match="código de negociação inválido"):
        eventos.salvar(demo, 1, replace(d, ticker="ITAU"), REFS, FISCAIS)


def test_custodia_com_codigo_antigo_vai_para_o_ativo_das_notas(demo: Path) -> None:
    """Caso real: custódia de CNTO3 em 31/12/2019 e notas gravadas como SBFG3 (trocas_ticker.csv).
    Eram dois ativos, e as vendas do código novo ficavam sem posição. Aqui, VELH4 era GGBR4: a
    carteira mostra uma linha só, somando a custódia às 300 ações das notas."""
    from coir.domain.referencias import TrocaTicker

    refs = REFS.model_copy(update={"trocas": (*REFS.trocas, TrocaTicker(
        ticker_impresso="VELH4", ticker="GGBR4", ate=date(2023, 12, 31)))})  # fmt: skip
    antes = _carteira(demo, date(2024, 1, 31))["GGBR4"]
    d = DadosEvento(tipo=TipoEvento.CUSTODIA_INICIAL, data=date(2007, 12, 31), conta=AGORA_CONTA,
                    ticker="VELH4", cv="C", quantidade=D(100), valor=D(3000))  # fmt: skip
    eventos.salvar_lote(demo, 1, [(d, None)], refs, FISCAIS)
    depois = _carteira(demo, date(2024, 1, 31))
    assert "VELH4" not in depois
    assert depois["GGBR4"] == (antes[0] + 100, antes[1] + 3000)


def test_custodia_com_codigo_antigo_sem_notas_nasce_com_o_codigo_novo(demo: Path) -> None:
    """Sem nota nenhuma do ativo: entra pelo código atual, e as notas futuras caem nele."""
    from coir.domain.referencias import TrocaTicker

    refs = REFS.model_copy(update={"trocas": (*REFS.trocas, TrocaTicker(
        ticker_impresso="VELH3", ticker="ITUB3", ate=date(2023, 12, 31)))})  # fmt: skip
    d = DadosEvento(tipo=TipoEvento.CUSTODIA_INICIAL, data=date(2023, 12, 31), conta=AGORA_CONTA,
                    ticker="VELH3", cv="C", quantidade=D(100), valor=D(3000))  # fmt: skip
    eventos.salvar_lote(demo, 1, [(d, None)], refs, FISCAIS)
    assert _carteira(demo, date(2024, 1, 31))["ITUB3"] == (D(100), D(3000))


def _automaticos(demo: Path) -> Path:
    """GGBR4 em carteira: desdobramento e subscrição até a última nota e um desdobramento depois."""
    from sqlalchemy import func, select

    from coir.db.modelos import NotaCorretagem
    from coir.db.sessao import conectar

    with conectar(demo) as fabrica, fabrica() as s:
        ultima = s.scalar(select(func.max(NotaCorretagem.data_pregao)))
    assert ultima is not None and ultima < date(2027, 1, 1)
    return _pacote_eventos(demo.parent, [
        "GGBR,BRGGBRTESTE1,DESDOBRAMENTO,100,2023-02-28,2023-02-01,BRGGBRTESTE1,,,",
        "GGBR,BRGGBRTESTE1,SUBSCRICAO,10,2023-05-31,2023-05-01,BRGGBRTESTE1,10,,2023-06-30",
        "GGBR,BRGGBRTESTE1,GRUPAMENTO,0.5,2023-08-31,2023-08-01,BRGGBRTESTE1,,,",
        "GGBR,BRGGBRTESTE1,DESDOBRAMENTO,100,2027-03-31,2027-03-01,BRGGBRTESTE1,,,",
    ])  # fmt: skip


def test_lanca_sozinho_o_que_nao_pede_nada_e_deixa_a_subscricao(demo: Path) -> None:
    """Pedido do usuário (09/11/2026): evento de ação em carteira é automático; a subscrição é
    opcional e fica para conferir. 300 ações: desdobramento de 100% vira 600; grupamento 2:1, 300.
    Só entra o que veio antes de a outra proposta do ativo depender dele; aqui a subscrição, que
    precisa de conferência, trava o grupamento seguinte do mesmo ativo."""
    pasta = _automaticos(demo)
    r = eventos.lancar_automaticos(demo, 1, REFS, FISCAIS, pasta, HOJE)
    assert len(r.ids) == 1  # o desdobramento de 2023
    lista = eventos.propostas(demo, 1, REFS, FISCAIS, pasta)
    do_ativo = {p.dados.tipo: p for p in lista
                if "eventos da B3" in p.movimentacao and p.codigo == "GGBR4"
                and p.situacao == "pendente" and not p.depois_da_ultima_nota}  # fmt: skip
    assert TipoEvento.SUBSCRICAO in do_ativo and not do_ativo[TipoEvento.SUBSCRICAO].segura
    assert not do_ativo[TipoEvento.GRUPAMENTO].segura  # depende da subscrição, ainda sem decisão
    # sem nada novo, rodar de novo não lança nada
    assert eventos.lancar_automaticos(demo, 1, REFS, FISCAIS, pasta, HOJE).ids == ()


def test_evento_depois_da_ultima_nota_nao_e_lancado_nem_pendente(demo: Path) -> None:
    """Pedido do usuário: com notas só até certa data, um evento posterior não vale: não se sabe se
    a posição ainda existia. Marcado para a tela deixar de fora, e nunca lançado sozinho."""
    pasta = _automaticos(demo)
    eventos.lancar_automaticos(demo, 1, REFS, FISCAIS, pasta, HOJE)
    [depois] = [p for p in eventos.propostas(demo, 1, REFS, FISCAIS, pasta)
                if p.data > date(2027, 1, 1) and p.codigo == "GGBR4"]  # fmt: skip
    assert depois.depois_da_ultima_nota and not depois.segura


def test_evento_automatico_apagado_nao_volta(demo: Path) -> None:
    pasta = _automaticos(demo)
    [evento] = eventos.lancar_automaticos(demo, 1, REFS, FISCAIS, pasta, HOJE).ids
    eventos.excluir(demo, 1, evento, REFS, FISCAIS, pasta)
    assert eventos.lancar_automaticos(demo, 1, REFS, FISCAIS, pasta, HOJE).ids == ()
    [ignorada] = [p for p in eventos.propostas(demo, 1, REFS, FISCAIS, pasta)
                  if p.dados.tipo is TipoEvento.DESDOBRAMENTO
                  and p.data == date(2023, 3, 1)]  # fmt: skip
    assert ignorada.situacao == "ignorada"


# -------------------------------------------------- evento anunciado (data ex que ainda não chegou)
GRUPAMENTO_JAN = "GGBR,BRGGBRTESTE1,GRUPAMENTO,0.1,2027-01-11,2026-12-01,BRGGBRTESTE1,,,"
DATA_EX, VESPERA = date(2027, 1, 12), date(2027, 1, 11)  # data com na segunda, 11/01/2027


def _sem_notas(demo: Path) -> int:
    """Titular novo, sem nenhuma nota: 100 GGBR4 pela custódia inicial de 31/12/2025."""
    from coir.db import repositorio as repo
    from coir.db.modelos import Conta
    from coir.db.sessao import conectar
    from tests.apoio import cpf_de_teste

    with conectar(demo) as fabrica, fabrica.begin() as s:
        titular = repo.adicionar_titular(s, cpf_de_teste("111444777"), "Titular Sem Notas").id
        da_agora = s.get(Conta, AGORA_CONTA)
        assert da_agora is not None
        conta = Conta(titular_id=titular, corretora_id=da_agora.corretora_id, numero="1")
        s.add(conta)
        s.flush()
        conta_id = conta.id
    custodia = DadosEvento(tipo=TipoEvento.CUSTODIA_INICIAL, data=date(2025, 12, 31),
                           conta=conta_id, ticker="GGBR4", cv="C", quantidade=D(100),
                           valor=D(1000))  # fmt: skip
    eventos.salvar(demo, titular, custodia, REFS, FISCAIS)
    return titular


def _do_grupamento(demo: Path, titular: int, pasta: Path, hoje: date) -> eventos.Proposta:
    [p] = [p for p in eventos.propostas(demo, titular, REFS, FISCAIS, pasta, hoje=hoje)
           if p.data == DATA_EX and p.codigo == "GGBR4"]  # fmt: skip
    return p


def test_anunciado_sem_notas_so_entra_sozinho_no_dia(demo: Path) -> None:
    """Sem nota nenhuma, a trava da última nota não existe, e o grupamento 10:1 entrava antes da
    data. Na véspera, nada; no dia, 100 ações viram 10 (saem 90) com o mesmo custo."""
    titular, pasta = _sem_notas(demo), _pacote_eventos(demo.parent, [GRUPAMENTO_JAN])
    p = _do_grupamento(demo, titular, pasta, VESPERA)
    assert (p.anunciada, p.segura, p.a_conferir, p.depois_da_ultima_nota) == (
        True, False, False, False)  # fmt: skip
    assert eventos.lancar_automaticos(demo, titular, REFS, FISCAIS, pasta, VESPERA).ids == ()
    p = _do_grupamento(demo, titular, pasta, DATA_EX)
    assert (p.anunciada, p.segura, p.a_conferir) == (False, True, True)
    assert len(eventos.lancar_automaticos(demo, titular, REFS, FISCAIS, pasta, DATA_EX).ids) == 1
    pos, _ = carteira_banco(demo, REFS, FISCAIS, DATA_EX, Visao.TITULAR)
    assert [(x.quantidade, x.custo) for x in pos if x.titular == titular] == [(D(10), D(1000))]


def test_anunciado_com_notas_nao_e_lancado_a_mao_na_vespera(demo: Path) -> None:
    """300 GGBR4 com notas até antes da data: na véspera nem o lançamento à mão passa, com a data
    trocada ou não; no dia, o usuário confere e grava (300 viram 30: saem 270)."""
    pasta = _pacote_eventos(demo.parent, [GRUPAMENTO_JAN])
    p = _do_grupamento(demo, 1, pasta, VESPERA)
    assert p.anunciada and p.depois_da_ultima_nota and not p.a_conferir
    antes = eventos.listar(demo, 1)
    for dados in (p.dados, replace(p.dados, data=date(2026, 10, 1))):
        with pytest.raises(ImportacaoError, match="anunciado para 12/01/2027"):
            eventos.salvar_proposta(demo, 1, p, [(dados, None)], REFS, FISCAIS, VESPERA)
    [recusada] = eventos.lancar_seguras(demo, 1, [p.chave], REFS, FISCAIS, pasta, VESPERA).recusadas
    assert recusada[0] == "GGBR4" and eventos.listar(demo, 1) == antes

    p = _do_grupamento(demo, 1, pasta, DATA_EX)
    assert not p.anunciada and p.depois_da_ultima_nota and p.dados.quantidade == 270
    # sem nota depois do evento, continua sem entrar sozinho
    assert eventos.lancar_automaticos(demo, 1, REFS, FISCAIS, pasta, DATA_EX).ids == ()
    assert eventos.salvar_proposta(demo, 1, p, [(p.dados, None)], REFS, FISCAIS, DATA_EX)


def test_proposta_que_ja_vale_nao_e_gravada_com_data_futura(demo: Path) -> None:
    pasta = _pacote_eventos(demo.parent, [GRUPAMENTO_JAN])
    p = _do_grupamento(demo, 1, pasta, DATA_EX)
    futura = replace(p.dados, data=date(2027, 2, 1))
    with pytest.raises(ImportacaoError, match="anunciado para 01/02/2027"):
        eventos.salvar_proposta(demo, 1, p, [(futura, None)], REFS, FISCAIS, DATA_EX)


def test_subscricao_com_prazo_aberto_continua_a_conferir(demo: Path) -> None:
    """Data ex 03/02/2026 e fim do prazo em 30/03/2026: em março o direito já está fixado (10%
    de 100 = 10 ações) e o usuário decide. Quem já pagou grava com a data do pagamento; com a do
    fim do prazo, ainda futura, não. Antes da data ex, é anúncio."""
    titular = _sem_notas(demo)
    pasta = _pacote_eventos(demo.parent, [
        "GGBR,BRGGBRTESTE1,SUBSCRICAO,10,2026-02-02,2026-01-05,BRGGBRTESTE1,10,,2026-03-30",
    ])  # fmt: skip

    def proposta(hoje: date) -> eventos.Proposta:
        [p] = [p for p in eventos.propostas(demo, titular, REFS, FISCAIS, pasta, hoje=hoje)
               if p.dados.tipo is TipoEvento.SUBSCRICAO]  # fmt: skip
        return p

    assert proposta(date(2026, 2, 2)).anunciada
    hoje = date(2026, 3, 2)
    p = proposta(hoje)
    assert (p.data, p.data_ex, p.dados.quantidade) == (date(2026, 3, 30), date(2026, 2, 3), 10)
    assert p.a_conferir and not p.anunciada
    with pytest.raises(ImportacaoError, match="anunciado para 30/03/2026"):
        eventos.salvar_proposta(demo, titular, p, [(p.dados, None)], REFS, FISCAIS, hoje)
    pago = replace(p.dados, data=date(2026, 2, 27))
    assert eventos.salvar_proposta(demo, titular, p, [(pago, None)], REFS, FISCAIS, hoje)


def test_evento_futuro_ja_gravado_aparece_como_lancado(demo: Path) -> None:
    pasta = _pacote_eventos(demo.parent, [GRUPAMENTO_JAN])
    p = _do_grupamento(demo, 1, pasta, VESPERA)
    eventos.salvar(demo, 1, p.dados, REFS, FISCAIS)
    p = _do_grupamento(demo, 1, pasta, VESPERA)
    assert (p.situacao, p.anunciada) == ("lançado", False)


def test_anunciado_nao_esconde_o_evento_que_a_b3_ja_mostra(demo: Path) -> None:
    """O crédito de 08/01/2027 na movimentação fica a menos de 10 dias do desdobramento anunciado,
    mas é outro evento (o anunciado ainda não aconteceu): os dois aparecem."""
    arquivo = planilha(demo.parent / "movimentacao-2027.xlsx", {"Movimentação": [
        CAB_MOV,
        ["Credito", "08/01/2027", "Desdobro", "GGBR4 - GERDAU S.A.", AGORA_B3, 300, "-", "-"],
    ]})  # fmt: skip
    importar_planilhas(demo, [arquivo], 1, datetime(2027, 1, 11, 12))
    pasta = _pacote_eventos(demo.parent, [
        "GGBR,BRGGBRTESTE1,DESDOBRAMENTO,100,2027-01-11,2026-12-01,BRGGBRTESTE1,,,"])  # fmt: skip

    def datas(hoje: date) -> dict[date, bool]:
        lista = eventos.propostas(demo, 1, REFS, FISCAIS, pasta, hoje=hoje)
        return {p.data: p.anunciada for p in lista if p.codigo == "GGBR4"}

    assert datas(VESPERA) == {DATA_EX: True, date(2027, 1, 8): False}
    assert datas(DATA_EX) == {DATA_EX: False}  # no dia, vale a janela de sempre


# ----------------------------------------------- pendência no livro (teste com notas reais, 3.0.1)
def _pendencias(monkeypatch: pytest.MonkeyPatch, *erros: MotorError | None) -> None:
    """O motor para em `erros[0]` antes de gravar e em `erros[1]` depois."""
    fila = list(erros)
    monkeypatch.setattr(lancamento, "_erro_do_livro", lambda *_: fila.pop(0))


ITSA = MotorError("exercício de 1050 ITSAL921 em 2023-12-15", date(2023, 12, 15))


@pytest.mark.parametrize(
    "depois",
    [
        MotorError(str(ITSA), ITSA.data),  # a pendência de antes continua (outro ativo)
        MotorError("exercício de 220 LRENL14 em 2024-12-20", date(2024, 12, 20)),  # resolveu ela
        None,
    ],
)
def test_pendencia_de_antes_nao_impede_gravar_outro_evento(
    demo: Path, monkeypatch: pytest.MonkeyPatch, depois: MotorError | None
) -> None:
    """Uma bonificação que falta trava o livro; o usuário lança os eventos um por vez."""
    _pendencias(monkeypatch, ITSA, depois)
    eventos.salvar(demo, 1, _desdobro(), REFS, FISCAIS)
    assert len(eventos.listar(demo, 1)) == 1


@pytest.mark.parametrize(
    ("antes", "depois"),
    [
        (None, ITSA),  # o livro fechava
        (ITSA, MotorError("outra pendência", date(2023, 3, 1))),  # mais cedo que a de antes
        (ITSA, MotorError("outra pendência", ITSA.data)),  # mesmo dia, outra pendência
    ],
)
def test_evento_que_cria_pendencia_nao_e_gravado(
    demo: Path, monkeypatch: pytest.MonkeyPatch, antes: MotorError | None, depois: MotorError
) -> None:
    _pendencias(monkeypatch, antes, depois)
    with pytest.raises(ImportacaoError, match="não fecha com as operações"):
        eventos.salvar(demo, 1, _desdobro(), REFS, FISCAIS)
    assert eventos.listar(demo, 1) == []


def test_propostas_do_pacote_com_o_livro_parado(
    demo: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """O livro para em 15/03/2023: os eventos até ali são propostos pela posição da véspera (é
    assim que se destrava o livro); os de depois esperam a pendência ser resolvida."""
    pasta = _pacote_eventos(demo.parent, [
        "GGBR,BRGGBRTESTE1,DESDOBRAMENTO,100,2023-02-28,2023-02-01,BRGGBRTESTE1,,,",
        "GGBR,BRGGBRTESTE1,BONIFICACAO,5,2023-05-31,2023-05-01,BRGGBRTESTE1,,,",
    ])  # fmt: skip
    real = pacote.movimentar

    def parado(*args: object, **kwargs: object) -> object:
        if args[3] == date.max:
            raise MotorError("exercício sem a opção", date(2023, 3, 15))
        return real(*args, **kwargs)  # type: ignore[arg-type]

    monkeypatch.setattr(pacote, "movimentar", parado)
    do_pacote = [p for p in eventos.propostas(demo, 1, REFS, FISCAIS, pasta)
                 if "eventos da B3" in p.movimentacao and p.codigo == "GGBR4"]  # fmt: skip
    assert [(p.dados.tipo, p.dados.quantidade) for p in do_pacote] == [
        (TipoEvento.DESDOBRAMENTO, 300)
    ]


def test_ativo_travado_nao_esconde_as_propostas_dos_outros(
    demo: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Um ativo que o motor isola em 15/03/2023 só limita as propostas dele. Antes, o primeiro
    problema parava o livro, e nenhum evento posterior de nenhum ativo era proposto."""
    from coir.domain.fiscal import AtivoIsolado

    pasta = _pacote_eventos(demo.parent, [
        "GGBR,BRGGBRTESTE1,DESDOBRAMENTO,100,2023-02-28,2023-02-01,BRGGBRTESTE1,,,",
        "GGBR,BRGGBRTESTE1,BONIFICACAO,5,2023-05-31,2023-05-01,BRGGBRTESTE1,,,",
    ])  # fmt: skip
    real = pacote.movimentar

    def com_isolado(ativo: int) -> object:
        def movimentar(
            *args: object, isolados: list[AtivoIsolado] | None = None, **_: object
        ) -> object:
            if isolados is not None:
                isolados.append(AtivoIsolado(titular=1, ativo=ativo, ticker="TRAVA3",
                                             desde=date(2023, 3, 15), motivo="teste"))  # fmt: skip
            return real(*args, isolados=[])  # type: ignore[arg-type]

        return movimentar

    def propostas() -> list[TipoEvento]:
        return [p.dados.tipo for p in eventos.propostas(demo, 1, REFS, FISCAIS, pasta)
                if "eventos da B3" in p.movimentacao and p.codigo == "GGBR4"]  # fmt: skip

    monkeypatch.setattr(pacote, "movimentar", com_isolado(999999))  # outro ativo travou
    assert set(propostas()) == {TipoEvento.DESDOBRAMENTO, TipoEvento.BONIFICACAO}
    from sqlalchemy import select

    from coir.db.modelos import TickerHistorico
    from coir.db.sessao import conectar

    with conectar(demo) as fabrica, fabrica() as s:
        ggbr = s.scalars(select(TickerHistorico.ativo_id)
                         .where(TickerHistorico.ticker == "GGBR4")).first()  # fmt: skip
    assert ggbr is not None
    monkeypatch.setattr(pacote, "movimentar", com_isolado(ggbr))  # o próprio ativo travou
    assert propostas() == [TipoEvento.DESDOBRAMENTO]  # o de depois espera a pendência


def test_bonificacao_do_pacote_com_custo_atribuido(demo: Path) -> None:
    """O pacote traz o custo por ação quando o aviso aos acionistas informa (coluna
    custo_atribuido): a proposta sai com o custo total, senão o PM das vendas seguintes fica errado
    (IN RFB 1.585/2015 art. 58: a bonificação entra pelo custo atribuído pela companhia). GGBR4:
    300 ações, bonificação de 5% = 15 a R$ 11,54731631 = 173,2097... -> 173,21."""
    pasta = _pacote_eventos(demo.parent, [])
    (pasta / "eventos_b3.csv").write_text(
        "emissor,isin,tipo,fator,data_com,aprovado_em,isin_emitido,preco,periodo,data_subscricao,"
        "origem,referencia,custo_atribuido\n"
        "GGBR,BRGGBRTESTE1,BONIFICACAO,5,2023-05-31,2023-05-01,BRGGBRTESTE1,,,,cvm_ipe,,11.54731631\n",
        encoding="utf-8",
    )  # fmt: skip
    [bonus] = [p for p in eventos.propostas(demo, 1, REFS, FISCAIS, pasta)
               if "eventos da B3" in p.movimentacao and p.codigo == "GGBR4"]  # fmt: skip
    assert (bonus.dados.quantidade, bonus.dados.valor) == (15, Decimal("173.21"))
    assert "11.54731631 por ação" in bonus.nota and "informe" not in bonus.nota


def test_dinheiro_de_incorporacao_propoe_a_parte_do_custo_nao_o_dinheiro(demo: Path) -> None:
    """Molde de PETZ3 -> AUAU3 (parecer do especialista de 07/11/2026; SC Cosit 37/2020): o evento
    tira das ações recebidas a parte do custo da ação resgatada, em % do custo. GGBR4: 300 ações na
    data com; 10% do custo; o dinheiro é só informado, com o programa em que ele vai."""
    pasta = _pacote_eventos(demo.parent, [])
    (pasta / "eventos_b3.csv").write_text(
        "emissor,isin,tipo,fator,data_com,aprovado_em,isin_emitido,preco,periodo,data_subscricao,"
        "origem,referencia,custo_atribuido\n"
        "GGBR,BRGGBRTESTE1,REDUCAO_CAPITAL,10,2023-05-31,2023-05-01,BRGGBRTESTE1,0.50,,2023-06-20,"
        "cvm_ipe,fato relevante,\n",
        encoding="utf-8",
    )  # fmt: skip
    [resgate] = [p for p in eventos.propostas(demo, 1, REFS, FISCAIS, pasta)
                 if "eventos da B3" in p.movimentacao]  # fmt: skip
    assert resgate.dados.tipo is TipoEvento.REDUCAO_CAPITAL
    assert (resgate.dados.cv, resgate.data) == ("V", date(2023, 6, 1))
    assert resgate.dados.valor != Decimal("150.00")  # o dinheiro: 300 x 0,50
    assert "O dinheiro (R$ 150,00, pago em 20/06/2023)" in resgate.nota and "GCAP" in resgate.nota
    assert resgate.situacao == "pendente"


def test_pendencia_na_visao_por_conta_nao_fica_escondida(
    demo: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """A visão por titular para no ITSA (dez/2023); a por conta, antes (evento na conta errada,
    mai/2021). Vale a mais antiga: senão o evento errado passa e o livro por conta, que propõe os
    eventos seguintes, trava sem o usuário saber por quê."""
    conta = MotorError("evento DESDOBRAMENTO de BIDI4 sem posição na conta", date(2021, 5, 27))

    def movimentar(*args: object) -> None:
        raise ITSA if args[-1] is lancamento.Visao.TITULAR else conta

    from coir.db.sessao import conectar

    monkeypatch.setattr(lancamento, "movimentar", movimentar)
    with conectar(demo) as fabrica, fabrica() as s:
        assert eventos._erro_do_livro(s, 1, REFS, FISCAIS) is conta


def test_so_o_evento_mais_antigo_do_ativo_e_seguro_e_o_numero_e_o_que_entra(demo: Path) -> None:
    """Dois desdobramentos seguidos de GGBR4 (300 na conta Ágora): primeiro só o de março é seguro,
    com 300. Lançado, o de junho passa a ser seguro, com 600: o que o usuário confere é o que entra.
    Bonificação sem custo, cisão e grupamento extremo ficam para o usuário."""
    pasta = _pacote_eventos(demo.parent, [
        "GGBR,BRGGBRTESTE1,DESDOBRAMENTO,100,2023-02-28,2023-02-01,BRGGBRTESTE1,,,",
        "GGBR,BRGGBRTESTE1,DESDOBRAMENTO,100,2023-05-31,2023-05-01,BRGGBRTESTE1,,,",
        "GGBR,BRGGBRTESTE1,BONIFICACAO,5,2023-08-31,2023-08-01,BRGGBRTESTE1,,,",
        "GGBR,BRGGBRTESTE1,GRUPAMENTO,0.01,2023-10-31,2023-10-01,BRGGBRTESTE1,,,",
        "GGBR,BRGGBRTESTE1,CIS RED CAP,28.29,2023-11-30,2023-11-01,BRGOAUTESTE1,,,",
    ])  # fmt: skip

    def seguras() -> list[eventos.Proposta]:
        return [p for p in eventos.propostas(demo, 1, REFS, FISCAIS, pasta)
                if p.segura and p.codigo == "GGBR4" and p.situacao == "pendente"]  # fmt: skip

    [primeira] = seguras()
    assert (primeira.data, primeira.dados.quantidade) == (date(2023, 3, 1), 300)
    r1 = eventos.lancar_seguras(demo, 1, [primeira.chave], REFS, FISCAIS, pasta, HOJE)
    [segunda] = seguras()
    assert (segunda.data, segunda.dados.quantidade) == (date(2023, 6, 1), 600)
    r2 = eventos.lancar_seguras(demo, 1, [segunda.chave], REFS, FISCAIS, pasta, HOJE)
    assert (len(r1.ids), r1.recusadas, len(r2.ids), r2.recusadas) == (1, (), 1, ())
    lancados = sorted(eventos.listar(demo, 1), key=lambda e: e.dados.data)
    assert [e.dados.quantidade for e in lancados] == [300, 600]
    assert _carteira(demo, date(2023, 6, 30))["GGBR4"][0] == 1200
    assert seguras() == []  # bonificação sem custo pede conferência e segura os seguintes
    resto = {p.dados.tipo: p for p in eventos.propostas(demo, 1, REFS, FISCAIS, pasta)
             if p.codigo == "GGBR4" and p.situacao == "pendente"}  # fmt: skip
    assert "lance antes o evento anterior" not in resto[TipoEvento.BONIFICACAO].nota
    assert "lance antes o evento anterior" in resto[TipoEvento.GRUPAMENTO].nota
    eventos.excluir_lote(demo, 1, [*r1.ids, *r2.ids], REFS, FISCAIS)
    assert eventos.listar(demo, 1) == []


def test_restituicao_de_capital_proposta_so_com_o_valor(demo: Path) -> None:
    """A quantidade da linha da B3 é a posição sobre a qual o dinheiro foi pago: levada ao evento
    (que tira), zeraria a posição e a venda seguinte viraria venda a descoberto."""
    movimentos = planilha(demo.parent / "movimentacao-2023.xlsx", {"Movimentação": [
        CAB_MOV,
        ["Credito", "10/05/2023", "Restituição de Capital", "GGBR4 - GERDAU S.A.", AGORA_B3, 300,
         0.1, 30],
    ]})  # fmt: skip
    importar_planilhas(demo, [movimentos], 1, AGORA)
    [p] = eventos.propostas(demo, 1, REFS)
    assert (p.dados.tipo, p.dados.cv, p.dados.quantidade, p.dados.valor) == (
        TipoEvento.REDUCAO_CAPITAL,
        "V",
        None,
        30,
    )
    eventos.salvar(demo, 1, p.dados, REFS, FISCAIS)
    quantidade, custo = _carteira(demo, date(2023, 5, 10))["GGBR4"]
    assert quantidade == 300 and custo < D(18687)


def test_aviso_quando_a_movimentacao_nao_cobre_as_notas(demo: Path) -> None:
    """Sem a movimentação da B3, subscrições e restituições não aparecem: a tela avisa; com ela
    cobrindo só parte das notas, diz o período que falta."""
    assert "Sem a movimentação da B3" in (eventos.lacuna_movimentacao(demo, 1) or "")
    movimentos = planilha(demo.parent / "movimentacao-2023.xlsx", {"Movimentação": [
        CAB_MOV,
        ["Credito", "03/03/2023", "Desdobro", "GGBR4 - GERDAU S.A.", AGORA_B3, 300, "-", "-"],
    ]})  # fmt: skip
    importar_planilhas(demo, [movimentos], 1, AGORA)
    aviso = eventos.lacuna_movimentacao(demo, 1) or ""
    assert "começa em 03/2023" in aviso or "termina em 03/2023" in aviso


def test_proposta_da_movimentacao_nunca_e_segura(demo: Path) -> None:
    """A movimentação traz a data do crédito, não a data ex: pede conferência."""
    movimentos = planilha(demo.parent / "movimentacao-2023.xlsx", {"Movimentação": [
        CAB_MOV,
        ["Credito", "03/03/2023", "Desdobro", "GGBR4 - GERDAU S.A.", AGORA_B3, 300, "-", "-"],
    ]})  # fmt: skip
    importar_planilhas(demo, [movimentos], 1, AGORA)
    [p] = eventos.propostas(demo, 1, REFS)
    assert (p.situacao, p.segura) == ("pendente", False)


def test_pendencia_anterior_do_ativo_tira_a_proposta_das_seguras(demo: Path) -> None:
    """Bonificação pendente (sem custo) antes do desdobramento: a quantidade do desdobramento
    depende dela, então ele espera a conferência. Conferida a bonificação, ele volta a ser seguro
    e com a quantidade certa (300 + 15 = 315)."""
    pasta = _pacote_eventos(demo.parent, [
        "GGBR,BRGGBRTESTE1,BONIFICACAO,5,2023-02-28,2023-02-01,BRGGBRTESTE1,,,",
        "GGBR,BRGGBRTESTE1,DESDOBRAMENTO,100,2023-05-31,2023-05-01,BRGGBRTESTE1,,,",
    ])  # fmt: skip
    por_tipo = {p.dados.tipo: p for p in eventos.propostas(demo, 1, REFS, FISCAIS, pasta)
                if p.codigo == "GGBR4"}  # fmt: skip
    assert not por_tipo[TipoEvento.DESDOBRAMENTO].segura
    eventos.salvar(demo, 1, replace(por_tipo[TipoEvento.BONIFICACAO].dados, valor=D("150")),
                   REFS, FISCAIS)  # fmt: skip
    [desdobro] = [p for p in eventos.propostas(demo, 1, REFS, FISCAIS, pasta)
                  if p.dados.tipo is TipoEvento.DESDOBRAMENTO and p.codigo == "GGBR4"]  # fmt: skip
    assert (desdobro.segura, desdobro.dados.quantidade) == (True, 315)
    assert "lance antes" not in desdobro.nota


def test_dois_eventos_do_ativo_na_mesma_data_pedem_conferencia(demo: Path) -> None:
    """A ordem deles muda a quantidade (ex.: grupamento e desdobramento no mesmo dia)."""
    pasta = _pacote_eventos(demo.parent, [
        "GGBR,BRGGBRTESTE1,DESDOBRAMENTO,100,2023-05-31,2023-05-01,BRGGBRTESTE1,,,",
        "GGBR,BRGGBRTESTE1,GRUPAMENTO,0.5,2023-05-31,2023-05-01,BRGGBRTESTE1,,,",
    ])  # fmt: skip
    assert not [p for p in eventos.propostas(demo, 1, REFS, FISCAIS, pasta)
                if p.codigo == "GGBR4" and p.segura]  # fmt: skip


def test_evento_que_emite_outra_classe_nao_e_seguro(demo: Path) -> None:
    """Desdobramento que emite outro ISIN: a proposta credita a ação possuída, por isso pede
    conferência."""
    pasta = _pacote_eventos(demo.parent, [
        "GGBR,BRGGBRTESTE1,DESDOBRAMENTO,100,2023-02-28,2023-02-01,BRGOAUTESTE1,,,",
    ])  # fmt: skip
    [p] = [x for x in eventos.propostas(demo, 1, REFS, FISCAIS, pasta) if x.codigo == "GGBR4"]
    assert not p.segura


def test_oferta_nao_esconde_proposta_proxima_do_mesmo_ativo(demo: Path) -> None:
    """Follow-on em 25/05/2023 e bonificação com data ex em 01/06/2023: a compra não conta como o
    evento já lançado."""
    pasta = _pacote_eventos(demo.parent, [
        "GGBR,BRGGBRTESTE1,BONIFICACAO,5,2023-05-31,2023-05-01,BRGGBRTESTE1,,,",
    ])  # fmt: skip
    oferta = DadosEvento(tipo=TipoEvento.OFERTA_PUBLICA, data=date(2023, 5, 25), conta=AGORA_CONTA,
                         ticker="GGBR4", cv="C", quantidade=D(100), valor=D(2000))  # fmt: skip
    eventos.salvar(demo, 1, oferta, REFS, FISCAIS)
    [p] = [x for x in eventos.propostas(demo, 1, REFS, FISCAIS, pasta) if x.codigo == "GGBR4"]
    assert (p.dados.tipo, p.situacao) == (TipoEvento.BONIFICACAO, "pendente")


def _dois_desdobramentos(demo: Path) -> tuple[Path, list[str]]:
    """Dois desdobramentos em sequência: só o primeiro é seguro."""
    pasta = _pacote_eventos(demo.parent, [
        "GGBR,BRGGBRTESTE1,DESDOBRAMENTO,100,2023-02-28,2023-02-01,BRGGBRTESTE1,,,",
        "GGBR,BRGGBRTESTE1,DESDOBRAMENTO,100,2023-05-31,2023-05-01,BRGGBRTESTE1,,,",
    ])  # fmt: skip
    lista = eventos.propostas(demo, 1, REFS, FISCAIS, pasta)
    return pasta, [p.chave for p in lista if p.segura]


def test_lote_recusado_volta_com_o_motivo_e_nao_trava_os_outros(
    demo: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Desdobramentos de GGBR4 e GOAU4 no mesmo lote: o motor recusa o de GGBR4; o outro entra."""
    oferta = DadosEvento(tipo=TipoEvento.OFERTA_PUBLICA, data=date(2023, 1, 10), conta=AGORA_CONTA,
                         ticker="GOAU4", cv="C", quantidade=D(100), valor=D(1000))  # fmt: skip
    eventos.salvar(demo, 1, oferta, REFS, FISCAIS)
    pasta = _pacote_eventos(demo.parent, [
        "GGBR,BRGGBRTESTE1,DESDOBRAMENTO,100,2023-02-28,2023-02-01,BRGGBRTESTE1,,,",
        "GOAU,BRGOAUTESTE1,DESDOBRAMENTO,100,2023-02-28,2023-02-01,BRGOAUTESTE1,,,",
    ])  # fmt: skip
    chaves = [p.chave for p in eventos.propostas(demo, 1, REFS, FISCAIS, pasta) if p.segura]
    assert len(chaves) == 2
    original = eventos.salvar_lote

    def recusa_ggbr(
        banco: Path, titular: int, lote: list[tuple[DadosEvento, int | None]], *resto: object
    ) -> list[int]:
        if any(d.ticker == "GGBR4" for d, _ in lote):
            raise ImportacaoError("não fecha")
        return original(banco, titular, lote, *resto)  # type: ignore[arg-type]

    monkeypatch.setattr(lancamento, "salvar_lote", recusa_ggbr)
    resultado = eventos.lancar_seguras(demo, 1, chaves, REFS, FISCAIS, pasta, HOJE)
    assert len(resultado.ids) == 1
    assert resultado.recusadas == (("GGBR4", "não fecha"),)
    assert _carteira(demo, date(2023, 3, 31))["GOAU4"][0] == 200


def test_lote_com_proposta_que_deixou_de_ser_segura_avisa(demo: Path) -> None:
    """A tela estava atrás do banco: pedir o segundo desdobramento antes do primeiro não lança nada
    com a quantidade errada; ele volta dizendo que precisa de conferência."""
    pasta = _pacote_eventos(demo.parent, [
        "GGBR,BRGGBRTESTE1,DESDOBRAMENTO,100,2023-02-28,2023-02-01,BRGGBRTESTE1,,,",
        "GGBR,BRGGBRTESTE1,DESDOBRAMENTO,100,2023-05-31,2023-05-01,BRGGBRTESTE1,,,",
    ])  # fmt: skip
    [segundo] = [p for p in eventos.propostas(demo, 1, REFS, FISCAIS, pasta)
                 if p.codigo == "GGBR4" and p.data == date(2023, 6, 1)]  # fmt: skip
    resultado = eventos.lancar_seguras(demo, 1, [segundo.chave], REFS, FISCAIS, pasta, HOJE)
    assert resultado.ids == ()
    assert resultado.recusadas == (("GGBR4", "agora precisa de conferência: lance na lista"),)


def test_desfazer_lote_com_evento_ja_excluido(demo: Path) -> None:
    pasta, chaves = _dois_desdobramentos(demo)
    resultado = eventos.lancar_seguras(demo, 1, chaves, REFS, FISCAIS, pasta, HOJE)
    eventos.excluir(demo, 1, max(resultado.ids), REFS, FISCAIS)
    eventos.excluir_lote(demo, 1, resultado.ids, REFS, FISCAIS, ignorar_ausentes=True)
    assert eventos.listar(demo, 1) == []


CAB_ORIGEM = ("emissor,isin,tipo,fator,data_com,aprovado_em,isin_emitido,preco,periodo,"
              "data_subscricao,origem,referencia,custo_atribuido\n")  # fmt: skip


def _pacote_bonus(demo: Path, *linhas: str) -> Path:
    pasta = demo.parent / "pacote"
    if not pasta.exists():
        _pacote_eventos(demo.parent, [])
    (pasta / "eventos_b3.csv").write_text(CAB_ORIGEM + "".join(f"{x}\n" for x in linhas),
                                          encoding="utf-8")  # fmt: skip
    referencias.definir_fonte_b3("local", pasta)  # as tabelas da bolsa do teste (ADR 0006)
    return pasta


def test_bonificacao_com_custo_da_cvm_e_segura_e_as_outras_nao(demo: Path) -> None:
    """Só com custo maior que zero lido do comunicado na CVM (cvm_ipe); o custo por ação e a fonte
    vão para a confirmação. 300 x 5% = 15 a 2,00 = 30,00."""
    pasta = _pacote_bonus(demo, "GGBR,BRGGBRTESTE1,BONIFICACAO,5,2023-05-31,2023-05-01,BRGGBRTESTE1"
                                ",,,,cvm_ipe,IPE RAD 1,2.00")  # fmt: skip
    [p] = [x for x in eventos.propostas(demo, 1, REFS, FISCAIS, pasta) if x.codigo == "GGBR4"]
    assert (p.segura, p.custo_por_acao, p.referencia) == (True, D("2.00"), "IPE RAD 1")
    assert p.dados.valor == D("30.00")
    resultado = eventos.lancar_seguras(demo, 1, [p.chave], REFS, FISCAIS, pasta, HOJE)
    assert (len(resultado.ids), resultado.recusadas) == (1, ())
    pasta = _pacote_bonus(demo, "GGBR,BRGGBRTESTE1,BONIFICACAO,5,2024-05-31,2024-05-01,BRGGBRTESTE1"
                                ",,,,b3,,2.00")  # fmt: skip
    [q] = [x for x in eventos.propostas(demo, 1, REFS, FISCAIS, pasta)
           if x.codigo == "GGBR4" and x.data.year == 2024]  # fmt: skip
    assert not q.segura


def test_bonificacao_noutra_classe_credita_a_classe_emitida(demo: Path) -> None:
    """GGBR4 recebe GOAU4 (ativo sem nota no banco): a proposta credita GOAU4, abre a posição ao
    gravar e nunca é segura."""
    pasta = _pacote_bonus(demo, "GGBR,BRGGBRTESTE1,BONIFICACAO,5,2023-05-31,2023-05-01,BRGOAUTESTE1"
                                ",,,,cvm_ipe,IPE RAD 1,2.00")  # fmt: skip
    [p] = [x for x in eventos.propostas(demo, 1, REFS, FISCAIS, pasta) if x.codigo == "GOAU4"]
    assert p.dados.natureza is NaturezaEvento.OUTRA_CLASSE
    assert not p.segura and "outra classe" in p.nota
    eventos.salvar(demo, 1, p.dados, REFS, FISCAIS)
    assert _carteira(demo, date(2023, 6, 30))["GOAU4"] == (D(15), D(30))
    assert _carteira(demo, date(2023, 6, 30))["GGBR4"][0] == 300


def test_subscricao_noutra_classe_credita_a_classe_emitida(demo: Path) -> None:
    pasta = _pacote_bonus(demo, "GGBR,BRGGBRTESTE1,SUBSCRICAO,10,2023-05-31,2023-05-01,BRGOAUTESTE1"
                                ",5.00,,,b3,,")  # fmt: skip
    [p] = [x for x in eventos.propostas(demo, 1, REFS, FISCAIS, pasta) if x.codigo == "GOAU4"]
    assert (p.dados.quantidade, p.dados.valor) == (30, D("150.00"))
    assert "outra classe" in p.nota
    eventos.salvar(demo, 1, p.dados, REFS, FISCAIS)
    assert _carteira(demo, date(2023, 6, 30))["GOAU4"] == (D(30), D(150))


def test_oferta_de_pme_leva_a_data_da_isencao_ao_motor(demo: Path) -> None:
    from coir.db.sessao import conectar
    from coir.servicos.apuracao import entradas

    oferta = DadosEvento(tipo=TipoEvento.OFERTA_PUBLICA, data=date(2019, 6, 17), conta=AGORA_CONTA,
                         ticker="AGRO3", cv="C", quantidade=D(100), valor=D(2700))  # fmt: skip
    eventos.salvar(demo, 1, oferta, REFS, FISCAIS)
    with conectar(demo) as fabrica, fabrica() as s:
        _, evs = entradas(s, REFS, FISCAIS)
    [e] = [x for x in evs if x.tipo is TipoEvento.OFERTA_PUBLICA]
    assert e.pme_ate == date(2023, 12, 31)


def _dividendo_em_bens(**troca: object) -> DadosEvento:
    base = DadosEvento(tipo=TipoEvento.DIVIDENDO_EM_BENS, data=date(2023, 3, 1), conta=AGORA_CONTA,
                       ticker="GGBR4", valor=D(2000), ticker_destino="KNRI11",
                       quantidade_destino=D(20), valor_corrente=D(1900))  # fmt: skip
    return replace(base, **troca)  # type: ignore[arg-type]


def test_dividendo_em_bens_poe_o_bem_na_carteira_e_o_valor_nos_dividendos_isentos(
    demo: Path,
) -> None:
    """B10(d) do parecer de 16/11/2026: o bem entra pelo menor entre o valor atribuído e o de
    mercado, e o valor atribuído vira dividendo isento da companhia que pagou (Lei 9.249/1995
    art. 10), mesmo sem linha na movimentação da B3."""
    from coir.domain.proventos import TipoProvento
    from coir.servicos.proventos import proventos_banco

    evento_id = eventos.salvar(demo, 1, _dividendo_em_bens(), REFS, FISCAIS)
    posicoes = _carteira(demo, date(2023, 3, 1))
    assert posicoes["KNRI11"] == (20, D(1900)) and posicoes["GGBR4"] == (300, D(18687))
    lista, _ = proventos_banco(demo, FISCAIS, 1)
    [provento] = [p for p in lista if p.origem == f"evento:{evento_id}"]
    assert (provento.tipo, provento.codigo, provento.liquido, provento.ano_declaracao) == (
        TipoProvento.DIVIDENDO, "GGBR4", D(2000), 2023)  # fmt: skip
    assert "20 KNRI11" in provento.observacao
    [lancado] = [e for e in eventos.listar(demo, 1) if e.id == evento_id]
    assert lancado.dados.valor_corrente == D(1900)


@pytest.mark.parametrize(
    ("troca", "motivo"),
    [
        ({"valor_corrente": None}, "valor de mercado"),
        ({"valor": D(0)}, "valor atribuído"),
        ({"ticker_destino": None}, "ativo recebido"),
        ({"quantidade_destino": None}, "quantidade recebida"),
        ({"quantidade": D(10)}, "só a quantidade recebida"),
    ],
)
def test_dividendo_em_bens_incompleto_nao_e_gravado(
    demo: Path, troca: dict[str, object], motivo: str
) -> None:
    with pytest.raises(ImportacaoError, match=motivo):
        eventos.salvar(demo, 1, _dividendo_em_bens(**troca), REFS, FISCAIS)
    assert eventos.listar(demo, 1) == []


def test_valor_de_mercado_so_vale_no_dividendo_em_bens(demo: Path) -> None:
    with pytest.raises(ImportacaoError, match="só vale no dividendo em bens"):
        eventos.salvar(demo, 1, replace(_desdobro(), valor_corrente=D(1)), REFS, FISCAIS)


def test_dividendo_em_bens_pelo_csv_e_o_mesmo_da_tela(demo: Path) -> None:
    from coir.db.sessao import conectar

    eventos.salvar(demo, 1, _dividendo_em_bens(), REFS, FISCAIS)
    linha = {"data": "2023-03-01", "corretora": "AGORA", "conta": "0", "ticker": "GGBR4",
             "tipo": "DIVIDENDO_EM_BENS", "cv": "", "quantidade": "", "valor": "2000",
             "corretora_destino": "", "conta_destino": "", "observacao": "", "origem": "",
             "ticker_destino": "KNRI11", "quantidade_destino": "20",
             "valor_corrente": "1900.00"}  # fmt: skip
    with conectar(demo) as fabrica, fabrica() as s:
        rel = eventos.importar_eventos(s, [linha], REFS, FISCAIS)
    assert (rel.novos, rel.ja_no_banco) == (0, 1)


def test_cisao_de_companhia_nao_identificada_continua_na_lista(demo: Path) -> None:
    """A companhia que nasceu da cisão ainda não está nas tabelas (código novo): a proposta fica, e
    o usuário informa o código. Antes a cisão sumia calada e a parte do custo ficava na antiga."""
    pasta = _pacote_eventos(demo.parent, [
        "GGBR,BRGGBRTESTE1,CIS RED CAP,28.29,2023-10-31,2023-10-01,BRNOVATESTE1,,,",
    ])  # fmt: skip
    [cisao] = [p for p in eventos.propostas(demo, 1, REFS, FISCAIS, pasta) if p.codigo == "GGBR4"]
    assert cisao.situacao == "pendente" and not cisao.segura
    assert (cisao.dados.tipo, cisao.dados.ticker_destino) == (TipoEvento.CISAO, None)
    assert cisao.dados.quantidade_destino == D("84.87") and "não identificou" in cisao.nota
    with pytest.raises(ImportacaoError, match="informe o ativo recebido"):
        eventos.salvar(demo, 1, replace(cisao.dados, percentual_custo=D("0.3")), REFS, FISCAIS)
    pronta = replace(cisao.dados, percentual_custo=D("0.3"), ticker_destino="GOAU4")
    eventos.salvar(demo, 1, pronta, REFS, FISCAIS)
    [depois] = [p for p in eventos.propostas(demo, 1, REFS, FISCAIS, pasta) if p.codigo == "GGBR4"]
    assert depois.situacao == "lançado"
