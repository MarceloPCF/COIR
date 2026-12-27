"""Data de liquidação do termo informada pelo usuário (sem a movimentação da B3). A regra fiscal é a
da liquidação antecipada: a alienação do vendedor e a entrada das ações do comprador são da data em
que o contrato liquidou (IN RFB 1.585/2015 art. 59 §2º IV e art. 62)."""

import json
import sqlite3
from collections.abc import Sequence
from dataclasses import replace
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

import pytest
from hypothesis import given
from hypothesis import strategies as st

from coir import referencias
from coir.db.sessao import conectar
from coir.domain.fiscal import Visao
from coir.domain.referencias import TrocaTicker
from coir.engine.rateio import ratear
from coir.erros import ImportacaoError
from coir.servicos import termo_informado as servico
from coir.servicos.apuracao import apurar_banco, carteira_banco, ler_entradas
from coir.servicos.estado import Estado
from coir.servicos.importacao import aplicar_tabelas
from coir.servicos.termo import Contrato, LinhaLiquidacao, Liquidacao, liquidacoes
from coir.servicos.termo_informado import ChaveTermo, ParteInformada
from tools.banco_demo import criar

D = Decimal
REFS, FISCAIS = referencias.carregar(), referencias.carregar_fiscais()
AGORA = datetime(2026, 12, 27, 12, 0, 0)
MARCO, ABRIL, VENC = date(2026, 3, 10), date(2026, 4, 20), date(2026, 5, 4)
PERIODO = {1: (date(2026, 1, 2), date(2026, 6, 30))}


# ------------------------------------------------------------------------- casamento, sem o banco
def _contratos(*negocios: tuple[str, str], cv: str = "C") -> list[Contrato]:
    return [Contrato(chave=i, titular=1, corretora="AGORA", ativo=7, ticker="GGBR4", cv=cv,
                     pregao=date(2026, 3, 2), vencimento=VENC, quantidade=D(q), preco=D(p))
            for i, (q, p) in enumerate(negocios, 1)]  # fmt: skip


def _b3(dia: date, quantidade: str, cv: str = "C") -> LinhaLiquidacao:
    return LinhaLiquidacao(titular=1, corretora="AGORA", ativo=7, entrada=cv == "C", data=dia,
                           quantidade=D(quantidade))  # fmt: skip


def _liquidar(contratos: list[Contrato], informadas: Sequence[tuple[date, str]],
              linhas: Sequence[LinhaLiquidacao] = (), vendas: Sequence[date] = (),
              ) -> dict[int, Liquidacao]:  # fmt: skip
    return liquidacoes(contratos, linhas, PERIODO if linhas else {}, {(1, 7): list(vendas)},
                       {contratos[0].da_conta: [(d, D(q)) for d, q in informadas]})  # fmt: skip


@pytest.mark.parametrize("cv", ["C", "V"])
def test_data_informada_vale_e_cala_o_aviso(cv: str) -> None:
    """300 ações liquidadas em 10/03: a venda a termo, que sempre avisa sem a B3, e a compra com
    venda à vista no prazo deixam de avisar."""
    liq = _liquidar(_contratos(("300", "10"), cv=cv), [(MARCO, "300")], vendas=[ABRIL])[1]
    assert liq.partes == ((MARCO, D(300)),)
    assert not liq.sem_b3 and liq.aviso == liq.aviso_informada == ""
    assert liq.informadas == {MARCO}


def test_informar_o_vencimento_confirma_a_data_e_cala_o_aviso() -> None:
    liq = _liquidar(_contratos(("300", "10"), cv="V"), [(VENC, "300")])[1]
    assert liq.partes == ((VENC, D(300)),) and not liq.sem_b3 and liq.aviso == ""


def test_informada_em_parte_o_resto_fica_no_vencimento_sem_aviso() -> None:
    """A tela diz que o que faltar liquida no vencimento: o usuário já respondeu."""
    liq = _liquidar(_contratos(("300", "10"), cv="V"), [(MARCO, "100")])[1]
    assert liq.partes == ((MARCO, D(100)), (VENC, D(200)))
    assert liq.sem_b3 and liq.resto_declarado and liq.aviso == liq.aviso_informada == ""
    sem_nada = _liquidar(_contratos(("300", "10"), cv="V"), [])[1]
    assert "informe a data em Cadastros, aba Termo" in sem_nada.aviso
    assert not sem_nada.resto_declarado


def test_a_b3_prevalece_e_a_parte_informada_igual_nao_conta_duas_vezes() -> None:
    """A B3 mostra 100 em 10/03. O usuário informou as mesmas 100 e mais 200 em 20/04."""
    liq = _liquidar(_contratos(("300", "10")), [(MARCO, "100"), (ABRIL, "200")],
                    [_b3(MARCO, "100")])[1]  # fmt: skip
    assert liq.partes == ((MARCO, D(100)), (ABRIL, D(200)))
    assert liq.informadas == {ABRIL} and liq.aviso == ""
    # a movimentação importada cobre o contrato e não mostra as 200: vale o digitado, com aviso
    assert "não mostra as 200 ações de 20/04/2026" in liq.aviso_informada
    assert "10/03/2026" not in liq.aviso_informada


def test_a_mesma_liquidacao_com_a_data_do_pedido_nao_conta_duas_vezes() -> None:
    """Parecer de 27/12/2026: 1.000 a termo; a B3 mostra 400 em 16/06, e o usuário informou 400 em
    15/06 (o dia do pedido) e 300 em 22/06. São 400 + 300, e 300 no vencimento, não 400 + 400."""
    venc, fim = date(2026, 7, 3), date(2026, 6, 30)
    contrato = Contrato(chave=1, titular=1, corretora="AGORA", ativo=7, ticker="BBAS3", cv="C",
                        pregao=date(2026, 5, 4), vencimento=venc, quantidade=D(1000),
                        preco=D(25))  # fmt: skip
    informadas = {contrato.da_conta: [(date(2026, 6, 15), D(400)), (date(2026, 6, 22), D(300))]}
    liq = liquidacoes([contrato], [_b3(date(2026, 6, 16), "400")],
                      {1: (date(2026, 1, 2), fim)}, None, informadas)[1]  # fmt: skip
    assert liq.partes == ((date(2026, 6, 16), D(400)), (date(2026, 6, 22), D(300)), (venc, D(300)))
    assert liq.aviso == "" and "400 ações que você informou em 15/06/2026" in liq.aviso_informada
    assert "a B3 mostra em 16/06/2026" in liq.aviso_informada
    assert "não mostra" not in liq.aviso_informada  # a movimentação para antes do vencimento


def test_mesma_quantidade_a_mais_de_tres_pregoes_e_outra_liquidacao() -> None:
    contratos = _contratos(("300", "10"))
    perto, longe = date(2026, 3, 13), date(2026, 3, 16)  # 3 e 4 pregões depois de 10/03
    liq = _liquidar(contratos, [(perto, "100")], [_b3(MARCO, "100")])[1]
    assert liq.partes == ((MARCO, D(100)), (VENC, D(200)))
    liq = _liquidar(contratos, [(longe, "100")], [_b3(MARCO, "100")])[1]
    assert liq.partes == ((MARCO, D(100)), (longe, D(100)), (VENC, D(100)))


def test_mesma_data_com_quantidade_diferente_avisa() -> None:
    liq = _liquidar(_contratos(("1000", "10")), [(MARCO, "500")], [_b3(MARCO, "400")])[1]
    assert liq.partes == ((MARCO, D(500)), (VENC, D(500)))
    assert "você informou 500 ações e a B3 mostra 400 ações" in liq.aviso_informada


def test_informada_diferente_da_b3_usa_a_b3_e_avisa() -> None:
    liq = _liquidar(_contratos(("300", "10")), [(MARCO, "300")], [_b3(ABRIL, "300")])[1]
    assert liq.partes == ((ABRIL, D(300)),) and liq.informadas == frozenset()
    assert "a B3 mostra a liquidação em 20/04/2026" in liq.aviso_informada
    assert "300 ações do que você informou não cabem" in liq.aviso_informada


def test_informada_maior_que_o_contrato_sem_a_b3_avisa_sem_falar_dela() -> None:
    liq = _liquidar(_contratos(("100", "10")), [(MARCO, "300")])[1]
    assert liq.partes == ((MARCO, D(100)),)
    assert "passa do contrato em 200 ações" in liq.aviso_informada


def test_informada_em_contrato_de_varios_negocios() -> None:
    """600 a 10,00 e 400 a 10,50. A parte de 400 é o segundo negócio; a de 500 não identifica
    nenhum e se reparte 300 + 200, com aviso se houver venda no meio."""
    contratos = _contratos(("600", "10"), ("400", "10.5"))
    liq = _liquidar(contratos, [(MARCO, "400"), (ABRIL, "600")])
    assert liq[1].partes == ((ABRIL, D(600)),) and liq[2].partes == ((MARCO, D(400)),)
    assert liq[1].aviso_reparticao == ""
    liq = _liquidar(contratos, [(MARCO, "500"), (ABRIL, "500")], vendas=[date(2026, 3, 20)])
    assert liq[1].partes == ((MARCO, D(300)), (ABRIL, D(300)))
    assert liq[2].partes == ((MARCO, D(200)), (ABRIL, D(200)))
    assert "liquidação de 500 das 1000 ações" in liq[1].aviso_reparticao


def test_informada_de_outro_contrato_nao_vale() -> None:
    contrato = _contratos(("300", "10"))[0]
    outro = (*contrato.grupo[:5], date(2026, 6, 1))
    liq = liquidacoes([contrato], [], {}, None, {(outro, 0): [(MARCO, D(300))]})[1]
    assert liq.partes == ((VENC, D(300)),) and liq.sem_b3


def _dois(conta_b: int = 0, vence_b: date = date(2026, 5, 5)) -> tuple[Contrato, Contrato]:
    a = _contratos(("300", "10"))[0]
    return a, replace(a, chave=2, conta=conta_b, vencimento=vence_b)


def test_a_linha_da_b3_e_do_contrato_com_a_data_informada() -> None:
    """Dois contratos de 300, vencendo em 04 e 05/05, e uma linha da B3 de 300 em 10/03. Sem nada
    informado, ela é do que vence antes; com 10/03 (ou o dia do pedido) no segundo, é dele: 300
    ações antecipadas, e não 600."""
    a, b = _dois()
    linhas = [_b3(MARCO, "300")]
    assert liquidacoes([a, b], linhas, PERIODO)[1].partes == ((MARCO, D(300)),)
    for dia in (MARCO, date(2026, 3, 6)):
        liq = liquidacoes([a, b], linhas, PERIODO, None, {b.da_conta: [(dia, D(300))]})
        assert liq[1].partes == ((VENC, D(300)),) and liq[2].partes == ((MARCO, D(300)),)
    # ou informando que o primeiro foi até o vencimento
    liq = liquidacoes([a, b], linhas, PERIODO, None, {a.da_conta: [(VENC, D(300))]})
    assert liq[1].partes == ((VENC, D(300)),) and liq[2].partes == ((MARCO, D(300)),)
    assert "não mostra" in liq[1].aviso_informada and liq[2].aviso_informada == ""


def test_a_data_informada_e_so_da_conta_em_que_foi_digitada() -> None:
    """O mesmo contrato em duas contas da corretora: a data da conta 2 não muda a conta 1, que segue
    com o aviso dela."""
    a, b = _dois(conta_b=2, vence_b=VENC)
    informada = {b.da_conta: [(MARCO, D(300))]}
    liq = liquidacoes([a, b], [], {}, {(1, 7): [ABRIL]}, informada)
    assert liq[1].partes == ((VENC, D(300)),) and liq[1].aviso
    assert liq[2].partes == ((MARCO, D(300)),) and not liq[2].aviso


def test_a_mesma_liquidacao_entregue_em_dois_dias() -> None:
    """400 informadas em 09/03; a B3 mostra 200 em 10/03 e 200 em 11/03: são as mesmas 400."""
    linhas = [_b3(MARCO, "200"), _b3(date(2026, 3, 11), "200")]
    liq = _liquidar(_contratos(("1000", "10")), [(date(2026, 3, 9), "400")], linhas)[1]
    assert liq.partes == ((MARCO, D(200)), (date(2026, 3, 11), D(200)), (VENC, D(600)))
    assert "10/03/2026 e 11/03/2026, e vale a data da B3" in liq.aviso_informada


QUANTIDADES = st.integers(1, 12).map(lambda n: str(n * 100))
DIAS = st.integers(3, 30).map(lambda d: date(2026, 3, d))


@given(
    st.lists(st.tuples(QUANTIDADES, st.sampled_from(["10", "10.5"])), min_size=1, max_size=3),
    st.dictionaries(DIAS, QUANTIDADES, max_size=3),
    st.lists(st.tuples(DIAS, QUANTIDADES), max_size=3),
)
def test_as_partes_sempre_somam_o_contrato(
    negocios: list[tuple[str, str]], informadas: dict[date, str], da_b3: list[tuple[date, str]]
) -> None:
    """Para quaisquer datas informadas e linhas da B3: cada negócio mantém a quantidade, em ações
    inteiras, e o que a B3 mostra não muda por causa do que foi digitado."""
    contratos = _contratos(*negocios)
    linhas = [_b3(d, q) for d, q in da_b3]
    liq = _liquidar(contratos, list(informadas.items()), linhas)
    so_b3 = liquidacoes(contratos, linhas, PERIODO)
    for c in contratos:
        partes = dict(liq[c.chave].partes)
        assert sum(partes.values()) == c.quantidade
        assert all(q > 0 and q == q.to_integral_value() for q in partes.values())
        for dia, q in so_b3[c.chave].partes:
            assert dia == VENC or partes[dia] >= q


# ------------------------------------------------------------------- com o banco (demonstração)
PREGAO, MAIO, JUNHO = date(2008, 4, 18), date(2008, 5, 5), date(2008, 6, 17)


@pytest.fixture
def termo(tmp_path: Path) -> Path:
    """A compra de 300 GGBR4 a 62,20 de 18/04/2008 vira compra a termo de 60 dias, que vence em
    17/06/2008 (como em test_termo_liquidacao)."""
    banco = criar(tmp_path / "demo")
    with sqlite3.connect(banco) as con:
        con.execute("update operacao set mercado='TERMO', prazo_termo_dias=60 where id=1")
    con.close()
    return banco


def _chave(banco: Path) -> ChaveTermo:
    [contrato] = _listar(banco)
    return contrato.chave


def _listar(banco: Path) -> list[servico.ContratoTermo]:
    return servico.contratos(banco, 1, ler_entradas(banco, REFS, FISCAIS), FISCAIS.calendario)


def _gravar(banco: Path, *partes: tuple[date, str], chave: ChaveTermo | None = None) -> None:
    servico.gravar(banco, 1, chave or _chave(banco), [ParteInformada(d, D(q)) for d, q in partes],
                   REFS, FISCAIS, AGORA)  # fmt: skip


def _ggbr4(banco: Path, dia: date) -> tuple[Decimal, Decimal]:
    pos, _ = carteira_banco(banco, REFS, FISCAIS, dia, Visao.TITULAR)
    return next(((p.quantidade, p.custo) for p in pos if p.ticker == "GGBR4"), (D(0), D(0)))


def test_banco_data_informada_muda_o_dia_em_que_as_acoes_entram(termo: Path) -> None:
    [antes] = _listar(termo)
    assert (antes.vencimento, antes.quantidade, antes.informadas) == (JUNHO, D(300), ())
    assert [(u.data, u.quantidade, u.fonte) for u in antes.usadas] == [
        (JUNHO, D(300), servico.FONTE_VENCIMENTO)
    ]
    _, custo = _ggbr4(termo, JUNHO)
    _gravar(termo, (MAIO, "300"))
    assert _ggbr4(termo, date(2008, 5, 2)) == (D(0), D(0))
    assert _ggbr4(termo, MAIO) == (D(300), custo)  # o mesmo custo, um mês antes
    [depois] = _listar(termo)
    assert [(u.data, u.quantidade, u.fonte) for u in depois.usadas] == [
        (MAIO, D(300), servico.FONTE_INFORMADA)
    ]
    _gravar(termo)  # apagar volta ao vencimento
    assert _ggbr4(termo, MAIO) == (D(0), D(0)) and _listar(termo) == [antes]


def test_banco_informada_em_partes_reparte_o_custo(termo: Path) -> None:
    """100 em 05/05 e o resto no vencimento: 6.220,00 mais 1/3 dos custos da nota."""
    _, total = _ggbr4(termo, JUNHO)
    _gravar(termo, (MAIO, "100"))
    custos = ratear(total - D(18660), [D(6220), D(12440)])
    assert _ggbr4(termo, MAIO) == (D(100), D(6220) + custos[0])
    assert _ggbr4(termo, JUNHO) == (D(300), total)
    _gravar(termo, (MAIO, "200"))  # a mesma data com outra quantidade: troca, não soma
    assert _ggbr4(termo, MAIO)[0] == 200


def test_banco_releitura_aproveitada_ve_a_data_nova(termo: Path) -> None:
    """A leitura guardada das notas (cache das telas) não pode esconder a data informada."""
    lidas = ler_entradas(termo, REFS, FISCAIS)
    assert ler_entradas(termo, REFS, FISCAIS, lidas) is lidas
    _gravar(termo, (MAIO, "300"))
    novas = ler_entradas(termo, REFS, FISCAIS, lidas)
    assert [o.liquidacao_termo for n in novas[0] for o in n.operacoes if o.id == 1] == [MAIO]


def test_banco_a_data_informada_sobrevive_a_troca_de_codigo(termo: Path) -> None:
    """Uma troca de código que entra nas tabelas depois (pela coleta da B3 ou numa versão nova)
    regrava a operação com o código novo. A data informada continua valendo; antes ficava órfã, e
    o termo voltava ao vencimento sem aviso, mudando o custo e o mês do resultado."""
    with sqlite3.connect(termo) as con:
        [(texto,)] = con.execute("select json_nota from nota_corretagem where id=1")
        nota = json.loads(texto)
        nota["negocios_bovespa"][0].update(mercado="TERMO", prazo="60")
        con.execute("update nota_corretagem set json_nota=? where id=1", (json.dumps(nota),))
    con.close()
    _gravar(termo, (MAIO, "300"))
    troca = TrocaTicker(ticker_impresso="GGBR4", ticker="GGXX4", ate=date(2026, 12, 18))
    refs = REFS.model_copy(update={"trocas": (*REFS.trocas, troca)})
    assert aplicar_tabelas(termo, refs, AGORA)
    entradas = ler_entradas(termo, refs, FISCAIS)
    [contrato] = servico.contratos(termo, 1, entradas, FISCAIS.calendario)
    assert (contrato.ticker, contrato.chave.ticker, contrato.quantidade) == (
        "GGXX4", "GGBR4", D(300))  # fmt: skip
    assert [(u.data, u.quantidade, u.fonte) for u in contrato.usadas] == [
        (MAIO, D(300), servico.FONTE_INFORMADA)
    ]
    assert [p.data for p in contrato.informadas] == [MAIO]


@pytest.mark.parametrize(
    ("partes", "erro"),
    [
        ([(PREGAO, "300")], "depois do pregão"),
        ([(date(2008, 6, 18), "300")], "até o vencimento"),
        ([(date(2008, 5, 3), "300")], "não é dia de pregão"),  # sábado
        ([(date(2008, 5, 1), "300")], "não é dia de pregão"),  # feriado
        ([(MAIO, "301")], "somam 301 ações, e o contrato tem 300"),
        ([(MAIO, "200"), (JUNHO, "200")], "somam 400"),
        ([(MAIO, "100"), (MAIO, "100")], "duas vezes"),
        ([(MAIO, "0")], "maior que zero"),
        ([(MAIO, "-5")], "maior que zero"),
        ([(MAIO, "1.5")], "número inteiro"),
        ([(date(2030, 5, 2), "300")], "ainda não chegou"),
    ],
)
def test_banco_recusa_o_que_nao_cabe_no_contrato(
    termo: Path, partes: list[tuple[date, str]], erro: str
) -> None:
    _gravar(termo, (MAIO, "50"))
    with pytest.raises(ImportacaoError, match=erro):
        _gravar(termo, *partes)
    assert [p.quantidade for p in _listar(termo)[0].informadas] == [D(50)]  # nada mudou


def test_banco_recusa_contrato_de_outro_titular_ou_inexistente(termo: Path) -> None:
    chave = _chave(termo)
    with pytest.raises(ImportacaoError, match="outro titular"):
        servico.gravar(termo, 2, chave, [ParteInformada(MAIO, D(300))], REFS, FISCAIS, AGORA)
    with pytest.raises(ImportacaoError, match="não está mais no COIR"):
        _gravar(termo, (MAIO, "300"), chave=chave._replace(ticker="PETR4"))


def test_banco_data_de_contrato_que_saiu_do_livro_so_pode_ser_apagada(termo: Path) -> None:
    _gravar(termo, (MAIO, "300"))
    chave = _chave(termo)
    with sqlite3.connect(termo) as con:
        con.execute("update operacao set mercado='VISTA', prazo_termo_dias=null where id=1")
    con.close()
    [solta] = _listar(termo)
    assert (solta.chave, solta.quantidade, solta.usadas) == (chave, D(0), ())
    estado = Estado(termo)
    estado.agora = lambda: AGORA
    estado.escolher_padrao(AGORA.date())
    assert [p.rota for p in estado.pendencias() if "data de termo" in p.texto] == ["/cadastros"]
    assert not [a for a in apurar_banco(termo, REFS, FISCAIS, date(2008, 12, 31)).avisos
                if a.startswith("Termo:")]  # fmt: skip
    _gravar(termo, chave=chave)
    assert _listar(termo) == []


def test_banco_venda_a_termo_sem_acoes_na_data_nao_grava(termo: Path) -> None:
    """Compra de 300 em 18/04 e venda a termo delas no mesmo pregão não existe aqui: a venda a termo
    descoberta liquidada em data sem ações para entregar é recusada pelo motor, e nada muda."""
    with sqlite3.connect(termo) as con:
        con.execute("update operacao set cv='V' where id=1")
    con.close()
    with conectar(termo) as fabrica, fabrica() as s:
        assert servico.pendencia_antes(s, 1, REFS, FISCAIS) is not None
    with pytest.raises(ImportacaoError, match="a data de liquidação não fecha com as operações"):
        _gravar(termo, (MAIO, "300"))
    assert _listar(termo)[0].informadas == ()
