"""Data da liquidação do termo pela movimentação da B3 (linha "Liquidação Termo"): antecipada,
parcial, no vencimento e sem a movimentação do período (vencimento, com aviso só quando há algo a
conferir, e um por contrato). A regra fiscal
(alienação na liquidação, no vencimento ou antecipada: IN RFB 1.585/2015 art. 59 §2º IV) está
nos casos de tests/fiscal_cases/test_termo_liquidacao_antecipada.py."""

import json
import sqlite3
from collections import defaultdict
from datetime import date, datetime, timedelta
from decimal import Decimal
from pathlib import Path

import pytest
from hypothesis import given
from hypothesis import strategies as st

from coir import referencias
from coir.db.sessao import conectar
from coir.domain.fiscal import NotaMotor, OperacaoMotor, TipoAtivo, Visao
from coir.domain.parametros import IsencaoPME
from coir.engine.rateio import ratear
from coir.servicos.apuracao import Entradas, apurar_banco, carteira_banco, entradas, termos_banco
from coir.servicos.b3 import importar_planilhas
from coir.servicos.termo import (
    Contrato,
    LinhaLiquidacao,
    Liquidacao,
    codigos_do_produto,
    e_liquidacao_termo,
    liquidacoes,
)
from tests.unit.test_importador_b3 import CAB_MOV, planilha
from tools.banco_demo import criar

D = Decimal
AGORA = datetime(2026, 10, 19, 12, 0, 0)
REFS, FISCAIS = referencias.carregar(), referencias.carregar_fiscais()
AGORA_B3 = "AGORA CORRETORA DE TITULOS E VALORES MOBILIARIOS S/A"
PREGAO = date(2008, 4, 18)  # da compra do banco de demonstração usada como termo
PRODUTO = "Termo Acoes - GGBR4T - GERDAU S.A."


def _contrato(chave: int = 1, quantidade: str = "300", cv: str = "C", **troca: object) -> Contrato:
    dados: dict[str, object] = {
        "chave": chave, "titular": 1, "corretora": "AGORA", "ativo": 7, "ticker": "GGBR4",
        "cv": cv, "pregao": date(2026, 3, 2), "vencimento": date(2026, 5, 4),
        "quantidade": D(quantidade),
    }  # fmt: skip
    dados.update(troca)
    return Contrato(**dados)  # type: ignore[arg-type]


def _linha(
    dia: date, quantidade: str, entrada: bool = True, ativo: int = 7, preco: str | None = None
) -> LinhaLiquidacao:
    return LinhaLiquidacao(titular=1, corretora="AGORA", ativo=ativo, entrada=entrada, data=dia,
                           quantidade=D(quantidade),
                           preco=None if preco is None else D(preco))  # fmt: skip


PERIODO = {1: (date(2026, 1, 2), date(2026, 6, 30))}


def test_rotulo_e_codigo_da_linha_de_termo() -> None:
    assert e_liquidacao_termo("Liquidação Termo") and e_liquidacao_termo(" LIQUIDACAO  TERMO ")
    assert not e_liquidacao_termo("Transferência - Liquidação")
    assert codigos_do_produto("Termo Acoes - PETR4T - PETROBRAS", "TERMO") == ["PETR4", "TERMO"]
    assert codigos_do_produto("Termo de Ação PETR4T", "PETR4T") == ["PETR4", "PETR4T"]
    assert codigos_do_produto("TAEE11T - TAESA", "TAEE11T") == ["TAEE11", "TAEE11T"]
    assert codigos_do_produto("PETR4 - PETROBRAS", "PETR4") == ["PETR4"]


def test_liquidacao_antecipada_total() -> None:
    liq = liquidacoes([_contrato()], [_linha(date(2026, 3, 16), "300")], PERIODO)[1]
    assert liq.partes == ((date(2026, 3, 16), D(300)),) and liq.aviso == ""


def test_liquidacao_no_vencimento_sem_aviso() -> None:
    liq = liquidacoes([_contrato()], [_linha(date(2026, 5, 4), "300")], PERIODO)[1]
    assert liq.partes == ((date(2026, 5, 4), D(300)),) and liq.aviso == ""


def test_antecipada_parcial_e_o_resto_no_vencimento() -> None:
    linhas = [_linha(date(2026, 3, 16), "100"), _linha(date(2026, 5, 4), "200")]
    liq = liquidacoes([_contrato()], linhas, PERIODO)[1]
    assert liq.partes == ((date(2026, 3, 16), D(100)), (date(2026, 5, 4), D(200)))
    assert liq.aviso == ""


def test_venda_a_termo_casa_com_o_debito() -> None:
    linhas = [_linha(date(2026, 3, 16), "300", entrada=True),
              _linha(date(2026, 4, 1), "300", entrada=False)]  # fmt: skip
    liq = liquidacoes([_contrato(cv="V")], linhas, PERIODO)[1]
    assert liq.partes == ((date(2026, 4, 1), D(300)),)


def test_linha_fora_do_contrato_ou_de_outro_ativo_nao_conta() -> None:
    linhas = [_linha(date(2026, 3, 2), "300"),  # no próprio pregão
              _linha(date(2026, 5, 5), "300"),  # depois do vencimento
              _linha(date(2026, 3, 16), "300", ativo=8)]  # fmt: skip
    liq = liquidacoes([_contrato()], linhas, PERIODO)[1]
    assert liq.partes == ((date(2026, 5, 4), D(300)),)
    assert ("importada a liquidação de 300 ações da compra a termo de 02/03/2026"
            in liq.aviso)  # fmt: skip


def test_dois_contratos_do_mesmo_ativo_cada_um_com_a_sua_linha() -> None:
    """A linha com a quantidade exata do contrato vem antes da ordem das datas."""
    contratos = [_contrato(1, "300"), _contrato(2, "100", pregao=date(2026, 3, 3),
                                                vencimento=date(2026, 5, 5))]  # fmt: skip
    linhas = [_linha(date(2026, 3, 10), "100"), _linha(date(2026, 3, 20), "300")]
    liq = liquidacoes(contratos, linhas, PERIODO)
    assert liq[1].partes == ((date(2026, 3, 20), D(300)),)
    assert liq[2].partes == ((date(2026, 3, 10), D(100)),)


def test_sem_movimentacao_a_venda_a_termo_sempre_avisa() -> None:
    """Quem antecipa é o comprador: o vendedor não tem como saber sem a B3 (parecer de
    17/11/2026)."""
    sem = liquidacoes([_contrato(cv="V")], [], {})[1]
    curta = liquidacoes([_contrato(cv="V")], [], {1: (date(2026, 3, 1), date(2026, 4, 30))})[1]
    for liq in (sem, curta):
        assert liq.partes == ((date(2026, 5, 4), D(300)),)
        assert liq.aviso.startswith("Termo: o COIR usou o vencimento, 04/05/2026")
        assert "venda a termo" in liq.aviso and "importe a movimentação da B3" in liq.aviso


def test_sem_movimentacao_a_compra_a_termo_so_avisa_com_venda_na_janela() -> None:
    """Compra a termo: venda à vista do ativo entre o pregão e o vencimento pode ter exigido a
    liquidação antecipada (entrega sem ações em custódia; parecer de 17/11/2026). Sem essa venda,
    liquidar no vencimento é o normal do contrato e não há aviso, nem com o vencimento em outro
    ano (pedido do usuário de 16/12/2026)."""
    assert liquidacoes([_contrato()], [], {})[1].aviso == ""
    fora = liquidacoes([_contrato()], [], {}, {(1, 7): [date(2026, 5, 4)]})[1]
    assert fora.aviso == ""  # venda no dia do vencimento: já com as ações do termo
    vendeu = liquidacoes([_contrato()], [], {}, {(1, 7): [date(2026, 4, 9)]})[1]
    assert vendeu.partes == ((date(2026, 5, 4), D(300)),)
    assert vendeu.aviso.startswith("Termo: houve venda à vista de GGBR4 em 09/04/2026")
    virada = _contrato(pregao=date(2025, 12, 1), vencimento=date(2026, 3, 2))
    normal = liquidacoes([virada], [], {}, {(1, 7): [date(2025, 11, 28), date(2026, 3, 2)]})[1]
    assert normal.partes == ((date(2026, 3, 2), D(300)),) and normal.aviso == ""
    vendeu = liquidacoes([virada], [], {}, {(1, 7): [date(2026, 2, 9), date(2025, 12, 30)]})[1]
    assert vendeu.aviso.startswith("Termo: houve venda à vista de GGBR4 em 30/12/2025")


@pytest.mark.parametrize(
    ("cv", "periodo", "vendas", "trecho"),
    [
        ("V", {}, [], "liquidação de 300 ações da venda a termo"),
        ("V", PERIODO, [], "importada a liquidação de 300 ações da venda a termo"),
        ("C", PERIODO, [], "importada a liquidação de 300 ações da compra a termo"),
        ("C", {}, [date(2026, 4, 9)], "houve venda à vista de GGBR4 em 09/04/2026"),
        ("C", {}, [], ""),
    ],
)
def test_contrato_em_varios_negocios_tem_um_aviso_com_a_soma(
    cv: str, periodo: dict[int, tuple[date, date]], vendas: list[date], trecho: str
) -> None:
    """A ordem executada em dois negócios (180 e 120) é um contrato só: o mesmo texto nas duas
    linhas, com as 300 ações. Cada linha continua com a sua quantidade e data."""
    negocios = [_contrato(1, "180", cv=cv), _contrato(2, "120", cv=cv)]
    liq = liquidacoes(negocios, [], periodo, {(1, 7): vendas})
    assert liq[1].partes == ((date(2026, 5, 4), D(180)),)
    assert liq[2].partes == ((date(2026, 5, 4), D(120)),)
    assert liq[1].aviso == liq[2].aviso
    assert trecho in liq[1].aviso if trecho else liq[1].aviso == ""


def test_o_aviso_soma_so_o_que_a_b3_nao_mostra() -> None:
    """Negócios de 180 e 120 e só 180 na B3: a linha liquidada não tem aviso; a outra diz 120."""
    negocios = [_contrato(1, "180"), _contrato(2, "120")]
    liq = liquidacoes(negocios, [_linha(date(2026, 3, 16), "180")], PERIODO)
    assert liq[1].partes == ((date(2026, 3, 16), D(180)),) and liq[1].aviso == ""
    assert liq[2].partes == ((date(2026, 5, 4), D(120)),)
    assert "a liquidação de 120 ações" in liq[2].aviso


@pytest.mark.parametrize(
    "troca",
    [
        {"titular": 2},
        {"corretora": "XP"},
        {"ativo": 8, "ticker": "GOAU4"},
        {"cv": "C"},
        {"pregao": date(2026, 3, 3)},
        {"vencimento": date(2026, 5, 5)},
    ],
)
def test_contratos_diferentes_continuam_com_avisos_separados(troca: dict[str, object]) -> None:
    """Outro titular, corretora, ativo, lado, pregão ou vencimento é outro contrato."""
    periodo = {1: PERIODO[1], 2: PERIODO[1]}
    contratos = [_contrato(1, "180", cv="V"), _contrato(2, "120", **{"cv": "V", **troca})]
    liq = liquidacoes(contratos, [], periodo)
    assert "a liquidação de 180 ações" in liq[1].aviso
    assert "a liquidação de 120 ações" in liq[2].aviso


# ---------------------------------------------- contrato em vários negócios: casamento com a B3
MARCO, ABRIL, VENC = date(2026, 3, 10), date(2026, 4, 20), date(2026, 5, 4)


def _negocios(*negocios: tuple[str, str], cv: str = "C") -> list[Contrato]:
    """Os negócios (quantidade, preço) de um contrato, com chaves 1, 2, ..."""
    return [_contrato(i, q, cv=cv, preco=D(p)) for i, (q, p) in enumerate(negocios, 1)]


def _partes(liq: Liquidacao) -> dict[date, int]:
    return {dia: int(q) for dia, q in liq.partes}


@pytest.mark.parametrize(
    "negocios", [[("1000", "10")], [("600", "10"), ("400", "10")], [("600", "10"), ("400", "10.5")]]
)
def test_linha_do_contrato_inteiro_vem_antes_mesmo_em_varios_negocios(
    negocios: list[tuple[str, str]],
) -> None:
    """A, de 1.000, vence em 04/05; B, de 300, em 01/06. A B3 mostra 300 em 10/03 e 1.000 em
    20/04: A liquida em 20/04 e B em 10/03, num negócio só ou em vários (pedido de 16/12/2026:
    com 600 + 400, A levava as 300 de B)."""
    b = _contrato(9, "300", vencimento=date(2026, 6, 1), preco=D("10.2"))
    liq = liquidacoes([*_negocios(*negocios), b], [_linha(MARCO, "300"), _linha(ABRIL, "1000")],
                      PERIODO)  # fmt: skip
    for chave, (quantidade, _) in enumerate(negocios, 1):
        assert _partes(liq[chave]) == {ABRIL: int(quantidade)}
    assert _partes(liq[9]) == {MARCO: 300}
    assert all(x.aviso == x.aviso_reparticao == "" for x in liq.values())


def test_antecipacao_parcial_sem_preco_vai_na_proporcao_dos_negocios() -> None:
    """500 de 1.000 (600 a 10,00 e 400 a 10,50): 500 x 600/1.000 = 300 e 500 x 400/1.000 = 200
    (parecer do especialista de 16/12/2026). O resto fica no vencimento, com o aviso da soma."""
    liq = liquidacoes(_negocios(("600", "10"), ("400", "10.5")), [_linha(MARCO, "500")], PERIODO)
    assert _partes(liq[1]) == {MARCO: 300, VENC: 300}
    assert _partes(liq[2]) == {MARCO: 200, VENC: 200}
    assert liq[1].aviso == liq[2].aviso and "a liquidação de 500 ações" in liq[1].aviso


def test_negocios_ao_mesmo_preco_liquidam_na_ordem_da_nota() -> None:
    """Ao mesmo preço a repartição não muda nada: 500 saem dos 600 do primeiro negócio, sem partir
    os dois."""
    linhas = [_linha(MARCO, "500"), _linha(ABRIL, "500")]
    liq = liquidacoes(_negocios(("600", "10"), ("400", "10")), linhas, PERIODO)
    assert _partes(liq[1]) == {MARCO: 500, ABRIL: 100} and _partes(liq[2]) == {ABRIL: 400}


def test_proporcao_em_acoes_inteiras_fecha_pelo_maior_resto() -> None:
    """100 de 333 + 333 + 334: 33,3, 33,3 e 33,4; a ação que sobra vai para o maior resto. Com
    10 de 300 + 300 + 300, 3,33 para cada: a que sobra vai para o primeiro da nota."""
    tres = _negocios(("333", "10"), ("333", "11"), ("334", "12"))
    liq = liquidacoes(tres, [_linha(MARCO, "100")], PERIODO)
    assert [_partes(liq[i])[MARCO] for i in (1, 2, 3)] == [33, 33, 34]
    assert [_partes(liq[i])[VENC] for i in (1, 2, 3)] == [300, 300, 300]
    iguais = _negocios(("300", "10"), ("300", "11"), ("300", "12"))
    liq = liquidacoes(iguais, [_linha(MARCO, "10")], PERIODO)
    assert [_partes(liq[i])[MARCO] for i in (1, 2, 3)] == [4, 3, 3]


@pytest.mark.parametrize("precos", [(None, None), ("10.5", "10")])
def test_linha_da_b3_por_negocio_vai_para_o_negocio_dela(precos: tuple[str | None, ...]) -> None:
    """A B3 mostra 400 em 10/03 e 600 em 20/04, e não as 1.000: cada linha é de um negócio."""
    linhas = [_linha(MARCO, "400", preco=precos[0]), _linha(ABRIL, "600", preco=precos[1])]
    liq = liquidacoes(_negocios(("600", "10"), ("400", "10.5")), linhas, PERIODO)
    assert _partes(liq[1]) == {ABRIL: 600} and _partes(liq[2]) == {MARCO: 400}
    assert all(x.aviso == x.aviso_reparticao == "" for x in liq.values())


def test_preco_da_linha_vale_mais_que_a_quantidade() -> None:
    """400 a 10,00: é parte do negócio de 600 a 10,00, e não o negócio de 400 a 10,50."""
    linhas = [_linha(MARCO, "400", preco="10.00")]
    liq = liquidacoes(_negocios(("600", "10"), ("400", "10.5")), linhas, PERIODO)
    assert _partes(liq[1]) == {MARCO: 400, VENC: 200} and _partes(liq[2]) == {VENC: 400}


def test_preco_que_nao_cabe_no_negocio_nao_identifica() -> None:
    """500 a 10,50 não cabe no negócio de 400 a 10,50: proporção, 300 e 200."""
    linhas = [_linha(MARCO, "500", preco="10.5")]
    liq = liquidacoes(_negocios(("600", "10"), ("400", "10.5")), linhas, PERIODO)
    assert (_partes(liq[1])[MARCO], _partes(liq[2])[MARCO]) == (300, 200)


@pytest.mark.parametrize(("preco", "marco"), [(None, (250, 250)), ("10", (500, 0)),
                                              ("10.5", (0, 500))])  # fmt: skip
def test_dois_negocios_da_mesma_quantidade(preco: str | None, marco: tuple[int, int]) -> None:
    """500 a 10,00 e 500 a 10,50, com uma linha de 500: a quantidade serve aos dois e não
    identifica nenhum (250 + 250); o preço, se vier, decide."""
    negocios = _negocios(("500", "10"), ("500", "10.5"))
    liq = liquidacoes(negocios, [_linha(MARCO, "500", preco=preco)], PERIODO)
    assert tuple(_partes(liq[i]).get(MARCO, 0) for i in (1, 2)) == marco


def test_linha_identificada_de_data_posterior_vem_antes_da_presumida() -> None:
    """200 sem preço em 10/03 e 600 a 10,00 em 20/04: as 600 são do primeiro negócio, e as 200 só
    podem ser do segundo. Nada foi presumido, e não há aviso de repartição."""
    linhas = [_linha(MARCO, "200"), _linha(ABRIL, "600", preco="10")]
    liq = liquidacoes(_negocios(("600", "10"), ("400", "10.5")), linhas, PERIODO,
                      {(1, 7): [date(2026, 4, 1)]})  # fmt: skip
    assert _partes(liq[1]) == {ABRIL: 600} and _partes(liq[2]) == {MARCO: 200, VENC: 200}
    assert liq[1].aviso_reparticao == liq[2].aviso_reparticao == ""


def test_linha_do_tamanho_do_contrato_com_preco_de_outro_nao_passa_na_frente() -> None:
    """A (600 a 10,00 + 400 a 10,50) liquida em 10/03, uma linha por negócio; C, de 1.000 a 11,00,
    em 20/04. A linha de 1.000 tem a soma de A, mas o preço dela não é de nenhum negócio de A."""
    c = _contrato(9, "1000", vencimento=date(2026, 6, 1), preco=D(11))
    linhas = [_linha(MARCO, "600", preco="10"), _linha(MARCO, "400", preco="10.5"),
              _linha(ABRIL, "1000", preco="11")]  # fmt: skip
    liq = liquidacoes([*_negocios(("600", "10"), ("400", "10.5")), c], linhas, PERIODO)
    assert [_partes(liq[i]) for i in (1, 2, 9)] == [{MARCO: 600}, {MARCO: 400}, {ABRIL: 1000}]


def test_linha_igual_ao_que_falta_vem_antes_da_ordem_das_datas() -> None:
    """Negócios de 600, 300 e 100; B, de 250, vence depois. A B3 mostra 600 a 10,00, depois 250 (de
    B) e 400, o que falta do contrato: 300 + 100 em 20/04."""
    b = _contrato(9, "250", vencimento=date(2026, 6, 1), preco=D(12))
    linhas = [_linha(MARCO, "600", preco="10"), _linha(date(2026, 3, 20), "250"),
              _linha(ABRIL, "400")]  # fmt: skip
    contratos = [*_negocios(("600", "10"), ("300", "10.5"), ("100", "10.6")), b]
    liq = liquidacoes(contratos, linhas, PERIODO)
    assert [_partes(liq[i]) for i in (1, 2, 3)] == [{MARCO: 600}, {ABRIL: 300}, {ABRIL: 100}]
    assert _partes(liq[9]) == {date(2026, 3, 20): 250}


@pytest.mark.parametrize(
    ("cv", "outro", "dia", "venda", "avisa"),
    [
        ("C", "10.5", MARCO, date(2026, 3, 11), True),  # venda entre as partes: o ganho muda
        ("C", "10.5", MARCO, date(2026, 3, 9), False),  # antes da primeira parte
        ("C", "10.5", MARCO, date(2026, 5, 5), False),  # depois da última: o contrato já fechou
        ("C", "10", MARCO, date(2026, 3, 11), False),  # mesmo preço: nada muda
        ("V", "10.5", MARCO, None, True),  # partes em meses diferentes
        ("V", "10.5", date(2026, 5, 1), None, False),  # no mesmo mês do vencimento
    ],
)
def test_aviso_da_reparticao_presumida_so_quando_ela_muda_algo(
    cv: str, outro: str, dia: date, venda: date | None, avisa: bool
) -> None:
    linhas = [_linha(dia, "500", entrada=cv == "C"), _linha(VENC, "500", entrada=cv == "C")]
    liq = liquidacoes(_negocios(("600", "10"), ("400", outro), cv=cv), linhas, PERIODO,
                      {(1, 7): [venda] if venda else []})  # fmt: skip
    assert liq[1].aviso == "" and liq[1].aviso_reparticao == liq[2].aviso_reparticao
    assert bool(liq[1].aviso_reparticao) is avisa
    if avisa:
        lado = "compra" if cv == "C" else "venda"
        assert (f"a liquidação de 500 das 1000 ações da {lado} a termo de 02/03/2026 (GGBR4, "
                "AGORA) em 10/03/2026" in liq[1].aviso_reparticao)  # fmt: skip


def test_aviso_da_reparticao_presumida_na_virada_do_ano() -> None:
    """Sem venda, a repartição ainda muda o custo da posição em 31/12 (ficha Bens e Direitos)."""
    contratos = [_contrato(i, q, pregao=date(2025, 12, 1), vencimento=date(2026, 3, 2),
                           preco=D(p))
                 for i, q, p in ((1, "600", "10"), (2, "400", "10.5"))]  # fmt: skip
    liq = liquidacoes(contratos, [_linha(date(2025, 12, 10), "500")], {})
    assert "em 10/12/2025, sem identificar o negócio da nota" in liq[1].aviso_reparticao


QUANTIDADES = st.integers(1, 12).map(lambda n: str(n * 100))
PRECOS = st.sampled_from(["10", "10.5", "11"])


@given(
    st.lists(st.tuples(QUANTIDADES, PRECOS), min_size=1, max_size=4),
    st.lists(st.tuples(st.integers(1, 63), st.integers(1, 1500), st.none() | PRECOS), max_size=5),
)
def test_as_partes_fecham_com_cada_negocio_e_nao_passam_da_b3(
    negocios: list[tuple[str, str]], da_b3: list[tuple[int, int, str | None]]
) -> None:
    """Para qualquer contrato e quaisquer linhas: cada negócio mantém a quantidade, em ações
    inteiras, e nenhuma data antes do vencimento leva mais do que a B3 mostra nela."""
    contratos = _negocios(*negocios)
    linhas = [_linha(date(2026, 3, 2) + timedelta(days=d), str(q), preco=p) for d, q, p in da_b3]
    liq = liquidacoes(contratos, linhas, PERIODO)
    por_dia: dict[date, Decimal] = defaultdict(Decimal)
    for c in contratos:
        assert sum(q for _, q in liq[c.chave].partes) == c.quantidade
        assert all(q > 0 and q == q.to_integral_value() for _, q in liq[c.chave].partes)
        for dia, q in liq[c.chave].partes:
            por_dia[dia] += q
    mostrado = sum((x.quantidade for x in linhas), D(0))
    casado = sum((q for dia, q in por_dia.items() if dia < VENC), D(0))
    for dia, q in por_dia.items():
        if dia < VENC:
            assert q <= sum(x.quantidade for x in linhas if x.data == dia)
    if mostrado >= sum(c.quantidade for c in contratos):
        assert all(x.aviso == "" for x in liq.values())  # a B3 mostra tudo: nada falta
    else:
        assert casado <= mostrado


# ------------------------------------------------------------------- com o banco (demonstração)
@pytest.fixture
def termo(tmp_path: Path) -> Path:
    """Banco de demonstração com a compra de 300 GGBR4 a 62,20 de 18/04/2008 (Agora, nota só
    com ela) transformada em compra a termo de 60 dias: vencimento em 17/06/2008."""
    banco = criar(tmp_path / "demo")
    con = sqlite3.connect(banco)
    with con:
        con.execute("update operacao set mercado='TERMO', prazo_termo_dias=60 where id=1")
    con.close()
    return banco


def _movimentacao(banco: Path, *linhas: list[object]) -> None:
    arquivo = planilha(banco.parent / "movimentacao-2008.xlsx", {"Movimentação": [
        CAB_MOV,
        ["Credito", "01/04/2008", "Dividendo", "BBAS3 - BANCO DO BRASIL S.A.", AGORA_B3, 1, 1, 1],
        *linhas,
        ["Credito", "01/12/2008", "Dividendo", "BBAS3 - BANCO DO BRASIL S.A.", AGORA_B3, 1, 1, 1],
    ]})  # fmt: skip
    importar_planilhas(banco, [arquivo], 1, AGORA)


def _ggbr4(banco: Path, dia: date) -> Decimal:
    pos, _ = carteira_banco(banco, REFS, FISCAIS, dia, Visao.TITULAR)
    return next((p.quantidade for p in pos if p.ticker == "GGBR4"), D(0))


def _avisos_termo(banco: Path) -> list[str]:
    ap = apurar_banco(banco, REFS, FISCAIS, date(2008, 12, 31))
    return [a for a in ap.avisos if a.startswith("Termo:")]


def test_banco_sem_movimentacao_liquida_no_vencimento(termo: Path) -> None:
    """Compra a termo sem venda do ativo no prazo do contrato: vencimento, sem aviso."""
    assert _ggbr4(termo, date(2008, 6, 16)) == 0
    assert _ggbr4(termo, date(2008, 6, 17)) == 300
    assert _avisos_termo(termo) == []


def _dividir(banco: Path, quantidade: int, preco: str, outro: str) -> None:
    """Parte a operação 1 (300 GGBR4) em dois negócios da mesma nota, com preços diferentes."""
    con = sqlite3.connect(banco)
    with con:
        [(nota, texto)] = con.execute(
            "select n.id, n.json_nota from nota_corretagem n join operacao o on o.nota_id = n.id "
            "where o.id = 1"
        )
        dados = json.loads(texto)
        [negocio] = dados["negocios_bovespa"]
        dados["negocios_bovespa"] = [negocio, negocio]
        con.execute("update nota_corretagem set json_nota=? where id=?", (json.dumps(dados), nota))
        colunas = [c[1] for c in con.execute("pragma table_info(operacao)") if c[1] != "id"]
        con.execute(f"insert into operacao ({', '.join(colunas)}) select "
                    f"{', '.join('ordem + 1' if c == 'ordem' else c for c in colunas)} "
                    "from operacao where id = 1")  # fmt: skip
        [(novo,)] = con.execute("select max(id) from operacao")
        for q, p, i in ((quantidade, preco, 1), (300 - quantidade, outro, novo)):
            con.execute("update operacao set quantidade=?, preco=?, total=? where id=?",
                        (str(q), p, str(q * D(p)), i))  # fmt: skip
    con.close()


def test_banco_contrato_em_dois_negocios_na_virada_do_ano_nao_avisa(termo: Path) -> None:
    """O caso que o usuário relatou (16/12/2026), com dados fictícios: dois negócios do mesmo
    contrato, vencimento no ano seguinte e nenhuma venda. Sem aviso; as 300 ações entram no
    vencimento (18/04/2008 + 300 dias = 12/02/2009), pela soma dos dois preços a termo."""
    _dividir(termo, 180, "62.20", "62.30")
    con = sqlite3.connect(termo)
    with con:
        con.execute("update operacao set prazo_termo_dias=300 where mercado='TERMO'")
    con.close()
    ap = apurar_banco(termo, REFS, FISCAIS, date(2009, 3, 31))
    assert [a for a in ap.avisos if a.startswith("Termo:")] == []
    assert _ggbr4(termo, date(2009, 2, 11)) == 0
    pos, _ = carteira_banco(termo, REFS, FISCAIS, date(2009, 2, 12), Visao.TITULAR)
    [p] = [x for x in pos if x.ticker == "GGBR4"]
    custos = sum((t.custo for t in termos_banco(termo, REFS, FISCAIS, date(2009, 2, 11))), D(0))
    assert (p.quantidade, p.custo) == (D(300), custos)
    assert custos > 180 * D("62.20") + 120 * D("62.30")  # mais os custos da nota


def test_banco_contrato_em_dois_negocios_com_precos_diferentes_avisa_uma_vez(termo: Path) -> None:
    """Movimentação de 2008 inteira sem a "Liquidação Termo": um aviso, com as 300 ações."""
    _dividir(termo, 180, "62.20", "62.30")
    _movimentacao(termo)
    [aviso] = _avisos_termo(termo)
    assert "importada a liquidação de 300 ações da compra a termo de 18/04/2008" in aviso


def test_banco_preco_da_b3_diz_o_negocio_da_antecipacao_parcial(termo: Path) -> None:
    """180 a 62,20 e 120 a 62,30; a B3 mostra 100 a 62,30 em 05/05/2008: são do segundo negócio.
    Entram por 6.230,00 mais a parte dos custos da nota (11.196,00 + 6.230,00 + 1.246,00)."""
    _dividir(termo, 180, "62.20", "62.30")
    _movimentacao(termo, ["Credito", "05/05/2008", "Liquidação Termo", PRODUTO, AGORA_B3, 100,
                          62.3, 6230])  # fmt: skip
    abertos = termos_banco(termo, REFS, FISCAIS, date(2008, 5, 2))
    assert sorted((t.liquidacao, t.quantidade) for t in abertos) == [
        (date(2008, 5, 5), D(100)),
        (date(2008, 6, 17), D(20)),
        (date(2008, 6, 17), D(180)),
    ]
    custos = sum((t.custo for t in abertos), D(0)) - D(18672)
    pos, _ = carteira_banco(termo, REFS, FISCAIS, date(2008, 5, 5), Visao.TITULAR)
    [p] = [x for x in pos if x.ticker == "GGBR4"]
    parte = ratear(custos, [D(11196), D(6230), D(1246)])[1]
    assert custos > 0 and (p.quantidade, p.custo) == (D(100), D(6230) + parte)


def test_banco_compra_a_termo_que_fecha_posicao_ja_vendida_avisa(termo: Path) -> None:
    """A posição vendida (300, venda de 01/04/2008) é anterior à compra a termo de 18/04 e não
    há venda no prazo: o serviço não manda aviso, só a marca, e o motor avisa pela posição. Com a
    "Liquidação Termo" da B3, a data é certa e não há aviso."""
    con = sqlite3.connect(termo)
    [(conta, ativo)] = con.execute(
        "select n.conta_id, o.ativo_id from operacao o "
        "join nota_corretagem n on n.id = o.nota_id where o.id=1"
    )
    con.close()
    with conectar(termo) as fabrica, fabrica() as s:
        notas, eventos = entradas(s, REFS, FISCAIS)
    [op] = [o for n in notas for o in n.operacoes if o.id == 1]
    assert op.sem_b3 and op.aviso == ""
    venda = NotaMotor(
        id=9999, titular=1, conta=conta, corretora="AGORA", numero="1", data=date(2008, 4, 1),
        custos=D(0), irrf=D(0), irrf_day_trade=D(0),
        operacoes=(OperacaoMotor(id=9999, ordem=0, ativo=ativo, ticker="GGBR4",
                                 tipo=TipoAtivo.ACAO, mercado="VISTA", cv="V", quantidade=D(300),
                                 preco=D(70), total=D(21000)),),
    )  # fmt: skip
    base = Entradas(sorted([*notas, venda], key=lambda n: n.data), eventos)
    ap = apurar_banco(termo, REFS, FISCAIS, date(2008, 12, 31), base=base)
    [aviso] = [a for a in ap.avisos if a.startswith("Termo:")]
    assert aviso.startswith("Termo: a posição de GGBR4 já estava vendida (-300) no fim do pregão")
    _movimentacao(termo, ["Credito", "05/05/2008", "Liquidação Termo", PRODUTO, AGORA_B3, 300,
                          62.2, 18660])  # fmt: skip
    with conectar(termo) as fabrica, fabrica() as s:
        notas, _ = entradas(s, REFS, FISCAIS)
    assert not any(o.sem_b3 for n in notas for o in n.operacoes)


def test_banco_venda_a_termo_sem_movimentacao_avisa(termo: Path) -> None:
    """A mesma operação como venda a termo descoberta (sem ações para entregar o motor para):
    aqui só o aviso, pelas entradas do serviço."""
    con = sqlite3.connect(termo)
    with con:
        con.execute("update operacao set cv='V' where id=1")
    con.close()
    with conectar(termo) as fabrica, fabrica() as s:
        notas, _ = entradas(s, REFS, FISCAIS)
    [op] = [o for n in notas for o in n.operacoes if o.id == 1]
    assert op.liquidacao_termo == date(2008, 6, 17)
    assert "17/06/2008" in op.aviso and "GGBR4" in op.aviso and "AGORA" in op.aviso


def test_banco_com_liquidacao_antecipada_pela_b3(termo: Path) -> None:
    _movimentacao(termo, ["Credito", "05/05/2008", "Liquidação Termo", PRODUTO, AGORA_B3, 300,
                          62.2, 18660])  # fmt: skip
    assert _ggbr4(termo, date(2008, 5, 2)) == 0
    assert _ggbr4(termo, date(2008, 5, 5)) == 300
    assert _avisos_termo(termo) == []
    assert termos_banco(termo, REFS, FISCAIS, date(2008, 5, 2))[0].liquidacao == date(2008, 5, 5)


def test_banco_com_liquidacao_antecipada_parcial(termo: Path) -> None:
    _movimentacao(termo, ["Credito", "05/05/2008", "Liquidação Termo", PRODUTO, AGORA_B3, 100,
                          62.2, 6220])  # fmt: skip
    assert _ggbr4(termo, date(2008, 5, 5)) == 100
    assert _ggbr4(termo, date(2008, 6, 17)) == 300
    pos, _ = carteira_banco(termo, REFS, FISCAIS, date(2008, 6, 17), Visao.TITULAR)
    sem_termo = next(p for p in pos if p.ticker == "GGBR4")
    pos_cheia, _ = carteira_banco(termo, REFS, FISCAIS, date(2008, 5, 5), Visao.TITULAR)
    parcial = next(p for p in pos_cheia if p.ticker == "GGBR4")
    custos = ratear(sem_termo.custo - D(18660), [D(6220), D(12440)])  # nota só com o termo
    assert parcial.custo == D(6220) + custos[0]
    [aviso] = _avisos_termo(termo)
    assert "importada a liquidação de 200 ações" in aviso


def test_linha_de_outro_titular_corretora_ou_sem_cadastro_nao_casa_e_o_aviso_diz() -> None:
    linhas = [
        LinhaLiquidacao(titular=2, corretora="AGORA", ativo=7, entrada=True,
                        data=date(2026, 3, 16), quantidade=D(300)),
        LinhaLiquidacao(titular=1, corretora="XP", ativo=7, entrada=True,
                        data=date(2026, 3, 16), quantidade=D(300)),
        LinhaLiquidacao(titular=1, corretora=None, ativo=7, entrada=True,
                        data=date(2026, 3, 16), quantidade=D(300)),
        LinhaLiquidacao(titular=1, corretora="AGORA", ativo=None, entrada=True,
                        data=date(2026, 3, 16), quantidade=D(300)),
    ]  # fmt: skip
    liq = liquidacoes([_contrato()], linhas, PERIODO)[1]
    assert liq.partes == ((date(2026, 5, 4), D(300)),)
    assert "Há 2 linhas " in liq.aviso and "não ligou a uma corretora" in liq.aviso


def test_dois_contratos_iguais_e_uma_linha_so_o_de_vencimento_anterior_consome() -> None:
    """Heurística (sem como distinguir): a linha vai para o contrato que vence antes."""
    contratos = [_contrato(1, vencimento=date(2026, 5, 5)), _contrato(2)]
    liq = liquidacoes(contratos, [_linha(date(2026, 3, 16), "300")], PERIODO)
    assert liq[2].partes == ((date(2026, 3, 16), D(300)),)
    assert liq[1].partes == ((date(2026, 5, 5), D(300)),) and liq[1].aviso


def test_partes_somam_a_operacao_e_contrato_sem_parte_fica_inteiro() -> None:
    from coir.servicos.apuracao import _partes_do_termo  # pyright: ignore[reportPrivateUsage]

    op = OperacaoMotor(id=1, ordem=1, ativo=7, ticker="GGBR4", tipo=TipoAtivo.ACAO,
                       mercado="TERMO", cv="C", quantidade=D(3), preco=D("10.01"),
                       total=D("30.04"))  # total da nota com arredondamento  # fmt: skip
    datas = ((date(2026, 3, 16), D(1)), (date(2026, 5, 4), D(2)))
    partes = _partes_do_termo(op, Liquidacao(datas, sem_b3=True, aviso="aviso"))
    assert [(p.quantidade, p.total, p.sem_b3, p.aviso) for p in partes] == [
        (D(1), D("10.01"), False, ""), (D(2), D("20.03"), True, "aviso")]  # fmt: skip
    assert _partes_do_termo(op, Liquidacao(())) == [op]


@pytest.mark.parametrize(
    ("aquisicao_ate", "elegiveis"),
    [
        (date(2008, 6, 17), {date(2008, 5, 16): True, date(2008, 6, 17): True}),
        (date(2008, 6, 16), {date(2008, 5, 16): True, date(2008, 6, 17): False}),
        (date(2008, 5, 15), {date(2008, 5, 16): False, date(2008, 6, 17): False}),
        (date(2008, 4, 17), {date(2008, 5, 16): False, date(2008, 6, 17): False}),
    ],
)
def test_pme_a_termo_exige_o_pregao_e_a_liquidacao_na_janela(
    termo: Path, aquisicao_ate: date, elegiveis: dict[date, bool]
) -> None:
    """Pregão de 18/04/2008, 100 antecipadas em 16/05 e 200 no vencimento, 17/06. A isenção (Lei
    13.043/2014 art. 16) é das ações adquiridas na janela, e a lei não diz qual data vale no termo:
    decisão do usuário de 26/12/2026, conservadora, exige as duas, cada parte pela sua liquidação.
    (Datas fictícias: a janela real começa em 10/07/2014.)"""
    _movimentacao(termo, ["Credito", "16/05/2008", "Liquidação Termo", PRODUTO, AGORA_B3, 100,
                          "62.20", 6220])  # fmt: skip
    janela = IsencaoPME(ticker="GGBR4", aquisicao_desde=date(2008, 1, 2),
                        aquisicao_ate=aquisicao_ate, vendas_ate=date(2008, 12, 31),
                        media_fim=D(70))  # fmt: skip
    fiscais = FISCAIS.model_copy(update={"pme": {"GGBR4": janela}})
    with conectar(termo) as fabrica, fabrica() as s:
        notas, _ = entradas(s, REFS, fiscais)
    ops = [o for n in notas for o in n.operacoes if o.mercado == "TERMO"]
    assert {o.liquidacao_termo: o.pme_ate is not None for o in ops} == elegiveis
    assert all((o.pme_media_fim is None) == (o.pme_ate is None) for o in ops)
    # avisa só a que perde a isenção por causa da liquidação, com as duas datas
    perdidas = [d for d, sim in elegiveis.items() if not sim and aquisicao_ate >= PREGAO]
    avisos = [a for a in apurar_banco(termo, REFS, fiscais, date(2008, 12, 31)).avisos
              if "isenção de PME" in a]  # fmt: skip
    assert len(avisos) == len(perdidas)
    for aviso, dia in zip(avisos, perdidas, strict=True):
        assert f"de 18/04/2008 liquidou em {dia:%d/%m/%Y}" in aviso
