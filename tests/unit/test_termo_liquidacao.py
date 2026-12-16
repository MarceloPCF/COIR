"""Data da liquidação do termo pela movimentação da B3 (linha "Liquidação Termo"): antecipada,
parcial, no vencimento e sem a movimentação do período (vencimento, com aviso só quando há algo a
conferir, e um por contrato). A regra fiscal
(alienação na liquidação, no vencimento ou antecipada: IN RFB 1.585/2015 art. 59 §2º IV) está
nos casos de tests/fiscal_cases/test_termo_liquidacao_antecipada.py."""

import json
import sqlite3
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

import pytest

from coir import referencias
from coir.db.sessao import conectar
from coir.domain.fiscal import Visao
from coir.engine.rateio import ratear
from coir.servicos.apuracao import apurar_banco, carteira_banco, entradas, termos_banco
from coir.servicos.b3 import importar_planilhas
from coir.servicos.termo import (
    Contrato,
    LinhaLiquidacao,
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
PRODUTO = "Termo Acoes - GGBR4T - GERDAU S.A."


def _contrato(chave: int = 1, quantidade: str = "300", cv: str = "C", **troca: object) -> Contrato:
    dados: dict[str, object] = {
        "chave": chave, "titular": 1, "corretora": "AGORA", "ativo": 7, "ticker": "GGBR4",
        "cv": cv, "pregao": date(2026, 3, 2), "vencimento": date(2026, 5, 4),
        "quantidade": D(quantidade),
    }  # fmt: skip
    dados.update(troca)
    return Contrato(**dados)  # type: ignore[arg-type]


def _linha(dia: date, quantidade: str, entrada: bool = True, ativo: int = 7) -> LinhaLiquidacao:
    return LinhaLiquidacao(titular=1, corretora="AGORA", ativo=ativo, entrada=entrada, data=dia,
                           quantidade=D(quantidade))  # fmt: skip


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
    assert "Há 2 linha(s)" in liq.aviso and "não ligou a uma corretora" in liq.aviso


def test_dois_contratos_iguais_e_uma_linha_so_o_de_vencimento_anterior_consome() -> None:
    """Heurística (sem como distinguir): a linha vai para o contrato que vence antes."""
    contratos = [_contrato(1, vencimento=date(2026, 5, 5)), _contrato(2)]
    liq = liquidacoes(contratos, [_linha(date(2026, 3, 16), "300")], PERIODO)
    assert liq[2].partes == ((date(2026, 3, 16), D(300)),)
    assert liq[1].partes == ((date(2026, 5, 5), D(300)),) and liq[1].aviso


def test_partes_somam_a_operacao_e_contrato_sem_parte_fica_inteiro() -> None:
    from coir.domain.fiscal import OperacaoMotor, TipoAtivo
    from coir.servicos.apuracao import _partes_do_termo  # pyright: ignore[reportPrivateUsage]
    from coir.servicos.termo import Liquidacao

    op = OperacaoMotor(id=1, ordem=1, ativo=7, ticker="GGBR4", tipo=TipoAtivo.ACAO,
                       mercado="TERMO", cv="C", quantidade=D(3), preco=D("10.01"),
                       total=D("30.04"))  # total da nota com arredondamento  # fmt: skip
    partes = _partes_do_termo(op, Liquidacao(((date(2026, 3, 16), D(1)),
                                              (date(2026, 5, 4), D(2))), "aviso"))  # fmt: skip
    assert [(p.quantidade, p.total, p.aviso) for p in partes] == [
        (D(1), D("10.01"), ""), (D(2), D("20.03"), "aviso")]  # fmt: skip
    assert _partes_do_termo(op, Liquidacao(())) == [op]
