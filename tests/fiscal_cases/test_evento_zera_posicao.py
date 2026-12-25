"""Evento que zera a posição com custo sobrando, ou que cai em posição vendida: o custo (ou o ganho
da venda) não pode sumir sem virar resultado (regra 5). O ativo fica isolado, com o que fazer na
mensagem (parecer do especialista de 24/12/2026; IN RFB 1.585/2015 art. 58 caput e §8º)."""

from datetime import date

import pytest

from coir.domain.fiscal import TipoEvento, Visao
from coir.erros import MotorError
from tests.fiscal_cases.apoio import D, Livro

ATE = date(2024, 6, 28)


def _comprado(q: int = 100, preco: str = "10") -> Livro:
    livro = Livro()
    livro.nota(date(2024, 2, 1), livro.op("C", "PETR4", q, preco))
    return livro


def test_grupamento_que_zera_pede_o_leilao_de_fracao() -> None:
    """5 ações a 10,00 num grupamento de 10 para 1 dão 0,5 ação, e não zero."""
    livro = _comprado(5)
    livro.evento(date(2024, 3, 1), "PETR4", TipoEvento.GRUPAMENTO, "V", "5")
    with pytest.raises(MotorError, match=r"sobram R\$ 50,00 de custo.*leilão de fração"):
        livro.movimentos(ATE)
    [isolado] = livro.apurar(ATE).isolados
    assert isolado.ticker == "PETR4"


def test_resgate_total_sai_pelo_custo() -> None:
    """Resgate total lançado pelo custo (1.000,00) zera sem resultado na bolsa; pelo dinheiro menor
    que o custo (900,00), a mensagem diz o valor a lançar."""
    livro = _comprado()
    livro.evento(date(2024, 3, 1), "PETR4", TipoEvento.REDUCAO_CAPITAL, "V", "100", "1000")
    assert livro.carteira(ATE) == [] and not livro.apurar(ATE).isolados
    livro = _comprado()
    livro.evento(date(2024, 3, 1), "PETR4", TipoEvento.REDUCAO_CAPITAL, "V", "100", "900")
    with pytest.raises(MotorError, match="lance como valor o custo total"):
        livro.movimentos(ATE)


def test_resgate_total_em_duas_contas_com_precos_diferentes() -> None:
    """Conta 1 com 100 a 10,00 e conta 2 com 100 a 20,00: o custo fiscal é 1.500,00 em cada uma.
    Fecha na visão do titular, e na de conta (que não entra no imposto) não trava."""
    livro = _comprado()
    livro.nota(date(2024, 2, 1), livro.op("C", "PETR4", 100, "20"), conta=2, corretora="BTG")
    for conta, corretora in ((1, "XP"), (2, "BTG")):
        livro.evento(date(2024, 3, 1), "PETR4", TipoEvento.REDUCAO_CAPITAL, "V", "100", "1500",
                     conta=conta, corretora=corretora)  # fmt: skip
    for visao in Visao:
        assert livro.carteira(ATE, visao) == []


@pytest.mark.parametrize(
    ("tipo", "cv"),
    [(TipoEvento.BONIFICACAO, "C"), (TipoEvento.DESDOBRAMENTO, "C"),
     (TipoEvento.CUSTODIA_INICIAL, "C"), (TipoEvento.REDUCAO_CAPITAL, "V")],
)  # fmt: skip
def test_evento_em_posicao_vendida_nao_cobre_a_venda(tipo: TipoEvento, cv: str) -> None:
    livro = Livro()
    livro.nota(date(2024, 2, 1), livro.op("V", "PETR4", 100, "10"))
    livro.evento(date(2024, 3, 1), "PETR4", tipo, cv, "100", "0")
    with pytest.raises(MotorError, match="posição está vendida em -100"):
        livro.movimentos(ATE)


def test_vendido_deve_o_desdobramento() -> None:
    """V 100 a 10,00 a descoberto; desdobramento de 1 para 2 lançado como V 100: deve 200 com a
    mesma receita. Recompra de 200 a 4,00: 1.000,00 - 800,00 = 200,00."""
    livro = Livro()
    livro.nota(date(2024, 2, 1), livro.op("V", "PETR4", 100, "10"))
    livro.evento(date(2024, 3, 1), "PETR4", TipoEvento.DESDOBRAMENTO, "V", "100")
    livro.nota(date(2024, 4, 1), livro.op("C", "PETR4", 200, "4"))
    assert sum(m.resultado for m in livro.movimentos(ATE)) == D(200)
