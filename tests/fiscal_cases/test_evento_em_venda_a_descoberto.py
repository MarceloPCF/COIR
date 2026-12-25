"""Desdobramento, grupamento e bonificação com venda a descoberto: a quantidade devida ao doador
muda, a receita da venda não, e o resultado só sai na recompra. Fonte: IN RFB 1.585/2015 arts. 58
(caput e §7º II) e 76; Lei 13.043/2014 art. 9º (até 2025) e Lei 15.265/2025 art. 29 §§1º e 2º. O
lançamento da quantidade devida como V ou C sem valor é critério do COIR (parecer do especialista
de 25/12/2026); nenhuma das normas fala desses eventos na posição vendida."""

from datetime import date
from itertools import permutations

import pytest

from coir.domain.fiscal import TipoEvento, Visao
from coir.erros import MotorError
from tests.fiscal_cases.apoio import D, Livro

ATE = date(2024, 6, 28)
EX = date(2024, 3, 1)
A, B = {"conta": 1, "corretora": "XP"}, {"conta": 2, "corretora": "BTG"}


def _resultado(livro: Livro, visao: Visao = Visao.TITULAR) -> D:
    return sum((m.resultado for m in livro.movimentos(ATE, visao)), D(0))


@pytest.mark.parametrize(
    ("venda", "preco", "tipo", "cv", "ajuste", "recompra", "por", "esperado"),
    [
        # 10 para 1: deve 10 (tira 90); 200,00 - 150,00 = 50,00
        (100, "2", TipoEvento.GRUPAMENTO, "C", "90", 10, "15", "50"),
        # 105 em 10 para 1 seriam 10,5: deve 10 (tira 95); 210,00 - 150,00 = 60,00, posição zero
        (105, "2", TipoEvento.GRUPAMENTO, "C", "95", 10, "15", "60"),
        # bonificação de 10%, sem valor mesmo com custo atribuído: 1.100,00 - 990,00 = 110,00
        (100, "11", TipoEvento.BONIFICACAO, "V", "10", 110, "9", "110"),
    ],
)  # fmt: skip
def test_vendido_muda_a_quantidade_devida_e_nao_a_receita(
    venda: int, preco: str, tipo: TipoEvento, cv: str, ajuste: str, recompra: int, por: str,
    esperado: str,
) -> None:  # fmt: skip
    livro = Livro()
    livro.nota(date(2024, 2, 1), livro.op("V", "PETR4", venda, preco))
    livro.evento(EX, "PETR4", tipo, cv, ajuste)
    livro.nota(date(2024, 4, 1), livro.op("C", "PETR4", recompra, por))
    assert _resultado(livro) == D(esperado) and livro.carteira(ATE) == []


def test_desdobramento_com_recompra_em_partes() -> None:
    """V 100 a 30,00 = 3.000,00; 1 para 3 (V 200): deve 300, a 10,00 cada. Recompra de 150 a 8,00:
    1.500,00 - 1.200,00 = 300,00; de 150 a 11,00: 1.500,00 - 1.650,00 = -150,00."""
    livro = Livro()
    livro.nota(date(2024, 2, 1), livro.op("V", "PETR4", 100, "30"))
    livro.evento(EX, "PETR4", TipoEvento.DESDOBRAMENTO, "V", "200")
    livro.nota(date(2024, 4, 1), livro.op("C", "PETR4", 150, "8"))
    livro.nota(date(2024, 5, 2), livro.op("C", "PETR4", 150, "11"))
    resultados = [m.resultado for m in livro.movimentos(ATE) if m.resultado]
    assert resultados == [D(300), D(-150)]


def _duas_contas(comprada: int, vendida: int, *eventos: tuple[str, str, str]) -> Livro:
    """Conta A compra a 10,00 e conta B vende a 12,00; ``eventos``: (C/V, quantidade, valor), o C
    na conta A e o V na B."""
    livro = Livro()
    livro.nota(date(2024, 2, 1), livro.op("C", "PETR4", comprada, "10"), **A)
    livro.nota(date(2024, 2, 15), livro.op("V", "PETR4", vendida, "12"), **B)
    for cv, quantidade, valor in eventos:
        tipo = TipoEvento.BONIFICACAO if D(valor) or quantidade in ("10", "20") else (
            TipoEvento.DESDOBRAMENTO)  # fmt: skip
        livro.evento(EX, "PETR4", tipo, cv, quantidade, valor, **(A if cv == "C" else B))
    return livro


@pytest.mark.parametrize("ordem", list(permutations([("C", "100", "0"), ("V", "200", "0")])))
def test_comprado_numa_conta_e_vendido_em_outra(ordem: tuple[tuple[str, str, str], ...]) -> None:
    """Líquido -100 (100 da venda saem com 200,00 de ganho). 1 para 2: soma C 100 e V 200, líquido
    -200 com a mesma receita de 1.200,00. C 400 a 5,00: fecha 200 por 1.000,00, ganho 200,00, e
    abre 200 por 1.000,00. Por conta: A tem 200 por 1.000,00; B, 2.400,00 - 2.000,00 = 400,00."""
    livro = _duas_contas(100, 200, *ordem)
    livro.nota(date(2024, 4, 1), livro.op("C", "PETR4", 400, "5"), **B)
    for visao in (Visao.TITULAR, Visao.CONTA):
        assert _resultado(livro, visao) == D(400)
        [p] = livro.carteira(ATE, visao)
        assert (p.quantidade, p.custo) == (D(200), D(1000))


@pytest.mark.parametrize("ordem", list(permutations([("C", "150", "0"), ("V", "100", "0")])))
def test_liquido_comprado_nao_depende_da_ordem(ordem: tuple[tuple[str, str, str], ...]) -> None:
    """A com 150 e B com -100: líquido 50 por 500,00. 1 para 2: 100 pelos mesmos 500,00."""
    [p] = _duas_contas(150, 100, *ordem).carteira(ATE)
    assert (p.quantidade, p.custo) == (D(100), D(500))


def test_contas_que_se_anulam() -> None:
    """A com 100 e B com -100: o desdobramento não muda nada no titular. A bonificação com custo
    atribuído não tem posição onde pôr o custo: recusa e aponta a transferência que falta."""
    livro = _duas_contas(100, 100, ("C", "100", "0"), ("V", "100", "0"))
    assert livro.carteira(ATE) == [] and _resultado(livro) == D(200)
    with pytest.raises(MotorError, match="transferência de custódia entre as contas"):
        _duas_contas(100, 100, ("C", "10", "50"), ("V", "10", "0")).movimentos(ATE)


def test_bonificacao_nas_duas_contas() -> None:
    """10% com custo de 5,00: A C 10 por 50,00 e B V 20 sem valor. Líquido -110, receita 1.200,00 -
    50,00 = 1.150,00. B recompra 220 a 10,00: 1.150,00 - 1.100,00 = 50,00, mais os 200,00 de
    fevereiro. Sobram 110 por 1.100,00."""
    livro = _duas_contas(100, 200, ("C", "10", "50"), ("V", "20", "0"))
    livro.nota(date(2024, 4, 1), livro.op("C", "PETR4", 220, "10"), **B)
    [p] = livro.carteira(ATE)
    assert (_resultado(livro), p.quantidade, p.custo) == (D(250), D(110), D(1100))


def test_falta_o_evento_da_conta_vendida() -> None:
    """Só o C da conta A, com o líquido vendido: cobriria a venda sem resultado. Recusa."""
    with pytest.raises(MotorError, match="lance o evento das duas"):
        _duas_contas(100, 200, ("C", "100", "0")).movimentos(ATE)


def test_limite_por_mes_mantem_a_proporcao_depois_do_desdobramento() -> None:
    """V 100 em janeiro a 20,00, 1 para 2 em fevereiro (deve 200), V 100 em março a 10,00: as partes
    são 200/300 e 100/300, e não metade para cada mês. Receita 3.000,00; recompra de 300 a 8,00:
    600,00 de ganho, 400,00 no limite de janeiro e 200,00 no de março (critério proporcional)."""
    livro = Livro()
    livro.nota(date(2024, 1, 10), livro.op("V", "PETR4", 100, "20"))
    livro.evento(date(2024, 2, 1), "PETR4", TipoEvento.DESDOBRAMENTO, "V", "100")
    livro.nota(date(2024, 3, 5), livro.op("V", "PETR4", 100, "10"))
    livro.nota(date(2024, 4, 1), livro.op("C", "PETR4", 300, "8"))
    [m] = [m for m in livro.movimentos(ATE) if m.limites]
    assert [(p.mes, p.resultado) for p in m.limites] == [
        (date(2024, 1, 1), D(400)), (date(2024, 3, 1), D(200))]  # fmt: skip
