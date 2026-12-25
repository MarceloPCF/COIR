"""O evento da bolsa nas várias contas do titular e na venda a descoberto (números à mão). Bancos
sintéticos, com notas digitadas."""

from dataclasses import replace
from datetime import date
from decimal import Decimal
from pathlib import Path

import pytest

from coir.db.sessao import migrar
from coir.domain.fiscal import TipoEvento
from coir.domain.nota import Segmento
from coir.erros import ImportacaoError
from coir.servicos import eventos
from coir.servicos import nota_manual as nm
from coir.servicos.cadastros import adicionar_titular
from coir.servicos.eventos import Proposta
from coir.servicos.eventos.dados import MUDOU
from tests.apoio import cpf_de_teste
from tests.unit.test_servicos_eventos import (
    AGORA,
    FISCAIS,
    HOJE,
    REFS,
    D,
    _carteira,
    _pacote_eventos,
)

DOBRO = "GOAU,BRGOAUTESTE1,DESDOBRAMENTO,100,2023-02-28,2023-02-01,BRGOAUTESTE1,,,"
ISIN = "GOAU,BRGOAUTESTE1"
CONTAS = {"XP": "1", "CLEAR": "2", "BTG": "3"}


class Cenario:
    """Titular sem notas, com as tabelas do teste."""

    def __init__(self, pasta: Path, *linhas: str) -> None:
        self.banco = pasta / "coir.db"
        migrar(self.banco, AGORA)
        adicionar_titular(self.banco, cpf_de_teste(), "Titular")
        self.pasta = _pacote_eventos(pasta, list(linhas))
        self.numero = 0

    def nota(self, corretora: str, dia: date, cv: nm.CV, quantidade: int, preco: str,
             ticker: str = "GOAU4") -> None:  # fmt: skip
        self.numero += 1
        negocio = nm.LinhaBovespa(cv, "VISTA", ticker, D(quantidade), D(preco))
        nm.gravar(self.banco, 1, nm.NotaManual(
            conta_id=None, corretora=corretora, conta=CONTAS[corretora], data=dia,
            numero=str(self.numero), segmento=Segmento.BOVESPA, bovespa=(negocio,)),
            REFS, FISCAIS, AGORA, confirmar_parecidas=True)  # fmt: skip

    def propostas(self) -> dict[str | None, Proposta]:
        lista = eventos.propostas(self.banco, 1, REFS, FISCAIS, self.pasta, hoje=HOJE)
        assert len({p.corretora for p in lista}) == len(lista)
        return {p.corretora: p for p in lista}

    def lancar(self) -> int:
        r = eventos.lancar_automaticos(self.banco, 1, REFS, FISCAIS, self.pasta, HOJE)
        assert not r.recusadas
        return len(r.ids)

    def gravar(self, p: Proposta) -> None:
        eventos.salvar_proposta(self.banco, 1, p, [(p.dados, p.evento_id)], REFS, FISCAIS, HOJE)

    def carteira(self) -> tuple[Decimal, Decimal]:
        return _carteira(self.banco, date(2023, 12, 29))["GOAU4"]


def _posicao(c: Cenario, xp: int = 0, clear: int = 0) -> None:
    for corretora, q in (("XP", xp), ("CLEAR", clear)):
        if q:
            c.nota(corretora, date(2023, 1, 10), "C" if q > 0 else "V", abs(q), "10")
    c.nota("XP", date(2023, 6, 1), "C", 1, "0.01")  # a última nota é depois


def test_corretora_importada_depois_tambem_recebe_o_evento(tmp_path: Path) -> None:
    """XP 100 com o desdobramento já lançado; as 50 da CLEAR chegam depois. Antes o evento saía
    como lançado para as duas, e a carteira ficava com 250 em vez de 300."""
    c = Cenario(tmp_path, DOBRO)
    _posicao(c, xp=100)
    assert c.lancar() == 1
    c.nota("CLEAR", date(2023, 1, 11), "C", 50, "10")
    da_clear = c.propostas()["CLEAR"]
    assert (da_clear.situacao, da_clear.segura, da_clear.dados.quantidade) == ("pendente", True, 50)
    assert "outra conta sua (XP)" in da_clear.nota
    assert c.lancar() == 1 and c.lancar() == 0
    assert c.carteira()[0] == 301  # 200 + 100 e a ação de junho


def test_soma_das_contas_lancada_numa_so_continua_valendo(tmp_path: Path) -> None:
    c = Cenario(tmp_path, DOBRO)
    _posicao(c, xp=100, clear=50)
    c.gravar(replace(c.propostas()["XP"], dados=replace(c.propostas()["XP"].dados,
                                                        quantidade=D(150))))  # fmt: skip
    assert {p.situacao for p in c.propostas().values()} == {"lançado"} and c.lancar() == 0


def test_nota_antiga_que_chega_depois_pede_a_correcao_do_evento(tmp_path: Path) -> None:
    """Lançado com 100; a nota de 30 ações de antes da data com chega depois: 130. Gravar a
    proposta corrige o mesmo evento, sem criar outro."""
    c = Cenario(tmp_path, DOBRO)
    _posicao(c, xp=100)
    c.lancar()
    c.nota("XP", date(2023, 1, 12), "C", 30, "10")
    p = c.propostas()["XP"]
    assert (p.situacao, p.a_conferir, p.segura) == (MUDOU, True, False)
    assert "lançado com 100" in p.nota and "é 130" in p.nota
    assert c.lancar() == 0  # nada muda sozinho
    c.gravar(p)
    assert c.carteira()[0] == 261 and len(eventos.listar(c.banco, 1)) == 1
    assert c.propostas()["XP"].situacao == "lançado"


def test_evento_digitado_pelo_usuario_nao_pede_correcao(tmp_path: Path) -> None:
    c = Cenario(tmp_path, DOBRO)
    _posicao(c, xp=100)
    dados = replace(c.propostas()["XP"].dados, quantidade=D(90), origem="tela")
    eventos.salvar(c.banco, 1, dados, REFS, FISCAIS)
    assert c.propostas()["XP"].situacao == "lançado"


@pytest.mark.parametrize(
    ("linha", "vendida", "cv", "quantidade"),
    [
        (DOBRO, 100, "V", 100),
        (f"{ISIN},GRUPAMENTO,0.1,2023-02-28,2023-02-01,BRGOAUTESTE1,,,", 105, "C", 95),
        (f"{ISIN},BONIFICACAO,10,2023-02-28,2023-02-01,BRGOAUTESTE1,,,", 105, "V", 10),
    ],
)  # fmt: skip
def test_vendido_a_descoberto_recebe_a_proposta_para_conferir(
    tmp_path: Path, linha: str, vendida: int, cv: str, quantidade: int
) -> None:
    """A fração devida é truncada: 105 em 10 para 1 deve 10 (tira 95), e a bonificação de 10%
    deve 10 (parecer do especialista de 25/12/2026)."""
    c = Cenario(tmp_path, linha)
    c.nota("XP", date(2023, 1, 10), "V", vendida, "10")
    c.nota("XP", date(2023, 6, 1), "V", 1, "10")
    p = c.propostas()["XP"]
    assert (p.dados.cv, p.dados.quantidade, p.dados.valor) == (cv, quantidade, 0)
    assert p.a_conferir and not p.segura and c.lancar() == 0
    assert "Confira primeiro se falta nota de compra" in p.nota
    c.gravar(p)
    assert c.propostas()["XP"].situacao == "lançado"
    assert eventos.bonificacoes_sem_custo(c.banco, 1) == []  # a devida não tem custo a informar


@pytest.mark.parametrize(
    ("linha", "trecho"),
    [
        (f"{ISIN},CIS RED CAP,28.29,2023-02-28,2023-02-01,BRGGBRTESTE1,,,", "nasceu da cisão"),
        (f"{ISIN},SUBSCRICAO,10,2023-02-28,2023-02-01,BRGOAUTESTE1,5,,2023-03-20",
         "não lance a subscrição"),
        (f"{ISIN},BONIFICACAO,10,2023-02-28,2023-02-01,BRGGBRTESTE1,,,", "classe entregue"),
        (f"{ISIN},GRUPAMENTO,0.005,2023-02-28,2023-02-01,BRGOAUTESTE1,,,", "menos de uma ação"),
    ],
)  # fmt: skip
def test_evento_sem_norma_na_vendida_so_avisa(tmp_path: Path, linha: str, trecho: str) -> None:
    c = Cenario(tmp_path, linha)
    c.nota("XP", date(2023, 1, 10), "V", 100, "10")
    c.nota("XP", date(2023, 6, 1), "V", 1, "10")
    p = c.propostas()["XP"]
    assert p.so_aviso and p.a_conferir and trecho in p.nota and p.dados.quantidade is None
    with pytest.raises(ImportacaoError, match="não é um evento a lançar"):
        c.gravar(p)
    eventos.ignorar(c.banco, 1, p.chave, AGORA)
    assert not c.propostas()["XP"].a_conferir


@pytest.mark.parametrize(("clear", "quantidade"), [(200, -200), (100, None), (50, 100)])
@pytest.mark.parametrize("por", ["XP", "CLEAR"])
def test_comprado_numa_conta_e_vendido_em_outra_entra_junto(
    tmp_path: Path, clear: int, quantidade: int | None, por: str
) -> None:
    """XP com 100 e CLEAR vendida: nada entra sozinho, e gravar por qualquer das duas leva o evento
    da outra (sobre a posição líquida, um sem o outro não fecha)."""
    c = Cenario(tmp_path, DOBRO)
    c.nota("XP", date(2023, 1, 10), "C", 100, "10")
    c.nota("CLEAR", date(2023, 1, 11), "V", clear, "12")
    c.nota("XP", date(2023, 6, 1), "C", 1, "10")
    c.nota("XP", date(2023, 6, 2), "V", 1, "10")
    lista = c.propostas()
    assert c.lancar() == 0 and "transferência de custódia" in lista["XP"].nota
    c.gravar(lista[por])
    assert len(eventos.listar(c.banco, 1)) == 2
    assert {p.situacao for p in c.propostas().values()} == {"lançado"}
    carteira = _carteira(c.banco, date(2023, 12, 29))
    assert (carteira["GOAU4"][0] if quantidade else carteira.get("GOAU4")) == quantidade


def test_aviso_da_vendida_nao_trava_o_evento_seguinte(tmp_path: Path) -> None:
    """A subscrição não muda a quantidade devida: o desdobramento seguinte, já com o titular
    comprado, continua entrando sozinho."""
    c = Cenario(tmp_path, f"{ISIN},SUBSCRICAO,10,2022-11-30,2022-11-01,BRGOAUTESTE1,5,,", DOBRO)
    c.nota("XP", date(2022, 11, 10), "V", 100, "10")
    c.nota("XP", date(2022, 12, 20), "C", 300, "10")
    c.nota("XP", date(2023, 6, 1), "C", 1, "10")
    assert c.lancar() == 1 and c.carteira()[0] == 401
    tipos = {p.dados.tipo: p.situacao for p in eventos.propostas(
        c.banco, 1, REFS, FISCAIS, c.pasta, hoje=HOJE)}  # fmt: skip
    assert tipos == {TipoEvento.SUBSCRICAO: "pendente", TipoEvento.DESDOBRAMENTO: "lançado"}


BONUS = "GOAU,BRGOAUTESTE1,BONIFICACAO,{},{},2023-02-01,BRGOAUTESTE1,{},,"


def _todas(c: Cenario) -> list[Proposta]:
    lista = eventos.propostas(c.banco, 1, REFS, FISCAIS, c.pasta, hoje=HOJE)
    return sorted(lista, key=lambda p: p.data)


def test_dois_eventos_iguais_a_poucos_dias_nao_se_confundem(tmp_path: Path) -> None:
    """Bonificações de 10% em 28/02 e de 20% em 07/03/2023 sobre 100 ações: 10 e 22. Lançada a
    primeira, a segunda continua na lista como outro evento, e não como a primeira com a
    quantidade errada; e não entra sozinha."""
    c = Cenario(tmp_path, BONUS.format(10, "2023-02-28", 5), BONUS.format(20, "2023-03-07", 5))
    _posicao(c, xp=100)
    primeira, _ = _todas(c)
    c.gravar(primeira)
    primeira, segunda = _todas(c)
    assert (primeira.situacao, segunda.situacao) == ("lançado", "pendente")
    assert (segunda.segura, segunda.evento_id, segunda.dados.quantidade) == (False, None, 22)
    assert "há outro evento deste ativo já lançado (01/03/2023)" in segunda.nota
    c.gravar(segunda)
    assert [p.situacao for p in _todas(c)] == ["lançado", "lançado"]
    assert c.carteira()[0] == 133  # 100 + 10 + 22 e a ação de junho


def test_quantidade_que_o_usuario_mudou_vale_a_dele(tmp_path: Path) -> None:
    c = Cenario(tmp_path, DOBRO)
    _posicao(c, xp=100)
    p = c.propostas()["XP"]
    c.gravar(replace(p, dados=replace(p.dados, quantidade=D(98))))
    assert c.propostas()["XP"].situacao == MUDOU  # gravada como se o COIR a tivesse proposto
    [e] = eventos.listar(c.banco, 1)
    eventos.excluir(c.banco, 1, e.id, REFS, FISCAIS)
    p = c.propostas()["XP"]
    eventos.salvar_proposta(c.banco, 1, p, [(replace(p.dados, quantidade=D(98)), None)],
                            REFS, FISCAIS, HOJE)  # fmt: skip
    assert c.propostas()["XP"].situacao == "lançado" and c.lancar() == 0


def test_soma_lancada_com_parte_menor_que_uma_acao(tmp_path: Path) -> None:
    """Bonificação de 10%: 10 da XP e 0,5 da CLEAR. Lançada a soma (10,5) na XP, a CLEAR não volta
    a pedir a fração; lançado só o da XP (10), pede."""
    c = Cenario(tmp_path, BONUS.format(10, "2023-02-28", 5))
    _posicao(c, xp=100, clear=5)
    p = c.propostas()["XP"]
    c.gravar(replace(p, dados=replace(p.dados, quantidade=D("10.5"), valor=D("52.5"))))
    assert {x.situacao for x in c.propostas().values()} == {"lançado"} and c.lancar() == 0
    [e] = eventos.listar(c.banco, 1)
    eventos.excluir(c.banco, 1, e.id, REFS, FISCAIS)
    c.gravar(c.propostas()["XP"])
    assert c.propostas()["CLEAR"].situacao == "pendente"


def _tres_contas(c: Cenario) -> None:
    """XP e BTG compradas, CLEAR vendida."""
    c.nota("XP", date(2023, 1, 10), "C", 100, "10")
    c.nota("BTG", date(2023, 1, 10), "C", 200, "10")
    c.nota("CLEAR", date(2023, 1, 11), "V", 50, "12")
    c.nota("XP", date(2023, 6, 1), "C", 1, "0.01")


def test_bonificacao_junta_leva_o_custo_por_acao_informado(tmp_path: Path) -> None:
    """10% sem custo publicado: 10, 20 e 5 devidas. O custo de R$ 5 por ação informado na XP
    (R$ 50) vale na BTG (R$ 100); a vendida fica sem custo."""
    c = Cenario(tmp_path, BONUS.format(10, "2023-02-28", ""))
    _tres_contas(c)
    p = c.propostas()["XP"]
    assert "BTG (soma 20)" in p.nota and "CLEAR (tira 5)" in p.nota
    c.gravar(replace(p, dados=replace(p.dados, valor=D(50))))
    gravados = {(e.dados.cv, e.dados.quantidade, e.dados.valor)
                for e in eventos.listar(c.banco, 1)}  # fmt: skip
    assert gravados == {("C", D(10), D(50)), ("C", D(20), D(100)), ("V", D(5), D(0))}


def test_subscricao_exercida_numa_conta_nao_grava_na_outra(tmp_path: Path) -> None:
    c = Cenario(tmp_path, f"{ISIN},SUBSCRICAO,10,2023-02-28,2023-02-01,BRGOAUTESTE1,5,,")
    _tres_contas(c)
    p = c.propostas()["XP"]
    assert not p.juntas and not p.segura
    c.gravar(replace(p, dados=replace(p.dados, quantidade=D(3), valor=D(15))))
    [e] = eventos.listar(c.banco, 1)
    assert (e.dados.quantidade, e.dados.valor) == (3, 15)


def test_nota_atrasada_com_contas_opostas_diz_o_que_fazer(tmp_path: Path) -> None:
    """XP 100 e CLEAR devendo 200, com o desdobramento nas duas. A nota de 130 da XP, de antes,
    não fecha: a mensagem manda excluir (saem os dois), gravar a nota e lançar de novo."""
    c = Cenario(tmp_path, DOBRO)
    c.nota("XP", date(2023, 1, 10), "C", 100, "10")
    c.nota("CLEAR", date(2023, 1, 11), "V", 200, "12")
    c.nota("XP", date(2023, 6, 1), "C", 1, "10")
    c.gravar(c.propostas()["XP"])
    with pytest.raises(ImportacaoError, match="exclua o evento, grave a nota e lance"):
        c.nota("XP", date(2023, 1, 12), "C", 130, "10")
    primeiro = eventos.listar(c.banco, 1)[0]
    assert eventos.excluir(c.banco, 1, primeiro.id, REFS, FISCAIS, c.pasta) == 2
    assert eventos.listar(c.banco, 1) == []
    c.nota("XP", date(2023, 1, 12), "C", 130, "10")
    c.gravar(c.propostas()["XP"])  # a ignorada ainda pode ser lançada
    assert c.carteira()[0] == 61  # (230 - 200) x 2 e a ação de junho


def test_apagar_o_evento_de_uma_conta_ignora_so_o_dela(tmp_path: Path) -> None:
    c = Cenario(tmp_path, DOBRO)
    _posicao(c, xp=100, clear=50)
    assert c.lancar() == 2
    [da_xp] = [e for e in eventos.listar(c.banco, 1) if e.dados.quantidade == 100]
    assert eventos.excluir(c.banco, 1, da_xp.id, REFS, FISCAIS, c.pasta) == 1
    assert {k: p.situacao for k, p in c.propostas().items()} == {
        "XP": "ignorada", "CLEAR": "lançado"}  # fmt: skip
    assert c.lancar() == 0


def test_apagar_o_evento_com_quantidade_velha_ignora_so_a_conta_dele(tmp_path: Path) -> None:
    c = Cenario(tmp_path, DOBRO)
    _posicao(c, xp=100)
    c.lancar()
    c.nota("XP", date(2023, 1, 12), "C", 30, "10")
    c.nota("CLEAR", date(2023, 1, 13), "C", 50, "10")
    [e] = eventos.listar(c.banco, 1)
    eventos.excluir(c.banco, 1, e.id, REFS, FISCAIS, c.pasta)
    assert {k: p.situacao for k, p in c.propostas().items()} == {
        "XP": "ignorada", "CLEAR": "pendente"}  # fmt: skip


def test_on_e_pn_na_mesma_conta_tambem_pedem_a_correcao(tmp_path: Path) -> None:
    """Bonificação de 10% nas duas classes; a nota atrasada de 30 PN só muda a da PN (10 -> 13)."""
    on = BONUS.format(10, "2023-02-28", 5).replace("TESTE1", "TESTE3")
    c = Cenario(tmp_path, BONUS.format(10, "2023-02-28", 5), on)
    instrumentos = c.pasta / "instrumentos_b3.csv"
    instrumentos.write_text(
        instrumentos.read_text(encoding="utf-8")
        + "GOAU3,BRGOAUTESTE3,SHARES,ON N1,GOAU,METALURGICA GERDAU,2026-10-20,2026-10-20\n",
        encoding="utf-8",
    )
    _posicao(c, xp=100)
    c.nota("XP", date(2023, 1, 11), "C", 100, "10", "GOAU3")
    for p in _todas(c):
        c.gravar(p)
    c.nota("XP", date(2023, 1, 12), "C", 30, "10")
    assert {p.codigo: (p.situacao, p.dados.quantidade) for p in _todas(c)} == {
        "GOAU3": ("lançado", 10), "GOAU4": (MUDOU, 13)}  # fmt: skip


def test_quantidade_corrigida_na_aba_lancados_vale_a_do_usuario(tmp_path: Path) -> None:
    c = Cenario(tmp_path, DOBRO)
    _posicao(c, xp=100)
    c.lancar()
    [e] = eventos.listar(c.banco, 1)
    eventos.salvar(c.banco, 1, replace(e.dados, quantidade=D(98)), REFS, FISCAIS, e.id)
    assert c.propostas()["XP"].situacao == "lançado"
    assert eventos.listar(c.banco, 1)[0].dados.observacao.endswith("informada por você)")


def test_cisao_com_uma_conta_vendida_so_avisa(tmp_path: Path) -> None:
    c = Cenario(tmp_path, f"{ISIN},CIS RED CAP,50,2023-02-28,2023-02-01,BRGGBRTESTE1,,,")
    _tres_contas(c)
    assert {(p.so_aviso, p.segura, p.juntas) for p in c.propostas().values()} == {(True, False, ())}
