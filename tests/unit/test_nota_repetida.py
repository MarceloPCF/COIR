"""Nota que já está no banco em outra conta do mesmo titular: a conta faz parte da chave, e o PDF
com outro número de conta entrava como nota nova e dobrava as operações sem aviso.
Só entra de novo se o usuário pedir."""

import sqlite3
from collections.abc import Callable, Sequence
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

import pytest
from sqlalchemy import func, select
from typer.testing import CliRunner

from coir import referencias
from coir.cli import app
from coir.config import VAR_DADOS
from coir.db.modelos import ArquivoImportado, Conta, Corretora, NotaCorretagem, Operacao
from coir.db.sessao import conectar
from coir.domain.nota import NotaExtraida, ResumoBovespa
from coir.erros import ImportacaoError
from coir.parsing.extrair import Rejeitada, ResultadoExtracao
from coir.servicos import cadastros, lote
from coir.servicos.estado import Estado
from coir.servicos.importacao import RelatorioImportacao, por_arquivo
from tests.apoio import cpf_de_teste
from tools import notas_ficticias
from tools.banco_demo import FIXTURES, extrator

AGORA = datetime(2026, 12, 17, 10, 0, 0)
REFS = referencias.carregar()
MEU, OUTRO = cpf_de_teste("529982247"), cpf_de_teste("111444777")
XP, RICO = "xp_2026_08_bovespa", "rico_2015_11_bovespa"
AJUPOS = "xp_2024_01_bmf_novo_ajupos_negativo"
Mudar = Callable[[NotaExtraida], NotaExtraida]


@dataclass
class Pdf:
    """O que um PDF da pasta traz: as notas da fixture, na conta e com o CPF pedidos."""

    fixture: str
    conta: str
    cpf: str | None = MEU
    mudar: Mudar = lambda n: n


class Leitor:
    def __init__(self, **pdfs: Pdf) -> None:
        self.pdfs = pdfs
        self.lidos: list[str] = []

    def __call__(self, caminho: Path) -> ResultadoExtracao:
        self.lidos.append(caminho.stem)
        return _notas(caminho, self.pdfs[caminho.stem])


def _notas(caminho: Path, pdf: Pdf) -> ResultadoExtracao:
    lido = extrator(pdf.cpf or MEU)(FIXTURES / f"{pdf.fixture}.txt")
    res = ResultadoExtracao()
    for n in lido.notas:
        nova = pdf.mudar(n.model_copy(update={"arquivo": caminho.name, "conta": pdf.conta}))
        res.notas.append(nova)
        if pdf.cpf is not None:
            res.clientes[nova.chave] = lido.clientes[n.chave]
    return res


@pytest.fixture
def estado(tmp_path: Path) -> Estado:
    e = Estado(tmp_path / "dados" / "coir.db")
    e.agora = lambda: AGORA
    e.preparar(AGORA)
    cadastros.adicionar_titular(e.banco, MEU, "Eu")
    return e


def _pasta(estado: Estado, *nomes: str) -> list[Path]:
    estado.pasta_notas.mkdir(exist_ok=True)
    saida: list[Path] = []
    for nome in nomes:
        saida.append(estado.pasta_notas / f"{nome}.pdf")
        saida[-1].write_bytes(nome.encode())  # só a identidade do arquivo: quem lê é o Leitor
    return saida


def _ler(estado: Estado, leitor: Leitor, *nomes: str, reprocessar: bool = False) -> lote.LoteLido:
    return lote.ler(estado.banco, _pasta(estado, *(nomes or leitor.pdfs)), REFS, AGORA,
                    extrator=leitor, reprocessar=reprocessar)  # fmt: skip


def _gravar(
    estado: Estado, lido: lote.LoteLido, aceitas: Sequence[lote.Repetidas] = (),
    lembrar: bool = True,
) -> RelatorioImportacao:  # fmt: skip
    return lote.importar(estado.banco, lido, REFS, AGORA, (), aceitas, lembrar)


def _contas(banco: Path) -> list[str]:
    """A conta de cada nota gravada."""
    with conectar(banco) as fabrica, fabrica() as s:
        return sorted(s.scalars(select(Conta.numero).join(NotaCorretagem)))


def _operacoes(banco: Path) -> int:
    with conectar(banco) as fabrica, fabrica() as s:
        return s.scalar(select(func.count()).select_from(Operacao)) or 0


def _conteudo(banco: Path) -> list[str]:
    con = sqlite3.connect(banco)
    try:
        return list(con.iterdump())
    finally:
        con.close()


def _com_quantidade(nota: NotaExtraida) -> NotaExtraida:
    """O mesmo número de nota com outros negócios."""
    primeiro = nota.negocios_bovespa[0]
    outro = primeiro.model_copy(update={"quantidade": primeiro.quantidade + 100})
    return nota.model_copy(update={"negocios_bovespa": (outro, *nota.negocios_bovespa[1:])})


# --------------------------------------------------------------------------------- a detecção
def test_nota_ja_gravada_em_outra_conta_e_apontada_antes_de_gravar(estado: Estado) -> None:
    leitor = Leitor(a=Pdf(XP, "111"), b=Pdf(XP, "222"))
    primeira = _ler(estado, leitor, "a")
    assert primeira.repetidas == []
    _gravar(estado, primeira)
    antes = _conteudo(estado.banco)
    [r] = _ler(estado, leitor).repetidas
    assert (r.conta, r.conta_nova, r.no_banco, r.notas, r.arquivos) == ("111", "222", True, 1, 1)
    assert r.corretora == primeira.lidos[next(iter(primeira.lidos))].notas[0].corretora
    assert r.de == r.ate and "111" not in repr(r) and "222" not in repr(r)
    assert _conteudo(estado.banco) == antes  # ler não grava nada


def test_por_padrao_a_repetida_nao_entra_e_a_escolha_fica_lembrada(estado: Estado) -> None:
    leitor = Leitor(a=Pdf(XP, "111"), b=Pdf(XP, "222"), c=Pdf(RICO, "333"))
    _gravar(estado, _ler(estado, leitor, "a"))
    quantas = _operacoes(estado.banco)
    rel = _gravar(estado, _ler(estado, leitor))
    assert (rel.notas_gravadas, rel.notas_outra_conta, rel.notas_fora) == (1, 1, 0)
    assert _contas(estado.banco) == ["111", "333"]
    assert {(x.arquivo, x.situacao) for x in por_arquivo(rel)} == {
        ("a.pdf", "repetido"), ("b.pdf", "outra_conta"), ("c.pdf", "gravado")}  # fmt: skip
    assert _operacoes(estado.banco) == quantas + rel.operacoes_gravadas
    # a pasta não tem mais nada a importar e o PDF repetido não é relido
    assert lote.conferir_pdfs(estado.banco, _pasta(estado, "a", "b", "c")).a_importar == 0
    leitor.lidos.clear()
    assert _ler(estado, leitor).repetidas == [] and leitor.lidos == []


def test_importar_mesmo_assim_grava_com_aviso(estado: Estado) -> None:
    leitor = Leitor(a=Pdf(XP, "111"), b=Pdf(XP, "222"))
    _gravar(estado, _ler(estado, leitor, "a"))
    lido = _ler(estado, leitor, "b")
    rel = _gravar(estado, lido, lido.repetidas)
    assert (rel.notas_gravadas, rel.notas_outra_conta) == (1, 0)
    assert any("ela conta duas vezes" in a for a in rel.avisos)
    assert _contas(estado.banco) == ["111", "222"]


def test_grupos_por_corretora_e_par_de_contas_com_uma_resposta_para_cada(estado: Estado) -> None:
    def outro_dia(n: NotaExtraida) -> NotaExtraida:
        return n.model_copy(update={"numero": "77", "data_pregao": date(2026, 8, 3)})

    leitor = Leitor(
        a=Pdf(XP, "111"), a2=Pdf(XP, "111", mudar=outro_dia), c=Pdf(RICO, "333"),
        b=Pdf(XP, "222"), b2=Pdf(XP, "222", mudar=outro_dia), d=Pdf(RICO, "444"),
    )  # fmt: skip
    _gravar(estado, _ler(estado, leitor, "a", "a2", "c"))
    lido = _ler(estado, leitor)
    xp, rico = sorted(lido.repetidas, key=lambda r: r.conta)
    assert (xp.conta, xp.conta_nova, xp.notas, xp.arquivos, xp.de) == (
        "111", "222", 2, 2, date(2026, 8, 3))  # fmt: skip
    assert xp.ate > xp.de and (rico.conta, rico.conta_nova, rico.notas) == ("333", "444", 1)
    rel = _gravar(estado, lido, [rico])
    assert (rel.notas_gravadas, rel.notas_outra_conta) == (1, 2)
    assert _contas(estado.banco) == ["111", "111", "333", "444"]


# ------------------------------------------------------------------------------- o que é legítimo
def test_mesmo_numero_com_outras_operacoes_nao_e_repetida(estado: Estado) -> None:
    """Duas contas do titular podem ter, em tese, notas com o mesmo número no mesmo dia."""
    leitor = Leitor(a=Pdf(XP, "111"), b=Pdf(XP, "222", mudar=_com_quantidade))
    _gravar(estado, _ler(estado, leitor, "a"))
    lido = _ler(estado, leitor)
    assert lido.repetidas == []
    _gravar(estado, lido)
    assert _contas(estado.banco) == ["111", "222"]


@pytest.mark.parametrize(
    "troca",
    [{"numero": "98765"}, {"data_pregao": date(2026, 8, 4)}, {"corretora": "RICO"}],
    ids=["numero", "data", "corretora"],
)
def test_outro_numero_data_ou_corretora_nao_e_repetida(
    estado: Estado, troca: dict[str, object]
) -> None:
    """Ordens iguais em contas diferentes saem em notas diferentes: são duas operações mesmo."""
    leitor = Leitor(
        a=Pdf(XP, "111"), b=Pdf(XP, "222", mudar=lambda n: n.model_copy(update=troca))
    )  # fmt: skip
    _gravar(estado, _ler(estado, leitor, "a"))
    assert _ler(estado, leitor).repetidas == []


def test_nota_igual_de_outro_titular_nao_e_repetida(estado: Estado) -> None:
    leitor = Leitor(a=Pdf(XP, "111"), b=Pdf(XP, "222", OUTRO))
    _gravar(estado, _ler(estado, leitor, "a"))
    lido = _ler(estado, leitor)
    assert lido.repetidas == [] and [t.notas for t in lido.novos] == [1]


def test_nao_pergunta_pela_nota_que_seria_recusada(estado: Estado) -> None:
    """Conta de outro titular, ativo sem cadastro e, com --titular, nota de outro CPF."""

    def sem_cadastro(n: NotaExtraida) -> NotaExtraida:
        return n.model_copy(update={"negocios_bovespa": tuple(
            x.model_copy(update={"especificacao": "EMPRESA INEXISTENTE ON"})
            for x in n.negocios_bovespa)})  # fmt: skip

    cadastros.adicionar_titular(estado.banco, OUTRO, "Outra pessoa")
    leitor = Leitor(a=Pdf(XP, "111"), b=Pdf(RICO, "222", OUTRO), c=Pdf(RICO, "222"),
                    d=Pdf(XP, "333", mudar=sem_cadastro))  # fmt: skip
    _gravar(estado, _ler(estado, leitor, "a", "b"))
    assert _ler(estado, leitor).repetidas == []
    com_titular = lote.ler(estado.banco, _pasta(estado, "e"), REFS, AGORA, MEU,
                           Leitor(e=Pdf(RICO, "555", OUTRO)))  # fmt: skip
    assert com_titular.repetidas == []


def test_custo_corrigido_ordem_e_texto_diferentes_ainda_sao_a_mesma_nota(estado: Estado) -> None:
    """O que dobra são as operações: a segunda via pode trazer outra ordem e outro líquido."""

    def segunda_via(n: NotaExtraida) -> NotaExtraida:
        resumo = n.resumo_bovespa
        assert isinstance(resumo, ResumoBovespa)
        liquido = resumo.liquido.model_copy(update={"valor": resumo.liquido.valor + Decimal("1")})
        return n.model_copy(update={
            "negocios_bovespa": n.negocios_bovespa[::-1],
            "resumo_bovespa": resumo.model_copy(update={"liquido": liquido}),
        })  # fmt: skip

    leitor = Leitor(a=Pdf(XP, "111"), b=Pdf(XP, "222", mudar=segunda_via))
    _gravar(estado, _ler(estado, leitor, "a"))
    assert [r.notas for r in _ler(estado, leitor).repetidas] == [1]


def test_nota_de_futuros_so_com_ajuste_compara_o_conteudo_inteiro(estado: Estado) -> None:
    """Sem operações, "as mesmas operações" valeria para qualquer nota: compara tudo."""

    def so_ajustes(n: NotaExtraida) -> NotaExtraida:
        ajustes = tuple(x for x in n.negocios_bmf if "AJUPOS" in x.tipo.replace(" ", "").upper())
        assert ajustes
        return n.model_copy(update={"negocios_bmf": ajustes})

    def outro_ajuste(n: NotaExtraida) -> NotaExtraida:
        n = so_ajustes(n)
        outro = n.negocios_bmf[0].model_copy(update={"valor": Decimal("9.99")})
        return n.model_copy(update={"negocios_bmf": (outro, *n.negocios_bmf[1:])})

    leitor = Leitor(a=Pdf(AJUPOS, "111", mudar=so_ajustes), b=Pdf(AJUPOS, "222", mudar=so_ajustes),
                    c=Pdf(AJUPOS, "333", mudar=outro_ajuste))  # fmt: skip
    _gravar(estado, _ler(estado, leitor, "a"))
    assert _operacoes(estado.banco) == 0
    assert [r.conta_nova for r in _ler(estado, leitor).repetidas] == ["222"]


# ------------------------------------------------------------------------------- no mesmo lote
def test_repetida_no_mesmo_lote_entra_uma_vez(estado: Estado) -> None:
    leitor = Leitor(a=Pdf(XP, "111"), b=Pdf(XP, "222"), c=Pdf(XP, "333"))
    lido = _ler(estado, leitor)
    assert [(r.conta, r.conta_nova, r.no_banco) for r in lido.repetidas] == [
        ("111", "222", False), ("111", "333", False)]  # fmt: skip
    rel = _gravar(estado, lido)
    assert (rel.notas_gravadas, rel.notas_outra_conta) == (1, 2)
    assert _contas(estado.banco) == ["111"]


def test_no_lote_fica_a_da_conta_que_ja_existe(estado: Estado) -> None:
    """O primeiro PDF pela ordem traz a conta estranha; a que o titular já usa é a outra."""
    antiga = Pdf(XP, "222", mudar=lambda n: n.model_copy(update={"numero": "1"}))
    leitor = Leitor(velha=antiga, a=Pdf(XP, "111"), b=Pdf(XP, "222"))
    _gravar(estado, _ler(estado, leitor, "velha"))
    lido = _ler(estado, leitor)
    assert [(r.conta, r.conta_nova) for r in lido.repetidas] == [("222", "111")]
    _gravar(estado, lido)
    assert _contas(estado.banco) == ["222", "222"]


def test_titular_novo_recusado_nao_gera_outra_pergunta(estado: Estado) -> None:
    leitor = Leitor(a=Pdf(XP, "111", OUTRO), b=Pdf(XP, "222", OUTRO))
    lido = _ler(estado, leitor)
    assert len(lido.repetidas) == 1 and lido.repetidas_sem([]) == lido.repetidas
    assert lido.repetidas_sem(lido.novos) == []
    rel = lote.importar(estado.banco, lido, REFS, AGORA, lido.novos)
    assert (rel.notas_fora, rel.notas_outra_conta, rel.notas_gravadas) == (2, 0, 0)


def test_nota_sem_cpf_segue_a_conta_do_lote(estado: Estado) -> None:
    cadastros.adicionar_titular(estado.banco, OUTRO, "Outra pessoa")  # dois titulares: sem padrão
    leitor = Leitor(
        a=Pdf(XP, "111"), b=Pdf(XP, "222", None),
        c=Pdf(XP, "222", mudar=lambda n: n.model_copy(update={"numero": "2"})),
    )  # fmt: skip
    _gravar(estado, _ler(estado, leitor, "a"))
    assert [r.conta_nova for r in _ler(estado, leitor, "a", "b", "c").repetidas] == ["222"]
    assert _ler(estado, leitor, "a", "b").repetidas == []  # sem titular definido: seria recusada


# ------------------------------------------------- corretora que ganhou perfil numa versão nova
GENERICA = "CORRETORA 999"


def _generica(nota: NotaExtraida) -> NotaExtraida:
    """A nota como o layout padrão a gravava antes de a corretora ter perfil (``nome_generico``)."""
    return nota.model_copy(update={"corretora": GENERICA})


def _corretoras(banco: Path) -> list[str]:
    """A corretora de cada nota gravada."""
    with conectar(banco) as fabrica, fabrica() as s:
        return sorted(s.scalars(select(Corretora.nome).join(Conta).join(NotaCorretagem)))


@pytest.mark.parametrize("conta", ["111", "222"], ids=["mesma_conta", "outra_conta"])
def test_nota_gravada_com_nome_generico_e_apontada_quando_o_perfil_le(
    estado: Estado, conta: str
) -> None:
    """A nota lida antes pelo layout padrão ("CORRETORA nnn") volta pelo perfil com outro nome de
    corretora e entraria em dobro; por padrão não entra, e a gravada não muda."""
    leitor = Leitor(a=Pdf(XP, "111", mudar=_generica), b=Pdf(XP, conta))
    _gravar(estado, _ler(estado, leitor, "a"))
    lido = _ler(estado, leitor, "b")
    [r] = lido.repetidas
    assert (r.lida_como, r.conta, r.conta_nova, r.no_banco, r.notas) == (
        GENERICA, "111", conta, True, 1)  # fmt: skip
    assert r.corretora != GENERICA and GENERICA not in repr(r.corretora)
    rel = _gravar(estado, lido)
    assert (rel.notas_gravadas, rel.notas_outra_conta) == (0, 1)
    assert _corretoras(estado.banco) == [GENERICA]


def test_nome_generico_lido_diferente_pelo_layout_padrao_ainda_e_repetida(estado: Estado) -> None:
    """O perfil existe porque o layout padrão lia algo errado: as operações podem divergir, mas os
    totais impressos no resumo (conciliados ao centavo nas duas leituras) são os mesmos."""
    leitor = Leitor(a=Pdf(XP, "111", mudar=_generica), b=Pdf(XP, "111", mudar=_com_quantidade))
    _gravar(estado, _ler(estado, leitor, "a"))
    assert [r.lida_como for r in _ler(estado, leitor, "b").repetidas] == [GENERICA]


def _pelo_cnpj(nota: NotaExtraida) -> NotaExtraida:
    return nota.model_copy(update={"corretora": "CORRETORA CNPJ 00000000000191"})


def test_duas_vias_uma_pelo_codigo_e_outra_pelo_cnpj_e_a_mesma_nota(estado: Estado) -> None:
    """A ordem do texto muda entre a via do e-mail e a do portal: a corretora sem perfil sai com
    dois nomes genéricos, e a nota não pode entrar duas vezes, nem no banco nem no mesmo lote."""
    leitor = Leitor(a=Pdf(XP, "111", mudar=_generica), b=Pdf(XP, "111", mudar=_pelo_cnpj))
    [r] = _ler(estado, leitor, "a", "b").repetidas
    assert (r.no_banco, r.sem_perfil, r.lida_como) == (False, True, GENERICA)
    _gravar(estado, _ler(estado, leitor, "a"))
    lido = _ler(estado, leitor, "b")
    assert [r.lida_como for r in lido.repetidas] == [GENERICA]
    assert _gravar(estado, lido).notas_gravadas == 0
    assert _corretoras(estado.banco) == [GENERICA]


def test_nome_generico_com_outro_resumo_e_outras_operacoes_nao_e_repetida(estado: Estado) -> None:
    def outra_nota(n: NotaExtraida) -> NotaExtraida:
        assert n.resumo_bovespa is not None
        resumo = n.resumo_bovespa.model_copy(
            update={"valor_operacoes": n.resumo_bovespa.valor_operacoes + 1}
        )
        return _com_quantidade(n).model_copy(update={"resumo_bovespa": resumo})

    leitor = Leitor(a=Pdf(XP, "111", mudar=_generica), b=Pdf(XP, "111", mudar=outra_nota))
    _gravar(estado, _ler(estado, leitor, "a"))
    assert _ler(estado, leitor, "b").repetidas == []


def test_nome_generico_de_outro_titular_nao_e_repetida(estado: Estado) -> None:
    leitor = Leitor(a=Pdf(XP, "111", OUTRO, mudar=_generica), b=Pdf(XP, "111"))
    lido = _ler(estado, leitor, "a")
    lote.importar(estado.banco, lido, REFS, AGORA)
    assert _ler(estado, leitor, "b").repetidas == []


def test_reprocessar_o_pdf_lido_pelo_nome_generico_troca_a_nota_sem_perguntar(
    estado: Estado,
) -> None:
    """Reprocessar o mesmo PDF é o caminho pedido pelo usuário (regra 7): com backup, a nota lida
    pelo perfil toma o lugar da genérica."""
    leitor = Leitor(a=Pdf(XP, "111", mudar=_generica))
    _gravar(estado, _ler(estado, leitor))
    leitor.pdfs["a"] = Pdf(XP, "111")
    lido = _ler(estado, leitor, reprocessar=True)
    assert lido.repetidas == []
    rel = _gravar(estado, lido)
    assert (rel.notas_gravadas, rel.notas_removidas) == (1, 1)
    assert GENERICA not in _corretoras(estado.banco)


# ------------------------------------------------------------------------------- reprocessar
def test_reprocessar_que_corrige_a_conta_nao_pergunta_e_troca_a_nota(estado: Estado) -> None:
    """O COIR tinha lido a conta errada: a releitura do mesmo PDF entra no lugar da antiga."""
    leitor = Leitor(a=Pdf(XP, "111"))
    _gravar(estado, _ler(estado, leitor))
    leitor.pdfs["a"] = Pdf(XP, "222")
    lido = _ler(estado, leitor, reprocessar=True)
    assert lido.repetidas == []
    rel = _gravar(estado, lido)
    assert (rel.notas_gravadas, rel.notas_removidas) == (1, 1)
    assert _contas(estado.banco) == ["222"]


def test_reprocessar_com_pagina_recusada_pergunta(estado: Estado) -> None:
    """Uma página da nota antiga foi recusada na releitura: ela não sai, e a nova dobraria."""
    leitor = Leitor(a=Pdf(XP, "111"))
    _gravar(estado, _ler(estado, leitor))

    def com_recusa(caminho: Path) -> ResultadoExtracao:
        res = _notas(caminho, Pdf(XP, "222"))
        res.rejeitadas.append(Rejeitada(caminho.name, res.notas[0].paginas, "ilegível"))
        return res

    lido = lote.ler(estado.banco, _pasta(estado, "a"), REFS, AGORA, extrator=com_recusa,
                    reprocessar=True)  # fmt: skip
    assert [r.conta_nova for r in lido.repetidas] == ["222"]
    _gravar(estado, lido)
    assert _contas(estado.banco) == ["111"]


def test_reprocessar_volta_a_perguntar_e_nao_mexe_no_que_ja_esta_em_dobro(estado: Estado) -> None:
    leitor = Leitor(a=Pdf(XP, "111"), b=Pdf(XP, "222"))
    _gravar(estado, _ler(estado, leitor, "a"))
    _gravar(estado, _ler(estado, leitor))  # não importar
    lido = _ler(estado, leitor, reprocessar=True)
    assert [r.conta_nova for r in lido.repetidas] == ["222"]
    rel = _gravar(estado, lido, lido.repetidas)  # mudou de ideia
    assert rel.notas_gravadas == 1 and _contas(estado.banco) == ["111", "222"]
    lido = _ler(estado, leitor, reprocessar=True)  # as duas já gravadas: nada a perguntar
    assert lido.repetidas == []
    rel = _gravar(estado, lido)
    assert not rel.mudou and _contas(estado.banco) == ["111", "222"]


# ---------------------------------------------------------------------------------- desfazer
@pytest.mark.parametrize("aceitar", [False, True])
def test_desfazer_volta_ao_de_antes_e_a_pergunta_volta(estado: Estado, aceitar: bool) -> None:
    leitor = Leitor(a=Pdf(XP, "111"), b=Pdf(XP, "222"), c=Pdf(RICO, "333"))
    _gravar(estado, _ler(estado, leitor, "a"))
    antes = _conteudo(estado.banco)
    lido = _ler(estado, leitor)
    rel = _gravar(estado, lido, lido.repetidas if aceitar else ())
    estado.importou(rel.backup, "notas", rel.o_que_entrou())
    assert estado.importacao is not None
    estado.desfazer_importacao(estado.importacao)
    assert _conteudo(estado.banco) == antes
    assert [r.conta_nova for r in _ler(estado, leitor).repetidas] == ["222"]  # nada ficou lembrado


def test_enviado_repetido_so_e_copiado_depois_da_resposta(estado: Estado) -> None:
    leitor = Leitor(a=Pdf(XP, "111"), b=Pdf(XP, "222"))
    _gravar(estado, _ler(estado, leitor, "a"))
    lido = lote.ler_enviados(estado.banco, [("b.pdf", b"b")], estado.pasta_notas, REFS, AGORA,
                             leitor)  # fmt: skip
    assert len(lido.repetidas) == 1 and not (estado.pasta_notas / "b.pdf").exists()


def test_pasta_trocada_depois_da_leitura_cancela_sem_gravar(estado: Estado, tmp_path: Path) -> None:
    """As repetidas foram procuradas no banco de antes: no da outra pasta, a resposta não vale."""
    lido = _ler(estado, Leitor(a=Pdf(XP, "111")))
    outra = tmp_path / "outra" / "coir.db"
    with pytest.raises(ImportacaoError, match="a pasta de dados mudou"):
        lote.importar(outra, lido, REFS, AGORA)
    assert not outra.exists() and _contas(estado.banco) == []


# ---------------------------------------------------------------------------- linha de comando
runner = CliRunner()


@pytest.fixture
def dados(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> Path:
    """Uma nota fictícia já importada e, na pasta das notas, a mesma nota com outra conta."""
    monkeypatch.setenv(VAR_DADOS, str(tmp_path))
    pasta = tmp_path / "_notas-corretagens"
    pasta.mkdir()
    roteiro = notas_ficticias.carregar()
    nome, texto = notas_ficticias.textos(roteiro)[0]
    notas_ficticias.pdf(texto, pasta / f"{nome}.pdf")
    assert runner.invoke(app, ["importar"]).exit_code == 0
    notas_ficticias.pdf(texto.replace(roteiro.conta, "7654321"), pasta / "outra-conta.pdf")
    return tmp_path


def _registrado(dados: Path, nome: str) -> bool:
    with conectar(dados / "coir.db") as fabrica, fabrica() as s:
        return s.scalar(select(ArquivoImportado.completo).where(ArquivoImportado.nome == nome)) is (
            True)  # fmt: skip


def test_cli_em_script_recusa_sem_travar_e_confere_de_novo(dados: Path) -> None:
    """Ninguém respondeu: não lembra, e a próxima rodada do script volta a acusar."""
    for _ in range(2):
        r = runner.invoke(app, ["importar"])  # a entrada não é um terminal
        assert r.exit_code == 1, r.output
        assert "Nota repetida em outra conta, não importada: 1 nota(s)" in r.output
        assert "coir importar --nota-repetida importar)" in r.output
        assert len(_contas(dados / "coir.db")) == 1 and not _registrado(dados, "outra-conta.pdf")


def test_cli_recusar_lembra_e_nao_e_erro(dados: Path) -> None:
    r = runner.invoke(app, ["importar", "--nota-repetida", "recusar"])
    assert r.exit_code == 0, r.output
    assert "--nota-repetida importar --reprocessar" in r.output
    assert len(_contas(dados / "coir.db")) == 1 and _registrado(dados, "outra-conta.pdf")
    r = runner.invoke(app, ["importar"])
    assert r.exit_code == 0 and "repetida" not in r.output


def test_cli_importar_mesmo_assim(dados: Path) -> None:
    r = runner.invoke(app, ["importar", "--nota-repetida", "importar"])
    assert r.exit_code == 0, r.output
    assert "ela conta duas vezes" in r.output and len(_contas(dados / "coir.db")) == 2


@pytest.mark.parametrize(("resposta", "quantas"), [("s", 2), ("n", 1), ("", 1)])
def test_cli_pergunta(dados: Path, resposta: str, quantas: int) -> None:
    r = runner.invoke(app, ["importar", "--nota-repetida", "perguntar"], input=f"{resposta}\n")
    assert r.exit_code == 0, r.output
    assert "Importar mesmo assim?" in r.output and len(_contas(dados / "coir.db")) == quantas
