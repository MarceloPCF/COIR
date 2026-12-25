"""Notas que o COIR não leu (pedido do usuário de 18/12/2026): o esqueleto do grupo para o
suporte, a corretora que o usuário diz qual é e o CLI. Notas fictícias de uma corretora sem
perfil, montadas a partir das da demonstração."""

import json
import re
from collections.abc import Iterator
from datetime import datetime
from pathlib import Path
from urllib.parse import unquote

import pytest
from sqlalchemy import select
from typer.testing import CliRunner

from coir import auditoria, referencias
from coir.cli import app
from coir.config import VAR_DADOS
from coir.db.modelos import CorretoraEscolhida, NotaCorretagem
from coir.db.sessao import conectar, migrar
from coir.domain.nota import Segmento
from coir.erros import AnonimizacaoError, ImportacaoError
from coir.parsing.anonimizar import DadosPessoais
from coir.parsing.diagnostico import Campo, Diagnostico, Grupo, LinhaEsqueleto, Situacao
from coir.parsing.extrair import Rejeitada, extrair_pdf, extrair_textos
from coir.parsing.paginas import OUTRA
from coir.servicos import diagnostico, lote, suporte
from coir.servicos.cadastros import adicionar_titular
from coir.servicos.estado import Estado
from coir.servicos.importacao import (
    corretoras_conhecidas,
    corretoras_escolhidas,
    escolhas_de_corretora,
    escolher_corretora,
    esquecer_corretora,
)
from tests import notas_visuais
from tests.apoio import cpf_de_teste
from tools import notas_ficticias

AGORA = datetime(2026, 12, 18, 10, 30, 15)
REFS = referencias.carregar()
runner = CliRunner()
REJEITADA = Rejeitada("a.pdf", (1,), "corretora não identificada")


def _demonstracao() -> list[str]:
    return [t for _, t in notas_ficticias.textos(notas_ficticias.carregar())]


def _nova(texto: str) -> str:
    return (
        texto.replace("XP INVESTIMENTOS", "CORRETORA NOVA")
        .replace("02.332.886/0001-04", "00.000.000/0001-91")
        .replace("3-5 ", "999-9 ")
        .replace("TITULAR DE DEMONSTRAÇÃO", "JOANA PRADO MERCADO")
    )


def _recusadas(*textos: str) -> list[Rejeitada]:
    rejeitadas: list[Rejeitada] = []
    for i, t in enumerate(textos):
        rejeitadas += extrair_textos(f"nota{i}.pdf", [t]).rejeitadas
    return rejeitadas


@pytest.fixture
def dados(tmp_path: Path) -> Iterator[Path]:
    pasta = tmp_path / "dados"
    pasta.mkdir()
    auditoria.configurar(pasta, "9.9.9")
    yield pasta
    auditoria.desligar()


def _eventos(pasta: Path, nome: str) -> list[dict[str, object]]:
    todos = [json.loads(x) for x in (pasta / auditoria.ARQUIVO).read_text("utf-8").splitlines()]
    return [e for e in todos if e["ev"] == nome]


# ------------------------------------------------------------------------------- o esqueleto
def test_grupo_de_recusas_vira_um_esqueleto_sem_dado_pessoal(dados: Path) -> None:
    demo = _demonstracao()
    textos = [_nova(demo[i]).replace("Data pregão", "Quando") for i in (0, 1)]
    [grupo] = diagnostico.grupos(_recusadas(*textos))
    assert grupo.quantas == 2 and "data do pregão" in grupo.titulo()
    esqueleto = diagnostico.montar(grupo, "9.9.9", frozenset({"prado"}))
    texto = esqueleto.texto
    assert "Corretora: código 999 na B3" in texto and "Layout mais próximo: XP" in texto
    assert "- data do pregão: não lido" in texto and "Nota 1 (completa)" in texto
    linhas = [x.split("|", 1)[1] for x in texto.splitlines() if "|" in x]
    assert linhas and not re.search(r"[0-8]", "".join(linhas))
    for pessoal in ("JOANA", "PRADO", "MERCADO", "00.000.000", "nota0.pdf", cpf_de_teste()[:3]):
        assert pessoal not in "".join(linhas)
    assert "0001-91" not in texto  # o CNPJ fica de fora: o de um cliente PJ sai igual
    assert esqueleto.linhas == len(linhas) and "data_pregao" in esqueleto.campos

    arquivo = diagnostico.gravar(dados, esqueleto, grupo, AGORA)
    assert arquivo == dados / suporte.PASTA_SUPORTE / "esqueleto-nota-20261218-103015.txt"
    assert arquivo.read_text(encoding="utf-8") == texto
    [evento] = _eventos(dados, "suporte.esqueleto")
    assert evento["d"] == {
        "segmento": "bovespa",
        "total": 2,
        "linhas": esqueleto.linhas,
        "campos": list(esqueleto.campos),
        "corretora": "desconhecida",
    }
    with pytest.raises(AnonimizacaoError, match="neste segundo"):
        diagnostico.gravar(dados, esqueleto, grupo, AGORA)


def test_esqueleto_diz_motivo_pagina_e_layouts_sem_dado_pessoal(tmp_path: Path) -> None:
    """O suporte precisa saber por que e onde: motivo por categoria, página, campo, versão e quanto
    cada layout leu. O texto da recusa, que traz valores da nota, fica de fora."""
    ruim = notas_visuais.trocar(notas_visuais.nota(), {"2.986,41": "2.996,41"})
    pdf = notas_visuais.gravar(tmp_path / "fulano.pdf", [notas_visuais.nota(), ruim])
    [grupo] = diagnostico.grupos(extrair_pdf(pdf).rejeitadas)
    texto = diagnostico.montar(grupo, "9.9.9", frozenset({"fulano"})).texto
    assert "COIR 9.9.9" in texto and "Página(s) da nota 1 no PDF: 2" in texto
    assert "Layout mais próximo: pela posição na página" in texto
    assert "Motivo da recusa da nota 1: os valores lidos não fecham entre si" in texto
    assert "- XP: " in texto and "- pela posição na página: " in texto
    for pessoal in ("FULANO", "fulano", "2.996,41", "2996.41", "1234567", "000.000", "4321"):
        assert pessoal not in texto


def test_palavra_cadastrada_some_mesmo_sendo_do_formulario() -> None:
    """ "Mercado" é rótulo da nota, mas é também sobrenome do titular cadastrado."""
    linha = LinhaEsqueleto(1, 5, "Cliente Mercado")
    d = Diagnostico("CORRETORA 999", "codigo:999", Segmento.BOVESPA, "xp",
                    (Campo("conta", "conta do cliente", "cliente", Situacao.NAO_LIDO,
                           esqueleto=(linha,)),))  # fmt: skip
    grupo = Grupo(d, ((REJEITADA, d),))
    assert "Cliente Mercado" in diagnostico.montar(grupo, "9.9.9").texto
    assert "Cliente x" in diagnostico.montar(grupo, "9.9.9", frozenset({"mercado"})).texto


def test_conferencia_final_recusa_digito_que_sobrou() -> None:
    linha = LinhaEsqueleto(1, 5, "Conta 1234")  # nunca sai assim do parsing: a guarda é a última
    d = Diagnostico("CORRETORA 999", "codigo:999", Segmento.BOVESPA, "xp",
                    (Campo("conta", "conta do cliente", "cliente", Situacao.NAO_LIDO,
                           esqueleto=(linha,)),))  # fmt: skip
    with pytest.raises(AnonimizacaoError, match="dígito"):
        diagnostico.montar(Grupo(d, ((REJEITADA, d),)), "9.9.9")


def test_palavras_pessoais_do_cadastro(tmp_path: Path) -> None:
    banco = tmp_path / "coir.db"
    migrar(banco, AGORA)
    adicionar_titular(banco, cpf_de_teste(), "Joana Prado Mercado")
    endereco = "Rua das Acácias, 10 - Vila Rosa"
    suporte.salvar_titular(
        tmp_path, DadosPessoais(cpf=cpf_de_teste(), nome="Joana Prado Mercado", endereco=endereco)
    )
    pessoais = diagnostico.palavras_pessoais(tmp_path, banco)
    palavras = pessoais.palavras
    assert {"joana", "prado", "mercado", "acacias", "vila", "rosa", "rua"} <= palavras
    assert not palavras & diagnostico.CONECTIVOS  # "das" não identifica ninguém
    assert not any(len(p) < diagnostico.MINIMO_PALAVRA_PESSOAL for p in palavras)
    assert pessoais.aviso == ""


def test_sem_titular_cadastrado_o_esqueleto_avisa(tmp_path: Path) -> None:
    pessoais = diagnostico.palavras_pessoais(tmp_path, tmp_path / "coir.db")
    assert not pessoais.palavras
    assert "não há titular cadastrado" in pessoais.aviso


def test_banco_ilegivel_nao_perde_os_dados_informados(tmp_path: Path) -> None:
    banco = tmp_path / "coir.db"
    banco.write_bytes(b"isto nao e um banco sqlite" * 100)
    suporte.salvar_titular(tmp_path, DadosPessoais(cpf=cpf_de_teste(), nome="Joana Mercado"))
    pessoais = diagnostico.palavras_pessoais(tmp_path, banco)
    assert {"joana", "mercado"} <= pessoais.palavras  # o arquivo informado é lido por si
    assert "cadastro dos titulares não abriu" in pessoais.aviso


def test_dados_informados_ilegiveis_avisam(tmp_path: Path) -> None:
    banco = tmp_path / "coir.db"
    migrar(banco, AGORA)
    adicionar_titular(banco, cpf_de_teste(), "Joana Mercado")
    (tmp_path / suporte.ARQUIVO_DADOS).parent.mkdir()
    (tmp_path / suporte.ARQUIVO_DADOS).write_text("{quebrado", encoding="utf-8")
    pessoais = diagnostico.palavras_pessoais(tmp_path, banco)
    assert {"joana", "mercado"} <= pessoais.palavras
    assert "tela Suporte não abriram" in pessoais.aviso


@pytest.mark.parametrize("sobra", ["7", "²", "٣", "½"])
def test_conferencia_final_recusa_qualquer_algarismo_que_nao_seja_9(sobra: str) -> None:
    with pytest.raises(AnonimizacaoError, match="dígito"):
        diagnostico._conferir(f"folha 1, linha 2 | Data pregão 99/99/999{sobra}", frozenset())  # pyright: ignore[reportPrivateUsage]


def test_esqueleto_nunca_sobrescreve(dados: Path) -> None:
    grupo = diagnostico.grupos(_recusadas(_nova(_demonstracao()[0]).replace("Data pregão", "Dt")))[
        0
    ]
    esqueleto = diagnostico.montar(grupo, "9.9.9")
    diagnostico.gravar(dados, esqueleto, grupo, AGORA)
    with pytest.raises(AnonimizacaoError, match="neste segundo"):
        diagnostico.gravar(dados, esqueleto, grupo, AGORA)


def test_email_leva_so_a_versao_e_o_nome_do_arquivo(tmp_path: Path) -> None:
    url = diagnostico.endereco_email(tmp_path / "esqueleto-nota-20261218-103015.txt", "9.9.9")
    assert url.startswith(f"mailto:{suporte.EMAIL_SUPORTE}?subject=")
    texto = unquote(url)
    assert "COIR 9.9.9" in texto and "esqueleto-nota-20261218-103015.txt" in texto
    assert str(tmp_path) not in texto


def test_recusa_sem_diagnostico_fica_a_parte() -> None:
    r = Rejeitada("a.pdf", (1,), "ativo sem cadastro")
    assert diagnostico.sem_diagnostico([r]) == [r] and diagnostico.grupos([r]) == []


# -------------------------------------------------------------------- escolha da corretora
def test_escolher_corretora_guarda_troca_e_registra(dados: Path) -> None:
    banco = dados / "coir.db"
    assert corretoras_escolhidas(banco) == {}
    escolher_corretora(banco, "codigo:999", "XP", AGORA)
    escolher_corretora(banco, "cnpj:00000000000191", OUTRA, AGORA)
    escolher_corretora(banco, "codigo:999", "BTG", AGORA)  # escolher de novo troca
    assert corretoras_escolhidas(banco) == {"codigo:999": "BTG", "cnpj:00000000000191": OUTRA}
    with conectar(banco) as fabrica, fabrica() as s:
        assert len(s.scalars(select(CorretoraEscolhida)).all()) == 2
    eventos = _eventos(dados, "importacao.corretora_escolhida")
    assert [e["d"] for e in eventos] == [{"corretora": "XP", "origem": "codigo"},
                                         {"corretora": OUTRA, "origem": "cnpj"},
                                         {"corretora": "BTG", "origem": "codigo"}]  # fmt: skip


@pytest.mark.parametrize(("chave", "corretora", "erro"), [
    ("308", "XP", "chave"), ("codigo:12345", "XP", "chave"), ("cnpj:123", "XP", "chave"),
    ("codigo:308", "CORRETORA NOVA", "corretora desconhecida"),
    ("codigo:308", "xp", "desconhecida"),
])  # fmt: skip
def test_escolha_invalida_falha_sem_gravar(tmp_path: Path, chave: str, corretora: str,
                                           erro: str) -> None:  # fmt: skip
    banco = tmp_path / "coir.db"
    with pytest.raises(ImportacaoError, match=erro):
        escolher_corretora(banco, chave, corretora, AGORA)
    assert corretoras_escolhidas(banco) == {}


def test_conhecidas_sao_os_perfis() -> None:
    conhecidas = corretoras_conhecidas()
    assert {"XP", "BTG", "CLEAR"} <= set(conhecidas) and OUTRA not in conhecidas


@pytest.fixture
def estado(tmp_path: Path) -> Estado:
    e = Estado(tmp_path / "dados" / "coir.db")
    e.agora = lambda: AGORA
    e.preparar(AGORA)
    return e


def _pdfs(estado: Estado, quantos: int = 2) -> list[Path]:
    estado.pasta_notas.mkdir(exist_ok=True)
    demo = _demonstracao()
    return [notas_ficticias.pdf(_nova(demo[i]), estado.pasta_notas / f"nova{i}.pdf")
            for i in range(quantos)]  # fmt: skip


def test_lote_avisa_a_corretora_e_a_escolha_vale_na_proxima_leitura(estado: Estado) -> None:
    arquivos = _pdfs(estado)
    lido = lote.ler(estado.banco, arquivos, REFS, AGORA)
    [c] = lido.corretoras
    assert (c.chave, c.impresso, c.paginas, c.arquivos, c.nome) == (
        "codigo:999", "código 999 na B3", 2, 2, "CORRETORA 999")  # fmt: skip
    escolher_corretora(estado.banco, c.chave, "XP", AGORA)  # nada gravado ainda: aceita
    relido = lote.ler(estado.banco, arquivos, REFS, AGORA)
    assert relido.corretoras == []
    assert {n.corretora for r in relido.lidos.values() for n in r.notas} == {"XP"}
    rel = lote.importar(estado.banco, relido, REFS, AGORA, ())
    assert rel.notas_gravadas == 2 and not rel.rejeitadas


def test_sem_resposta_a_leitura_segue_como_antes(estado: Estado) -> None:
    lido = lote.ler(estado.banco, _pdfs(estado, 1), REFS, AGORA)
    assert lido.corretoras
    rel = lote.importar(estado.banco, lido, REFS, AGORA, ())
    assert rel.notas_gravadas == 1 and any("layout padrão" in a for a in rel.avisos)
    with conectar(estado.banco) as fabrica, fabrica() as s:
        assert s.scalars(select(NotaCorretagem)).all()


def test_nota_ja_gravada_pelo_nome_generico_impede_escolher_uma_conhecida(estado: Estado) -> None:
    """Lidas de novo como XP, as notas gravadas como CORRETORA 999 ficariam em dobro."""
    lido = lote.ler(estado.banco, _pdfs(estado, 1), REFS, AGORA)
    lote.importar(estado.banco, lido, REFS, AGORA, ())
    with pytest.raises(ImportacaoError, match=r"1 nota.*CORRETORA 999.*em dobro"):
        escolher_corretora(estado.banco, "codigo:999", "XP", AGORA)
    assert corretoras_escolhidas(estado.banco) == {}
    escolher_corretora(estado.banco, "codigo:999", OUTRA, AGORA)  # o mesmo nome: sem dobro
    assert corretoras_escolhidas(estado.banco) == {"codigo:999": OUTRA}


def test_escolha_que_gravou_notas_nao_pode_ser_trocada_nem_esquecida(estado: Estado) -> None:
    """O PDF com uma nota recusada é lido em toda importação: se a escolha mudasse, a nota que
    entrou como XP seria lida com outro nome e entraria em dobro."""
    estado.pasta_notas.mkdir(exist_ok=True)
    demo = _demonstracao()
    ruim = _nova(demo[1]).replace("Líquido para", "Liquido p/")  # esta folha não é lida
    pdf = notas_ficticias.pdf(f"{_nova(demo[0])}\f{ruim}", estado.pasta_notas / "mista.pdf")
    escolher_corretora(estado.banco, "codigo:999", "XP", AGORA)
    rel = lote.importar(estado.banco, lote.ler(estado.banco, [pdf], REFS, AGORA), REFS, AGORA, ())
    assert rel.notas_gravadas == 1 and len(rel.rejeitadas) == 1
    [escolha] = escolhas_de_corretora(estado.banco)
    assert escolha.usada
    for trocar in ("BTG", OUTRA):
        with pytest.raises(ImportacaoError, match=r"já gravou notas.*em dobro"):
            escolher_corretora(estado.banco, "codigo:999", trocar, AGORA)
    with pytest.raises(ImportacaoError, match="já gravou notas"):
        esquecer_corretora(estado.banco, "codigo:999")
    escolher_corretora(estado.banco, "codigo:999", "XP", AGORA)  # a mesma: nada muda
    assert corretoras_escolhidas(estado.banco) == {"codigo:999": "XP"}
    relido = lote.importar(estado.banco, lote.ler(estado.banco, [pdf], REFS, AGORA), REFS, AGORA,
                           ())  # fmt: skip
    assert relido.notas_gravadas == 0  # a nota já gravada não entra de novo
    with conectar(estado.banco) as fabrica, fabrica() as sessao:
        assert len(sessao.scalars(select(NotaCorretagem)).all()) == 1


def test_escolha_que_nao_gravou_nada_pode_ser_trocada(estado: Estado) -> None:
    escolher_corretora(estado.banco, "codigo:999", "XP", AGORA)
    lote.ler(estado.banco, _pdfs(estado, 1), REFS, AGORA)  # leu, mas não gravou
    escolher_corretora(estado.banco, "codigo:999", "BTG", AGORA)
    [escolha] = escolhas_de_corretora(estado.banco)
    assert escolha.corretora == "BTG" and not escolha.usada


def test_esquecer_a_escolha(dados: Path) -> None:
    banco = dados / "coir.db"
    escolher_corretora(banco, "codigo:999", "XP", AGORA)
    esquecer_corretora(banco, "codigo:999")
    assert corretoras_escolhidas(banco) == {}
    with pytest.raises(ImportacaoError, match="nenhuma escolha"):
        esquecer_corretora(banco, "codigo:999")
    [evento] = _eventos(dados, "importacao.corretora_esquecida")
    assert evento["d"] == {"origem": "codigo"}


# ------------------------------------------------------------------------------------- CLI
@pytest.fixture
def pasta_cli(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> Path:
    monkeypatch.setenv(VAR_DADOS, str(tmp_path))
    estado = Estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    estado.pasta_notas.mkdir()
    demo = _demonstracao()
    notas_ficticias.pdf(_nova(demo[0]), estado.pasta_notas / "nova.pdf")
    notas_ficticias.pdf(_nova(demo[1]).replace("Data pregão", "Quando"),
                        estado.pasta_notas / "sem_data.pdf")  # fmt: skip
    return tmp_path


def test_cli_em_script_diz_como_responder_e_mostra_os_grupos(pasta_cli: Path) -> None:
    r = runner.invoke(app, ["importar", "--titular-novo", "criar"])
    assert r.exit_code == 1, r.output  # uma nota recusada
    assert "Corretora não identificada (código 999 na B3" in r.output
    assert "entram como CORRETORA 999" in r.output and "--corretora 999=<" in r.output
    # o aviso vem depois do resultado da gravação
    assert r.output.index("Notas gravadas") < r.output.index("Corretora não identificada")
    assert "Notas não lidas, por corretora e layout:" in r.output
    assert "data do pregão: não lido" in r.output
    assert cpf_de_teste() not in r.output


def test_cli_opcao_corretora_guarda_e_le_pelo_perfil(pasta_cli: Path) -> None:
    r = runner.invoke(app, ["importar", "--titular-novo", "criar", "--corretora", "999=xp"])
    assert r.exit_code == 1, r.output  # a sem data continua recusada
    assert "Corretora não identificada" not in r.output
    assert corretoras_escolhidas(pasta_cli / "coir.db") == {"codigo:999": "XP"}
    with conectar(pasta_cli / "coir.db") as fabrica, fabrica() as s:
        assert {n.conta.corretora.nome for n in s.scalars(select(NotaCorretagem))} == {"XP"}


@pytest.mark.parametrize("opcao", ["999", "999=", "12345=XP", "abc=XP"])
def test_cli_opcao_corretora_invalida(pasta_cli: Path, opcao: str) -> None:
    r = runner.invoke(app, ["importar", "--corretora", opcao])
    assert r.exit_code != 0
    assert corretoras_escolhidas(pasta_cli / "coir.db") == {}


class _Terminal:
    @staticmethod
    def isatty() -> bool:
        return True


@pytest.mark.parametrize(("resposta", "guardada"), [("0", OUTRA), ("00", OUTRA), ("1", None)])
def test_cli_no_terminal_zero_e_outra_nunca_a_ultima_da_lista(
    dados: Path, monkeypatch: pytest.MonkeyPatch, resposta: str, guardada: str | None
) -> None:
    from types import SimpleNamespace

    from coir.cli import importacao as cli_importacao

    monkeypatch.setattr(cli_importacao.sys, "stdin", _Terminal())
    monkeypatch.setattr(cli_importacao.typer, "prompt", lambda *_, **__: resposta)
    banco = dados / "coir.db"
    migrar(banco, AGORA)
    lido = SimpleNamespace(
        corretoras=[lote.CorretoraAPerguntar("codigo:999", "código 999 na B3", 1, 1)]
    )
    cli_importacao._perguntar_corretoras(banco, lido, AGORA)  # pyright: ignore[reportPrivateUsage, reportArgumentType]
    esperado = guardada or corretoras_conhecidas()[0]
    assert corretoras_escolhidas(banco) == {"codigo:999": esperado}


def test_juntar_soma_as_perguntas_e_une_as_escolhas_usadas() -> None:
    a = extrair_textos("a.pdf", [_nova(_demonstracao()[0])])
    b = extrair_textos("b.pdf", [_nova(_demonstracao()[1])])
    c = extrair_textos("c.pdf", [_nova(_demonstracao()[0])], {"codigo:999": "XP"})
    d = extrair_textos("d.pdf", [_nova(_demonstracao()[1])], {"codigo:999": "XP"})
    assert c.escolhas_usadas == {"codigo:999": {"c.pdf"}}
    junto = type(a)()
    for r in (a, b, c, d):
        junto.juntar(r)
    assert junto.perguntar["codigo:999"].paginas == 2
    assert junto.escolhas_usadas == {"codigo:999": {"c.pdf", "d.pdf"}}
    assert c.escolhas_usadas == {"codigo:999": {"c.pdf"}}  # juntar não altera o original


def test_todo_layout_tem_nome_na_tela() -> None:
    from typing import get_args

    from coir.parsing.paginas import Gramatica

    assert set(get_args(Gramatica)) <= set(diagnostico.NOMES_LAYOUT)
