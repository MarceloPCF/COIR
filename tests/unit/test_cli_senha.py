"""A linha de comando num banco com senha (ADR 0007)."""

import os
import subprocess
import sys
from collections.abc import Callable
from datetime import datetime
from pathlib import Path

import pytest
from typer.testing import CliRunner

from coir.cli import app, main, senha
from coir.config import VAR_DADOS, VAR_SENHA
from coir.db import cofre, protecao
from coir.erros import SenhaError
from tests.apoio import cpf_de_teste

SENHA, OUTRA = "frase fictícia de teste", "outra frase fictícia"
runner = CliRunner()


@pytest.fixture(autouse=True)
def leve(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(cofre, "MEMORIA_KIB", 8 * 1024)
    monkeypatch.setattr(cofre, "ITERACOES", 1)
    monkeypatch.delenv(VAR_SENHA, raising=False)


@pytest.fixture
def banco(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> Path:
    monkeypatch.setenv(VAR_DADOS, str(tmp_path))
    assert runner.invoke(app, ["titular", "adicionar", cpf_de_teste(), "--nome", "Fictício"]
                         ).exit_code == 0  # fmt: skip
    return tmp_path / "coir.db"


@pytest.fixture
def digitar(monkeypatch: pytest.MonkeyPatch) -> Callable[..., list[str]]:
    """Um terminal em que as senhas são digitadas nesta ordem; devolve o que foi perguntado."""

    def preparar(*respostas: str) -> list[str]:
        fila, perguntas = list(respostas), list[str]()

        def ler(texto: str, stream: object = None) -> str:
            perguntas.append(texto)
            return fila.pop(0)

        monkeypatch.setattr(senha, "_tem_quem_responda", lambda: True)
        monkeypatch.setattr(senha.getpass, "getpass", ler)
        return perguntas

    return preparar


def _proteger(banco: Path, digitar: Callable[..., list[str]], monkeypatch: pytest.MonkeyPatch,
              ) -> str:  # fmt: skip
    """``coir banco proteger``; devolve a chave de recuperação e deixa o banco bloqueado."""
    vista: list[str] = []
    monkeypatch.setattr(senha, "confirmar_que_guardou", vista.append)
    digitar("curta", SENHA, "diferente da primeira", SENHA, SENHA)
    saida = runner.invoke(app, ["banco", "proteger"])
    assert saida.exit_code == 0, saida.output
    assert "Banco protegido por senha" in saida.output and SENHA not in saida.output
    cofre.esquecer(banco)
    assert cofre.bloqueado(banco)
    return vista[0]


def test_proteger_e_usar_com_a_senha(
    banco: Path, digitar: Callable[..., list[str]], monkeypatch: pytest.MonkeyPatch
) -> None:
    _proteger(banco, digitar, monkeypatch)
    digitar("errada", "errada de novo", SENHA)
    saida = runner.invoke(app, ["titular", "listar"])
    assert saida.exit_code == 0 and "1: Fictício" in saida.output
    cofre.esquecer(banco)
    perguntas = digitar("a", "b", "c", SENHA)
    saida = runner.invoke(app, ["titular", "listar"])
    assert isinstance(saida.exception, SenhaError) and len(perguntas) == 3
    assert "Fictício" not in saida.output


def test_a_variavel_serve_a_tarefa_agendada_e_sai_do_ambiente(
    banco: Path, digitar: Callable[..., list[str]], monkeypatch: pytest.MonkeyPatch
) -> None:
    _proteger(banco, digitar, monkeypatch)
    monkeypatch.setattr(senha, "_tem_quem_responda", lambda: False)
    saida = runner.invoke(app, ["titular", "listar"])
    assert isinstance(saida.exception, SenhaError) and VAR_SENHA in str(saida.exception)
    monkeypatch.setenv(VAR_SENHA, "errada")
    assert isinstance(runner.invoke(app, ["titular", "listar"]).exception, SenhaError)
    assert VAR_SENHA not in os.environ
    monkeypatch.setenv(VAR_SENHA, SENHA)
    saida = runner.invoke(app, ["titular", "listar"])
    assert saida.exit_code == 0 and "Fictício" in saida.output
    assert VAR_SENHA not in os.environ


def test_trocar_e_recuperar(
    banco: Path, digitar: Callable[..., list[str]], monkeypatch: pytest.MonkeyPatch
) -> None:
    chave = _proteger(banco, digitar, monkeypatch)
    digitar(SENHA, OUTRA, OUTRA)
    assert runner.invoke(app, ["banco", "trocar-senha"]).exit_code == 0
    cofre.esquecer(banco)
    digitar(SENHA)
    assert isinstance(runner.invoke(app, ["banco", "trocar-senha"]).exception, SenhaError)
    for arquivo in banco.parent.rglob("*.chave"):
        arquivo.unlink()  # sem o arquivo da chave, só a de recuperação
    digitar(chave, SENHA, SENHA)
    saida = runner.invoke(app, ["banco", "recuperar"])
    assert saida.exit_code == 0, saida.output
    cofre.esquecer(banco)
    digitar(SENHA)
    assert "Fictício" in runner.invoke(app, ["titular", "listar"]).output


def test_tirar_a_senha(
    banco: Path, digitar: Callable[..., list[str]], monkeypatch: pytest.MonkeyPatch,
    caplog: pytest.LogCaptureFixture,
) -> None:  # fmt: skip
    _proteger(banco, digitar, monkeypatch)
    digitar("errada")
    assert isinstance(runner.invoke(app, ["banco", "tirar-senha"]).exception, SenhaError)
    assert cofre.bloqueado(banco)
    digitar(SENHA)
    saida = runner.invoke(app, ["banco", "tirar-senha"])
    assert saida.exit_code == 0 and "sem senha" in saida.output and SENHA not in saida.output
    caplog.clear()
    perguntas = digitar()
    assert "Fictício" in runner.invoke(app, ["titular", "listar"]).output and perguntas == []
    assert "não tem senha" not in caplog.text  # foi escolha dele: não avisa a cada comando


def test_sobra_de_uma_retirada_interrompida_sai_antes_da_senha(
    banco: Path, digitar: Callable[..., list[str]], monkeypatch: pytest.MonkeyPatch
) -> None:
    _proteger(banco, digitar, monkeypatch)
    sobra = banco.with_name(f"coir.db.abrindo-{os.getpid() + 1}-1")
    sobra.write_bytes(cofre.CABECALHO_ABERTO)
    digitar("a", "b", "c")
    assert isinstance(runner.invoke(app, ["titular", "listar"]).exception, SenhaError)
    assert not sobra.exists()


def test_comandos_de_senha_em_banco_sem_senha_e_proteger_duas_vezes(
    banco: Path, digitar: Callable[..., list[str]], monkeypatch: pytest.MonkeyPatch
) -> None:
    perguntas = digitar()
    for comando in ("trocar-senha", "tirar-senha", "recuperar"):
        saida = runner.invoke(app, ["banco", comando])
        assert "não tem senha" in str(saida.exception)
    _proteger(banco, digitar, monkeypatch)
    assert "já tem senha" in str(runner.invoke(app, ["banco", "proteger"]).exception)
    assert perguntas == []


def test_confirmar_que_guardou_insiste_ate_o_fim_da_chave(
    monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    respostas = iter(["0000", " wxyz "])
    monkeypatch.setattr(senha.typer, "prompt", lambda _: next(respostas))
    senha.confirmar_que_guardou("AAAA-BBBB-CCCC-DDDD-EEEE-FFFF-WXYZ")
    saida = capsys.readouterr()
    assert "AAAA-BBBB" in saida.out and "Não confere" in saida.err


def test_sem_terminal_o_erro_e_curto(
    banco: Path, digitar: Callable[..., list[str]], monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:  # fmt: skip
    _proteger(banco, digitar, monkeypatch)
    monkeypatch.setattr(senha, "_tem_quem_responda", lambda: False)
    monkeypatch.setattr(sys, "argv", ["coir", "titular", "listar"])
    with pytest.raises(SystemExit) as fim:
        main()
    assert fim.value.code == 1
    assert "Erro: o banco tem senha" in capsys.readouterr().err


@pytest.mark.parametrize("entrada", [subprocess.DEVNULL, subprocess.PIPE])
def test_entrada_que_nao_e_terminal_nao_fica_esperando(entrada: int) -> None:
    """O ``NUL`` do Windows se passa por terminal (``isatty``): a tarefa agendada sem a variável
    ficava parada para sempre em vez de sair com erro."""
    codigo = "from coir.cli import senha; print(senha._tem_quem_responda())"
    saida = subprocess.run([sys.executable, "-c", codigo], stdin=entrada, capture_output=True,
                           text=True, timeout=60, check=True)  # fmt: skip
    assert saida.stdout.strip() == "False"


def test_a_variavel_sai_do_ambiente_mesmo_sem_ser_usada(
    banco: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Banco sem senha: ninguém a pediria, e os processos filhos herdariam a variável."""
    monkeypatch.setenv(VAR_SENHA, SENHA)
    assert runner.invoke(app, ["titular", "listar"]).exit_code == 0
    assert VAR_SENHA not in os.environ


def test_sem_o_arquivo_da_chave_a_mensagem_diz_o_que_fazer(
    banco: Path, digitar: Callable[..., list[str]]
) -> None:
    cofre_novo = cofre.sortear()
    protecao.proteger(banco, SENHA, cofre_novo, datetime(2026, 12, 25, 10))
    cofre.esquecer(banco)
    for a in (banco.with_name("coir.db.chave"), banco.parent / "backups" / "coir.db.chave"):
        a.unlink()
    saida = runner.invoke(app, ["titular", "listar"])
    assert isinstance(saida.exception, SenhaError)
    assert "chave de recuperação" in str(saida.exception)
    assert "coir banco recuperar" in str(saida.exception)
    digitar(cofre.para_texto(cofre_novo), OUTRA, OUTRA)
    assert runner.invoke(app, ["banco", "recuperar"]).exit_code == 0
