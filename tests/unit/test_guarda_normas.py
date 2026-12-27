"""Trava do agente especialista-fiscal-b3 (tools/guarda_normas.py) e nomes do baixador de normas."""

from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path

import pytest

from tools import normas_acervo
from tools.guarda_normas import RAIZ, decidir, motivo_bash

BASE = "uv run python -m tools.normas_acervo"


@pytest.mark.parametrize(
    "comando",
    [
        BASE,
        f"{BASE} --help",
        f"{BASE} --so IN_RFB_1585_2015",
        f"{BASE} --so IN_RFB_1585_2015 SC_Cosit_42_2020",
        f"cd {RAIZ.as_posix()} && {BASE} --so Lei_11033_2004",
        f'cd "{RAIZ.as_posix()}" && {BASE}',
    ],
)
def test_terminal_so_baixa_normas(comando: str) -> None:
    assert motivo_bash(comando) is None


@pytest.mark.parametrize(
    "comando",
    [
        "ls",
        "git status",
        f"{BASE}; ls",
        f"{BASE} && ls",
        f"{BASE} | cat",
        f"{BASE} > x.txt",
        f"{BASE}\nls",
        f"{BASE} --so $(ls)",
        f"{BASE} --so `ls`",
        f"{BASE} --so ../x",
        f"{BASE} --destino C:/Windows",
        f"{BASE} --so Lei_11033_2004 --destino docs",
        "uv run python -m tools.outro",
        "uv run python tools/normas_acervo.py",
        f"cd /tmp && {BASE}",
        f"cd {RAIZ.as_posix()} && cd /tmp && {BASE}",
        "",
    ],
)
def test_terminal_recusa_o_resto(comando: str) -> None:
    assert motivo_bash(comando) is not None


def _escrita(caminho: str, ferramenta: str = "Write") -> str | None:
    return decidir({"tool_name": ferramenta, "tool_input": {"file_path": caminho}})


@pytest.mark.parametrize(
    "caminho",
    [
        "docs/regras-fiscais.md",
        "docs/normas/acervo.csv",
        "docs/normas/nova.md",
        "tests/fiscal_cases/caso.yaml",
        ".claude/agent-memory/especialista-fiscal-b3/MEMORY.md",
        str(RAIZ / "docs" / "normas" / "README.md"),
    ],
)
def test_escrita_permitida(caminho: str) -> None:
    assert _escrita(caminho) is None and _escrita(caminho, "Edit") is None


@pytest.mark.parametrize(
    "caminho",
    [
        "tools/normas_acervo.py",  # o programa que o terminal deixa rodar
        "tools/guarda_normas.py",
        ".claude/agents/especialista-fiscal-b3.md",
        "coir/engine/pm.py",
        "data/parametros.csv",
        "pyproject.toml",
        "tests/fiscal_cases/conftest.py",
        "docs/normas/../../coir/cli.py",
        "docs/normas/x.py",
        "docs/regras-fiscais.md.py",
        "",
    ],
)
def test_escrita_recusada(caminho: str) -> None:
    assert _escrita(caminho) is not None


def test_outras_ferramentas_e_evento_invalido_sao_recusados() -> None:
    assert decidir({"tool_name": "NotebookEdit", "tool_input": {}}) is not None
    assert decidir({"tool_name": "Bash"}) is not None
    assert decidir({"tool_name": "Bash", "tool_input": {}}) is not None


@pytest.mark.parametrize(
    ("entrada", "codigo"),
    [
        (json.dumps({"tool_name": "Bash", "tool_input": {"command": BASE}}), 0),
        (json.dumps({"tool_name": "Bash", "tool_input": {"command": "ls"}}), 2),
        ("isto não é json", 2),
        ("[]", 2),
    ],
)
def test_codigo_de_saida_do_hook(entrada: str, codigo: int) -> None:
    r = subprocess.run(
        [sys.executable, str(RAIZ / "tools" / "guarda_normas.py")],
        input=entrada.encode("utf-8"),
        capture_output=True,
        check=False,
    )
    assert r.returncode == codigo


def test_nome_fora_do_acervo_e_erro(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    assert normas_acervo.main(["--destino", str(tmp_path), "--so", "Norma_Que_Nao_Existe"]) == 1
    assert "Norma_Que_Nao_Existe" in capsys.readouterr().out


@pytest.mark.parametrize(
    "url",
    [
        "file:///C:/segredo.txt",
        "http://www.gov.br/x",
        "https://exemplo.com/x",
        "https://gov.br.exemplo.com/x",
        "https://falsogov.br/x",
    ],
)
def test_baixador_so_abre_site_oficial(url: str) -> None:
    with pytest.raises(ValueError, match="fora dos sites oficiais"):
        normas_acervo._get(url)  # pyright: ignore[reportPrivateUsage]
