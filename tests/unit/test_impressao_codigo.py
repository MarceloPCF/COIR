"""Impressão do código usada pela skill verificar-coir (tools/impressao_codigo.py)."""

from __future__ import annotations

import subprocess
from pathlib import Path

from tools.impressao_codigo import impressao


def test_muda_com_qualquer_alteracao_e_volta_ao_desfazer(tmp_path: Path) -> None:
    def git(*args: str) -> None:
        subprocess.run(["git", "-C", str(tmp_path), *args], check=True, capture_output=True)

    git("init", "-q")
    (tmp_path / ".gitignore").write_text(".cache/\n", encoding="utf-8")
    codigo = tmp_path / "a.py"
    codigo.write_text("x = 1\n", encoding="utf-8")
    git("add", ".")
    inicial = impressao(tmp_path)

    codigo.write_text("x = 2\n", encoding="utf-8")
    assert impressao(tmp_path) != inicial
    codigo.write_text("x = 1\n", encoding="utf-8")
    assert impressao(tmp_path) == inicial

    novo = tmp_path / "ação.py"  # arquivo novo, ainda fora do Git
    novo.write_text("y = 1\n", encoding="utf-8")
    com_novo = impressao(tmp_path)
    assert com_novo != inicial
    git("add", ".")  # preparar para o commit não muda o código
    assert impressao(tmp_path) == com_novo
    novo.unlink()
    assert impressao(tmp_path) != com_novo

    git("rm", "-q", "--cached", "ação.py")
    (tmp_path / ".cache").mkdir()
    (tmp_path / ".cache" / "x").write_text("z", encoding="utf-8")
    assert impressao(tmp_path) == inicial
