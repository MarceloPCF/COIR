"""Impressão (SHA-256) do código como está no disco, com as alterações e os arquivos novos.

Uso: ``uv run python -m tools.impressao_codigo``. Duas execuções com o mesmo resultado viram o mesmo
código; a skill ``verificar-coir`` usa isso para o revisor não repetir a suíte que acabou de rodar.
Arquivos ignorados pelo Git (``.cache/``, ``.venv/``) não contam.
"""

from __future__ import annotations

import hashlib
import subprocess
import sys
from pathlib import Path


def _git(raiz: Path, *args: str) -> bytes:
    return subprocess.run(["git", "-C", str(raiz), *args], capture_output=True, check=True).stdout


def impressao(raiz: Path) -> str:
    """Muda com alteração, arquivo novo, renomeado ou apagado; commit do mesmo conteúdo não muda."""
    resumo = hashlib.sha256()
    nomes = _git(raiz, "ls-files", "-z", "--cached", "--others", "--exclude-standard").split(b"\0")
    for nome in sorted({n for n in nomes if n}):
        arquivo = raiz / nome.decode("utf-8")
        conteudo = hashlib.sha256(arquivo.read_bytes()).digest() if arquivo.is_file() else b"-"
        resumo.update(nome + b"\0" + conteudo + b"\0")
    return resumo.hexdigest()[:16]


def main() -> int:
    raiz = Path(_git(Path.cwd(), "rev-parse", "--show-toplevel").decode("utf-8").strip())
    sys.stdout.write(impressao(raiz) + "\n")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
