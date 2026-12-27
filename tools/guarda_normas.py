"""Hook PreToolUse do agente ``especialista-fiscal-b3``: o terminal só baixa normas.

Ligado no frontmatter de ``.claude/agents/especialista-fiscal-b3.md``. Lê o evento (JSON) da entrada
padrão e sai com código 2 (bloqueia) quando a chamada não está na lista; qualquer erro inesperado
também bloqueia (falha fechada).

Bash permitido (opcionalmente precedido de ``cd <raiz do repositório> &&``):
- ``uv run python -m tools.normas_acervo`` e ``... --help``;
- ``... --so <nome> [<nome>...]`` (nomes da coluna ``nome`` de ``docs/normas/acervo.csv``).

Write/Edit: só ``docs/regras-fiscais.md``, ``docs/normas/`` (.md e .csv), ``tests/fiscal_cases/``
(.yaml, .yml e .md) e a memória do agente. Sem isso, a trava do terminal não valeria: bastaria o
agente reescrever o programa que ela deixa rodar.

Só biblioteca padrão e nenhum import do projeto: um import que falhasse sairia com código 1, que não
bloqueia. O arquivo é chamado pelo caminho pelo mesmo motivo: se ele faltar, o Python sai com 2.
"""

from __future__ import annotations

import json
import re
import sys
from pathlib import Path

RAIZ = Path(__file__).resolve().parents[1]
_MEMORIA = Path(".claude") / "agent-memory" / "especialista-fiscal-b3"
_COMANDO = re.compile(
    r"uv run python -m tools\.normas_acervo(?: --help| --so(?: [A-Za-z0-9_]{1,80}){1,40})?"
)
_CD = re.compile(r"^cd (?P<dir>\"[^\"]+\"|'[^']+'|\S+) && ")


def _raizes_da_memoria() -> list[Path]:
    """A deste checkout e, numa worktree em ``.claude/worktrees/``, a da pasta principal."""
    raizes = [RAIZ]
    if RAIZ.parent.name == "worktrees" and RAIZ.parent.parent.name == ".claude":
        raizes.append(RAIZ.parents[2])
    return raizes


#: (base, extensões aceitas); arquivo ou pasta.
ESCRITA: tuple[tuple[Path, frozenset[str]], ...] = (
    (RAIZ / "docs" / "regras-fiscais.md", frozenset({".md"})),
    (RAIZ / "docs" / "normas", frozenset({".md", ".csv"})),
    (RAIZ / "tests" / "fiscal_cases", frozenset({".yaml", ".yml", ".md"})),
    *((raiz / _MEMORIA, frozenset({".md"})) for raiz in _raizes_da_memoria()),
)


def _caminho(bruto: str) -> Path:
    m = re.match(r"^/([a-zA-Z])/(.*)$", bruto)  # /e/Claude-IA/... (Git Bash)
    if m:
        bruto = f"{m.group(1)}:/{m.group(2)}"
    caminho = Path(bruto)
    return (caminho if caminho.is_absolute() else RAIZ / caminho).resolve()


def motivo_bash(comando: str) -> str | None:
    """``None`` se o comando é permitido; senão, o motivo do bloqueio."""
    texto = comando.strip()
    m = _CD.match(texto)
    if m:
        if _caminho(m.group("dir").strip("\"'")) != RAIZ:
            return f"cd só para a raiz deste checkout ({RAIZ.as_posix()})"
        texto = texto[m.end() :]
    if _COMANDO.fullmatch(texto):
        return None
    return "no terminal, só 'uv run python -m tools.normas_acervo [--so <nome> ...]'"


def motivo_escrita(entrada: dict[str, object]) -> str | None:
    valor = entrada.get("file_path")
    if not isinstance(valor, str) or not valor:
        return "escrita sem 'file_path'"
    caminho = _caminho(valor)
    for base, extensoes in ESCRITA:
        if (caminho == base or base in caminho.parents) and caminho.suffix.lower() in extensoes:
            return None
    return (
        "escrita só em docs/regras-fiscais.md, docs/normas/ (.md, .csv), tests/fiscal_cases/ "
        "(.yaml, .md) e na memória do agente"
    )


def decidir(evento: dict[str, object]) -> str | None:
    ferramenta = evento.get("tool_name")
    entrada = evento.get("tool_input")
    if not isinstance(entrada, dict):
        return "evento sem tool_input"
    dados: dict[str, object] = {str(k): v for k, v in entrada.items()}  # type: ignore[misc]
    if ferramenta == "Bash":
        comando = dados.get("command")
        return motivo_bash(comando) if isinstance(comando, str) else "Bash sem comando"
    if ferramenta in ("Write", "Edit"):
        return motivo_escrita(dados)
    return f"ferramenta {ferramenta!r} fora da lista da trava"


def main() -> int:
    try:
        evento = json.loads(sys.stdin.buffer.read().decode("utf-8"))
        motivo = decidir(evento) if isinstance(evento, dict) else "evento inválido"
    except Exception as erro:  # noqa: BLE001 - falha fechada: qualquer erro bloqueia
        motivo = f"erro no hook ({type(erro).__name__})"
    if motivo is None:
        return 0
    sys.stderr.write(f"Bloqueado pela trava do especialista fiscal: {motivo}.\n")
    return 2


if __name__ == "__main__":
    raise SystemExit(main())
