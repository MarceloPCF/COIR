"""Hook PreToolUse do agente ``suporte-email``: só deixa passar o que o agente precisa.

Ligado no frontmatter de ``.claude/agents/suporte-email.md``. Lê o evento (JSON) da entrada
padrão e sai com código 2 (bloqueia) quando a chamada não está na lista; qualquer erro inesperado
também bloqueia (falha fechada). É a trava real contra instrução escondida em e-mail: o texto do
agente pede, o hook garante.

Bash permitido (opcionalmente precedido de ``cd <raiz do repositório> &&``):
- ``uv run python -m tools.suporte_email novos|pendencias|testar|--help`` (opções simples);
- ``... fio <número>``;
- ``... aplicar - [--simular] <<'EOF'`` + JSON + ``EOF`` (heredoc citado: o corpo não é
  interpretado pelo shell; ainda assim precisa ser JSON válido).

Read/Grep/Glob: só em ``docs/``, ``coir/``, ``data/``, ``tools/suporte_email/``, ``CHANGELOG.md``,
``README.md``, ``index.html`` e ``novidades.html`` (nada de ``.claude/``, testes ou dados).

Só biblioteca padrão: roda antes de qualquer outra coisa, sem importar o projeto.
"""

from __future__ import annotations

import json
import re
import sys
from pathlib import Path

RAIZ = Path(__file__).resolve().parents[2]
PERMITIDOS_LEITURA = (
    RAIZ / "docs",
    RAIZ / "coir",
    RAIZ / "data",
    RAIZ / "tools" / "suporte_email",
    RAIZ / "CHANGELOG.md",
    RAIZ / "README.md",
    RAIZ / "index.html",
    RAIZ / "novidades.html",
)
_LISTA_LEITURA = "docs/, coir/, data/, tools/suporte_email/, CHANGELOG.md, README.md e o site"

_BASE = r"uv run python -m tools\.suporte_email"
_SIMPLES = re.compile(
    rf"{_BASE} (?:novos(?: --dias \d{{1,3}})?(?: --limite \d{{1,3}})?|pendencias|testar|--help"
    r"|usuarios|duvidas(?: --tema [a-z0-9-]{1,60})?|duvidas-site(?: --minimo \d{1,2})?"
    r"|anunciar-versao|precisa-rodar|rodada-concluida)"
)
_FIO = re.compile(rf"{_BASE} fio \d{{1,25}}")
_APLICAR = re.compile(rf"{_BASE} aplicar -(?: --simular)? <<-?'(?P<fim>[A-Z_]{{2,12}})'")
_CD = re.compile(r"^cd (?P<dir>\"[^\"]+\"|'[^']+'|\S+) && ")


def _dentro(caminho: Path, base: Path) -> bool:
    return caminho == base or base in caminho.parents


def _cd_permitido(diretorio: str) -> bool:
    bruto = diretorio.strip("\"'")
    m = re.match(r"^/([a-zA-Z])/(.*)$", bruto)  # /e/Claude-IA/... (Git Bash)
    if m:
        bruto = f"{m.group(1)}:/{m.group(2)}"
    try:
        return Path(bruto).resolve() == RAIZ
    except OSError:
        return False


def motivo_bash(comando: str) -> str | None:
    """``None`` se o comando é permitido; senão, o motivo do bloqueio."""
    texto = comando.replace("\r\n", "\n").strip()
    m = _CD.match(texto)
    if m:
        if not _cd_permitido(m.group("dir")):
            return "cd só para a raiz do repositório"
        texto = texto[m.end() :]
    primeira, _, resto = texto.partition("\n")
    primeira = primeira.strip()
    if not resto:
        if _SIMPLES.fullmatch(primeira) or _FIO.fullmatch(primeira):
            return None
        return "comando fora da lista do agente suporte-email"
    ap = _APLICAR.fullmatch(primeira)
    if not ap:
        return "só 'aplicar - <<'EOF'' pode ter mais de uma linha"
    linhas = resto.split("\n")
    while linhas and not linhas[-1].strip():
        linhas.pop()
    if not linhas or linhas[-1].strip() != ap.group("fim"):
        return "heredoc do aplicar sem o delimitador final"
    corpo = linhas[:-1]
    if any(linha.strip() == ap.group("fim") for linha in corpo):
        return "delimitador do heredoc repetido no meio do plano"
    try:
        json.loads("\n".join(corpo))
    except ValueError:
        return "o corpo do heredoc do aplicar precisa ser JSON"
    return None


def motivo_leitura(ferramenta: str, entrada: dict[str, object]) -> str | None:
    chave = "file_path" if ferramenta == "Read" else "path"
    valor = entrada.get(chave)
    if not isinstance(valor, str) or not valor:
        return f"{ferramenta} precisa de '{chave}' explícito em {_LISTA_LEITURA}"
    caminho = Path(valor)
    if not caminho.is_absolute():
        caminho = RAIZ / caminho
    try:
        caminho = caminho.resolve()
    except OSError:
        return "caminho inválido"
    if any(_dentro(caminho, base) for base in PERMITIDOS_LEITURA):
        return None
    return f"leitura permitida só em {_LISTA_LEITURA}"


def decidir(evento: dict[str, object]) -> str | None:
    ferramenta = evento.get("tool_name")
    entrada = evento.get("tool_input")
    if not isinstance(entrada, dict):
        return "evento sem tool_input"
    entrada_dict: dict[str, object] = {str(k): v for k, v in entrada.items()}  # type: ignore[misc]
    if ferramenta == "Bash":
        comando = entrada_dict.get("command")
        return motivo_bash(comando) if isinstance(comando, str) else "Bash sem comando"
    if ferramenta in ("Read", "Grep", "Glob"):
        return motivo_leitura(str(ferramenta), entrada_dict)
    return f"ferramenta {ferramenta!r} não é usada pelo agente suporte-email"


def main() -> int:
    try:
        evento = json.loads(sys.stdin.read())
        motivo = decidir(evento) if isinstance(evento, dict) else "evento inválido"
    except Exception as erro:  # noqa: BLE001 - falha fechada: qualquer erro bloqueia
        motivo = f"erro no hook ({type(erro).__name__})"
    if motivo is None:
        return 0
    sys.stderr.write(f"Bloqueado pela trava do agente suporte-email: {motivo}.\n")
    return 2


if __name__ == "__main__":
    raise SystemExit(main())
