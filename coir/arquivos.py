"""Gravar, trocar e apagar arquivos que outro programa pode estar segurando.

A pasta de dados pode ficar no Dropbox, no OneDrive ou sob um antivírus: eles abrem o arquivo
recém-gravado por instantes, e no Windows trocar, renomear ou apagar nesse momento dá "Acesso
negado" (WinError 5 ou 32). Aqui a operação é repetida por alguns segundos; se ninguém soltar, o
erro sai como veio, e o arquivo antigo continua inteiro.
"""

import errno
import hashlib
import json
import logging
import os
import shutil
import threading
from collections.abc import Callable
from pathlib import Path

log = logging.getLogger(__name__)
SELO = "integridade.json"  # as somas dos arquivos de uma pasta de tabelas
ESPERAS = (0.1, 0.2, 0.4, 0.8, 1.5, 3.0)  # segundos antes de cada nova tentativa (6 ao todo)


def _passageiro(erro: OSError) -> bool:
    """Arquivo aberto por outro programa, ou pasta ainda com um arquivo que está sendo apagado."""
    return isinstance(erro, PermissionError) or erro.errno == errno.ENOTEMPTY


def _insistir(acao: Callable[[], object]) -> None:
    for espera in (*ESPERAS, None):
        try:
            acao()
            return
        except OSError as erro:
            if espera is None or not _passageiro(erro):
                raise
            threading.Event().wait(espera)


def gravar(destino: Path, conteudo: bytes) -> None:
    """Grava num temporário ao lado e troca de uma vez: quem lê vê o antigo ou o novo, inteiros."""
    destino.parent.mkdir(parents=True, exist_ok=True)
    temporario = destino.with_name(destino.name + ".tmp")
    _insistir(lambda: temporario.write_bytes(conteudo))
    _insistir(lambda: os.replace(temporario, destino))


def _somas(pasta: Path) -> dict[str, str]:
    return {a.relative_to(pasta).as_posix(): hashlib.sha256(a.read_bytes()).hexdigest()
            for a in sorted(pasta.rglob("*")) if a.is_file() and a.name != SELO}  # fmt: skip


def selar(pasta: Path) -> None:
    """Grava o SHA-256 de cada arquivo da pasta, para ``integra`` conferir ao abrir."""
    gravar(pasta / SELO, json.dumps(_somas(pasta), indent=1).encode())


def integra(pasta: Path) -> bool:
    """Os arquivos selados estão inteiros? Disco com defeito e sincronização pela metade deixam
    arquivo cortado, vazio ou faltando. Arquivo a mais não conta: o Windows (``desktop.ini``) e o
    Dropbox ("cópia em conflito") os criam. Sem selo (de versão anterior), nada a conferir."""
    try:
        selo = json.loads((pasta / SELO).read_bytes())
        return isinstance(selo, dict) and selo.items() <= _somas(pasta).items()
    except FileNotFoundError:
        return not (pasta / SELO).exists()
    except (OSError, ValueError):
        return False


def trocar(origem: Path, destino: Path, conferir: Callable[[], object] | None = None) -> None:
    """``origem`` toma o lugar de ``destino`` de uma vez. ``conferir`` roda antes de cada tentativa,
    e o erro dele desiste da troca: enquanto se espera, ``destino`` pode ter mudado."""

    def tentar() -> None:
        if conferir is not None:
            conferir()
        os.replace(origem, destino)

    _insistir(tentar)


def renomear(origem: Path, destino: Path) -> None:
    """Renomeia arquivo ou pasta."""
    _insistir(lambda: origem.rename(destino))


def apagar_pasta(pasta: Path, *, tolerar: bool = False) -> None:
    """Apaga a pasta, se existir. ``tolerar``: sobra de outra operação que, se ficar, não atrapalha
    (só registra)."""

    def apagar() -> None:
        if pasta.exists():
            shutil.rmtree(pasta)

    try:
        _insistir(apagar)
    except OSError as erro:
        if not tolerar:
            raise
        log.warning("pasta não apagada: %s (%s)", pasta.name, type(erro).__name__)
