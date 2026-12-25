"""A senha do banco na linha de comando (ADR 0007): perguntada no terminal, sem aparecer, ou lida da
variável ``COIR_SENHA`` quando não há quem responda (tarefa agendada, script)."""

import getpass
import os
import sys
from pathlib import Path

import typer

from coir.config import VAR_SENHA
from coir.erros import SenhaError

TENTATIVAS = 3


def _tem_quem_responda() -> bool:
    """Há um terminal de verdade na entrada? No Windows, ``isatty`` diz que sim também para o
    ``NUL`` (a entrada de uma tarefa agendada), e o comando esperaria a senha para sempre."""
    if sys.stdin is None or not sys.stdin.isatty():
        return False
    if sys.platform != "win32":
        return True
    import ctypes
    import msvcrt

    modo = ctypes.c_ulong()
    entrada = ctypes.c_void_p(msvcrt.get_osfhandle(sys.stdin.fileno()))
    return bool(ctypes.windll.kernel32.GetConsoleMode(entrada, ctypes.byref(modo)))


_da_variavel: list[str] = []


def recolher_variavel() -> None:
    """No começo de todo comando: tira a senha do ambiente, mesmo que ele não a use. Os processos
    que o COIR abre (leitura dos PDFs, por exemplo) não a herdam."""
    _da_variavel.clear()
    if (senha := os.environ.pop(VAR_SENHA, None)) is not None:
        _da_variavel.append(senha)


def _senha_da_variavel() -> str | None:
    return _da_variavel.pop() if _da_variavel else None  # usada uma vez


def perguntar(texto: str) -> str:
    if not _tem_quem_responda():
        raise SenhaError(
            "o banco tem senha, e não há terminal para perguntá-la. Rode o comando num terminal "
            f"ou defina a variável {VAR_SENHA} só para ele"
        )
    return getpass.getpass(f"{texto}: ", stream=sys.stderr)


def desbloquear(banco: Path) -> None:
    """Pede a senha até acertar (3 vezes). A da variável só é tentada uma vez."""
    from coir.servicos import acesso

    if (da_variavel := _senha_da_variavel()) is not None:
        acesso.desbloquear(banco, da_variavel)
        return
    for resta in reversed(range(TENTATIVAS)):
        try:
            acesso.desbloquear(banco, perguntar("Senha do COIR"))
            return
        except SenhaError as erro:
            if not resta or not _tem_quem_responda():
                raise
            print(erro, file=sys.stderr)


def nova_senha() -> str:
    from coir.servicos import acesso

    while True:
        senha = perguntar(f"Senha nova (mínimo de {acesso.MINIMO_SENHA} caracteres)")
        try:
            acesso.conferir_senha_nova(senha)
        except SenhaError as erro:
            print(erro, file=sys.stderr)
            continue
        if perguntar("Repita a senha nova") == senha:
            return senha
        print("As duas senhas não são iguais.", file=sys.stderr)


def confirmar_que_guardou(texto: str) -> None:
    """Mostra a chave de recuperação e só segue quando o usuário digita o fim dela."""
    print("\nChave de recuperação (guarde fora deste computador, no papel por exemplo):\n")
    print(f"    {texto}\n")
    print("Sem a senha e sem esta chave, ninguém consegue abrir o banco, nem o COIR.")
    fim = texto.rsplit("-", 1)[-1]
    while typer.prompt("Para confirmar que guardou, digite os 4 últimos caracteres da chave"
                       ).strip().upper() != fim:  # fmt: skip
        print("Não confere: veja o fim da chave acima.", file=sys.stderr)
