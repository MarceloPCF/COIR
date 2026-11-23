"""Pasta local da ferramenta, configuração e senha de app.

A pasta vem de ``COIR_SUPORTE`` (sem ela, ``~/COIR-suporte``) e fica FORA do repositório.
Nela: ``config.toml`` (opcional), ``estado.json``, ``acoes.jsonl`` e ``relatorios/``.

A senha de app do Gmail fica no Gerenciador de Credenciais do Windows (alvo
``COIR-suporte-email:<conta>``); fora do Windows, na variável ``COIR_SUPORTE_SENHA``.
"""

from __future__ import annotations

import os
import sys
import time
import tomllib
from collections.abc import Iterator
from contextlib import contextmanager
from dataclasses import dataclass, field
from pathlib import Path

VAR_PASTA = "COIR_SUPORTE"
VAR_SENHA = "COIR_SUPORTE_SENHA"
CONTA_PADRAO = "suporte.coir@gmail.com"
ASSINATURA_PADRAO = "Equipe COIR\nhttps://coir.com.br"


class ErroSuporteEmail(Exception):
    """Erro da ferramenta de e-mail do suporte (configuração, IMAP ou plano inválido)."""


@dataclass(frozen=True)
class Config:
    conta: str = CONTA_PADRAO
    assinatura: str = ASSINATURA_PADRAO
    #: Imagem da assinatura em HTML (a mesma da assinatura do Gmail). Vazio: só texto.
    assinatura_logo_url: str = ""
    #: PNG embutido na assinatura (tem prioridade sobre a URL). Vazio: o logo padrão do COIR,
    #: ``tools/suporte_email/assinatura-logo.png``; "nenhum": não embute.
    assinatura_logo_arquivo: str = ""
    assinatura_site: str = "https://coir.com.br"
    assinatura_logo_tamanho: tuple[int, int] = (96, 25)
    #: Remetentes (endereço completo ou domínio) que nunca vão para o spam; para a lixeira,
    #: só quando o Gmail os pôs na aba Promoções.
    remetentes_protegidos: tuple[str, ...] = field(default_factory=tuple)
    #: Dias sem resposta para um e-mail de usuário aparecer como atrasado.
    dias_atraso: int = 3
    #: Horas das rodadas agendadas (as tentativas a cada 5 min param quando a rodada conclui).
    horarios_rodada: tuple[int, ...] = (8, 18)


@contextmanager
def trava(pasta: Path, *, validade_min: int = 30) -> Iterator[None]:
    """Uma rodada por vez (agendada x manual): ``estado.lock`` criado em modo exclusivo.

    Trava mais velha que ``validade_min`` (processo que morreu) é descartada.
    """
    arquivo = pasta / "estado.lock"
    for _ in range(2):
        try:
            fd = os.open(arquivo, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
        except FileExistsError:
            idade = time.time() - arquivo.stat().st_mtime
            if idade > validade_min * 60:
                arquivo.unlink(missing_ok=True)
                continue
            raise ErroSuporteEmail(
                "Outra rodada da caixa do suporte está em andamento; tente de novo em alguns "
                f"minutos (ou apague {arquivo} se nenhuma estiver rodando)."
            ) from None
        os.write(fd, str(os.getpid()).encode())
        os.close(fd)
        break
    try:
        yield
    finally:
        arquivo.unlink(missing_ok=True)


def pasta_suporte() -> Path:
    valor = os.environ.get(VAR_PASTA)
    pasta = Path(valor) if valor else Path.home() / "COIR-suporte"
    pasta.mkdir(parents=True, exist_ok=True)
    (pasta / "relatorios").mkdir(exist_ok=True)
    return pasta


def carregar_config(pasta: Path) -> Config:
    arquivo = pasta / "config.toml"
    if not arquivo.exists():
        return Config()
    dados = tomllib.loads(arquivo.read_text(encoding="utf-8"))
    protegidos = dados.get("remetentes_protegidos", [])
    if not isinstance(protegidos, list) or not all(isinstance(p, str) for p in protegidos):
        raise ErroSuporteEmail("config.toml: remetentes_protegidos deve ser uma lista de textos")
    return Config(
        conta=str(dados.get("conta", CONTA_PADRAO)),
        assinatura=str(dados.get("assinatura", ASSINATURA_PADRAO)),
        assinatura_logo_url=str(dados.get("assinatura_logo_url", "")),
        assinatura_logo_arquivo=str(dados.get("assinatura_logo_arquivo", "")),
        assinatura_site=str(dados.get("assinatura_site", "https://coir.com.br")),
        assinatura_logo_tamanho=(
            int(dados.get("assinatura_logo_largura", 96)),
            int(dados.get("assinatura_logo_altura", 25)),
        ),
        remetentes_protegidos=tuple(p.lower() for p in protegidos),
        dias_atraso=int(dados.get("dias_atraso", 3)),
        horarios_rodada=tuple(int(h) for h in dados.get("horarios_rodada", [8, 18])),
    )


def _alvo(conta: str) -> str:
    return f"COIR-suporte-email:{conta}"


if sys.platform == "win32":
    import ctypes
    from ctypes import wintypes

    _CRED_TYPE_GENERIC = 1
    _CRED_PERSIST_LOCAL_MACHINE = 2
    _ERROR_NOT_FOUND = 1168

    class _Credencial(ctypes.Structure):
        _fields_ = [
            ("Flags", wintypes.DWORD),
            ("Type", wintypes.DWORD),
            ("TargetName", wintypes.LPWSTR),
            ("Comment", wintypes.LPWSTR),
            ("LastWritten", wintypes.FILETIME),
            ("CredentialBlobSize", wintypes.DWORD),
            ("CredentialBlob", ctypes.POINTER(ctypes.c_ubyte)),
            ("Persist", wintypes.DWORD),
            ("AttributeCount", wintypes.DWORD),
            ("Attributes", ctypes.c_void_p),
            ("TargetAlias", wintypes.LPWSTR),
            ("UserName", wintypes.LPWSTR),
        ]

    _advapi32 = ctypes.WinDLL("advapi32", use_last_error=True)

    def gravar_senha(conta: str, senha: str) -> None:
        blob = senha.encode("utf-16-le")
        buffer = ctypes.create_string_buffer(blob, len(blob))
        cred = _Credencial()
        cred.Type = _CRED_TYPE_GENERIC
        cred.TargetName = _alvo(conta)
        cred.UserName = conta
        cred.CredentialBlobSize = len(blob)
        cred.CredentialBlob = ctypes.cast(buffer, ctypes.POINTER(ctypes.c_ubyte))
        cred.Persist = _CRED_PERSIST_LOCAL_MACHINE
        if not _advapi32.CredWriteW(ctypes.byref(cred), 0):
            raise ctypes.WinError(ctypes.get_last_error())

    def ler_senha(conta: str) -> str | None:
        ponteiro = ctypes.POINTER(_Credencial)()
        if not _advapi32.CredReadW(_alvo(conta), _CRED_TYPE_GENERIC, 0, ctypes.byref(ponteiro)):
            erro = ctypes.get_last_error()
            if erro == _ERROR_NOT_FOUND:
                return os.environ.get(VAR_SENHA)
            raise ctypes.WinError(erro)
        try:
            cred = ponteiro.contents
            blob = ctypes.string_at(cred.CredentialBlob, cred.CredentialBlobSize)
            return blob.decode("utf-16-le")
        finally:
            _advapi32.CredFree(ponteiro)

else:

    def gravar_senha(conta: str, senha: str) -> None:
        raise ErroSuporteEmail(
            f"Fora do Windows, defina a variável {VAR_SENHA} em vez de gravar a senha."
        )

    def ler_senha(conta: str) -> str | None:
        return os.environ.get(VAR_SENHA)
