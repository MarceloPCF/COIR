"""A chave do banco criptografado (ADR 0007): onde fica guardada e quem a tem agora.

O banco é cifrado com um **segredo** sorteado de 128 bits, e não com a senha:

- ``coir.db.chave`` (com cópia em ``backups/``) guarda o segredo fechado pela senha (Argon2id e
  AES-GCM). Trocar a senha regrava só esse arquivo, e os backups antigos abrem com a senha nova.
- A **chave de recuperação** é o próprio segredo, escrito em letras e números. Ela abre o banco
  mesmo sem o arquivo ``.chave``.

A senha e o segredo nunca são gravados abertos nem vão para o registro de atividades. Com o banco
desbloqueado, o segredo fica só na memória deste processo (``segredo``).
"""

import base64
import binascii
import hashlib
import json
import logging
import os
import unicodedata
from contextlib import suppress
from datetime import datetime
from pathlib import Path
from threading import Lock
from typing import cast

from cryptography.exceptions import InvalidTag
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.ciphers.aead import AESGCM
from cryptography.hazmat.primitives.kdf.argon2 import Argon2id
from cryptography.hazmat.primitives.kdf.hkdf import HKDF

from coir import arquivos
from coir.erros import SenhaError

log = logging.getLogger(__name__)
SUFIXO = ".chave"
PAGINA = 4096  # bytes por página do banco (o padrão do SQLite e do SQLCipher)
CABECALHO_ABERTO = b"SQLite format 3\0"  # os 16 primeiros bytes de um banco sem criptografia
FORMATO = 1
MINIMO_SENHA = 10
MAXIMO_SENHA = 1024
TAMANHO_SEGREDO = 16
# RFC 9106, seção 4, segunda recomendação: 64 MiB, 3 passagens, 4 faixas (uns 0,1 s por tentativa)
MEMORIA_KIB, ITERACOES, FAIXAS = 64 * 1024, 3, 4
ALFABETO = "ABCDEFGHIJKLMNOPQRSTUVWXYZ234567"  # base32 (RFC 4648): sem 0, 1, 8 e 9
CONFUNDIDOS = str.maketrans("018", "OIB")  # o que se lê errado no papel
LETRAS = 28  # 128 bits do segredo + 12 de conferência, 5 por letra
ERRADA = "Senha incorreta."

_abertos: dict[Path, bytes] = {}  # banco -> segredo, só dos desbloqueados neste processo
_trava = Lock()


# --------------------------------------------------------------------------- quem está aberto
def segredo(banco: Path) -> bytes | None:
    """O segredo do banco, se ele foi desbloqueado neste processo."""
    with _trava:
        return _abertos.get(banco.resolve())


def lembrar(banco: Path, valor: bytes) -> None:
    with _trava:
        _abertos[banco.resolve()] = valor


def esquecer(banco: Path) -> None:
    """Bloqueia: sem o segredo na memória, nenhuma conexão nova abre o banco."""
    with _trava:
        _abertos.pop(banco.resolve(), None)


def em_claro(arquivo: Path) -> bool:
    """O arquivo é um banco SQLite sem criptografia?"""
    try:
        with arquivo.open("rb") as f:
            return f.read(len(CABECALHO_ABERTO)) == CABECALHO_ABERTO
    except OSError:
        return False


def tem_cofre(banco: Path) -> bool:
    return any(a.is_file() for a in _lugares(banco))


def parece_cifrado(arquivo: Path) -> bool:
    """Tem o tamanho de um banco (páginas inteiras) e não é um banco aberto. Um banco danificado
    também pode parecer: sem a chave, não dá para saber."""
    try:
        tamanho = arquivo.stat().st_size
    except OSError:
        return False
    return tamanho > 0 and tamanho % PAGINA == 0 and not em_claro(arquivo)


def bloqueado(banco: Path) -> bool:
    """Há senha neste banco e ela ainda não foi informada. Com o banco fora do lugar também: os
    backups dele só abrem com a senha."""
    return segredo(banco) is None and tem_cofre(banco) and not em_claro(banco)


# ------------------------------------------------------------------------------- o segredo
def sortear() -> bytes:
    return os.urandom(TAMANHO_SEGREDO)


def chave_do_banco(valor: bytes) -> str:
    """A chave de 256 bits do SQLCipher, em hexadecimal, derivada do segredo."""
    return HKDF(hashes.SHA256(), 32, salt=None, info=b"COIR banco 1").derive(valor).hex()


def _conferencia(valor: bytes) -> int:
    return int.from_bytes(hashlib.sha256(b"COIR recuperacao 1" + valor).digest()[:2]) >> 4


def para_texto(valor: bytes) -> str:
    """A chave de recuperação: 7 grupos de 4 letras e números."""
    numero = int.from_bytes(valor) << 12 | _conferencia(valor)
    letras = "".join(ALFABETO[numero >> 5 * i & 31] for i in reversed(range(LETRAS)))
    return "-".join(letras[i : i + 4] for i in range(0, LETRAS, 4))


def de_texto(texto: str) -> bytes:
    """O segredo da chave de recuperação digitada (espaços, traços e minúsculas não importam)."""
    letras = "".join(c for c in texto.upper() if c.isalnum()).translate(CONFUNDIDOS)
    if len(letras) != LETRAS or any(c not in ALFABETO for c in letras):
        raise SenhaError(f"A chave de recuperação tem {LETRAS} letras e números, em 7 grupos de 4.")
    numero = 0
    for c in letras:
        numero = numero << 5 | ALFABETO.index(c)
    valor = (numero >> 12).to_bytes(TAMANHO_SEGREDO)
    if _conferencia(valor) != numero & 0xFFF:
        raise SenhaError("Chave de recuperação incorreta: confira letra por letra.")
    return valor


# --------------------------------------------------------------------------- o arquivo .chave
def _lugares(banco: Path) -> tuple[Path, Path]:
    nome = banco.name + SUFIXO
    return banco.with_name(nome), banco.parent / "backups" / nome


def conferir_senha_nova(senha: str) -> None:
    if len(senha) < MINIMO_SENHA:
        raise SenhaError(f"A senha precisa de pelo menos {MINIMO_SENHA} caracteres.")
    if len(senha) > MAXIMO_SENHA:
        raise SenhaError(f"A senha pode ter no máximo {MAXIMO_SENHA} caracteres.")
    if len(set(senha)) < 4:
        raise SenhaError("Senha fácil demais: use uma frase ou caracteres variados.")


def _fechadura(senha: str, sal: bytes, memoria: int, iteracoes: int, faixas: int) -> AESGCM:
    # NFKC: a mesma senha acentuada, digitada em outro teclado ou sistema, dá os mesmos bytes
    texto = unicodedata.normalize("NFKC", senha).encode()
    kdf = Argon2id(salt=sal, length=32, iterations=iteracoes, lanes=faixas, memory_cost=memoria)
    return AESGCM(kdf.derive(texto))


def _contexto(memoria: int, iteracoes: int, faixas: int) -> bytes:
    """Dados autenticados junto com o segredo: mexer nos parâmetros invalida o arquivo."""
    return f"COIR cofre {FORMATO}|argon2id|{memoria}|{iteracoes}|{faixas}".encode()


def fechar(banco: Path, senha: str, valor: bytes) -> None:
    """Grava o segredo fechado pela senha (na criação e em cada troca)."""
    conferir_senha_nova(senha)
    sal, nonce = os.urandom(16), os.urandom(12)
    fechadura = _fechadura(senha, sal, MEMORIA_KIB, ITERACOES, FAIXAS)
    contexto = _contexto(MEMORIA_KIB, ITERACOES, FAIXAS)
    conteudo = json.dumps(
        {
            "sobre": "Chave do banco do COIR, fechada pela senha. Não apague.",
            "formato": FORMATO, "kdf": "argon2id", "memoria_kib": MEMORIA_KIB,
            "iteracoes": ITERACOES, "faixas": FAIXAS,
            "sal": base64.b64encode(sal).decode(), "nonce": base64.b64encode(nonce).decode(),
            "segredo": base64.b64encode(fechadura.encrypt(nonce, valor, contexto)).decode(),
        },
        ensure_ascii=False, indent=1,
    ).encode()  # fmt: skip
    principal, copia = _lugares(banco)
    try:
        arquivos.gravar(principal, conteudo)
    except OSError as erro:
        raise SenhaError(f"A senha não foi gravada: {erro}") from erro
    try:
        arquivos.gravar(copia, conteudo)
    except OSError as erro:  # a cópia velha abriria com a senha de antes: melhor nenhuma
        log.warning("cópia do arquivo da chave não gravada (%s)", type(erro).__name__)
        with suppress(OSError):
            copia.unlink(missing_ok=True)


def abrir(banco: Path, senha: str) -> bytes:
    """O segredo, se a senha confere. Não desbloqueia (ver ``coir.db.protecao``)."""
    dados = _ler(banco)
    memoria, iteracoes, faixas = (cast(int, dados[c]) for c in PARAMETROS)
    sal, nonce, fechado = (cast(bytes, dados[c]) for c in ("sal", "nonce", "segredo"))
    try:
        return _fechadura(senha[: MAXIMO_SENHA + 1], sal, memoria, iteracoes, faixas).decrypt(
            nonce, fechado, _contexto(memoria, iteracoes, faixas)
        )
    except InvalidTag:
        raise SenhaError(ERRADA) from None


PARAMETROS = ("memoria_kib", "iteracoes", "faixas")
LIMITES = {"memoria_kib": (8 * 1024, 1024 * 1024), "iteracoes": (1, 20), "faixas": (1, 16)}
TAMANHOS = {"sal": 16, "nonce": 12, "segredo": TAMANHO_SEGREDO + 16}


def _ler(banco: Path) -> dict[str, int | bytes]:
    """O arquivo da chave ou, se ele sumiu ou está estragado, a cópia de ``backups/``."""
    for lugar in _lugares(banco):
        try:
            return _validado(lugar.read_bytes())
        except FileNotFoundError:
            continue
        except (OSError, ValueError, KeyError, TypeError) as erro:
            log.warning("arquivo da chave ilegível em %s (%s)", lugar.parent.name,
                        type(erro).__name__)  # fmt: skip
    raise SenhaError(
        f"O arquivo da chave ({banco.name}{SUFIXO}) sumiu ou está danificado, e sem ele a senha "
        "não abre o banco. Use a chave de recuperação."
    )


def _validado(conteudo: bytes) -> dict[str, int | bytes]:
    lido = json.loads(conteudo)
    if lido["formato"] != FORMATO or lido["kdf"] != "argon2id":
        raise ValueError("formato desconhecido")
    saida: dict[str, int | bytes] = {}
    for campo, (minimo, maximo) in LIMITES.items():  # sem limite, um arquivo forjado travaria o PC
        if type(lido[campo]) is not int or not minimo <= lido[campo] <= maximo:
            raise ValueError(campo)
        saida[campo] = lido[campo]
    for campo, tamanho in TAMANHOS.items():
        try:
            valor = base64.b64decode(lido[campo], validate=True)
        except binascii.Error as erro:
            raise ValueError(campo) from erro
        if len(valor) != tamanho:
            raise ValueError(campo)
        saida[campo] = valor
    return saida


def separar(banco: Path, destino: Path, agora: datetime) -> list[tuple[Path, Path]]:
    """Tira do lugar o arquivo da chave de um banco que não é mais o que está em uso, sem apagar:
    os backups dele continuam abrindo só com ela. Devolve (de, para) de cada um; se falhar no meio,
    os que já saíram voltam."""
    mudados: list[tuple[Path, Path]] = []
    try:
        for n, lugar in enumerate(_lugares(banco)):
            if lugar.is_file():
                fim = f"-{n + 1}" if n else ""
                nome = f"{banco.stem}-{agora:%Y%m%d-%H%M%S}{fim}{SUFIXO}.anterior"
                arquivos.renomear(lugar, destino / nome)
                mudados.append((lugar, destino / nome))
    except OSError:
        devolver(mudados)
        raise
    return mudados


def devolver(mudados: list[tuple[Path, Path]]) -> None:
    """Desfaz ``separar``."""
    for lugar, guardado in mudados:
        try:
            arquivos.renomear(guardado, lugar)
        except OSError as erro:  # continua inteiro na pasta de backups, com o outro nome
            log.warning("arquivo da chave ficou em %s (%s)", guardado, type(erro).__name__)


def descartar(banco: Path) -> None:
    """Apaga o arquivo da chave recém-criado de uma proteção que não terminou (nada foi cifrado
    com ele). Só depois de ``separar``: o que já existia não pode ser apagado."""
    for lugar in _lugares(banco):
        with suppress(OSError):
            lugar.unlink(missing_ok=True)
