"""Conexão com o arquivo do banco, com ou sem criptografia, e a cópia que cifra (ADR 0007).

O SQLCipher é o SQLite com cada página cifrada (AES-256) e autenticada (HMAC-SHA512). Sem chave,
ele abre os bancos comuns; por isso é o único driver, e os dois casos passam pelo mesmo código.
"""

import hashlib
from contextlib import closing
from pathlib import Path
from typing import Any

from sqlcipher3 import dbapi2

from coir.db import cofre
from coir.erros import BancoBloqueadoError

sqlite: Any = dbapi2  # o módulo é em C, sem tipos
ESPERA_PADRAO = 5.0

# o SQLCipher escreve cada senha errada ou página estragada no console: o COIR já trata o erro
with closing(sqlite.connect(":memory:")) as _con:
    _con.execute("PRAGMA cipher_log_level = NONE")


def segredo_para(arquivo: Path, banco: Path) -> bytes | None:
    """O segredo com que abrir (ou criar) ``arquivo``, que é ``banco`` ou uma cópia dele. None: o
    arquivo não é cifrado, ou não é um banco (o SQLite dirá)."""
    if cofre.em_claro(arquivo):
        return None
    valor = cofre.segredo(banco)
    if valor is None and cofre.tem_cofre(banco):
        raise BancoBloqueadoError("o banco está protegido por senha; desbloqueie-o para continuar")
    return valor


def usar_chave(con: Any, valor: bytes | None) -> None:
    """Tem de vir antes de qualquer leitura. A chave não tem aspas nem texto do usuário."""
    if valor is not None:
        con.execute(f"PRAGMA key = \"x'{cofre.chave_do_banco(valor)}'\"")


def ligar(arquivo: Path, valor: bytes | None, *, espera: float = ESPERA_PADRAO) -> Any:
    con = sqlite.connect(str(arquivo), timeout=espera)
    try:
        usar_chave(con, valor)
    except sqlite.Error:
        con.close()
        raise
    return con


def conferir_paginas(con: Any) -> None:
    """``PRAGMA quick_check``: 25 ms num banco de 10 MB."""
    achado = con.execute("PRAGMA quick_check(1)").fetchone()
    if achado is None or achado[0] != "ok":
        raise sqlite.DatabaseError(str(achado[0]) if achado else "conferência sem resposta")


def abre_com(arquivo: Path, valor: bytes) -> bool:
    """O segredo abre este arquivo cifrado? (Banco preso por outro programa: OperationalError.)"""
    with closing(ligar(arquivo, valor)) as con:
        try:
            con.execute("SELECT count(*) FROM sqlite_master").fetchone()
        except sqlite.OperationalError:
            raise
        except sqlite.DatabaseError:
            return False
    return True


def cifrar_copia(origem: Path, destino: Path, valor: bytes, *, espera: float) -> None:
    """Grava em ``destino`` (que não existe) uma cópia cifrada do banco aberto ``origem``, e só
    volta depois de reler a cópia do disco e ver que esquema e dados são os mesmos."""
    chave = cofre.chave_do_banco(valor)
    with closing(sqlite.connect(str(origem), timeout=espera, isolation_level=None)) as con:
        conferir_paginas(con)
        con.execute(f"ATTACH DATABASE ? AS cifrado KEY \"x'{chave}'\"", (str(destino),))
        con.execute("BEGIN IMMEDIATE")  # ninguém grava na origem durante a cópia
        versao = int(con.execute("PRAGMA main.user_version").fetchone()[0])
        antes = _resumo(con)
        con.execute("SELECT sqlcipher_export('cifrado')").fetchone()
        con.execute(f"PRAGMA cifrado.user_version = {versao}")  # a exportação não a leva
        con.execute("COMMIT")
        con.execute("DETACH DATABASE cifrado")
    if cofre.em_claro(destino):
        raise sqlite.DatabaseError("a cópia não saiu cifrada")
    with closing(ligar(destino, valor)) as con:
        conferir_paginas(con)
        if (
            con.execute("PRAGMA cipher_integrity_check").fetchall()
            or int(con.execute("PRAGMA user_version").fetchone()[0]) != versao
            or _resumo(con) != antes
        ):
            raise sqlite.DatabaseError("a cópia cifrada não confere com o banco")


def _resumo(con: Any) -> str:
    """SHA-256 do esquema e de todas as linhas de todas as tabelas."""
    soma = hashlib.sha256()
    esquema = con.execute(
        "SELECT type, name, tbl_name, sql FROM main.sqlite_master ORDER BY 1, 2"
    ).fetchall()
    soma.update(repr(esquema).encode())
    for nome in (linha[1] for linha in esquema if linha[0] == "table"):
        soma.update(repr(nome).encode())
        for linha in con.execute(f'SELECT * FROM main."{nome}" ORDER BY rowid'):
            soma.update(repr(linha).encode())
    return soma.hexdigest()
