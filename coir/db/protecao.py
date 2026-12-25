"""Pôr senha no banco, desbloquear, trocar a senha e recuperar o acesso (ADR 0007).

A conversão nunca deixa o banco pela metade: a cópia cifrada é gravada ao lado, relida do disco e
comparada com o original antes de tomar o lugar dele. Se algo falhar antes disso, nada muda.
"""

import hashlib
import logging
import os
from contextlib import suppress
from datetime import datetime
from pathlib import Path

from coir import arquivos
from coir.db import cifra, cofre, sessao
from coir.db.cifra import sqlite
from coir.erros import BancoCorrompidoError, BancoError, SenhaError

log = logging.getLogger(__name__)
CIFRANDO = ".cifrando"  # a cópia cifrada que ainda não tomou o lugar do original


def protegido(banco: Path) -> bool:
    """O banco existe e está cifrado (ou foi cifrado e o arquivo sumiu, com a chave na pasta)."""
    return cofre.tem_cofre(banco) and not cofre.em_claro(banco)


def _pastas_de_backup(banco: Path) -> list[Path]:
    raiz = banco.parent / "backups"
    return [raiz, *sorted(raiz.glob("anteriores-*"))] if raiz.is_dir() else []


def em_claro(banco: Path) -> list[Path]:
    """Os arquivos do COIR na pasta de dados que ainda se leem sem senha: backups antigos, o banco
    danificado que a restauração separou e as "cópias em conflito" do Dropbox."""
    achados: list[Path] = []
    for pasta in (banco.parent, *_pastas_de_backup(banco)):
        try:
            nomes = sorted(pasta.glob(f"{banco.stem}*"))
        except OSError as erro:
            log.warning("pasta não conferida (%s)", type(erro).__name__)
            continue
        achados += [a for a in nomes if a.is_file() and cofre.em_claro(a)]
    return achados


def proteger(banco: Path, senha: str, valor: bytes, agora: datetime) -> list[Path]:
    """Cifra o banco e os backups com o segredo ``valor`` (de ``cofre.sortear``; quem chama já
    mostrou a chave de recuperação) e o deixa desbloqueado. Devolve o que não deu para cifrar.
    Faz antes um backup, que também acaba cifrado: uma cópia aberta anularia a senha."""
    cofre.conferir_senha_nova(senha)
    if not banco.is_file():
        raise BancoError(f"banco não encontrado: {banco}")
    if not cofre.em_claro(banco):
        raise BancoError("o banco já tem senha, ou está danificado")
    cofre.esquecer(banco)  # se havia um segredo na memória, era de um banco que foi trocado
    sessao.fazer_backup(banco, agora)
    copia = banco.with_name(banco.name + CIFRANDO)
    # o banco aberto pode ter tomado o lugar de um que já tinha senha (uma versão antiga trazida da
    # nuvem): a chave e os backups daquele vão juntos para uma pasta à parte, sem apagar nada
    anteriores = sessao.pasta_anteriores(banco, agora)
    chave_anterior: list[tuple[Path, Path]] = []
    separada = False
    try:
        copia.unlink(missing_ok=True)  # sobra de uma tentativa interrompida
        antes = _soma(banco)
        cifra.cifrar_copia(banco, copia, valor, espera=sessao.ESPERA)
        if cofre.tem_cofre(banco):
            anteriores.mkdir(parents=True, exist_ok=True)
            chave_anterior = cofre.separar(banco, anteriores, agora)
        separada = True
        cofre.fechar(banco, senha, valor)
        if cofre.abrir(banco, senha) != valor:  # relido do disco, antes de depender dele
            raise SenhaError("o arquivo da chave não confere")
        if _soma(banco) != antes:
            raise BancoError("o banco mudou durante a proteção (outra janela do COIR?)")
        arquivos.trocar(copia, banco)
    except (sqlite.Error, OSError, BancoError, SenhaError) as erro:
        copia.unlink(missing_ok=True)
        if separada and cofre.em_claro(banco):
            cofre.descartar(banco)  # o arquivo da chave desta tentativa
            cofre.devolver(chave_anterior)
        with suppress(OSError):
            anteriores.rmdir()  # só se ficou vazia
        if isinstance(erro, sqlite.DatabaseError) and not isinstance(erro, sqlite.OperationalError):
            raise BancoCorrompidoError(
                f"o banco está danificado ({erro}); restaure um backup antes de pôr a senha"
            ) from erro
        raise BancoError(
            f"a senha não foi posta, e nada mudou no banco ({erro}). Feche outras janelas do COIR, "
            "confira o espaço em disco e tente de novo"
        ) from erro
    cofre.lembrar(banco, valor)
    log.info("banco protegido por senha")
    _guardar_de_outra_senha(banco, anteriores)
    return proteger_copias(banco)


def _guardar_de_outra_senha(banco: Path, pasta: Path) -> None:
    """Os backups cifrados com o segredo anterior não abrem com o novo: na lista, só enganariam."""
    for backup in sessao.listar_backups(banco):
        if cofre.em_claro(backup):
            continue
        try:
            pasta.mkdir(parents=True, exist_ok=True)
            arquivos.renomear(backup, pasta / backup.name)
        except OSError as erro:  # fica na lista; restaurá-lo explica que é de outra senha
            log.warning("backup de outra senha não separado: %s (%s)", backup.name,
                        type(erro).__name__)  # fmt: skip


def _soma(banco: Path) -> str:
    return hashlib.sha256(banco.read_bytes()).hexdigest()


def proteger_copias(banco: Path) -> list[Path]:
    """Cifra os backups que ainda estão abertos (da conversão, de uma conversão interrompida ou
    postos na pasta à mão). Devolve os arquivos que continuam abertos: nada é apagado."""
    valor = cofre.segredo(banco)
    if valor is None:
        return em_claro(banco)
    for backup in em_claro(banco):
        if backup.parent == banco.parent or backup.suffix != banco.suffix:
            continue  # cópia de outro programa ou banco danificado: só avisa
        parcial = backup.with_name(f"{backup.name}{sessao.EM_COPIA}-{os.getpid()}")
        try:
            parcial.unlink(missing_ok=True)
            cifra.cifrar_copia(backup, parcial, valor, espera=sessao.ESPERA)
            arquivos.trocar(parcial, backup)
        except (sqlite.Error, OSError) as erro:
            log.warning("backup não cifrado: %s (%s)", backup.name, type(erro).__name__)
            try:
                parcial.unlink(missing_ok=True)
            except OSError:
                log.warning("sobra da cópia não apagada: %s", parcial.name)
    return em_claro(banco)


def desbloquear(banco: Path, senha: str) -> None:
    """Abre com a senha. O banco danificado também desbloqueia, para os backups poderem voltar."""
    cofre.lembrar(banco, cofre.abrir(banco, senha))
    log.info("banco desbloqueado")


def trocar_senha(banco: Path, atual: str, nova: str) -> None:
    """A chave de recuperação e os backups continuam valendo: só muda o arquivo da chave."""
    cofre.fechar(banco, nova, cofre.abrir(banco, atual))
    log.info("senha do banco trocada")


def conferir_recuperacao(banco: Path, texto: str) -> bytes:
    """O segredo da chave de recuperação, se ela abre este banco (ou, sem ele, um backup)."""
    valor = cofre.de_texto(texto)
    candidatos = [a for a in (banco, *sessao.listar_backups(banco))
                  if a.is_file() and a.stat().st_size and not cofre.em_claro(a)]  # fmt: skip
    try:
        if any(cifra.abre_com(a, valor) for a in candidatos):
            return valor
    except sqlite.OperationalError as erro:
        raise BancoError(f"banco em uso ({erro}); feche outras janelas do COIR") from erro
    raise SenhaError("Esta chave de recuperação não abre este banco.")


def recuperar(banco: Path, texto: str, nova: str) -> None:
    """Esqueceu a senha, ou o arquivo da chave se perdeu: a chave de recuperação cria outra."""
    cofre.conferir_senha_nova(nova)
    valor = conferir_recuperacao(banco, texto)
    cofre.fechar(banco, nova, valor)
    cofre.lembrar(banco, valor)
    log.info("senha do banco refeita com a chave de recuperação")


def chave_de_recuperacao(banco: Path, senha: str) -> str:
    return cofre.para_texto(cofre.abrir(banco, senha))
