"""Pôr e tirar a senha do banco, desbloquear, trocar a senha e recuperar o acesso (ADR 0007).

A conversão, nos dois sentidos, nunca deixa o banco pela metade: a cópia é gravada ao lado, relida
do disco e comparada com o original antes de tomar o lugar dele. Se algo falhar antes, nada muda.
"""

import hashlib
import logging
import os
import threading
from collections.abc import Callable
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
        arquivos.trocar(copia, banco, lambda: _sem_mudanca(banco, antes))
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


def tirar_senha(banco: Path, senha: str, agora: datetime) -> list[Path]:
    """Volta o banco e os backups a arquivos comuns, com o banco em uso. Devolve os backups que
    continuam com a senha. A chave não é apagada: vai para uma pasta à parte, porque uma cópia
    antiga guardada em outro lugar (pen drive, nuvem) ainda precisa dela."""
    if not banco.is_file():
        raise BancoError(f"banco não encontrado: {banco}")
    if cofre.em_claro(banco):
        raise BancoError("o banco já está sem senha")
    valor = cofre.abrir(banco, senha)
    cofre.lembrar(banco, valor)
    sessao.fazer_backup(banco, agora)
    # se o programa parar no meio, ``sessao.limpar_sobras`` apaga esta cópia, que se lê sem senha,
    # na próxima abertura (antes de pedir a senha) ou no próximo comando
    copia = banco.with_name(f"{banco.name}{sessao.ABRINDO}-{os.getpid()}-{threading.get_ident()}")
    try:
        antes = _soma(banco)
        cifra.decifrar_copia(banco, copia, valor, espera=sessao.ESPERA)
        arquivos.trocar(copia, banco, lambda: _sem_mudanca(banco, antes))
    except (sqlite.Error, OSError, BancoError) as erro:
        if isinstance(erro, sqlite.DatabaseError) and not isinstance(erro, sqlite.OperationalError):
            raise BancoCorrompidoError(
                f"o banco está danificado ({erro}); restaure um backup antes de tirar a senha"
            ) from erro
        raise BancoError(
            f"a senha não foi tirada, e nada mudou no banco ({erro}). Feche outras janelas do "
            "COIR, confira o espaço em disco e tente de novo"
        ) from erro
    finally:  # também se o usuário interromper o comando com Ctrl+C
        with suppress(OSError):
            copia.unlink(missing_ok=True)
    # daqui em diante a senha já saiu: o que falhar é avisado, e não vira erro
    cofre.esquecer(banco)
    log.info("senha do banco tirada")
    _decifrar_copias(banco, valor)
    try:
        separar_chave(banco, agora)
    except (BancoError, OSError) as erro:  # a próxima abertura pergunta o que fazer com ela
        log.warning("%s", erro)
    return [b for b in _backups(banco) if _tem_o_segredo(b, valor)]


def separar_chave(banco: Path, agora: datetime) -> None:
    """O banco em uso está sem senha e na pasta há a chave de quando ele tinha: ela e os backups que
    só ela abre vão para ``backups/anteriores-...``, sem apagar nada."""
    if not cofre.em_claro(banco):
        raise BancoError("o banco tem senha")
    cofre.esquecer(banco)
    if not cofre.tem_cofre(banco):
        return
    anteriores = sessao.pasta_anteriores(banco, agora)
    try:
        anteriores.mkdir(parents=True, exist_ok=True)
        cofre.separar(banco, anteriores, agora)
    except OSError as erro:
        with suppress(OSError):
            anteriores.rmdir()  # só se ficou vazia
        raise BancoError(f"não foi possível guardar o arquivo da chave anterior: {erro}") from erro
    _guardar_de_outra_senha(banco, anteriores)


def _backups(banco: Path) -> list[Path]:
    """Os da lista e os das pastas ``anteriores-...``."""
    try:
        return [b for p in _pastas_de_backup(banco) for b in sorted(p.glob(f"{banco.stem}-*.db"))]
    except OSError as erro:
        log.warning("backups não conferidos (%s)", type(erro).__name__)
        return []


def _tem_o_segredo(arquivo: Path, valor: bytes) -> bool:
    """Está cifrado com este segredo? Preso por outro programa, conta como se estivesse."""
    try:
        if cofre.em_claro(arquivo) or not arquivo.stat().st_size:
            return False
        return cifra.abre_com(arquivo, valor)
    except (sqlite.Error, OSError):
        return True


def _decifrar_copias(banco: Path, valor: bytes) -> None:
    for backup in _backups(banco):
        if _tem_o_segredo(backup, valor):
            _refazer(backup, lambda de, para: cifra.decifrar_copia(
                de, para, valor, espera=sessao.ESPERA))  # fmt: skip


def _refazer(backup: Path, copiar: Callable[[Path, Path], None]) -> None:
    """Troca o backup pela cópia convertida; se não der, ele fica como estava."""
    parcial = backup.with_name(f"{backup.name}{sessao.EM_COPIA}-{os.getpid()}")
    try:
        parcial.unlink(missing_ok=True)
        copiar(backup, parcial)
        arquivos.trocar(parcial, backup)
    except (sqlite.Error, OSError) as erro:
        log.warning("backup não convertido: %s (%s)", backup.name, type(erro).__name__)
        try:
            parcial.unlink(missing_ok=True)
        except OSError:
            log.warning("sobra da cópia não apagada: %s", parcial.name)


def _sem_mudanca(banco: Path, antes: str) -> None:
    if _soma(banco) != antes:
        raise BancoError("o banco mudou durante a conversão (outra janela do COIR?)")


def _soma(banco: Path) -> str:
    return hashlib.sha256(banco.read_bytes()).hexdigest()


def proteger_copias(banco: Path) -> list[Path]:
    """Cifra os backups que ainda estão abertos (da conversão, de uma conversão interrompida ou
    postos na pasta à mão). Devolve os arquivos que continuam abertos: nada é apagado."""
    valor = cofre.segredo(banco)
    if valor is None or cofre.em_claro(banco):  # outro processo tirou a senha: nada a cifrar
        return em_claro(banco)
    for backup in em_claro(banco):
        if backup.parent == banco.parent or backup.suffix != banco.suffix:
            continue  # cópia de outro programa ou banco danificado: só avisa
        _refazer(backup, lambda de, para: cifra.cifrar_copia(
            de, para, valor, espera=sessao.ESPERA))  # fmt: skip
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
