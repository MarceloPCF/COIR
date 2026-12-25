"""Abertura, migração e backup do banco SQLite (``%COIR_DADOS%\\coir.db``).

Backup antes de migrar e antes de importar (regra 8): cópia consistente pela API de backup do
SQLite em ``<pasta do banco>/backups/``, mantendo as ``MANTER_BACKUPS`` mais recentes.
"""

import logging
import os
import sqlite3
import threading
from collections.abc import Iterator
from contextlib import contextmanager, suppress
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any

from alembic import command
from alembic.config import Config
from alembic.runtime.migration import MigrationContext
from alembic.script import ScriptDirectory
from sqlalchemy import Engine, create_engine, event
from sqlalchemy.exc import DatabaseError, OperationalError
from sqlalchemy.orm import Session, sessionmaker

from coir import arquivos
from coir.erros import BancoCorrompidoError, BancoError

log = logging.getLogger(__name__)
PASTA_MIGRACOES = Path(__file__).with_name("migracoes")
NOME_BANCO = "coir.db"
MANTER_BACKUPS = 10
ESPERA = 5.0  # segundos por um banco preso por outro programa, antes de desistir
EM_COPIA = ".parcial"  # backup ainda sendo gravado: fora da lista até terminar inteiro
SEPARADO = ".danificado"  # o banco estragado que a restauração tirou do lugar


def _ligar_chaves_estrangeiras(conexao: Any, _registro: Any) -> None:
    cursor = conexao.cursor()
    cursor.execute("PRAGMA foreign_keys=ON")
    cursor.close()


def criar_engine(banco: Path) -> Engine:
    # sem parâmetros nas mensagens de erro: podem trazer CPF e nome (regra 9)
    engine = create_engine(f"sqlite:///{banco}", hide_parameters=True)
    event.listen(engine, "connect", _ligar_chaves_estrangeiras)
    return engine


def _engine_de_migracao(banco: Path) -> Engine:
    """Engine em que a migração inteira é uma transação: o ``sqlite3`` do Python só abre transação
    no primeiro INSERT, e sem isto cada CREATE ou ALTER valeria na hora. O programa que fechasse no
    meio deixaria o banco pela metade, sem conseguir abrir nem migrar de novo."""
    engine = criar_engine(banco)

    def sem_transacao_do_python(conexao: Any, _registro: Any) -> None:
        conexao.isolation_level = None

    def comecar(conexao: Any) -> None:
        conexao.exec_driver_sql("BEGIN IMMEDIATE")

    event.listen(engine, "connect", sem_transacao_do_python)
    event.listen(engine, "begin", comecar)
    return engine


def _config_alembic() -> Config:
    config = Config()
    config.set_main_option("script_location", str(PASTA_MIGRACOES))
    return config


def revisao_atual(engine: Engine) -> str | None:
    """Revisão do esquema; arquivo que não é banco SQLite (corrompido, ou outro arquivo com o nome
    do banco) e banco travado viram BancoError, que a janela explica em vez de não abrir."""
    try:
        with engine.connect() as conexao:
            return MigrationContext.configure(conexao).get_current_revision()
    except OperationalError as erro:
        raise BancoError(
            f"banco em uso ou inacessível: {engine.url.database} ({erro.orig}); feche outras "
            "janelas do COIR e tente de novo"
        ) from erro
    except DatabaseError as erro:
        raise BancoCorrompidoError(
            f"{engine.url.database} não é um banco do COIR ou está corrompido ({erro.orig}); "
            "restaure um backup da pasta backups"
        ) from erro


def revisao_final() -> str | None:
    return ScriptDirectory.from_config(_config_alembic()).get_current_head()


def revisoes_conhecidas() -> set[str]:
    return {r.revision for r in ScriptDirectory.from_config(_config_alembic()).walk_revisions()}


def _recusar_mais_novo(banco: Path, atual: str | None) -> None:
    """Banco gravado por uma versão mais nova do COIR (revisão que este programa não conhece):
    abrir ou migrar estragaria os dados. Ver o guia de atualização (docs/manual)."""
    if atual is not None and atual not in revisoes_conhecidas():
        raise BancoError(
            f"o banco {banco} foi gravado por uma versão mais nova do COIR (revisão {atual}). "
            "Abra-o com a versão mais nova do programa, ou restaure um backup feito por esta "
            "versão (pasta backups)."
        )


@dataclass(frozen=True)
class Migracao:
    """O que ``migrar`` fez com um banco existente (a tela avisa na abertura)."""

    de: str
    para: str
    backup: Path | None


def migrar(banco: Path, agora: datetime, backup: bool = True) -> Migracao | None:
    """Leva o banco à última revisão (cria se não existir); backup antes, se houver o que migrar
    (``backup=False`` quando quem chama acabou de copiar o banco). Devolve a migração feita num
    banco que já existia; None se ele já estava na última revisão ou acabou de ser criado."""
    try:
        banco.parent.mkdir(parents=True, exist_ok=True)
    except OSError as erro:
        raise BancoError(f"não foi possível criar a pasta {banco.parent}: {erro}") from erro
    if not banco.is_file() and listar_backups(banco):
        # um banco vazio no lugar do que sumiu giraria os backups até apagar os bons
        raise BancoError(f"{banco} não está na pasta, mas há backups dele; restaure um deles")
    if banco.is_file() and banco.stat().st_size == 0 and listar_backups(banco):
        # um arquivo vazio viraria um banco novo, e o histórico sumiria sem aviso
        raise BancoCorrompidoError(f"{banco} está vazio (0 bytes); restaure um backup da pasta "
                                   "backups")  # fmt: skip
    engine = criar_engine(banco)
    try:
        atual = revisao_atual(engine)
        if atual == revisao_final():
            return None
        _recusar_mais_novo(banco, atual)
        copia = None
        if backup and banco.is_file() and atual is not None:
            copia = fazer_backup(banco, agora)
        config = _config_alembic()
        engine.dispose()
        engine = _engine_de_migracao(banco)
        try:
            with engine.begin() as conexao:
                config.attributes["connection"] = conexao
                command.upgrade(config, "head")
        except DatabaseError as erro:
            raise BancoError(
                f"o banco não pôde ser atualizado para esta versão ({erro.orig}); nada mudou "
                "nele. Confira o espaço em disco, feche outras janelas do COIR e tente de novo"
            ) from erro
        log.info("banco migrado de %s para %s: %s", atual, revisao_final(), banco)
        return None if atual is None else Migracao(atual, str(revisao_final()), copia)
    finally:
        engine.dispose()


def _engine_migrado(banco: Path) -> Engine:
    if not banco.is_file():
        raise BancoError(f"banco não encontrado: {banco} (rode `coir banco migrar`)")
    engine = criar_engine(banco)
    try:
        atual = revisao_atual(engine)
    except BancoError:
        engine.dispose()  # no Windows, a conexão aberta impediria trocar o banco danificado
        raise
    if atual != revisao_final():
        engine.dispose()
        _recusar_mais_novo(banco, atual)
        raise BancoError(f"banco desatualizado: {banco} (rode `coir banco migrar`)")
    return engine


def abrir(banco: Path) -> sessionmaker[Session]:
    """Fábrica de sessões de um banco já migrado; falha alto se o esquema estiver desatualizado.
    Quem chama libera as conexões; prefira ``conectar``."""
    return sessionmaker(_engine_migrado(banco), expire_on_commit=False)


@contextmanager
def conectar(banco: Path) -> Iterator[sessionmaker[Session]]:
    """Como ``abrir``, liberando as conexões ao sair (no Windows, conexão aberta trava o .db)."""
    engine = _engine_migrado(banco)
    try:
        yield sessionmaker(engine, expire_on_commit=False)
    except OperationalError as erro:  # ex.: "database is locked" (outra janela, a CLI)
        raise BancoError(f"nada foi gravado: banco em uso, sem permissão de gravação ou disco "
                         f"cheio ({erro.orig}); confira e tente de novo") from erro  # fmt: skip
    except DatabaseError as erro:
        if type(erro.orig) is not sqlite3.DatabaseError:  # subclasse: erro do programa
            raise
        raise BancoCorrompidoError(f"o banco está danificado ({erro.orig}); restaure um backup em "
                                   "Configurações") from erro  # fmt: skip
    finally:
        engine.dispose()


def _reservar(con: sqlite3.Connection, modo: str) -> None:
    """Espera a vez no banco por ``ESPERA`` segundos e falha (OperationalError). Sem isto, a cópia
    do SQLite tentaria para sempre com o banco preso por outro programa."""
    con.execute(f"BEGIN {modo}")
    con.execute("SELECT count(*) FROM sqlite_master").fetchone()


def _conferir_paginas(con: sqlite3.Connection) -> None:
    """``PRAGMA quick_check``: 25 ms num banco de 10 MB."""
    achado = con.execute("PRAGMA quick_check(1)").fetchone()
    if achado is None or achado[0] != "ok":
        raise sqlite3.DatabaseError(str(achado[0]) if achado else "conferência sem resposta")


def integro(banco: Path) -> bool:
    """As páginas do banco estão inteiras? (Banco preso por outro programa conta como inteiro.)"""
    con = sqlite3.connect(banco, timeout=ESPERA)
    try:
        _conferir_paginas(con)
    except sqlite3.OperationalError:
        return True
    except sqlite3.DatabaseError:
        return False
    finally:
        con.close()
    return True


def fazer_backup(banco: Path, agora: datetime, manter: int = MANTER_BACKUPS) -> Path | None:
    """Copia o banco para ``backups/coir-AAAAMMDD-HHMMSS.db``; sem banco, não faz nada. A cópia só
    entra na lista inteira e conferida: a de um banco danificado é recusada, para não empurrar os
    backups bons para fora."""
    if not banco.is_file():
        return None
    pasta = banco.parent / "backups"
    try:
        pasta.mkdir(exist_ok=True)
    except OSError as erro:
        raise BancoError(f"não foi possível usar a pasta de backups {pasta}: {erro}") from erro
    for resto in pasta.glob(f"*{EM_COPIA}*"):  # o programa fechou no meio de uma cópia
        with suppress(OSError):  # a de outra janela do COIR, em andamento, está presa: fica
            resto.unlink()
    destino, n = pasta / f"{banco.stem}-{agora:%Y%m%d-%H%M%S}.db", 1
    while destino.exists():  # nunca sobrescreve outro backup do mesmo segundo
        n += 1
        destino = pasta / f"{banco.stem}-{agora:%Y%m%d-%H%M%S}-{n:02d}.db"
    # duas janelas (ou a atualização em segundo plano) no mesmo segundo: cada uma na sua cópia
    dono = f"-{os.getpid()}-{threading.get_ident()}"
    parcial = destino.with_name(destino.name + EM_COPIA + dono)
    try:
        _copiar(banco, parcial)
        arquivos.renomear(parcial, destino)
    except (sqlite3.Error, OSError) as erro:
        parcial.unlink(missing_ok=True)
        if isinstance(erro, sqlite3.DatabaseError) and not isinstance(
            erro, sqlite3.OperationalError
        ):
            raise BancoCorrompidoError(
                f"o banco está danificado ({erro}); restaure um backup em Configurações. Nada foi "
                "gravado"
            ) from erro
        raise BancoError(
            f"não foi possível fazer o backup do banco ({erro}), e nada foi gravado. Confira o "
            "espaço em disco e se outro programa está usando a pasta de dados"
        ) from erro
    antigos = sorted(pasta.glob(f"{banco.stem}-*.db"), key=_ordem)[:-manter]
    for velho in antigos:
        try:
            velho.unlink(missing_ok=True)
        except OSError as erro:  # preso por outro programa: sai no próximo backup
            log.warning("backup antigo não apagado: %s (%s)", velho.name, type(erro).__name__)
    log.info("backup do banco: %s", destino)
    return destino


def _copiar(banco: Path, destino: Path) -> None:
    origem = sqlite3.connect(banco, timeout=ESPERA)
    try:
        _reservar(origem, "DEFERRED")
        copia = sqlite3.connect(destino)
        try:
            origem.backup(copia)
            _conferir_paginas(copia)
        finally:
            copia.close()
    finally:
        origem.close()


def _ordem(backup: Path) -> tuple[str, int]:
    """coir-AAAAMMDD-HHMMSS[-NN].db -> (data e hora, sequência no mesmo segundo)."""
    partes = backup.stem.split("-")
    return "-".join(partes[1:3]), int(partes[3]) if len(partes) > 3 and partes[3].isdigit() else 1


def listar_backups(banco: Path) -> list[Path]:
    """Backups do banco, do mais recente ao mais antigo."""
    pasta = banco.parent / "backups"
    if not pasta.is_dir():
        return []
    return sorted(pasta.glob(f"{banco.stem}-*.db"), key=_ordem, reverse=True)


def restaurar_backup(banco: Path, origem: Path, agora: datetime) -> Path | None:
    """Volta o banco a um backup da pasta ``backups/``. Antes, o banco atual vira um backup
    (desfaz a restauração); depois, o restaurado é migrado à última revisão. O banco danificado,
    que não dá para copiar, é tirado do lugar (``coir.db.danificado``), e nada é apagado."""
    if origem.resolve() not in {b.resolve() for b in listar_backups(banco)}:
        raise BancoError(f"backup desconhecido: {origem.name}")
    memoria = sqlite3.connect(":memory:")
    try:
        leitura = sqlite3.connect(f"file:{origem.as_posix()}?mode=ro", uri=True)
        try:
            _reservar(leitura, "DEFERRED")
            leitura.backup(memoria)  # lido antes de girar os backups (o mais antigo sai)
        finally:
            leitura.close()
        _conferir_paginas(memoria)
        _recusar_mais_novo(origem, _revisao_em(memoria))  # antes de trocar o banco
        try:
            atual = fazer_backup(banco, agora) if banco.is_file() and banco.stat().st_size else None
        except BancoCorrompidoError as erro:
            log.warning("banco danificado tirado do lugar para a restauração: %s", erro)
            atual = None
            _separar_danificado(banco, agora)
        destino = sqlite3.connect(banco, timeout=ESPERA)
        try:
            _reservar(destino, "IMMEDIATE")
            destino.rollback()
            memoria.backup(destino)
        finally:
            destino.close()
    except sqlite3.Error as erro:
        raise BancoError(f"não foi possível restaurar {origem.name}: {erro}") from erro
    except OSError as erro:
        raise BancoError(f"não foi possível trocar o banco danificado: {erro}") from erro
    finally:
        memoria.close()
    log.info("banco restaurado do backup %s (o anterior ficou em %s)", origem.name,
             atual.name if atual else "-")  # fmt: skip
    migrar(banco, agora, backup=False)  # o banco anterior já está em `atual`
    return atual


def _revisao_em(con: sqlite3.Connection) -> str | None:
    if con.execute("SELECT 1 FROM sqlite_master WHERE name = 'alembic_version'").fetchone() is None:
        return None
    linha = con.execute("SELECT version_num FROM alembic_version").fetchone()
    return str(linha[0]) if linha else None


def guardar_backups(banco: Path, agora: datetime) -> Path | None:
    """Tira os backups da lista e da rotação, sem apagar nada (``backups/anteriores-...``): só o
    usuário que decide começar um banco novo onde já houve outro chega aqui."""
    lista = listar_backups(banco)
    if not lista:
        return None
    guarda = banco.parent / "backups" / f"anteriores-{agora:%Y%m%d-%H%M%S}"
    try:
        guarda.mkdir(parents=True, exist_ok=True)
        for b in lista:
            arquivos.renomear(b, guarda / b.name)
    except OSError as erro:
        raise BancoError(f"não foi possível guardar os backups anteriores: {erro}") from erro
    log.info("%d backup(s) guardado(s) em %s", len(lista), guarda.name)
    return guarda


def _separar_danificado(banco: Path, agora: datetime) -> None:
    """Tira do lugar o banco e os arquivos de trabalho dele: o SQLite aplicaria o ``-journal`` do
    banco velho no restaurado."""
    for sufixo in ("", "-journal", "-wal", "-shm"):
        arquivo = banco.with_name(banco.name + sufixo)
        if arquivo.is_file():
            arquivos.renomear(arquivo, banco.with_name(
                f"{banco.stem}-{agora:%Y%m%d-%H%M%S}{banco.suffix}{sufixo}{SEPARADO}"))  # fmt: skip


def marca_do_banco(banco: Path, nova: int | None = None) -> int:
    """``PRAGMA user_version`` (o Alembic não usa): a marca das tabelas de data/ já aplicadas ao
    banco. Com ``nova``, grava antes de ler."""
    con = sqlite3.connect(banco)
    try:
        if nova is not None:
            con.execute(f"PRAGMA user_version = {int(nova)}")
            con.commit()
        return int(con.execute("PRAGMA user_version").fetchone()[0])
    except sqlite3.Error as erro:
        raise BancoError(f"banco em uso ou sem permissão de gravação ({erro})") from erro
    finally:
        con.close()
