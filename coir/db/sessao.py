"""Abertura, migração e backup do banco SQLite (``%COIR_DADOS%\\coir.db``).

Backup antes de migrar e antes de importar (regra 8): cópia consistente pela API de backup do
SQLite em ``<pasta do banco>/backups/``, mantendo as ``MANTER_BACKUPS`` mais recentes. Com senha
(ADR 0007), o banco e as cópias ficam cifrados; a senha e a conversão estão em ``coir.db.protecao``.
"""

import logging
import os
import re
import shutil
import threading
from collections.abc import Callable, Iterator
from contextlib import closing, contextmanager, suppress
from dataclasses import dataclass
from datetime import datetime
from functools import cache
from pathlib import Path
from typing import TYPE_CHECKING, Any

from sqlalchemy import Engine, create_engine, event, inspect
from sqlalchemy.exc import DatabaseError, OperationalError
from sqlalchemy.orm import Session, sessionmaker

from coir import arquivos
from coir.db import cofre
from coir.db.cifra import cifrar_copia, conferir_paginas, ligar, segredo_para, sqlite, usar_chave
from coir.erros import BancoCorrompidoError, BancoError

if TYPE_CHECKING:
    from alembic.config import Config

log = logging.getLogger(__name__)
PASTA_MIGRACOES = Path(__file__).with_name("migracoes")
NOME_BANCO = "coir.db"
MANTER_BACKUPS = 10
ESPERA = 5.0  # segundos por um banco preso por outro programa, antes de desistir
ESPERA_VEZ = 120.0  # segundos que uma importação espera outra (janela e linha de comando) terminar
# páginas já lidas que a conexão guarda: com os 2 MB de fábrica, a mesma tabela era lida (e, com
# senha, decifrada) de novo a cada consulta
MEMORIA_KIB = 32 * 1024
RESTAURANDO = ".restaurando"  # a cópia de trabalho de uma restauração
ABRINDO = ".abrindo"  # a cópia sem senha que ainda não tomou o lugar do banco (tirar a senha)
EM_COPIA = ".parcial"  # backup ainda sendo gravado: fora da lista até terminar inteiro
# o SQLite tranca bytes a partir de 1 GiB, e o Windows não deixaria copiar um arquivo desses
LIMITE_COPIA = 2**30
SEPARADO = ".danificado"  # o banco estragado que a restauração tirou do lugar


def _ajustar_conexao(conexao: Any, _registro: Any) -> None:
    cursor = conexao.cursor()
    cursor.execute("PRAGMA foreign_keys=ON")
    cursor.execute(f"PRAGMA cache_size=-{MEMORIA_KIB}")
    cursor.close()


def criar_engine(banco: Path) -> Engine:
    # sem parâmetros nas mensagens de erro: podem trazer CPF e nome (regra 9)
    engine = create_engine(f"sqlite:///{banco}", module=sqlite, hide_parameters=True)

    def abrir_conexao(_dialeto: Any, _registro: Any, args: Any, opcoes: Any) -> Any:
        valor = segredo_para(banco, banco)  # a cada conexão: o COIR pode ter sido bloqueado
        con = sqlite.connect(*args, **opcoes)
        usar_chave(con, valor)
        return con

    event.listen(engine, "do_connect", abrir_conexao)
    event.listen(engine, "connect", _ajustar_conexao)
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


def _config_alembic() -> "Config":
    from alembic.config import Config  # só para migrar: carregá-lo custa 0,25 s em toda abertura

    config = Config()
    config.set_main_option("script_location", str(PASTA_MIGRACOES))
    return config


def revisao_atual(engine: Engine) -> str | None:
    """Revisão do esquema; arquivo que não é banco SQLite (corrompido, ou outro arquivo com o nome
    do banco) e banco travado viram BancoError, que a janela explica em vez de não abrir."""
    try:
        with engine.connect() as conexao:
            if not inspect(conexao).has_table("alembic_version"):
                return None
            linha = conexao.exec_driver_sql("SELECT version_num FROM alembic_version").first()
            return None if linha is None else str(linha[0])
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


RE_REVISAO = re.compile(r'^(revision|down_revision)\b[^=\n]*= *(?:"([^"]+)"|None)', re.MULTILINE)


@cache  # não muda com o programa aberto
def _revisoes() -> dict[str, str | None]:
    """Revisão -> a anterior, lidas do texto dos scripts: pelo Alembic, cada conexão ao banco
    esperava 16 ms e a abertura do programa carregava o Alembic inteiro sem ter o que migrar."""
    saida: dict[str, str | None] = {}
    for script in (PASTA_MIGRACOES / "versions").glob("*.py"):
        campos = {c: v or None for c, v in RE_REVISAO.findall(script.read_text(encoding="utf-8"))}
        if (revisao := campos.get("revision")) is None or "down_revision" not in campos:
            raise BancoError(f"migração {script.name} sem revisão: o programa está incompleto")
        saida[revisao] = campos["down_revision"]
    return saida


@cache
def revisao_final() -> str:
    finais = _revisoes().keys() - set(_revisoes().values())
    if len(finais) != 1:
        raise BancoError("as migrações do banco não formam uma sequência: o programa está "
                         "incompleto; instale-o de novo")  # fmt: skip
    return finais.pop()


def revisoes_conhecidas() -> frozenset[str]:
    return frozenset(_revisoes())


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
        from alembic import command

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
        return None if atual is None else Migracao(atual, revisao_final(), copia)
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
        if type(erro.orig) is not sqlite.DatabaseError:  # subclasse: erro do programa
            raise
        raise BancoCorrompidoError(f"o banco está danificado ({erro.orig}); restaure um backup em "
                                   "Configurações") from erro  # fmt: skip
    finally:
        engine.dispose()


def reservar_gravacao(sessao: Session) -> None:
    """Começa a transação da sessão já com a gravação reservada, esperando até ``ESPERA_VEZ`` a
    outra importação terminar. O sqlite3 do Python só pediria a gravação no primeiro INSERT, e outro
    processo poderia gravar o mesmo entre a conferência e a gravação."""
    conexao = sessao.connection()
    conexao.exec_driver_sql(f"PRAGMA busy_timeout={round(ESPERA_VEZ * 1000)}")
    try:
        conexao.exec_driver_sql("BEGIN IMMEDIATE")
    finally:
        conexao.exec_driver_sql(f"PRAGMA busy_timeout={round(ESPERA * 1000)}")


@contextmanager
def vigiar(fabrica: sessionmaker[Session]) -> Iterator[Callable[[], bool]]:
    """Responde se outra conexão gravou no banco desde a entrada (``PRAGMA data_version``)."""
    with fabrica() as sessao:
        conexao = sessao.connection()

        def versao() -> int:
            return int(conexao.exec_driver_sql("PRAGMA data_version").scalar_one())

        antes = versao()
        yield lambda: versao() != antes


def _reservar(con: Any, modo: str) -> None:
    """Espera a vez no banco por ``ESPERA`` segundos e falha (OperationalError). Sem isto, a cópia
    do SQLite tentaria para sempre com o banco preso por outro programa."""
    con.execute(f"BEGIN {modo}")
    con.execute("SELECT count(*) FROM sqlite_master").fetchone()


def integro(banco: Path) -> bool:
    """As páginas do banco estão inteiras? (Banco preso por outro programa conta como inteiro.)"""
    with closing(ligar(banco, segredo_para(banco, banco), espera=ESPERA)) as con:
        try:
            conferir_paginas(con)
        except sqlite.OperationalError:
            return True
        except sqlite.DatabaseError:
            return False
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
        _copiar(banco, parcial, banco)
        arquivos.renomear(parcial, destino)
    except (sqlite.Error, OSError) as erro:
        parcial.unlink(missing_ok=True)
        if isinstance(erro, sqlite.DatabaseError) and not isinstance(erro, sqlite.OperationalError):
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


def _copiar(origem: Path, destino: Path, banco: Path) -> None:
    """Cópia consistente e conferida de ``banco`` ou de um backup dele. Se o banco está com senha,
    a cópia sai cifrada, mesmo a de um backup de antes da senha."""
    valor = cofre.segredo(banco)
    # banco aberto e sem a chave na pasta: outro processo do COIR tirou a senha, e o segredo daqui é
    # de antes. Com a chave na pasta, ninguém a tirou (a nuvem trouxe uma versão antiga)
    tiraram = cofre.em_claro(banco) and not cofre.tem_cofre(banco)
    if valor is not None and cofre.em_claro(origem) and not tiraram:
        cifrar_copia(origem, destino, valor, espera=ESPERA)
        return
    valor = segredo_para(origem, banco)
    with closing(ligar(origem, valor, espera=ESPERA)) as de:
        _reservar(de, "DEFERRED")
        modo = de.execute("PRAGMA journal_mode").fetchone()[0]
        if modo == "delete" and origem.stat().st_size < LIMITE_COPIA:
            # a leitura aberta acima impede qualquer gravação até o fim da cópia, e sem WAL o
            # arquivo é o banco inteiro: copiar os bytes evita decifrar e cifrar tudo de novo
            shutil.copyfile(origem, destino)
            de.rollback()
            with closing(ligar(destino, valor)) as para:
                conferir_paginas(para)
            return
        with closing(ligar(destino, valor)) as para:
            de.backup(para)
            conferir_paginas(para)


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


def limpar_sobras(banco: Path, marcas: tuple[str, ...] = (RESTAURANDO, ABRINDO)) -> None:
    """Apaga a cópia de trabalho de uma restauração, ou da retirada da senha, que o programa não
    terminou (o arquivo de onde ela veio continua na pasta): sem senha, ela ficaria legível ao lado
    do banco."""
    for marca in marcas:
        for sobra in banco.parent.glob(f"{banco.name}{marca}-*"):
            if sobra.name.startswith(f"{banco.name}{marca}-{os.getpid()}-"):
                continue  # desta execução, talvez em andamento
            with suppress(OSError):  # a de outra janela do COIR está presa: fica
                sobra.unlink()


def restaurar_backup(banco: Path, origem: Path, agora: datetime) -> Path | None:
    """Volta o banco a um backup da pasta ``backups/``. Antes, o banco atual vira um backup
    (desfaz a restauração); depois, o restaurado é migrado à última revisão. O banco danificado,
    que não dá para copiar, é tirado do lugar (``coir.db.danificado``), e nada é apagado."""
    if origem.resolve() not in {b.resolve() for b in listar_backups(banco)}:
        raise BancoError(f"backup desconhecido: {origem.name}")
    # copiado antes de girar os backups (o mais antigo sai) e fora da pasta deles, que o próprio
    # backup limpa
    dono = f"-{os.getpid()}-{threading.get_ident()}"
    lido = banco.with_name(f"{banco.name}{RESTAURANDO}{dono}")
    try:
        _copiar(origem, lido, banco)
        with closing(ligar(lido, segredo_para(lido, banco))) as copia:
            _recusar_mais_novo(origem, _revisao_em(copia))  # antes de trocar o banco
            try:
                atual = (fazer_backup(banco, agora)
                         if banco.is_file() and banco.stat().st_size else None)  # fmt: skip
            except BancoCorrompidoError as erro:
                log.warning("banco danificado tirado do lugar para a restauração: %s", erro)
                atual = None
                _separar_danificado(banco, agora)
            with closing(ligar(banco, segredo_para(banco, banco), espera=ESPERA)) as destino:
                _reservar(destino, "IMMEDIATE")
                destino.rollback()
                copia.backup(destino)
    except sqlite.Error as erro:
        senha = " (se ele é de quando havia outra senha, ela não o abre)"
        cifrado = origem.is_file() and not cofre.em_claro(origem)
        raise BancoError(f"não foi possível restaurar {origem.name}: {erro}"
                         f"{senha if cifrado else ''}") from erro  # fmt: skip
    except OSError as erro:
        raise BancoError(f"não foi possível trocar o banco danificado: {erro}") from erro
    finally:
        with suppress(OSError):
            lido.unlink(missing_ok=True)
    log.info("banco restaurado do backup %s (o anterior ficou em %s)", origem.name,
             atual.name if atual else "-")  # fmt: skip
    migrar(banco, agora, backup=False)  # o banco anterior já está em `atual`
    return atual


def _revisao_em(con: Any) -> str | None:
    if con.execute("SELECT 1 FROM sqlite_master WHERE name = 'alembic_version'").fetchone() is None:
        return None
    linha = con.execute("SELECT version_num FROM alembic_version").fetchone()
    return str(linha[0]) if linha else None


def pasta_anteriores(banco: Path, agora: datetime) -> Path:
    """Onde ficam os backups (e a chave) de um banco que deu lugar a outro: uma pasta nova."""
    nome, n = f"anteriores-{agora:%Y%m%d-%H%M%S}", 1
    pasta = banco.parent / "backups" / nome
    while pasta.exists():
        n += 1
        pasta = pasta.with_name(f"{nome}-{n}")
    return pasta


def guardar_backups(banco: Path, agora: datetime) -> Path | None:
    """Tira os backups da lista e da rotação, sem apagar nada (``backups/anteriores-...``): só o
    usuário que decide começar um banco novo onde já houve outro chega aqui. O arquivo da chave vai
    junto: só ele (ou a chave de recuperação) abre esses backups."""
    lista = listar_backups(banco)
    if not lista and not cofre.tem_cofre(banco):
        return None
    guarda = pasta_anteriores(banco, agora)
    try:
        guarda.mkdir(parents=True, exist_ok=True)
        for b in lista:
            arquivos.renomear(b, guarda / b.name)
        cofre.separar(banco, guarda, agora)
    except OSError as erro:
        raise BancoError(f"não foi possível guardar os backups anteriores: {erro}") from erro
    cofre.esquecer(banco)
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
    con = ligar(banco, segredo_para(banco, banco))
    try:
        if nova is not None:
            con.execute(f"PRAGMA user_version = {int(nova)}")
            con.commit()
        return int(con.execute("PRAGMA user_version").fetchone()[0])
    except sqlite.Error as erro:
        raise BancoError(f"banco em uso ou sem permissão de gravação ({erro})") from erro
    finally:
        con.close()
