"""O banco preso, estragado, vazio, sem espaço ou migrado pela metade (ataques de 24/12/2026): nada
trava, nada some calado, e o backup bom sempre pode ser restaurado."""

import shutil
import sqlite3
import time
from datetime import datetime
from pathlib import Path
from typing import Any

import pytest
from sqlalchemy import event
from sqlalchemy.exc import DatabaseError

from coir.db import sessao
from coir.db.sessao import (
    fazer_backup,
    integro,
    listar_backups,
    marca_do_banco,
    migrar,
    restaurar_backup,
)
from coir.erros import BancoCorrompidoError, BancoError
from coir.servicos import cadastros, manutencao
from coir.servicos.estado import Estado
from tests.apoio import cpf_de_teste

AGORA = datetime(2026, 12, 24, 10)


@pytest.fixture
def banco(tmp_path: Path) -> Path:
    caminho = tmp_path / "coir.db"
    migrar(caminho, AGORA)
    cadastros.adicionar_titular(caminho, cpf_de_teste(), "Teste")
    con = sqlite3.connect(caminho)
    con.execute("CREATE TABLE enche (x)")
    con.executemany("INSERT INTO enche VALUES (?)", [("y" * 500,)] * 2000)
    con.commit()
    con.close()
    return caminho


def _estragar_dados(banco: Path) -> None:
    """Páginas do meio com lixo: o esquema continua legível, e o banco ainda abre."""
    dados = bytearray(banco.read_bytes())
    meio = len(dados) * 3 // 4
    dados[meio : meio + 20_000] = b"\xff" * 20_000
    banco.write_bytes(dados)


def test_backup_com_o_banco_preso_desiste(banco: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """A cópia do SQLite tentaria para sempre: a importação ficava girando sem fim."""
    monkeypatch.setattr(sessao, "ESPERA", 0.2)
    outro = sqlite3.connect(banco, isolation_level=None)
    outro.execute("BEGIN EXCLUSIVE")
    inicio = time.monotonic()
    try:
        with pytest.raises(BancoError, match="nada foi gravado"):
            fazer_backup(banco, AGORA)
    finally:
        outro.close()
    assert time.monotonic() - inicio < 10
    assert listar_backups(banco) == [] and not list((banco.parent / "backups").iterdir())


def test_backup_de_banco_danificado_nao_empurra_os_bons(banco: Path) -> None:
    bom = fazer_backup(banco, AGORA)
    _estragar_dados(banco)
    assert not integro(banco)
    for _ in range(sessao.MANTER_BACKUPS + 1):
        with pytest.raises(BancoCorrompidoError):
            fazer_backup(banco, AGORA)
    assert listar_backups(banco) == [bom]


@pytest.mark.parametrize("estrago", ["cabeçalho", "tudo", "vazio", "dados", "sumiu"])
def test_restaurar_com_o_banco_danificado(banco: Path, estrago: str) -> None:
    """A mensagem manda restaurar um backup: a restauração tem de funcionar com o banco estragado,
    sem apagar o arquivo dele."""
    bom = fazer_backup(banco, AGORA)
    assert bom is not None
    dados = banco.read_bytes()
    if estrago == "cabeçalho":
        banco.write_bytes(b"\0" * 4096 + dados[4096:])
    elif estrago == "tudo":
        banco.write_bytes(b"\xff" * len(dados))
    elif estrago == "vazio":
        banco.write_bytes(b"")
    elif estrago == "sumiu":
        banco.unlink()
    else:
        _estragar_dados(banco)
    if estrago not in ("dados", "sumiu"):
        with pytest.raises(BancoCorrompidoError):
            migrar(banco, AGORA)
    Path(f"{banco}-journal").write_bytes(b"resto do banco velho")
    restaurar_backup(banco, bom, AGORA)
    assert [t.nome for t in Estado(banco).titulares()] == ["Teste"] and integro(banco)
    separados = list(banco.parent.glob("*.danificado"))
    # o -journal inválido o próprio SQLite já apaga ao abrir o banco; se sobrar, sai junto
    assert any(s.name.endswith(".db.danificado") for s in separados) == (
        estrago not in ("vazio", "sumiu")
    )
    assert not Path(f"{banco}-journal").exists()


def test_backup_danificado_nao_e_restaurado(banco: Path) -> None:
    ruim = fazer_backup(banco, AGORA)
    assert ruim is not None
    _estragar_dados(ruim)
    antes = banco.read_bytes()
    with pytest.raises(BancoError, match="não foi possível restaurar"):
        restaurar_backup(banco, ruim, AGORA)
    assert banco.read_bytes() == antes


def test_banco_danificado_que_ainda_abre_avisa(banco: Path) -> None:
    _estragar_dados(banco)
    estado = Estado(banco)
    estado.preparar(AGORA)
    assert estado.aviso_banco is not None and "Restaure um backup" in estado.aviso_banco


def test_backup_interrompido_nao_entra_na_lista(banco: Path) -> None:
    pasta = banco.parent / "backups"
    pasta.mkdir()
    resto = pasta / "coir-20261201-100000.db.parcial"
    resto.write_bytes(b"pela metade")
    feito = fazer_backup(banco, AGORA)
    assert listar_backups(banco) == [feito] and not resto.exists()


def test_disco_cheio_nao_grava_nada(banco: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    con = sqlite3.connect(banco)
    paginas = con.execute("PRAGMA page_count").fetchone()[0]
    con.close()
    criar = sessao.criar_engine

    def cheio(caminho: Path) -> Any:
        engine = criar(caminho)
        event.listen(engine, "connect",
                     lambda c, _: c.execute(f"PRAGMA max_page_count={paginas}"))  # fmt: skip
        return engine

    with monkeypatch.context() as m:
        m.setattr(sessao, "criar_engine", cheio)
        with pytest.raises(BancoError, match="disco cheio"):
            for i in range(200, 400):
                cadastros.adicionar_titular(banco, cpf_de_teste(f"{i:09d}"), "A" * 119)
    assert integro(banco)


def test_migracao_interrompida_nao_deixa_o_banco_pela_metade(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """O programa morre no enésimo comando da migração desde a primeira revisão: o banco continua
    igual e migra na abertura seguinte."""
    base = tmp_path / "base.db"
    primeira = min(sessao.revisoes_conhecidas())
    with monkeypatch.context() as m:
        m.setattr(sessao, "revisao_final", lambda: primeira)
        m.setattr(sessao.command, "upgrade",
                  lambda c, _r, f=sessao.command.upgrade: f(c, primeira))  # fmt: skip
        migrar(base, AGORA)
    antes = _esquema(base)
    engine_real = sessao._engine_de_migracao
    for parada in (5, 40, 80, 120):
        alvo = tmp_path / f"alvo-{parada}.db"
        shutil.copy(base, alvo)
        comandos = [0]

        def morre(*_: Any, comandos: list[int] = comandos, parada: int = parada) -> None:
            comandos[0] += 1
            if comandos[0] == parada:
                raise KeyboardInterrupt

        def engine(caminho: Path, morre: Any = morre) -> Any:
            e = engine_real(caminho)
            event.listen(e, "before_cursor_execute", morre)
            return e

        with monkeypatch.context() as m:
            m.setattr(sessao, "_engine_de_migracao", engine)
            with pytest.raises(KeyboardInterrupt):
                migrar(alvo, AGORA)
        assert _esquema(alvo) == antes
        assert migrar(alvo, AGORA) is not None


def _esquema(banco: Path) -> list[tuple[str, str]]:
    con = sqlite3.connect(banco)
    try:
        return con.execute("SELECT name, sql FROM sqlite_master ORDER BY 1").fetchall()
    finally:
        con.close()


def test_marca_com_o_banco_sem_permissao(banco: Path) -> None:
    banco.chmod(0o444)
    try:
        with pytest.raises(BancoError, match="permissão"):
            marca_do_banco(banco, 7)
    finally:
        banco.chmod(0o666)


def test_banco_que_sumiu_nao_abre_como_primeiro_uso(banco: Path) -> None:
    estado = Estado(banco)
    assert estado.falha_ao_abrir() is None
    fazer_backup(banco, AGORA)
    banco.unlink()
    assert "há backups dele" in (estado.falha_ao_abrir() or "")


def test_banco_novo_nao_nasce_em_cima_dos_backups(banco: Path) -> None:
    """Dez importações no banco novo apagariam os backups do que sumiu."""
    bom = fazer_backup(banco, AGORA)
    assert bom is not None
    with pytest.raises(BancoError, match="já existe"):
        manutencao.comecar_do_zero(banco, AGORA)
    banco.unlink()
    with pytest.raises(BancoError, match="há backups dele"):
        migrar(banco, AGORA)
    assert not banco.exists()
    guarda = manutencao.comecar_do_zero(banco, AGORA)
    migrar(banco, AGORA)
    for _ in range(sessao.MANTER_BACKUPS + 1):
        fazer_backup(banco, AGORA)
    assert guarda is not None and (guarda / bom.name).is_file()


def test_erro_do_programa_nao_vira_banco_danificado(banco: Path) -> None:
    """Dizer "restaure um backup" por um erro nosso faria o usuário perder o que lançou."""
    with pytest.raises(DatabaseError), sessao.conectar(banco) as fabrica, fabrica() as s:
        s.connection().exec_driver_sql("SELECT ?", (object(),))


def test_backup_de_versao_mais_nova_nao_troca_o_banco(banco: Path) -> None:
    copia = fazer_backup(banco, AGORA)
    assert copia is not None
    con = sqlite3.connect(copia)
    con.execute("UPDATE alembic_version SET version_num = 'do_futuro'")
    con.commit()
    con.close()
    antes = banco.read_bytes()
    with pytest.raises(BancoError, match="versão mais nova"):
        restaurar_backup(banco, copia, AGORA)
    assert banco.read_bytes() == antes
