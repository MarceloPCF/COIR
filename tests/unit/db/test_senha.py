"""A senha do banco (ADR 0007): sem ela, ou sem a chave de recuperação, os arquivos não se leem; e a
conversão, a troca de senha e a recuperação nunca perdem nem deixam pela metade os dados."""

import json
import logging
import os
import re
import sqlite3
from contextlib import closing
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any

import pytest
from sqlalchemy import select

from coir import arquivos
from coir.db import cifra, cofre, protecao, sessao
from coir.db import repositorio as repo
from coir.db.modelos import Titular
from coir.db.sessao import conectar, fazer_backup, listar_backups, migrar, restaurar_backup
from coir.erros import BancoBloqueadoError, BancoCorrompidoError, BancoError, SenhaError
from tests.apoio import cpf_de_teste

AGORA = datetime(2026, 12, 25, 10, 0, 0)
SENHA, OUTRA = "frase fictícia de teste", "outra frase fictícia"
NOME = "Titular Fictício da Senha"


@pytest.fixture(autouse=True)
def fechadura_leve(monkeypatch: pytest.MonkeyPatch) -> None:
    """O Argon2id de verdade leva 0,1 s por senha; aqui, o mínimo que o COIR aceita ler."""
    monkeypatch.setattr(cofre, "MEMORIA_KIB", 8 * 1024)
    monkeypatch.setattr(cofre, "ITERACOES", 1)


@pytest.fixture
def aberto(tmp_path: Path) -> Path:
    """Um banco de antes da senha, com um titular e um backup."""
    banco = tmp_path / "coir.db"
    migrar(banco, AGORA)
    with conectar(banco) as fabrica, fabrica.begin() as s:
        repo.adicionar_titular(s, cpf_de_teste(), NOME)
    fazer_backup(banco, AGORA)
    return banco


@pytest.fixture
def protegido(aberto: Path) -> tuple[Path, str]:
    """O mesmo banco com a senha posta, já bloqueado, e a chave de recuperação."""
    valor = cofre.sortear()
    assert protecao.proteger(aberto, SENHA, valor, AGORA + timedelta(minutes=1)) == []
    cofre.esquecer(aberto)
    return aberto, cofre.para_texto(valor)


def _nomes(banco: Path) -> list[str]:
    with conectar(banco) as fabrica, fabrica() as s:
        return list(s.scalars(select(Titular.nome)))


def _conteudo(con: Any) -> dict[str, object]:
    esquema = con.execute("SELECT name, type, sql FROM sqlite_master ORDER BY name").fetchall()
    linhas = {n: con.execute(f'SELECT * FROM "{n}"').fetchall() for n, t, _ in esquema
              if t == "table"}  # fmt: skip
    return {**linhas, "esquema": esquema, "versao": con.execute("PRAGMA user_version").fetchone()}


def _todos(pasta: Path) -> dict[str, bytes]:
    return {str(a.relative_to(pasta)): a.read_bytes() for a in pasta.rglob("*") if a.is_file()}


# ----------------------------------------------------------------------------- critério da sessão
def test_sem_a_senha_nada_se_le_nem_no_banco_nem_nos_backups(protegido: tuple[Path, str]) -> None:
    banco, _ = protegido
    bancos = [banco, *listar_backups(banco)]
    assert len(bancos) == 3  # o de antes, o da conversão e o banco: os dois backups foram cifrados
    for nome, conteudo in _todos(banco.parent).items():
        for texto in (NOME, cpf_de_teste(), "titular", "CREATE TABLE", SENHA):
            for codigo in ("utf-8", "utf-16-le"):
                assert texto.encode(codigo) not in conteudo, (nome, texto)
    for arquivo in bancos:
        with closing(sqlite3.connect(arquivo)) as con, pytest.raises(sqlite3.DatabaseError):
            con.execute("SELECT * FROM sqlite_master").fetchall()
    with pytest.raises(BancoBloqueadoError):
        _nomes(banco)
    with pytest.raises(BancoBloqueadoError):
        fazer_backup(banco, AGORA)
    with pytest.raises(BancoBloqueadoError):
        migrar(banco, AGORA)


def test_a_senha_abre_e_a_errada_nao(protegido: tuple[Path, str]) -> None:
    banco, _ = protegido
    for errada in ("", "x", SENHA + " ", SENHA.upper(), "y" * 5000):
        with pytest.raises(SenhaError, match=r"^Senha incorreta\.$"):
            protecao.desbloquear(banco, errada)
        assert cofre.bloqueado(banco)
    protecao.desbloquear(banco, SENHA)
    assert _nomes(banco) == [NOME]
    cofre.esquecer(banco)
    with pytest.raises(BancoBloqueadoError):
        _nomes(banco)


def test_senha_acentuada_vale_nas_duas_formas_do_unicode(protegido: tuple[Path, str]) -> None:
    import unicodedata

    decomposta = unicodedata.normalize("NFD", SENHA)
    assert decomposta != SENHA
    protecao.desbloquear(protegido[0], decomposta)


# --------------------------------------------------------------------------------- recuperação
def test_chave_de_recuperacao_abre_sem_o_arquivo_da_chave(protegido: tuple[Path, str]) -> None:
    banco, chave = protegido
    for arquivo in banco.parent.rglob("*.chave"):
        arquivo.unlink()
    assert not cofre.bloqueado(banco) and not cofre.em_claro(banco)
    with pytest.raises(BancoCorrompidoError):
        migrar(banco, AGORA)
    protecao.recuperar(banco, f" {chave.lower().replace('-', ' ')} ", OUTRA)
    assert _nomes(banco) == [NOME]
    cofre.esquecer(banco)
    with pytest.raises(SenhaError):
        protecao.desbloquear(banco, SENHA)
    protecao.desbloquear(banco, OUTRA)
    assert protecao.chave_de_recuperacao(banco, OUTRA) == chave


def test_chave_de_recuperacao_errada_diz_se_foi_digitacao_ou_outro_banco(
    protegido: tuple[Path, str],
) -> None:
    banco, chave = protegido
    antes = _todos(banco.parent)
    trocada = ("A" if chave[0] != "A" else "B") + chave[1:]
    for texto, motivo in ((chave[:-1], "28 letras"), ("", "28 letras"), ("!" * 28, "28 letras"),
                          (trocada, "letra por letra"),
                          (cofre.para_texto(b"\0" * 16), "não abre este banco")):  # fmt: skip
        with pytest.raises(SenhaError, match=motivo):
            protecao.recuperar(banco, texto, OUTRA)
    with pytest.raises(SenhaError, match="pelo menos"):
        protecao.recuperar(banco, chave, "curta")
    assert _todos(banco.parent) == antes and cofre.bloqueado(banco)


def test_chave_de_recuperacao_ida_e_volta_e_letras_confundidas() -> None:
    for valor in (b"\0" * 16, b"\xff" * 16, *(cofre.sortear() for _ in range(50))):
        texto = cofre.para_texto(valor)
        assert re.fullmatch(r"([A-Z2-7]{4}-){6}[A-Z2-7]{4}", texto)
        lido_no_papel = texto.replace("O", "0").replace("I", "1").replace("B", "8")
        assert cofre.de_texto(texto) == cofre.de_texto(lido_no_papel) == valor


# ------------------------------------------------------------------------------ troca de senha
def test_trocar_a_senha_nao_mexe_no_banco_nem_nos_backups(protegido: tuple[Path, str]) -> None:
    banco, chave = protegido
    bancos = {a: a.read_bytes() for a in (banco, *listar_backups(banco))}
    with pytest.raises(SenhaError, match="incorreta"):
        protecao.trocar_senha(banco, OUTRA, OUTRA)
    with pytest.raises(SenhaError, match="pelo menos"):
        protecao.trocar_senha(banco, SENHA, "curta")
    protecao.trocar_senha(banco, SENHA, OUTRA)
    assert {a: a.read_bytes() for a in bancos} == bancos
    with pytest.raises(SenhaError):
        protecao.desbloquear(banco, SENHA)
    protecao.desbloquear(banco, OUTRA)
    assert protecao.chave_de_recuperacao(banco, OUTRA) == chave
    for backup in listar_backups(banco):  # os de antes da troca abrem com a senha nova
        restaurar_backup(banco, backup, AGORA + timedelta(hours=1))
        assert _nomes(banco) == [NOME]


@pytest.mark.parametrize("senha", ["", "123456789", "aaaaaaaaaaaa", "abababababab", "x" * 1025])
def test_senha_nova_fraca_ou_enorme_e_recusada(aberto: Path, senha: str) -> None:
    antes = _todos(aberto.parent)
    with pytest.raises(SenhaError):
        protecao.proteger(aberto, senha, cofre.sortear(), AGORA)
    assert _todos(aberto.parent) == antes


# --------------------------------------------------------------------------- o arquivo da chave
def test_arquivo_da_chave_perdido_ou_estragado_usa_a_copia(protegido: tuple[Path, str]) -> None:
    banco, _ = protegido
    principal, copia = banco.with_name("coir.db.chave"), banco.parent / "backups" / "coir.db.chave"
    bom = principal.read_bytes()
    dados = json.loads(bom)
    estragos: list[bytes] = [
        b"", b"\0" * len(bom), bom[:50], b"[]", b"{}",
        *(json.dumps(dados | troca).encode() for troca in (
            {"formato": 2}, {"kdf": "md5"}, {"sal": "x"}, {"segredo": ""}, {"iteracoes": True},
            {"memoria_kib": 10**9}, {"iteracoes": 10**9}, {"faixas": 0}, {"nonce": None})),
    ]  # fmt: skip
    for estrago in estragos:
        principal.write_bytes(estrago)
        protecao.desbloquear(banco, SENHA)
        cofre.esquecer(banco)
    principal.unlink()
    protecao.desbloquear(banco, SENHA)
    cofre.esquecer(banco)
    copia.write_bytes(b"estragada")
    with pytest.raises(SenhaError, match="chave de recuperação"):
        protecao.desbloquear(banco, SENHA)


def test_parametro_alterado_no_arquivo_da_chave_nao_abre(protegido: tuple[Path, str]) -> None:
    """Enfraquecer o Argon2id no arquivo (para adivinhar a senha mais rápido) invalida o selo."""
    banco, _ = protegido
    for lugar in (banco.with_name("coir.db.chave"), banco.parent / "backups" / "coir.db.chave"):
        lugar.write_text(json.dumps(json.loads(lugar.read_bytes()) | {"iteracoes": 2}))
    with pytest.raises(SenhaError, match="incorreta"):
        protecao.desbloquear(banco, SENHA)


# ----------------------------------------------------------------------------------- conversão
def test_conversao_guarda_tudo_e_faz_backup_antes(aberto: Path) -> None:
    with closing(sqlite3.connect(aberto)) as con:
        antes = _conteudo(con)
    assert antes["titular"] and antes["alembic_version"]
    protecao.proteger(aberto, SENHA, cofre.sortear(), AGORA + timedelta(minutes=1))
    assert len(listar_backups(aberto)) == 2
    valor = cofre.segredo(aberto)
    for arquivo in (aberto, *listar_backups(aberto)):
        with closing(cifra.ligar(arquivo, valor)) as con:
            assert _conteudo(con) == antes
    assert sorted(a.name for a in aberto.parent.iterdir()) == [
        "backups", "coir.db", "coir.db.chave"]  # fmt: skip


@pytest.mark.parametrize("onde", ["cifrar", "chave", "conferir", "trocar"])
def test_falha_no_meio_da_conversao_deixa_o_banco_como_estava(
    aberto: Path, monkeypatch: pytest.MonkeyPatch, onde: str
) -> None:
    antes = aberto.read_bytes()

    def falhar(*_: object, **__: object) -> None:
        raise OSError(28, "No space left on device")

    with monkeypatch.context() as m:
        if onde == "cifrar":
            m.setattr(cifra, "cifrar_copia", falhar)
        elif onde == "chave":
            m.setattr(cofre, "fechar", falhar)
        elif onde == "conferir":
            m.setattr(cofre, "abrir", lambda *_: b"outro")
        else:
            m.setattr(arquivos, "trocar", falhar)
        with pytest.raises(BancoError, match="nada mudou no banco"):
            protecao.proteger(aberto, SENHA, cofre.sortear(), AGORA + timedelta(minutes=1))
    assert aberto.read_bytes() == antes and _nomes(aberto) == [NOME]
    assert not cofre.tem_cofre(aberto) and not cofre.bloqueado(aberto)
    assert [a.name for a in aberto.parent.glob("*cifrando*")] == []
    protecao.proteger(
        aberto, SENHA, cofre.sortear(), AGORA + timedelta(minutes=2)
    )  # e tenta de novo
    assert _nomes(aberto) == [NOME]


def _com_o_banco_aberto_de_volta(protegido: tuple[Path, str]) -> Path:
    """Uma versão do banco de antes da senha (trazida da nuvem) no lugar do que já tinha senha."""
    banco, _ = protegido
    banco.unlink()
    outro = banco.parent / "outro" / "coir.db"
    outro.parent.mkdir()
    migrar(outro, AGORA)
    with conectar(outro) as fabrica, fabrica.begin() as s:
        repo.adicionar_titular(s, cpf_de_teste(), NOME)
    outro.rename(banco)
    return banco


@pytest.mark.parametrize("onde", ["cifrar", "separar", "chave", "conferir", "trocar"])
def test_protecao_que_falha_nao_perde_a_chave_que_ja_existia(
    protegido: tuple[Path, str], monkeypatch: pytest.MonkeyPatch, onde: str
) -> None:
    """Os backups cifrados só abrem com a chave antiga: a tentativa que falha não pode apagá-la."""
    banco = _com_o_banco_aberto_de_volta(protegido)
    lugares = [banco.with_name("coir.db.chave"), banco.parent / "backups" / "coir.db.chave"]
    antes = [a.read_bytes() for a in lugares]
    renomear, vezes = arquivos.renomear, [0]

    def falhar(*_: object, **__: object) -> None:
        raise OSError(28, "No space left on device")

    def na_segunda(origem: Path, destino: Path) -> None:
        if destino.name.endswith(".anterior"):
            vezes[0] += 1
            if vezes[0] == 2:
                falhar()
        renomear(origem, destino)

    with monkeypatch.context() as m:
        if onde == "separar":
            m.setattr(arquivos, "renomear", na_segunda)
        elif onde == "conferir":
            m.setattr(cofre, "abrir", lambda *_: b"outro")
        else:
            alvo = {"cifrar": (cifra, "cifrar_copia"), "chave": (cofre, "fechar"),
                    "trocar": (arquivos, "trocar")}[onde]  # fmt: skip
            m.setattr(*alvo, falhar)
        with pytest.raises(BancoError, match="nada mudou no banco"):
            protecao.proteger(banco, OUTRA, cofre.sortear(), AGORA + timedelta(minutes=5))
    assert [a.read_bytes() for a in lugares] == antes
    assert list(banco.parent.glob("backups/anteriores-*")) == []
    assert len(cofre.abrir(banco, SENHA)) == 16  # a senha de antes continua abrindo o arquivo


def test_proteger_de_novo_separa_os_backups_da_outra_senha(protegido: tuple[Path, str]) -> None:
    _, chave = protegido
    banco = _com_o_banco_aberto_de_volta(protegido)
    velhos = {b.name for b in listar_backups(banco)}
    assert velhos
    valor = cofre.sortear()
    assert protecao.proteger(banco, OUTRA, valor, AGORA + timedelta(minutes=5)) == []
    lista = listar_backups(banco)
    assert lista and all(cifra.abre_com(b, valor) for b in lista)  # tudo o que está na lista volta
    [guarda] = banco.parent.glob("backups/anteriores-*")
    assert velhos <= {a.name for a in guarda.iterdir()}
    assert all(cifra.abre_com(guarda / n, cofre.de_texto(chave)) for n in velhos)
    # os dois arquivos levados para outra pasta, com os nomes de sempre, abrem com a senha de antes
    outra = banco.parent / "de-antes"
    outra.mkdir()
    [chave_velha, *_] = sorted(guarda.glob("*.anterior"))
    chave_velha.rename(outra / "coir.db.chave")
    (guarda / min(velhos)).rename(outra / "coir.db")
    protecao.desbloquear(outra / "coir.db", SENHA)
    assert _nomes(outra / "coir.db") == [NOME]


def test_comecar_do_zero_sem_backups_tambem_separa_a_chave(protegido: tuple[Path, str]) -> None:
    banco, _ = protegido
    banco.unlink()
    for b in listar_backups(banco):
        b.unlink()
    assert cofre.bloqueado(banco)
    guarda = sessao.guardar_backups(banco, AGORA)
    assert guarda is not None and len(list(guarda.glob("*.anterior"))) == 2
    assert not cofre.tem_cofre(banco) and not cofre.bloqueado(banco)


def test_sobra_de_restauracao_interrompida_e_apagada(aberto: Path) -> None:
    sobra = aberto.with_name(f"coir.db.restaurando-{os.getpid() + 1}-1")
    desta = aberto.with_name(f"coir.db.restaurando-{os.getpid()}-1")
    for a in (sobra, desta):
        a.write_bytes(aberto.read_bytes())
    sessao.limpar_sobras(aberto)
    assert not sobra.exists() and desta.exists() and aberto.exists()


def test_programa_morto_no_meio_da_conversao(aberto: Path) -> None:
    """Desligou o computador depois de gravar a chave e antes da troca: o banco aberto continua
    valendo, e a próxima conversão não aproveita nem a chave nem a cópia que sobraram."""
    cofre.fechar(aberto, OUTRA, cofre.sortear())
    aberto.with_name("coir.db.cifrando").write_bytes(b"pela metade")
    assert not cofre.bloqueado(aberto) and _nomes(aberto) == [NOME]
    protecao.proteger(aberto, SENHA, cofre.sortear(), AGORA + timedelta(minutes=1))
    cofre.esquecer(aberto)
    protecao.desbloquear(aberto, SENHA)
    assert _nomes(aberto) == [NOME]
    assert not aberto.with_name("coir.db.cifrando").exists()


def test_backup_da_conversao_interrompida_e_cifrado_ao_desbloquear(
    protegido: tuple[Path, str], tmp_path: Path
) -> None:
    banco, _ = protegido
    protecao.desbloquear(banco, SENHA)
    solto = banco.parent / "backups" / "coir-20200101-000000.db"
    antigo = banco.parent / "backups" / "anteriores-20200101-000000" / "coir-20190101-000000.db"
    antigo.parent.mkdir()
    conflito = banco.with_name("coir (cópia em conflito).db")
    for destino in (solto, antigo, conflito):
        with closing(sqlite3.connect(destino)) as con:
            con.execute("CREATE TABLE t (x)")
            con.commit()
    assert protecao.proteger_copias(banco) == [conflito]  # de outro programa: avisa e não mexe
    for arquivo in (solto, antigo):
        with closing(cifra.ligar(arquivo, cofre.segredo(banco))) as con:
            assert con.execute("SELECT count(*) FROM t").fetchone() == (0,)


def test_banco_danificado_nao_recebe_senha(aberto: Path) -> None:
    conteudo = bytearray(aberto.read_bytes())
    conteudo[4096 * 3 : 4096 * 6] = os.urandom(4096 * 3)
    aberto.write_bytes(conteudo)
    with pytest.raises(BancoCorrompidoError):
        protecao.proteger(aberto, SENHA, cofre.sortear(), AGORA + timedelta(minutes=1))
    assert aberto.read_bytes() == bytes(conteudo) and not cofre.tem_cofre(aberto)


def test_banco_em_uso_nao_recebe_senha(aberto: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(sessao, "ESPERA", 0.1)
    with closing(sqlite3.connect(aberto)) as outra:
        outra.execute("BEGIN EXCLUSIVE")
        with pytest.raises(BancoError):
            protecao.proteger(aberto, SENHA, cofre.sortear(), AGORA + timedelta(minutes=1))
    assert cofre.em_claro(aberto) and not cofre.tem_cofre(aberto) and _nomes(aberto) == [NOME]


def test_banco_com_senha_nao_recebe_outra(protegido: tuple[Path, str], tmp_path: Path) -> None:
    antes = _todos(tmp_path)
    with pytest.raises(BancoError, match="já tem senha"):
        protecao.proteger(protegido[0], OUTRA, cofre.sortear(), AGORA)
    with pytest.raises(BancoError, match="não encontrado"):
        protecao.proteger(tmp_path / "outro.db", OUTRA, cofre.sortear(), AGORA)
    assert _todos(tmp_path) == antes


# --------------------------------------------------------------------------- com a senha posta
def test_gravar_fazer_backup_e_restaurar_continua_cifrado(protegido: tuple[Path, str]) -> None:
    banco, _ = protegido
    protecao.desbloquear(banco, SENHA)
    depois = AGORA + timedelta(hours=2)
    copia = fazer_backup(banco, depois)
    assert copia is not None and not cofre.em_claro(copia)
    with conectar(banco) as fabrica, fabrica.begin() as s:
        s.scalars(select(Titular)).one().nome = "Outro Nome"
    restaurar_backup(banco, copia, depois + timedelta(minutes=1))
    assert _nomes(banco) == [NOME]
    assert protecao.em_claro(banco) == []


def test_backup_aberto_restaurado_num_banco_com_senha_entra_cifrado(
    protegido: tuple[Path, str], tmp_path: Path
) -> None:
    banco, _ = protegido
    protecao.desbloquear(banco, SENHA)
    antigo = tmp_path / "antigo" / "coir.db"
    migrar(antigo, AGORA)
    with conectar(antigo) as fabrica, fabrica.begin() as s:
        repo.adicionar_titular(s, cpf_de_teste(), "Do Backup Aberto")
    aberto = banco.parent / "backups" / "coir-20250101-000000.db"
    aberto.write_bytes(antigo.read_bytes())
    restaurar_backup(banco, aberto, AGORA + timedelta(hours=1))
    assert _nomes(banco) == ["Do Backup Aberto"]
    assert not cofre.em_claro(banco)


def test_banco_novo_depois_de_outro_com_senha_nao_herda_a_chave(
    protegido: tuple[Path, str],
) -> None:
    banco, chave = protegido
    protecao.desbloquear(banco, SENHA)
    banco.unlink()
    guarda = sessao.guardar_backups(banco, AGORA + timedelta(hours=1))
    assert guarda is not None and not cofre.tem_cofre(banco) and cofre.segredo(banco) is None
    migrar(banco, AGORA)
    assert cofre.em_claro(banco) and _nomes(banco) == []
    [backup, *_] = sorted(guarda.glob("coir-*.db"))
    assert cifra.abre_com(backup, cofre.de_texto(chave))  # os antigos continuam recuperáveis


def test_registro_de_atividades_nunca_leva_a_senha_nem_a_chave(
    aberto: Path, caplog: pytest.LogCaptureFixture
) -> None:
    caplog.set_level(logging.DEBUG)
    valor = cofre.sortear()
    protecao.proteger(aberto, SENHA, valor, AGORA + timedelta(minutes=1))
    protecao.trocar_senha(aberto, SENHA, OUTRA)
    with pytest.raises(SenhaError) as erro:
        protecao.desbloquear(aberto, SENHA)
    protecao.recuperar(aberto, cofre.para_texto(valor), SENHA)
    _nomes(aberto)
    tudo = caplog.text + str(erro.value)
    for segredo in (SENHA, OUTRA, cofre.para_texto(valor), valor.hex(),
                    cofre.chave_do_banco(valor)):  # fmt: skip
        assert segredo not in tudo
