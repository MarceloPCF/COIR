"""A janela: quem pode falar com ela, e a marca de arquivo baixado que sai das DLLs do COIR.exe
extraído de um .zip."""

import sys
from pathlib import Path
from types import SimpleNamespace
from typing import cast

import pytest
from starlette.applications import Starlette
from starlette.middleware.trustedhost import TrustedHostMiddleware
from starlette.responses import PlainTextResponse
from starlette.routing import Route
from starlette.testclient import TestClient

from coir.servicos.estado import Estado
from coir.ui import janela
from coir.ui.janela import ENDERECOS, desbloquear_dlls


@pytest.fixture(autouse=True)
def sem_temporizador(monkeypatch: pytest.MonkeyPatch) -> None:
    """O do bloqueio por falta de uso é do programa inteiro: ficaria para os outros testes."""
    monkeypatch.setattr(janela.inatividade, "vigiar", lambda _: None)


MARCA = "[ZoneTransfer]\nZoneId=3\n"


@pytest.mark.skipif(sys.platform != "win32", reason="Zone.Identifier é um fluxo NTFS")
def test_desbloquear_dlls_tira_a_marca_so_das_dlls(tmp_path: Path) -> None:
    lib = tmp_path / "_internal" / "pythonnet" / "runtime"
    lib.mkdir(parents=True)
    dll, txt, limpa = lib / "Python.Runtime.dll", tmp_path / "LEIA-ME.txt", tmp_path / "x.dll"
    for arquivo in (dll, txt, limpa):
        arquivo.write_bytes(b"x")
    for arquivo in (dll, txt):
        Path(f"{arquivo}:Zone.Identifier").write_text(MARCA, encoding="ascii")

    assert desbloquear_dlls(tmp_path) == 1
    assert not Path(f"{dll}:Zone.Identifier").exists()
    assert Path(f"{txt}:Zone.Identifier").exists()
    assert dll.read_bytes() == b"x"
    assert desbloquear_dlls(tmp_path) == 0


def test_a_janela_so_responde_pelo_endereco_deste_computador(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """DNS rebinding: um site que aponta o próprio nome para 127.0.0.1 chega com o nome dele no
    cabeçalho Host e é recusado."""
    postos: list[tuple[object, dict[str, object]]] = []
    monkeypatch.setattr(janela.app, "add_middleware", lambda c, **k: postos.append((c, k)))
    janela.so_este_computador()
    assert postos == [(TrustedHostMiddleware, {"allowed_hosts": list(ENDERECOS)})]

    servidor = Starlette(routes=[Route("/", lambda _: PlainTextResponse("tela"))])
    servidor.add_middleware(TrustedHostMiddleware, allowed_hosts=list(ENDERECOS))
    cliente = TestClient(servidor)
    for host, situacao in (("127.0.0.1:8123", 200), ("localhost:8123", 200),
                           ("site-qualquer.example:8123", 400)):  # fmt: skip
        assert cliente.get("/", headers={"host": host}).status_code == situacao


def test_abrir_o_programa_poe_a_protecao_antes_do_servidor(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    feito: list[str] = []
    monkeypatch.setattr(janela, "configurar_registro", lambda _: None)
    monkeypatch.setattr(janela.conexao, "instalar_filtro", lambda: None)
    monkeypatch.setattr(janela.app, "native", SimpleNamespace(start_args={}, window_args={}))
    monkeypatch.setattr(janela, "so_este_computador", lambda: feito.append("proteção"))
    monkeypatch.setattr(janela.ui, "run", lambda *_, **k: feito.append(str(k["host"])))
    janela.iniciar(
        cast(
            Estado,
            SimpleNamespace(
                dados=tmp_path,
                banco=tmp_path / "coir.db",
                existe=False,
                falha_ao_abrir=lambda: None,
            ),
        ),
        navegador=True,
    )
    assert feito == ["proteção", "127.0.0.1"]


def test_pasta_que_sumiu_nao_e_criada_de_novo(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """O registro de atividades recriava a pasta, e a segunda abertura parecia o primeiro uso."""
    sumiu = tmp_path / "sumiu"
    monkeypatch.setattr(janela.conexao, "instalar_filtro", lambda: None)
    monkeypatch.setattr(janela.app, "native", SimpleNamespace(start_args={}, window_args={}))
    monkeypatch.setattr(janela, "so_este_computador", lambda: None)
    monkeypatch.setattr(janela.ui, "run", lambda *_, **__: None)
    estado = SimpleNamespace(
        dados=sumiu, banco=sumiu / "coir.db", existe=False, falha_ao_abrir=lambda: "não encontrada"
    )
    janela.iniciar(cast(Estado, estado), navegador=True)
    assert not sumiu.exists()


@pytest.mark.parametrize(
    ("bloqueado", "falta_senha", "esperado"),
    [(True, False, []), (False, True, ["preparar"]), (False, False, ["preparar", "coletar"])],
)
def test_antes_da_senha_o_banco_nao_e_aberto_nem_a_bolsa_consultada(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path, bloqueado: bool, falta_senha: bool,
    esperado: list[str],
) -> None:  # fmt: skip
    monkeypatch.setattr(janela, "configurar_registro", lambda _: None)
    monkeypatch.setattr(janela.conexao, "instalar_filtro", lambda: None)
    monkeypatch.setattr(janela.app, "native", SimpleNamespace(start_args={}, window_args={}))
    monkeypatch.setattr(janela, "so_este_computador", lambda: None)
    monkeypatch.setattr(janela.ui, "run", lambda *_, **__: None)
    feito: list[str] = []
    estado = SimpleNamespace(
        dados=tmp_path, banco=tmp_path / "coir.db", existe=True,
        bloqueado=bloqueado, falta_senha=falta_senha,
        falha_ao_abrir=lambda: None, preparar=lambda _: feito.append("preparar"),
        coletar_b3_ao_abrir=lambda: feito.append("coletar"),
    )  # fmt: skip
    sobra = tmp_path / "coir.db.abrindo-1-1"  # a cópia sem senha de uma retirada interrompida
    sobra.touch()
    janela.iniciar(cast(Estado, estado), navegador=True)
    assert feito == esperado and not sobra.exists()
    assert estado.exige_senha is True and estado.erro_abertura is None
