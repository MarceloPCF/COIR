"""Gravação em pasta sincronizada (Dropbox, OneDrive): outro programa segura o arquivo por
instantes, e a troca dele falha com "Acesso negado" (WinError 5) se ninguém insistir."""

import os
import shutil
import threading
from pathlib import Path

import pytest

from coir import arquivos


@pytest.fixture(autouse=True)
def esperas_curtas(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(arquivos, "ESPERAS", (0.01, 0.02, 0.05, 0.1, 0.3, 0.6))


def _segurar(caminho: Path, segundos: float) -> threading.Timer:
    """Abre o arquivo como outro programa faria: no Windows, ninguém o troca até soltar."""
    aberto = caminho.open("rb")
    relogio = threading.Timer(segundos, aberto.close)
    relogio.start()
    return relogio


def test_troca_espera_o_outro_programa_soltar_o_arquivo(tmp_path: Path) -> None:
    destino = tmp_path / "indice.json"
    destino.write_bytes(b"antigo")
    relogio = _segurar(destino, 0.3)
    arquivos.gravar(destino, b"novo")
    relogio.join()
    assert destino.read_bytes() == b"novo"
    assert list(tmp_path.iterdir()) == [destino]  # sem sobra do temporário


def test_pasta_com_arquivo_preso_e_renomeada_e_apagada_depois_de_solta(tmp_path: Path) -> None:
    pasta = tmp_path / "novo"
    pasta.mkdir()
    (pasta / "tabela.csv").write_bytes(b"x")
    relogio = _segurar(pasta / "tabela.csv", 0.3)
    arquivos.renomear(pasta, tmp_path / "atual")
    relogio.join()
    relogio = _segurar(tmp_path / "atual" / "tabela.csv", 0.3)
    arquivos.apagar_pasta(tmp_path / "atual")
    relogio.join()
    assert list(tmp_path.iterdir()) == []


def test_preso_ate_o_fim_falha_e_o_arquivo_antigo_continua(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    destino = tmp_path / "indice.json"
    destino.write_bytes(b"antigo")
    vezes: list[int] = []

    def presa(*_a: object) -> None:
        vezes.append(1)
        raise PermissionError(5, "Acesso negado")

    monkeypatch.setattr(os, "replace", presa)
    with pytest.raises(PermissionError):
        arquivos.gravar(destino, b"novo")
    assert destino.read_bytes() == b"antigo" and len(vezes) == len(arquivos.ESPERAS) + 1


def test_erro_que_nao_passa_esperando_sai_na_hora(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    vezes: list[int] = []

    def cheio(*_a: object) -> None:
        vezes.append(1)
        raise OSError(28, "No space left on device")

    monkeypatch.setattr(os, "replace", cheio)
    with pytest.raises(OSError, match="space"):
        arquivos.gravar(tmp_path / "x.json", b"novo")
    with pytest.raises(FileNotFoundError):
        arquivos.renomear(tmp_path / "nao_existe", tmp_path / "y")
    arquivos.apagar_pasta(tmp_path / "nao_existe")  # já não há o que apagar
    assert len(vezes) == 1


def test_apagar_o_que_puder_nao_falha(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    pasta = tmp_path / "sobra"
    pasta.mkdir()

    def presa(*_a: object, **_k: object) -> None:
        raise PermissionError(5, "Acesso negado")

    monkeypatch.setattr(shutil, "rmtree", presa)
    arquivos.apagar_pasta(pasta, tolerar=True)
    with pytest.raises(PermissionError):
        arquivos.apagar_pasta(pasta)
