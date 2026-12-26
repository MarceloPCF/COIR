"""O "Procurar..." do modo navegador: o caminho volta do PowerShell sem perder nenhum caractere."""

import subprocess
import sys
from pathlib import Path
from typing import Any

import pytest

from coir.ui import dialogos

PASTA = Path(r"C:\Usuários\José da Conceição\Declaração 日本 €")


@pytest.mark.skipif(sys.platform != "win32", reason="PowerShell do Windows")
def test_caminho_com_acento_volta_inteiro_do_powershell() -> None:
    """Varredura de 26/12/2026: "José" voltava trocado (página de código do console), e a pasta
    escolhida "não existia". Aqui o PowerShell de verdade devolve a pasta que recebeu."""
    comando = dialogos._devolver("$env:COIR_PASTA_INICIAL")  # pyright: ignore[reportPrivateUsage]
    assert dialogos._powershell(PASTA, comando) == PASTA  # pyright: ignore[reportPrivateUsage]


@pytest.mark.parametrize("saida", [b"", b"  \r\n", b"C:\\pasta", b"/w=="])
def test_cancelado_ou_resposta_ilegivel_nao_escolhe_nada(
    saida: bytes, monkeypatch: pytest.MonkeyPatch
) -> None:
    def rodar(*args: Any, **_: Any) -> "subprocess.CompletedProcess[bytes]":
        return subprocess.CompletedProcess(args[0], 0, saida, b"")

    monkeypatch.setattr(subprocess, "run", rodar)
    assert dialogos._powershell(None) is None  # pyright: ignore[reportPrivateUsage]


@pytest.mark.parametrize("comando", [dialogos._POWERSHELL, dialogos._POWERSHELL_ZIP])  # pyright: ignore[reportPrivateUsage]
def test_os_dois_dialogos_devolvem_em_base64(comando: str) -> None:
    assert "ToBase64String" in comando and "{{" not in comando
