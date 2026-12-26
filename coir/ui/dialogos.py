"""Janelas do Windows para escolher uma pasta ou um arquivo (o "Procurar..." do Explorer).

Na janela própria do COIR (WebView2) usa o diálogo do pywebview; no modo navegador, o diálogo
do Windows por um PowerShell local (o servidor roda no mesmo computador). Sem nenhum dos
dois, devolve None e a tela continua aceitando o caminho digitado.
"""

import base64
import logging
import subprocess
import sys
from pathlib import Path

from nicegui import app, run

log = logging.getLogger(__name__)


def _devolver(caminho: str) -> str:
    """O caminho sai em base64: o PowerShell escreve na página de código do console, e "José" ou um
    nome fora dela chegaria trocado."""
    return (f"[Console]::Out.Write([Convert]::ToBase64String("
            f"[Text.Encoding]::UTF8.GetBytes({caminho})))")  # fmt: skip


_POWERSHELL = (
    "Add-Type -AssemblyName System.Windows.Forms;"
    "$d = New-Object System.Windows.Forms.FolderBrowserDialog;"
    "$d.Description = 'Escolha a pasta';"
    "$d.UseDescriptionForTitle = $true;"
    "$d.SelectedPath = $env:COIR_PASTA_INICIAL;"
    "$janela = New-Object System.Windows.Forms.Form -Property @{TopMost = $true};"
    f"if ($d.ShowDialog($janela) -eq 'OK') {{ {_devolver('$d.SelectedPath')} }}"
)


async def escolher_pasta(inicial: Path | None = None) -> Path | None:
    """A pasta escolhida, ou None (cancelado ou sem diálogo disponível)."""
    janela = getattr(app.native, "main_window", None)
    if janela is not None:
        import webview

        tipo = webview.FileDialog.FOLDER  # pywebview 6
        escolhidas = await janela.create_file_dialog(tipo, directory=str(inicial or ""))
        return Path(escolhidas[0]) if escolhidas else None
    if sys.platform != "win32":
        return None
    return await run.io_bound(_powershell, inicial)


_POWERSHELL_ZIP = (
    "Add-Type -AssemblyName System.Windows.Forms;"
    "$d = New-Object System.Windows.Forms.OpenFileDialog;"
    "$d.Title = 'Escolha o arquivo zip';"
    "$d.Filter = 'Arquivos zip (*.zip)|*.zip';"
    "$d.InitialDirectory = $env:COIR_PASTA_INICIAL;"
    "$janela = New-Object System.Windows.Forms.Form -Property @{TopMost = $true};"
    f"if ($d.ShowDialog($janela) -eq 'OK') {{ {_devolver('$d.FileName')} }}"
)


async def escolher_zip(inicial: Path | None = None) -> Path | None:
    """O arquivo zip escolhido, ou None (cancelado ou sem diálogo disponível)."""
    janela = getattr(app.native, "main_window", None)
    if janela is not None:
        import webview

        escolhidos = await janela.create_file_dialog(
            webview.FileDialog.OPEN, directory=str(inicial or ""),
            file_types=("Arquivos zip (*.zip)",),
        )  # fmt: skip
        return Path(escolhidos[0]) if escolhidos else None
    if sys.platform != "win32":
        return None
    return await run.io_bound(_powershell, inicial, _POWERSHELL_ZIP)


def _powershell(inicial: Path | None, comando: str = _POWERSHELL) -> Path | None:
    import os

    ambiente = {**os.environ, "COIR_PASTA_INICIAL": str(inicial or "")}
    try:
        saida = subprocess.run(
            ["powershell", "-NoProfile", "-STA", "-Command", comando], env=ambiente,
            capture_output=True, timeout=600,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )  # fmt: skip
    except (OSError, subprocess.TimeoutExpired) as erro:
        log.warning("diálogo de escolha indisponível: %s", erro)
        return None
    try:
        escolhida = base64.b64decode(saida.stdout.strip(), validate=True).decode("utf-8")
    except ValueError as erro:
        log.warning("resposta ilegível do diálogo de escolha: %s", type(erro).__name__)
        return None
    return Path(escolhida) if escolhida else None
