# PyInstaller, modo pasta: COIR.exe (janela) e coir-cli.exe (console) na mesma pasta, com
# _internal/ compartilhado. Gerado por tools/empacotar.py (não rodar o PyInstaller direto).
# -*- mode: python ; coding: utf-8 -*-

from importlib.metadata import files
from pathlib import Path

from PyInstaller.utils.hooks import collect_data_files, collect_submodules

RAIZ = Path(SPECPATH).parent  # noqa: F821 (definido pelo PyInstaller)
AQUI = Path(SPECPATH)  # noqa: F821

# Componentes JavaScript do NiceGUI que o COIR usa (ui.aggrid e ui.echart). Os outros (Mermaid,
# Plotly, three.js, Leaflet, CodeMirror...) ficam fora do pacote: o NiceGUI só os carrega quando a
# tela usa o elemento, e cada um traria dezenas de bibliotecas a declarar em AVISOS-DE-TERCEIROS.
# Usar outro elemento desses pede incluí-lo aqui e a licença em empacotamento/licencas
# (tests/unit/test_empacotamento.py confere).
ELEMENTOS_JS = {"aggrid", "echart"}
# Só os arquivos que a própria distribuição do NiceGUI lista (RECORD): o Windows já gravou arquivos
# estranhos (.xbf de controles XAML) dentro da pasta instalada e da cache do uv, e eles iriam no
# pacote sem dono nem licença.
DO_NICEGUI = {f.as_posix() for f in files("nicegui") or []}

dados = [
    (str(RAIZ / "data"), "data"),  # tabelas de referência (coir.recursos.pasta_data)
    (str(RAIZ / "coir" / "db" / "migracoes"), "coir/db/migracoes"),  # o Alembic lê os .py
    (str(RAIZ / "coir" / "parsing" / "profiles"), "coir/parsing/profiles"),
    (str(RAIZ / "coir" / "parsing" / "rotulos.yaml"), "coir/parsing"),  # rótulos das notas
    (str(RAIZ / "coir" / "parsing" / "esqueleto.yaml"), "coir/parsing"),  # vocabulário do esqueleto
    (str(RAIZ / "coir" / "ui" / "estaticos"), "coir/ui/estaticos"),
    (str(RAIZ / "docs" / "manual" / "telas" / "*.md"), "docs/manual/telas"),  # "Como faço?"
    *collect_data_files("nicegui"),
    # reportlab: nenhum arquivo de dados. O PDF usa Helvetica, que vem nas métricas embutidas;
    # a pasta reportlab/fonts (DarkGarden GPL, Vera e Type1 sem licença no pacote) não é usada.
]
ocultos = [
    *collect_submodules("coir"),
    # o hook do pywebview para o PyInstaller (webview.__pyinstaller) importaria o PyInstaller
    # inteiro para dentro do pacote
    *collect_submodules("webview", filter=lambda nome: "__pyinstaller" not in nome),
    "alembic.runtime.plugins",
    "sqlalchemy.dialects.sqlite",
]
# Ferramentas de desenvolvimento nunca vão no pacote: _pytest entraria pelo anyio (só para rodar
# testes) e setuptools pelo cffi (só para compilar extensões).
# ImageMath do Pillow: o COIR não usa, e a divisão dele derruba o programa com imagem forjada até a
# 13.0.0 (GHSA-rr9w-vmjp-9cg9).
excluir = [
    "tkinter", "pytest", "_pytest", "hypothesis", "pyright", "ruff", "tests", "tools",
    "PyInstaller", "setuptools", "_distutils_hack", "pkg_resources",
    "PIL.ImageMath", "PIL._imagingmath",
]  # fmt: skip


def _fora_do_pacote(destino: str) -> bool:
    partes = Path(destino).parts
    if partes[0] == "nicegui" and Path(destino).as_posix() not in DO_NICEGUI:
        return True
    if partes[:2] == ("nicegui", "elements") and len(partes) > 3 and partes[3] in ("dist", "lib"):
        return partes[2] not in ELEMENTOS_JS
    return partes[:2] == ("reportlab", "fonts")


def analise(script: str) -> Analysis:  # noqa: F821
    a = Analysis(  # noqa: F821
        [str(AQUI / script)],
        pathex=[str(RAIZ)],
        datas=dados,
        hiddenimports=ocultos,
        excludes=excluir,
        noarchive=False,
    )
    # os hooks (hook-nicegui coleta a pasta inteira) entram depois de `datas`: o filtro vale no fim
    a.datas = [d for d in a.datas if not _fora_do_pacote(d[0])]
    return a


janela, cli = analise("coir_janela.py"), analise("coir_cli.py")
icone = str(AQUI / "coir.ico")
exe_janela = EXE(  # noqa: F821
    PYZ(janela.pure),  # noqa: F821
    janela.scripts, [], exclude_binaries=True, name="COIR", icon=icone,
    console=False, upx=False,
)
exe_cli = EXE(  # noqa: F821
    PYZ(cli.pure),  # noqa: F821
    cli.scripts, [], exclude_binaries=True, name="coir-cli", icon=icone,
    console=True, upx=False,
)
COLLECT(  # noqa: F821
    exe_janela, janela.binaries, janela.datas,
    exe_cli, cli.binaries, cli.datas,
    name="COIR", upx=False,
)
