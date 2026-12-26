"""As páginas que não são telas: a do banco que não abriu, com a faixa do topo só com a marca, e a
da senha, sem a faixa, com o símbolo e o cartão no centro da janela."""

from nicegui import ui

from coir.ui import preferencias, tema


def marca() -> None:
    with ui.row().classes("items-center gap-3 no-wrap").mark("marca"):
        ui.label("COIR").classes("coir-marca")
        ui.label("Controle de Operações e Imposto de Renda").classes("coir-marca-nome gt-sm")


def pagina_central(titulo: str, largura: int) -> ui.column:
    """Sem o topo: o símbolo, o título e, abaixo, o que entrar na coluna (``largura`` em pixels)."""
    tema.aplicar()
    preferencias.aplicar_tema()
    with (
        ui.column().classes("coir-entrada"),
        ui.column().classes("w-full items-center gap-4").style(f"max-width: {largura}px") as coluna,
    ):
        ui.html(tema.simbolo_svg(), sanitize=False).classes("coir-simbolo").mark("simbolo")
        ui.label(titulo).classes("coir-titulo-pagina text-center")
    return coluna


def pagina_simples() -> None:
    tema.aplicar()
    preferencias.aplicar_tema()
    with ui.header().classes("coir-topo items-center gap-4 pl-6 pr-4 py-2"):
        marca()
