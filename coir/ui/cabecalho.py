"""A faixa do topo das páginas que não são telas (senha, banco que não abriu): só a marca."""

from nicegui import ui

from coir.ui import preferencias, tema


def marca() -> None:
    with ui.row().classes("items-center gap-3 no-wrap").mark("marca"):
        ui.label("COIR").classes("coir-marca")
        ui.label("Controle de Operações e Imposto de Renda").classes("coir-marca-nome gt-sm")


def pagina_simples() -> None:
    tema.aplicar()
    preferencias.aplicar_tema()
    with ui.header().classes("coir-topo items-center gap-4 pl-6 pr-4 py-2"):
        marca()
