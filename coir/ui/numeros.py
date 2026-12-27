"""Números grandes no alto de uma aba: o rótulo pequeno em cima e o valor embaixo."""

from collections.abc import Iterable

from nicegui import ui


def linha(itens: Iterable[tuple[str, str, str]]) -> ui.row:
    """``itens``: (rótulo, texto já formatado, classe de cor ou vazio)."""
    with ui.row().classes("w-full gap-x-10 gap-y-2") as fila:
        for rotulo, texto, cor in itens:
            with ui.column().classes("gap-0"):
                ui.label(rotulo).classes("coir-campo-rotulo")
                ui.label(texto).classes(f"coir-numero text-xl {cor}")
    return fila
