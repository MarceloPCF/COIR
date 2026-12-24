"""Seção de uma tela em folhas: título, explicação e, se houver, o selo que diz se está em dia."""

from nicegui import ui

from coir.servicos.em_dia import EmDia


def secao(titulo: str, texto: str) -> ui.column:
    with ui.column().classes("coir-folha w-full gap-2") as coluna:
        ui.label(titulo).classes("coir-titulo text-base")
        ui.label(texto).classes("coir-subtitulo text-sm")
    return coluna


CORES_DO_SELO = ("coir-positivo", "coir-carimbo", "coir-subtitulo")


class Selo:
    """O "Em dia" ou o que falta, no canto direito do título; muda sem redesenhar a tela."""

    def __init__(self, marca: str) -> None:
        self._rotulo = ui.label("").classes("coir-selo").mark(marca)

    def mostrar(self, situacao: EmDia) -> None:
        if self._rotulo.is_deleted:
            return
        self._rotulo.set_text(situacao.selo)
        cor = ("coir-subtitulo" if situacao.neutro
               else "coir-positivo" if situacao.ok else "coir-carimbo")  # fmt: skip
        self._rotulo.classes(add=cor, remove=" ".join({*CORES_DO_SELO} - {cor}))


def secao_com_selo(titulo: str, texto: str, marca: str) -> tuple[ui.column, Selo]:
    with ui.column().classes("coir-folha w-full gap-2") as coluna:
        with ui.row().classes("w-full items-center gap-3 no-wrap"):
            ui.label(titulo).classes("coir-titulo text-base")
            ui.space()
            selo = Selo(marca)
        ui.label(texto).classes("coir-subtitulo text-sm")
    return coluna, selo
