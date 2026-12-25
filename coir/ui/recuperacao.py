"""O que dá para fazer quando o banco não abre: voltar a um backup, começar um banco novo ou usar
outra pasta de dados, sem sair do programa nem mexer em arquivo à mão."""

from collections.abc import Callable

from nicegui import run, ui

from coir.erros import CoirError
from coir.servicos import manutencao
from coir.servicos.estado import Estado
from coir.ui import clique, dialogos, ocupado, pasta_dados

MOSTRAR = 5  # backups na tela de erro (os mais recentes)


def quando(b: manutencao.Backup) -> str:
    return f"{b.feito_em:%d/%m/%Y %H:%M:%S}" if b.feito_em else b.caminho.name


def botao_do_zero(estado: Estado, resolvido: Callable[[], object]) -> None:
    """Só onde não há banco: os backups e a chave do anterior vão para uma pasta à parte."""
    if estado.existe or not estado.dados.is_dir():
        return

    @clique.unico
    async def do_zero() -> None:
        with ui.dialog() as dialogo, ui.card():
            ui.label("Começar um banco vazio?").classes("coir-titulo text-base")
            ui.label("Será preciso importar e lançar tudo de novo. Os backups de antes não são "
                     "apagados: ficam em backups, numa pasta com o nome \"anteriores\".").classes(
                "coir-subtitulo text-sm")  # fmt: skip
            with ui.row().classes("w-full justify-end gap-2"):
                ui.button("Cancelar", on_click=lambda: dialogo.submit(False)).props("flat")
                ui.button("Começar do zero", on_click=lambda: dialogo.submit(True)).mark(
                    "recuperar-do-zero-sim"
                )
        if not await dialogo:
            return
        try:
            await run.io_bound(manutencao.comecar_do_zero, estado.banco, estado.agora())
        except CoirError as erro:
            ui.notify(str(erro), type="negative", multi_line=True)
            return
        estado.erro_abertura = None
        resolvido()

    ui.button("Começar um banco novo", icon="note_add", on_click=do_zero).props("flat").mark(
        "recuperar-do-zero"
    )


def opcoes(estado: Estado, resolvido: Callable[[], object]) -> None:
    """``resolvido``: abre as telas normais depois da recuperação."""

    @clique.unico
    async def voltar(b: manutencao.Backup) -> None:
        try:
            with ocupado.processando("Restaurando o backup"):
                await run.io_bound(manutencao.restaurar, estado.banco, b.caminho, estado.agora())
                await run.io_bound(estado.preparar, estado.agora())
        except (CoirError, OSError) as erro:
            ui.notify(f"Restauração não feita: {erro}", type="negative", multi_line=True,
                      timeout=0, close_button="OK")  # fmt: skip
            return
        estado.erro_abertura = None
        resolvido()

    @clique.unico
    async def outra_pasta() -> None:
        pasta = await dialogos.escolher_pasta(estado.dados.parent)
        if pasta is not None and await pasta_dados.trocar(estado, pasta):
            resolvido()

    lista = manutencao.backups(estado.banco)[:MOSTRAR]
    with ui.column().classes("coir-folha w-full gap-2").mark("recuperacao"):
        ui.label("O que você pode fazer").classes("coir-titulo text-base")
        if lista:
            ui.label("Voltar a um backup: o que foi gravado depois dele precisa ser importado ou "
                     "lançado de novo. O arquivo atual não é apagado.").classes(
                "coir-subtitulo text-sm")  # fmt: skip
        for b in lista:
            with ui.row().classes("w-full items-center gap-3"):
                ui.label(quando(b)).classes("coir-numero w-[170px]")
                ui.button("Restaurar", icon="restore", on_click=lambda _, b=b: voltar(b)).props(
                    "flat dense").mark(f"recuperar-{b.caminho.name}")  # fmt: skip
        with ui.row().classes("gap-3"):
            ui.button("Usar outra pasta de dados", icon="folder_open", on_click=outra_pasta).props(
                "outline").mark("recuperar-outra-pasta")  # fmt: skip
            botao_do_zero(estado, resolvido)
    ocupado.montar()
