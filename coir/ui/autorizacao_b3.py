"""A pergunta que vem antes da primeira consulta à B3 (ADR 0006): o que vai, o que não vai e para
quê. Só o botão "Autorizar" autoriza; fechar a janela deixa a pergunta para a próxima abertura.

A trava não está aqui: sem a autorização gravada, ``coleta_b3.coletar`` não consulta nada."""

from collections.abc import Awaitable, Callable

from nicegui import ElementFilter, ui
from nicegui.events import ValueChangeEventArguments

from coir.config import AutorizacaoB3, autorizacao_b3, salvar_autorizacao_b3
from coir.erros import CoirError
from coir.servicos import coleta_b3
from coir.servicos.estado import Estado
from coir.ui import clique


def gravar(sim: bool) -> bool:
    """Grava a escolha; se não der, avisa, e vale a que já estava gravada."""
    try:
        salvar_autorizacao_b3(sim)
    except (CoirError, OSError) as erro:
        vale = "o COIR não consulta a B3" if sim else "a autorização continua valendo"
        ui.notify(f"A escolha não foi gravada, e {vale}: {erro}", type="negative",
                  multi_line=True)  # fmt: skip
        return False
    return True


def perguntar(
    estado: Estado,
    autorizou: Callable[[], Awaitable[None]],
    respondeu: Callable[[], object] | None = None,
) -> None:
    """Abre a pergunta. ``autorizou`` continua o que o usuário pediu; ``respondeu`` redesenha a
    tela com a escolha (qualquer que seja)."""
    if any(d.value for d in ElementFilter(kind=ui.dialog, marker="autorizar-b3")):
        return  # clique duplo: já está aberta

    def mudou(e: ValueChangeEventArguments) -> None:
        if not e.value:  # só depois de vista e fechada: a página recarregada mostra de novo
            estado.perguntou_b3 = True

    with (
        ui.dialog().mark("autorizar-b3") as janela,
        ui.card().classes("w-[620px] max-w-full gap-3"),
    ):
        ui.label(coleta_b3.PERGUNTA).classes("coir-titulo text-base")
        for rotulo, texto in coleta_b3.EXPLICACAO:
            with ui.column().classes("gap-0"):
                ui.label(rotulo).classes("font-medium text-sm")
                ui.label(texto).classes("text-sm")

        @clique.unico
        async def sim() -> None:
            if not gravar(True):
                return
            janela.close()
            if respondeu is not None:
                respondeu()
            await autorizou()

        def nao() -> None:
            if not gravar(False):
                return
            janela.close()
            if respondeu is not None:
                respondeu()
            ui.notify("O COIR não vai consultar a B3 e continua com os dados que já tem.")

        with ui.row().classes("w-full justify-end"):
            ui.button("Decidir depois", on_click=janela.close).props("flat").mark("b3-depois")
            ui.button("Não autorizar", on_click=nao).props("outline").mark("b3-nao")
            ui.button("Autorizar", on_click=sim).mark("b3-sim")
    janela.on_value_change(mudou)
    janela.open()


def perguntar_uma_vez(
    estado: Estado,
    autorizou: Callable[[], Awaitable[None]],
    respondeu: Callable[[], object] | None = None,
) -> None:
    """Por conta própria (na abertura, depois de importar), só para quem nunca respondeu e uma vez
    por abertura do programa: quem recusou não é perguntado de novo."""
    if (estado.fonte_b3 and not estado.perguntou_b3
            and autorizacao_b3() is AutorizacaoB3.NAO_PERGUNTADO):  # fmt: skip
        perguntar(estado, autorizou, respondeu)
