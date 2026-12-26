"""A troca da pasta de dados e o aviso, na abertura, de que a pasta em uso não é a última escolhida
no programa (a variável ``COIR_DADOS`` vale mais que a escolha)."""

from collections.abc import Callable
from pathlib import Path

from nicegui import run, ui

from coir.config import VAR_DADOS, configurar_registro, dados_da_variavel, mesma_pasta
from coir.erros import CoirError
from coir.servicos.estado import Estado
from coir.ui import clique, janelas, ocupado


@clique.longo
async def trocar(estado: Estado, pasta: Path) -> bool:
    """O único caminho de troca (assistente e faixa da abertura): cria ou migra o banco da pasta com
    a janela bloqueada. Devolve se dá para seguir na tela: falso se não trocou (avisa, e
    fica tudo na pasta de antes) ou se a pasta nova pede a senha primeiro (a janela recarrega)."""
    try:
        with ocupado.processando("Abrindo a pasta de dados"):
            await run.io_bound(estado.trocar_dados, pasta, estado.agora())
            configurar_registro(estado.dados)
    except (CoirError, OSError) as erro:
        ui.notify(f"Não foi possível usar a pasta: {erro}", type="negative", multi_line=True)
        return False
    if estado.bloqueado or estado.falta_senha or estado.erro_abertura is not None:
        janelas.recarregar_todas()  # a senha do banco da outra pasta vem antes das telas
        return False
    return True


def _motivo(estado: Estado) -> str:
    da_variavel = dados_da_variavel()
    if da_variavel is not None and mesma_pasta(da_variavel, estado.dados):
        return f"A variável {VAR_DADOS} do Windows vale mais que a pasta escolhida no programa."
    return "O COIR foi aberto com outra pasta."


def faixa(estado: Estado, ao_trocar: Callable[[], object] | None) -> None:
    """As duas pastas e o que fazer. Sem divergência, nada. ``ao_trocar``: refaz a janela depois da
    resposta; None na tela de erro do banco, que só informa."""
    outra = estado.outra_pasta
    if outra is None:
        return

    @clique.unico
    async def usar() -> None:
        if not await trocar(estado, outra.pasta):
            return
        _refazer(estado, ao_trocar)
        ate_quando = (
            " Ela vale até fechar o programa; para ficar sempre nela, veja Configurações."
            if dados_da_variavel() is not None
            else ""
        )
        ui.notify(f"Pasta de dados trocada.{ate_quando}", type="positive", multi_line=True)

    def continuar() -> None:
        try:
            estado.manter_pasta()
        except (CoirError, OSError) as erro:
            ui.notify(f"A escolha não foi gravada: {erro}", type="warning", multi_line=True)
            return
        _refazer(estado, ao_trocar)
        ui.notify("A pasta em uso passou a ser a escolhida.", type="positive")

    with ui.row().classes("coir-folha w-full items-start gap-3 no-wrap").mark("faixa-outra-pasta"):
        ui.icon("warning", size="22px").classes("coir-carimbo shrink-0")
        with ui.column().classes("gap-1 grow min-w-0"):
            ui.label("A pasta de dados em uso não é a última que você escolheu").classes(
                "coir-titulo text-base"
            )
            for rotulo, caminho in (
                ("Em uso agora", estado.dados),
                ("Última escolhida no programa", outra.pasta),
            ):
                ui.label(f"{rotulo}: {caminho}").classes("coir-numero text-sm break-all")
            if outra.problema:
                ui.label(outra.problema).classes("coir-carimbo text-sm").mark("pasta-indisponivel")
            ui.label(
                f"{_motivo(estado)} Cada pasta tem o seu banco: o que foi gravado em uma não "
                "aparece na outra."
            ).classes("coir-subtitulo text-sm").style("max-width: none")
            if ao_trocar is not None:
                with ui.row().classes("gap-2 pt-1"):
                    if not outra.problema:
                        ui.button("Usar a pasta escolhida", icon="folder", on_click=usar).mark(
                            "usar-pasta-escolhida"
                        )
                    ui.button("Continuar na pasta em uso", on_click=continuar).props(
                        "outline"
                    ).mark("continuar-pasta-em-uso")


def _refazer(estado: Estado, ao_trocar: Callable[[], object] | None) -> None:
    estado.escolher_padrao(estado.agora().date())
    if ao_trocar is not None:
        ao_trocar()
