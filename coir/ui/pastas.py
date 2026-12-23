"""Escolha da pasta das notas e da pasta das planilhas da B3 (tela Importar)."""

from collections.abc import Awaitable, Callable
from pathlib import Path

from nicegui import ui

from coir.erros import ConfiguracaoError
from coir.servicos.estado import Estado
from coir.ui import clique
from coir.ui.dialogos import escolher_pasta


def seletor(estado: Estado, chave: str, rotulo: str, atual: Path,
            recarregar: Callable[[], object]) -> Callable[[], Awaitable[None]]:  # fmt: skip
    """Mostra a pasta em uso e permite trocar por outra (ex.: a pasta onde você já guarda as
    notas) ou voltar à padrão, dentro da pasta de dados. Devolve a ação do "Trocar a pasta" da
    confirmação: abre esta parte da tela e a janela de escolha."""
    with ui.row().classes("items-center gap-2"):
        ui.label(f"{rotulo}: {atual}").classes("coir-subtitulo text-xs").mark(f"{chave}-atual")
        with (
            ui.expansion("Trocar", icon="drive_folder_upload")
            .props("dense")
            .classes("text-xs")
            .mark(f"{chave}-trocar") as troca
        ):
            campo = ui.input("Caminho da pasta", value=str(atual)).props(
                "outlined dense").classes("w-[460px]").mark(f"{chave}-campo")  # fmt: skip

            def usar(pasta: Path | None) -> None:
                try:
                    estado.escolher_pasta(chave, pasta)
                except ConfiguracaoError as erro:
                    ui.notify(str(erro), type="warning")
                    return
                ui.notify("Pasta trocada." if pasta else "Voltou à pasta padrão.", type="positive")
                recarregar()

            def usar_digitada() -> None:
                """Campo vazio ou caminho relativo viraria a pasta onde o COIR foi aberto (o
                Path("") é a pasta atual): pede o caminho completo."""
                texto = (campo.value or "").strip().strip('"')
                if not texto or not Path(texto).is_absolute():
                    ui.notify("Informe o caminho completo da pasta (ou use Procurar...).",
                              type="warning")  # fmt: skip
                    return
                usar(Path(texto))

            @clique.longo
            async def procurar() -> None:
                escolhida = await escolher_pasta(Path(campo.value or str(atual)))
                if escolhida is not None and not campo.is_deleted:
                    campo.set_value(str(escolhida))
                    usar(escolhida)

            async def trocar() -> None:
                troca.open()  # sem a janela do Windows, resta digitar o caminho
                await procurar()

            with ui.row().classes("gap-2"):
                ui.button("Procurar...", icon="folder_open", on_click=procurar).props(
                    "flat dense").mark(f"{chave}-procurar")  # fmt: skip
                ui.button("Usar esta pasta", icon="check", on_click=usar_digitada,
                          ).props("flat dense").mark(f"{chave}-usar")  # fmt: skip
                ui.button("Voltar à padrão", icon="undo", on_click=lambda: usar(None)).props(
                    "flat dense")  # fmt: skip
    return trocar
