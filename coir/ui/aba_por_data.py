"""Aba calculada numa data escolhida numa lista (as duas novas da Carteira): o seletor, a espera, o
erro na própria aba e a garantia de que vale a última data pedida."""

from collections.abc import Awaitable, Callable, Mapping
from dataclasses import dataclass
from datetime import date

from nicegui import run, ui
from nicegui.events import ValueChangeEventArguments

from coir.erros import CoirError


@dataclass
class Dia:
    """A data que o usuário escolheu, a mesma nas abas que a dividem; None: a sugerida por cada."""

    escolhido: date | None = None


@dataclass(frozen=True)
class Datas:
    rotulos: Mapping[date, str]  # o que a lista mostra; vazio: não há o que calcular
    sugerida: date


def montar[T](
    titulo: str, marca: str, dia: Dia, datas: Callable[[], Datas | None],
    calcular: Callable[[date], T | None], desenhar: Callable[[T | None], None],
) -> Callable[[], Awaitable[None]]:  # fmt: skip
    """Desenha a aba e devolve o que a calcula (ao abrir). ``desenhar`` recebe None quando não há
    data nenhuma, ou quando a escolhida deixou de existir com a tela aberta."""
    filtro = ui.row().classes("w-full items-center gap-3")
    corpo = ui.column().classes("w-full gap-3")
    pedida: list[date] = []  # a data do último cálculo pedido

    def mostrar(conteudo: Callable[[], object]) -> None:
        corpo.clear()
        with corpo:
            conteudo()

    def falhou(erro: CoirError) -> None:
        if not corpo.is_deleted:
            mostrar(lambda: ui.label(f"Não foi possível calcular: {erro}").classes("coir-negativo"))

    async def abrir() -> None:
        try:
            lista = await run.io_bound(datas)
        except CoirError as erro:
            falhou(erro)
            return
        if corpo.is_deleted:
            return
        filtro.clear()
        if lista is None:
            mostrar(lambda: desenhar(None))
            return
        escolhida = dia.escolhido
        if escolhida is None or escolhida not in lista.rotulos:
            escolhida = lista.sugerida
        with filtro:
            ui.select(
                {d.isoformat(): r for d, r in sorted(lista.rotulos.items(), reverse=True)},
                value=escolhida.isoformat(), label=titulo, on_change=trocar,
            ).props("outlined dense options-dense").classes("min-w-[190px]").mark(
                marca)  # fmt: skip
        await carregar(escolhida)

    async def trocar(e: ValueChangeEventArguments) -> None:
        dia.escolhido = date.fromisoformat(str(e.value))
        await carregar(dia.escolhido)

    async def carregar(data: date) -> None:
        pedida[:] = [data]
        mostrar(lambda: ui.spinner(size="lg"))
        try:
            dados = await run.io_bound(calcular, data)
        except CoirError as erro:
            if pedida == [data]:
                falhou(erro)
            return
        if corpo.is_deleted or pedida != [data]:
            return  # a tela foi refeita, ou a data trocada, durante o cálculo
        mostrar(lambda: desenhar(dados))

    return abrir
