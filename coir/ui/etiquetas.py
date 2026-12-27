"""A janela das etiquetas de estratégia: criar, renomear, apagar e ver as marcas que ficaram sem
operação no livro. Quem põe a etiqueta nas operações é a tela Operações."""

from collections.abc import Awaitable, Callable

from nicegui import run, ui

from coir.domain.formato import quantos
from coir.erros import CoirError
from coir.servicos import etiquetas
from coir.servicos.estado import Estado
from coir.servicos.etiquetas import EtiquetaCadastro
from coir.ui import clique


class Janela:
    """``ao_mudar``: depois de qualquer gravação, para a tela se refazer."""

    def __init__(self, estado: Estado, titular: int, ao_mudar: Callable[[], Awaitable[None]]):
        self._estado, self._titular, self._ao_mudar = estado, titular, ao_mudar
        self._apagar: int | None = None  # a etiqueta que espera a confirmação
        with ui.dialog() as self._janela, ui.card().classes("w-[620px] max-w-full gap-3"):
            ui.label("Etiquetas de estratégia").classes("coir-titulo text-lg")
            ui.label("Cada operação pode ter uma etiqueta. Ela não muda o imposto nem o preço "
                     "médio.").classes("coir-subtitulo text-sm")  # fmt: skip
            with ui.row().classes("w-full items-center gap-2"):
                self._nova = ui.input(
                    "Nova etiqueta", placeholder="ex.: longo prazo"
                ).props(f"outlined dense maxlength={etiquetas.TAMANHO_DO_NOME}").classes(
                    "grow").mark("nova-etiqueta")  # fmt: skip
                self._nova.on("keydown.enter", self._criar)
                ui.button("Criar", icon="add", on_click=self._criar).mark("criar-etiqueta")
            self._corpo = ui.column().classes("w-full gap-2").mark("lista-etiquetas")
            ui.button("Fechar", on_click=self._janela.close).props("flat").classes("self-end")

    @clique.longo
    async def abrir(self) -> None:
        self._apagar = None
        await self._desenhar()
        if not self._janela.is_deleted:
            self._janela.open()

    async def _desenhar(self) -> None:
        banco, titular = self._estado.banco, self._titular
        lista = await run.io_bound(etiquetas.listar, banco, titular)
        soltas = await run.io_bound(etiquetas.soltas, banco, titular)
        if self._corpo.is_deleted:
            return
        self._corpo.clear()
        with self._corpo:
            if not lista:
                ui.label("Nenhuma etiqueta criada.").classes("coir-subtitulo")
            for x in lista:
                self._linha(x)
            if soltas:
                self._soltas(soltas)

    def _linha(self, x: EtiquetaCadastro) -> None:
        with ui.row().classes("w-full items-center gap-2 no-wrap"):
            if self._apagar == x.id:
                ui.label(f'Apagar "{x.nome}"? As operações continuam no livro, sem etiqueta.'
                         ).classes("grow")  # fmt: skip
                ui.button("Cancelar", on_click=lambda: self._confirmar(None)).props("flat dense")
                ui.button("Apagar", on_click=lambda: self._gravar(
                    etiquetas.remover, x.id)).props("dense color=negative").mark(
                    f"confirmar-apagar-{x.id}")  # fmt: skip
                return
            nome = ui.input(value=x.nome).props(
                f"outlined dense maxlength={etiquetas.TAMANHO_DO_NOME}"
                ' aria-label="Nome da etiqueta"'
            ).classes("grow").mark(f"nome-etiqueta-{x.id}")  # fmt: skip
            # a marca vale para as operações iguais da nota: não é o número de linhas do livro
            ui.label(quantos(x.operacoes, "marcação", "marcações")).classes(
                "coir-subtitulo text-sm w-[110px]")  # fmt: skip

            def renomear() -> object:
                novo = str(nome.value or "")
                return None if novo == x.nome else self._gravar(etiquetas.renomear, x.id, novo)

            ui.button("Renomear", on_click=renomear).props("flat dense").mark(f"renomear-{x.id}")
            ui.button(icon="delete", on_click=lambda: self._confirmar(x.id)).props(
                'flat dense aria-label="Apagar a etiqueta"').mark(f"apagar-{x.id}")  # fmt: skip

    def _soltas(self, soltas: list[etiquetas.MarcaSolta]) -> None:
        with ui.expansion(
            f"{quantos(len(soltas), 'marcação', 'marcações')} sem operação no livro"
        ).classes("w-full").mark("etiquetas-soltas"):  # fmt: skip
            ui.label("A nota saiu do livro ou foi relida de outro jeito. Se a operação voltar, a "
                     "etiqueta volta com ela.").classes("coir-subtitulo text-sm")  # fmt: skip
            for m in soltas[:50]:
                sentido = "compra" if m.cv == "C" else "venda"
                ui.label(f"{m.data:%d/%m/%Y} · {m.corretora} · nota {m.nota} · {sentido} de "
                         f"{m.ativo} · {m.etiqueta}").classes("text-sm")  # fmt: skip
            if len(soltas) > 50:
                ui.label(f"E mais {len(soltas) - 50}.").classes("text-sm")
            ids = [m.id for m in soltas]
            ui.button("Descartar estas marcações", on_click=lambda: self._gravar(
                etiquetas.descartar_soltas, ids)).props("flat dense").mark(
                "descartar-soltas")  # fmt: skip

    @clique.unico
    async def _confirmar(self, etiqueta: int | None) -> None:
        self._apagar = etiqueta
        await self._desenhar()

    @clique.unico
    async def _criar(self) -> None:
        nome = str(self._nova.value or "")
        if await self._fazer(etiquetas.criar, nome) and not self._nova.is_deleted:
            self._nova.set_value("")

    @clique.unico
    async def _gravar(self, funcao: Callable[..., object], *args: object) -> None:
        await self._fazer(funcao, *args)

    @clique.longo
    async def _fazer(self, funcao: Callable[..., object], *args: object) -> bool:
        try:
            await run.io_bound(funcao, self._estado.banco, self._titular, *args)
        except CoirError as erro:
            ui.notify(str(erro), type="negative")
            return False
        self._apagar = None
        self._estado.invalidar()
        await self._desenhar()
        await self._ao_mudar()
        return True
