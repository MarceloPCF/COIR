"""Tela 5 — Operações: o livro de operações do ano numa grade, com filtros e totais. As linhas
marcadas recebem, juntas, uma etiqueta de estratégia (``servicos.etiquetas``)."""

from collections.abc import Awaitable, Callable

from nicegui import run, ui
from nicegui.events import ValueChangeEventArguments

from coir.domain.fiscal import ZERO
from coir.domain.formato import quantos
from coir.erros import CoirError
from coir.reports.fiscais import MESES
from coir.reports.modelo import Coluna, TipoColuna, Valor
from coir.servicos import etiquetas
from coir.servicos.estado import Estado
from coir.servicos.etiquetas import SEM_ETIQUETA, EtiquetaCadastro
from coir.servicos.operacoes import LinhaOperacao
from coir.ui import clique, mascara, tabela
from coir.ui.etiquetas import Janela

T = TipoColuna
COLUNAS = (
    Coluna("Data", T.DATA),
    Coluna("Corretora"),
    Coluna("Conta"),
    Coluna("Nota"),
    Coluna("Ativo"),
    Coluna("Mercado"),
    Coluna("C/V"),
    Coluna("Tipo"),
    Coluna("Qtd.", T.QUANTIDADE),
    Coluna("Preço", T.PRECO),
    Coluna("Total", T.DINHEIRO),
    Coluna("Custos", T.DINHEIRO),
    Coluna("Etiqueta"),
)
ETIQUETA = len(COLUNAS) - 1
# nenhum valor cortado, e tudo cabe sem rolar para o lado numa janela de 1.280
MINIMAS = (82, 74, 76, 56, 76, 84, 38, 70, 56, 78, 84, 60, 84)


def _valores(linhas: list[LinhaOperacao]) -> list[tuple[Valor, ...]]:
    return [
        (
            o.data,
            o.corretora,
            o.conta,
            o.nota,
            o.ativo,
            o.mercado,
            o.cv,
            "Day trade" if o.day_trade else "Comum",
            o.quantidade,
            o.preco,
            o.total,
            o.custos,
            o.etiqueta,
        )
        for o in linhas
    ]


def _total(linhas: list[LinhaOperacao]) -> tuple[Valor, ...]:
    custos = sum((o.custos or ZERO for o in linhas), ZERO)
    return (
        quantos(len(linhas), "operação", "operações"),
        "",
        "",
        "",
        "",
        "",
        "",
        "",
        None,
        None,
        None,
        custos,
        "",
    )


def _compras_e_vendas(linhas: list[LinhaOperacao]) -> str:
    compras = sum((o.total for o in linhas if o.cv == "C"), ZERO)
    vendas = sum((o.total for o in linhas if o.cv == "V"), ZERO)
    return f"Compras {mascara.dinheiro(compras)} · Vendas {mascara.dinheiro(vendas)}"


def montar(estado: Estado, ao_mudar: Callable[[], object]) -> None:
    ui.label("Operações").classes("coir-titulo-pagina")
    ui.label(
        f"O livro de operações de {estado.ano}, como lido das notas. Clique numa operação para "
        'abrir a nota. Para o histórico de um ativo, ligue "Todos os anos" e digite o código.',
    ).classes("coir-subtitulo")
    todas = estado.livro()
    if not todas and not estado.livro(todos_os_anos=True):
        ui.label("Nenhuma operação importada.").classes("coir-vazio w-full")
        return
    filtro: dict[str, object] = {"ativo": "", "corretora": "", "mercado": "", "mes": 0, "dt": False,
                                 "etiqueta": "", "todos": False}  # fmt: skip

    def vistas() -> list[LinhaOperacao]:
        ativo = str(filtro["ativo"]).strip().upper()
        return [
            o
            for o in todas
            if ativo in o.ativo
            and (not filtro["corretora"] or o.corretora == filtro["corretora"])
            and (not filtro["mercado"] or o.mercado == filtro["mercado"])
            and (not filtro["mes"] or o.data.month == filtro["mes"])
            and (not filtro["dt"] or o.day_trade)
            and (not filtro["etiqueta"] or (o.etiqueta or SEM_ETIQUETA) == filtro["etiqueta"])
        ]

    def redesenhar() -> None:
        linhas = vistas()
        tabela.atualizar(
            grade, COLUNAS, _valores(linhas), chaves=[o.id for o in linhas], total=_total(linhas)
        )
        somas.set_text(_compras_e_vendas(linhas))
        if barra is not None:  # a grade nova começa sem nada marcado
            barra.escolher([])

    def ano_todo(todos: bool) -> None:
        filtro["todos"] = todos
        if todos:
            filtro["mes"] = 0
        todas[:] = estado.livro(todos_os_anos=todos)
        redesenhar()

    def mudar(chave: str, valor: object) -> None:
        filtro[chave] = valor
        redesenhar()

    def ao_escolher(chave: str) -> Callable[[ValueChangeEventArguments], None]:
        return lambda e: mudar(chave, e.value)

    def abrir_nota(operacao: object) -> None:
        nota = next((o.id_nota for o in todas if o.id == operacao), None)
        if nota is not None:  # a linha do total não é de nota nenhuma
            ui.navigate.to(f"/notas/{nota}")

    async def etiquetas_mudaram() -> None:
        """Depois de gravar: o livro e as etiquetas de novo, com os mesmos filtros."""
        novas = await run.io_bound(estado.livro, bool(filtro["todos"]))
        lista = await run.io_bound(etiquetas.listar, estado.banco, titular) if titular else []
        if grade.is_deleted:
            return
        todas[:] = novas
        mostrar_etiquetas(lista)
        redesenhar()

    def mostrar_etiquetas(lista: list[EtiquetaCadastro]) -> None:
        nomes = [x.nome for x in lista]
        if filtro["etiqueta"] not in ("", SEM_ETIQUETA, *nomes):
            filtro["etiqueta"] = ""  # a escolhida foi apagada ou renomeada
        por_etiqueta.set_options({x: x or "Todas" for x in ("", SEM_ETIQUETA, *nomes)},
                                 value=filtro["etiqueta"])  # fmt: skip
        por_etiqueta.set_visibility(bool(nomes))
        grade.options["columnDefs"][ETIQUETA]["hide"] = not nomes
        if barra is not None:
            barra.mostrar(lista)

    titular = estado.titular
    barra = None
    with ui.row().classes("w-full items-center gap-3"):
        ui.input("Ativo", on_change=lambda e: mudar("ativo", e.value or "")).props(
            "outlined dense clearable"
        ).classes("w-[150px]").mark("filtro-ativo")
        for chave, rotulo, opcoes, largura in (
            ("corretora", "Corretora", sorted({o.corretora for o in todas}), "w-[150px]"),
            ("mercado", "Mercado", sorted({o.mercado for o in todas}), "w-[170px]"),
        ):
            ui.select(
                {"": "Todas" if chave == "corretora" else "Todos", **{x: x for x in opcoes}},
                value="",
                label=rotulo,
                on_change=ao_escolher(chave),
            ).props("outlined dense options-dense").classes(largura)
        ui.select(
            {0: "Todos os meses", **{i + 1: m for i, m in enumerate(MESES)}},
            value=0,
            label="Mês",
            on_change=lambda e: mudar("mes", e.value),
        ).props("outlined dense options-dense").classes("w-[170px]")
        por_etiqueta = ui.select(
            {"": "Todas"}, value="", label="Etiqueta", on_change=ao_escolher("etiqueta")
        ).props("outlined dense options-dense").classes("w-[170px]").mark(
            "filtro-etiqueta")  # fmt: skip
        ui.checkbox("Só day trade", on_change=lambda e: mudar("dt", e.value)).mark("filtro-dt")
        ui.switch("Todos os anos", on_change=lambda e: ano_todo(bool(e.value))).mark(
            "filtro-todos-os-anos")  # fmt: skip
    somas = ui.label(_compras_e_vendas(todas)).classes("coir-numero").mark("totais-operacoes")
    if titular is not None:
        barra = _Barra(estado, titular, etiquetas_mudaram)
    grade = tabela.grade(
        COLUNAS,
        _valores(todas),
        chaves=[o.id for o in todas],
        total=_total(todas),
        minimas=MINIMAS,
        altura="h-[680px]",
        ao_clicar=abrir_nota,
    )
    grade.mark("grade-operacoes").classes("coir-matriz")  # células mais juntas: são 13 colunas
    # "3.109 operações", no rodapé, não cabe na coluna da data
    grade.options["columnDefs"][0][":colSpan"] = "p => p.node.rowPinned ? 2 : 1"
    if barra is not None:
        # a caixa marca a linha; o clique no resto dela continua abrindo a nota
        grade.options["rowSelection"] = {"mode": "multiRow", "checkboxes": True,
                                         "headerCheckbox": True,
                                         "enableClickSelection": False}  # fmt: skip
        grade.on("selectionChanged", lambda: _ler_escolhidas(grade, barra), args=[])
    mostrar_etiquetas(etiquetas.listar(estado.banco, titular) if titular is not None else [])


async def _ler_escolhidas(grade: ui.aggrid, barra: "_Barra") -> None:
    """Só os ids: a grade mandaria as linhas inteiras, e "marcar todas" pode ser o livro todo."""
    ids = await ui.run_javascript(
        f"getElement({grade.id}).api.getSelectedRows().map(r => r._chave)", timeout=10
    )
    if not grade.is_deleted:
        barra.escolher(ids)


class _Barra:
    """As operações marcadas na grade e o que fazer com elas."""

    def __init__(self, estado: Estado, titular: int, ao_mudar: Callable[[], Awaitable[None]]):
        self._estado, self._titular, self._ao_mudar = estado, titular, ao_mudar
        self._ids: list[int] = []
        self._janela = Janela(estado, titular, ao_mudar)
        with ui.row().classes("coir-folha w-full items-center gap-3 py-2").mark("barra-etiquetas"):
            self._texto = ui.label().classes("text-sm").mark("operacoes-escolhidas")
            self._qual = ui.select({}, label="Etiqueta").props(
                "outlined dense options-dense").classes("w-[200px]").mark(
                "etiqueta-escolhida")  # fmt: skip
            self._por = ui.button("Pôr etiqueta", icon="label", on_click=lambda: self._marcar(
                True)).mark("por-etiqueta")  # fmt: skip
            self._tirar = ui.button("Tirar", on_click=lambda: self._marcar(False)).props(
                "flat").mark("tirar-etiqueta")  # fmt: skip
            self._cadastro = ui.button("Etiquetas...", on_click=self._janela.abrir).props(
                "flat").mark("abrir-etiquetas")  # fmt: skip

    def mostrar(self, lista: list[EtiquetaCadastro]) -> None:
        opcoes = {x.id: x.nome for x in lista}
        atual = self._qual.value if self._qual.value in opcoes else next(iter(opcoes), None)
        self._qual.set_options(opcoes, value=atual)
        for x in (self._qual, self._por, self._tirar):
            x.set_visibility(bool(opcoes))
        self._cadastro.set_text("Etiquetas..." if opcoes else "Criar etiqueta")
        self.escolher(self._ids)

    def escolher(self, ids: list[int]) -> None:
        self._ids = ids
        if not self._qual.options:
            texto = ("Separe o resultado por estratégia, como giro ou longo prazo, com etiquetas "
                     "nas operações.")  # fmt: skip
        elif ids:
            texto = quantos(len(ids), "operação marcada", "operações marcadas")
        else:
            texto = "Marque as operações na tabela para pôr uma etiqueta."
        self._texto.set_text(texto)
        for x in (self._por, self._tirar):
            x.set_enabled(bool(ids))

    @clique.unico
    async def _marcar(self, por: bool) -> None:
        ids, etiqueta = self._ids, self._qual.value if por else None
        if not ids or (por and etiqueta is None):
            return
        nome = self._qual.options[etiqueta] if por else ""  # type: ignore[index]
        try:
            n = await run.io_bound(etiquetas.marcar, self._estado.banco, self._titular, ids,
                                   etiqueta)  # fmt: skip
        except CoirError as erro:
            ui.notify(str(erro), type="negative")
            return
        self._estado.invalidar()
        await self._ao_mudar()
        onde = quantos(n, "operação", "operações")
        texto = f'"{nome}" em {onde}.' if por else f"Etiqueta tirada de {onde}."
        if n > len(ids):
            texto += " As do mesmo ativo, no mesmo sentido e na mesma nota vão juntas."
        ui.notify(texto, type="positive")
