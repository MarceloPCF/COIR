"""Aba "Por ativo" da tela Proventos: quem mais pagou, no ano ou em todos eles, e quanto isso
pesa no total. Clicar num ativo mostra os pagamentos dele."""

from collections.abc import Awaitable, Callable

from nicegui import run, ui

from coir.domain.fiscal import ZERO
from coir.domain.formato import quantos
from coir.erros import CoirError
from coir.reports.fiscais import NOME_PROVENTO
from coir.reports.modelo import Coluna, TipoColuna, Valor
from coir.servicos.estado import Estado
from coir.servicos.proventos_por_ativo import LinhaAtivo, PorAtivo
from coir.ui import tabela

T = TipoColuna
MAXIMO_DE_ANOS = 8  # com mais, os antigos vão juntos: a tabela não rola para o lado
COLUNAS_PAGAMENTOS = (
    Coluna("Pagamento", T.DATA),
    Coluna("Tipo"),
    Coluna("Instituição"),
    Coluna("Líquido", T.DINHEIRO),
)
# a barra é a parte do ativo comparada à do que mais pagou; o número vai escrito
PARTE = """p => {
    const e = document.createElement('div'); e.className = 'flex items-center gap-2 h-full';
    if (!p.node.rowPinned) {
        const b = document.createElement('div');
        b.className = 'coir-barra'; b.style.width = `${p.data.barra}%`; e.append(b);
    }
    e.append(p.value); return e;
}"""


def montar(estado: Estado) -> Callable[[], Awaitable[None]]:
    """Desenha a aba e devolve o que a calcula de novo (ao abrir: um crédito de JCP informado na
    outra aba muda o ano)."""
    todos = {"anos": True}
    with ui.row().classes("w-full items-center gap-3"):
        ui.toggle({False: str(estado.ano), True: "Desde o início"}, value=True,
                  on_change=lambda e: trocar(bool(e.value))).props("dense no-caps").mark(
            "periodo-por-ativo")  # fmt: skip
        ui.label("Clique num ativo para ver os pagamentos dele.").classes("coir-subtitulo text-sm")
    corpo = ui.column().classes("w-full gap-3")
    with ui.dialog() as janela, ui.card().classes("w-[720px] max-w-full gap-3"):
        pagamentos = ui.column().classes("w-full gap-2").mark("pagamentos-do-ativo")
        ui.button("Fechar", on_click=janela.close).props("flat").classes("self-end")

    async def carregar() -> None:
        pedido = todos["anos"]
        corpo.clear()
        with corpo:
            ui.spinner(size="lg")
        erro_texto, dados = "", None
        try:
            dados = await run.io_bound(estado.proventos_por_ativo, pedido)
        except CoirError as erro:
            erro_texto = f"Não foi possível calcular: {erro}"
        if corpo.is_deleted or pedido != todos["anos"]:
            return  # a tela foi refeita, ou o período trocado, durante o cálculo
        corpo.clear()
        with corpo:
            if dados is None:
                ui.label(erro_texto).classes("coir-negativo")
            else:
                _conteudo(dados, pedido, abrir)

    async def trocar(valor: bool) -> None:
        todos["anos"] = valor
        await carregar()

    def abrir(x: LinhaAtivo) -> None:
        pagamentos.clear()
        with pagamentos:
            ui.label(f"Proventos de {x.ativo}").classes("coir-titulo text-lg")
            tabela.grade(
                COLUNAS_PAGAMENTOS,
                [(p.data, NOME_PROVENTO[p.tipo], p.instituicao, p.liquido) for p in x.itens],
                total=(None, quantos(x.pagamentos, "pagamento", "pagamentos"), "", x.total),
                minimas=(100, 150, 250, 90), altura="h-[420px]",
            ).mark("grade-pagamentos")  # fmt: skip
        janela.open()

    return carregar


def _conteudo(dados: PorAtivo, todos: bool, abrir: Callable[[LinhaAtivo], None]) -> None:
    if not dados.linhas:
        ui.label(
            "Nenhum provento neste período. Importe a movimentação da B3 em Importar."
        ).classes("coir-vazio w-full")
        return
    # um ano só: no lugar das colunas de ano, quantos pagamentos
    recentes = list(dados.anos[-MAXIMO_DE_ANOS:]) if todos else []
    antigos = dados.anos[:-MAXIMO_DE_ANOS] if todos else ()
    colunas = [Coluna("Ativo")]
    if antigos:
        colunas.append(Coluna(f"Antes de {recentes[0]}", T.DINHEIRO))
    colunas += [Coluna(str(a), T.DINHEIRO) for a in recentes]
    if not todos:
        colunas.append(Coluna("Pagamentos", T.INTEIRO))
    colunas += [Coluna("Total líquido", T.DINHEIRO), Coluna("Parte do total", T.PERCENTUAL)]

    def valores(nome: str, x: LinhaAtivo | PorAtivo, parte: Valor) -> tuple[Valor, ...]:
        anos: list[Valor] = [x.por_ano.get(a) for a in recentes]
        if antigos:
            anos.insert(0, sum((x.por_ano.get(a, ZERO) for a in antigos), ZERO) or None)
        if not todos:
            anos.append(x.pagamentos)
        return (nome, *anos, x.total, parte)

    grade = tabela.grade(
        colunas, [valores(x.ativo, x, x.participacao) for x in dados.linhas],
        chaves=list(range(len(dados.linhas))), total=valores("Total", dados, 1),
        altura="h-[600px]",
        ao_clicar=lambda i: abrir(dados.linhas[int(str(i))]) if i is not None else None,
    ).classes("coir-matriz").mark("grade-por-ativo")  # fmt: skip
    definicoes = grade.options["columnDefs"]
    linhas = grade.options["rowData"]
    todas = [*linhas, *grade.options["pinnedBottomRowData"]]
    for i in range(1, len(colunas) - 1):
        definicoes[i]["minWidth"] = max(tabela.largura(x[f"c{i}"]) for x in todas)
    maior = max(x.participacao for x in dados.linhas)
    for linha, x in zip(linhas, dados.linhas, strict=True):
        # até 60% da célula, para o número caber ao lado
        linha["barra"] = round(max(x.participacao, ZERO) / maior * 60) if maior > 0 else 0
    definicoes[-1] |= {":cellRenderer": PARTE, "minWidth": 150, "type": "leftAligned"}
    ui.label(
        "O valor é o líquido que a B3 creditou; o dividendo pago em ações de outra empresa entra "
        "pelo valor do evento lançado. O JCP conta no ano do crédito, como na declaração. "
        "A restituição de capital e a amortização que reduz o custo ficam de fora, porque não são "
        "rendimento. Empresa que trocou de código aparece com o atual."
    ).classes("coir-subtitulo text-sm")
