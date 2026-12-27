"""Aba "Resumo do mês" da tela Resultados: compras, vendas, custos por taxa, IRRF, proventos e o que
entrou ou saiu em cada mês (ou em cada ano, desde o início). Clicar numa linha mostra a conta dela.
Os filtros da tela não valem aqui: custo, IRRF e líquido são da nota inteira."""

from collections.abc import Sequence
from decimal import Decimal

from nicegui import ui

from coir.domain.fiscal import ZERO
from coir.reports.fiscais import MESES, NOME_PROVENTO
from coir.reports.modelo import Coluna, TipoColuna, Valor
from coir.servicos import resumo_mes as servico
from coir.servicos.resumo_mes import ResumoMes
from coir.ui import mascara, tabela
from coir.ui.aviso import aviso

T = TipoColuna
COLUNAS = (
    Coluna("Mês"),
    Coluna("Notas", T.INTEIRO),
    Coluna("Compras", T.DINHEIRO),
    Coluna("Vendas", T.DINHEIRO),
    Coluna("Futuros", T.DINHEIRO),
    Coluna("Custos", T.DINHEIRO),
    Coluna("IRRF", T.DINHEIRO),
    Coluna("Proventos", T.DINHEIRO),
    Coluna("Capital devolvido", T.DINHEIRO),
    Coluna("Entrou ou saiu", T.DINHEIRO),
    Coluna("Resultado apurado", T.DINHEIRO),
)
SO_COM_VALOR = (4, 8)  # futuros e capital devolvido: a coluna some para quem não tem
NOTA = (
    "Vale a data do pregão; o dinheiro da nota entra ou sai da conta dias depois. Não é o extrato "
    "da corretora: a operação a termo só é paga no vencimento e aparece à parte, e transferências, "
    "depósitos e a amortização que não reduz o custo ficam de fora. O resultado apurado é o da "
    "Apuração mensal, com o ganho isento, e não depende do que entrou ou saiu."
)


def montar(meses: Sequence[ResumoMes], por_ano: bool) -> None:
    if not meses:
        ui.label("Nenhuma nota, provento ou custo neste período.").classes("coir-vazio w-full")
        return
    linhas = servico.por_ano(meses) if por_ano else list(meses)
    total = servico.somar(meses)

    def valores(x: ResumoMes, nome: str) -> tuple[Valor, ...]:
        n = x.notas
        return (nome, n.notas or None, n.compras or None, n.vendas or None, n.futuros or None,
                x.total_custos or None, x.total_irrf or None, x.total_proventos or None,
                x.capital or None, x.liquido, x.resultado)  # fmt: skip

    ui.label(f"Clique num {'ano' if por_ano else 'mês'} para ver a conta dele.").classes(
        "coir-subtitulo text-sm")  # fmt: skip
    corpo = [valores(x, _nome(x, curto=True)) for x in linhas]
    rodape = valores(total, "Total")
    grade = tabela.grade(
        (Coluna("Ano" if por_ano else "Mês"), *COLUNAS[1:]), corpo,
        chaves=list(range(len(linhas))), total=rodape, altura="h-[520px]",
        ao_clicar=lambda i: mostrar(linhas[int(str(i))]) if i is not None else None,
    ).classes("coir-matriz").mark("grade-resumo")  # fmt: skip
    definicoes = grade.options["columnDefs"]
    # pela ordem no tempo, e não pelo nome do mês
    definicoes[0][":comparator"] = "(a, b, x, y) => x.data._chave - y.data._chave"
    todas = [*grade.options["rowData"], *grade.options["pinnedBottomRowData"]]
    for i in range(1, len(COLUNAS)):
        definicoes[i]["minWidth"] = max(tabela.largura(x[f"c{i}"]) for x in todas)
    tabela.esconder(grade, (i for i in SO_COM_VALOR if rodape[i] is None
                            and all(x[i] is None for x in corpo)))  # fmt: skip
    provisorios = [_nome(x) for x in linhas if x.provisorio]
    if provisorios:
        aviso(f"Resultado provisório em {', '.join(provisorios)}: falta um evento, e há ativo fora "
              "do cálculo. As compras e vendas dele estão nesta tabela, mas o resultado ainda não. "
              "Resolva em Eventos.")  # fmt: skip
    detalhe = ui.column().classes("w-full gap-3").mark("conta-do-mes")

    def mostrar(x: ResumoMes) -> None:
        detalhe.clear()
        with detalhe:
            _conta(x)
        ui.run_javascript(
            f"getHtmlElement({detalhe.id})?.scrollIntoView("
            "{behavior: 'smooth', block: 'nearest'})"
        )

    with detalhe:
        _conta(linhas[-1])  # o mais recente
    ui.label(NOTA).classes("coir-subtitulo text-sm")


def _nome(x: ResumoMes, curto: bool = False) -> str:
    if not x.mes:
        return str(x.ano)
    return MESES[x.mes - 1][:3] if curto else f"{MESES[x.mes - 1].lower()} de {x.ano}"


def _conta(x: ResumoMes) -> None:
    n = x.notas
    with ui.element("div").classes("w-full grid grid-cols-1 lg:grid-cols-3 gap-3"):
        with ui.column().classes("coir-folha w-full gap-1"):
            ui.label(f"Conta de {_nome(x)}").classes("coir-titulo text-base")
            for nome, valor in x.parcelas:
                _linha(nome, valor)
            _linha("Entrou ou saiu", x.liquido, forte=True)
            a_termo = [(nome, v) for nome, v in (("compras", n.termo_compras),
                                                 ("vendas", n.termo_vendas)) if v]  # fmt: skip
            if a_termo:
                partes = " e ".join(f"{nome} de R$ {mascara.dinheiro(v)}" for nome, v in a_termo)
                ui.label(f"Fora desta conta, a termo: {partes}, a pagar ou receber no vencimento."
                         ).classes("coir-subtitulo text-xs")  # fmt: skip
        _barras("Custos por taxa", [*n.custos.items(), *(
            [("Outros custos lançados", x.outros_custos)] if x.outros_custos else [])],
            x.total_custos, "Nenhum custo.")  # fmt: skip
        _barras("Proventos por tipo", [(NOME_PROVENTO[t], v) for t, v in x.proventos.items()],
                x.total_proventos, "Nenhum provento.")  # fmt: skip


def _linha(nome: str, valor: Decimal, forte: bool = False) -> None:
    with ui.row().classes(
        "w-full justify-between no-wrap text-sm" + (" coir-total font-semibold" if forte else "")
    ):
        ui.label(nome)
        cor = " coir-negativo" if forte and valor < 0 else ""
        ui.label(mascara.dinheiro(valor)).classes("coir-numero" + cor)


def _barras(titulo: str, partes: list[tuple[str, Decimal]], total: Decimal, vazio: str) -> None:
    with ui.column().classes("coir-folha w-full gap-1"):
        ui.label(titulo).classes("coir-titulo text-base")
        if not partes:
            ui.label(vazio).classes("coir-subtitulo text-sm")
            return
        maior = max(v for _, v in partes)
        for nome, valor in partes:
            with ui.row().classes("w-full items-center no-wrap gap-2 text-sm"):
                ui.label(nome).classes("w-[46%]")
                with ui.element("div").classes("grow"):
                    # a parte do maior: só o desenho, o valor vai escrito ao lado
                    parte = round(max(valor, ZERO) / maior * 100) if maior > 0 else 0
                    ui.element("div").classes("coir-barra").style(f"width: {parte}%")
                ui.label(mascara.dinheiro(valor)).classes("coir-numero")
        _linha("Total", total, forte=True)
