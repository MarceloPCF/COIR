"""Tabelas densas (AG Grid) com a formatação dos relatórios.

O texto de cada célula sai de `reports.modelo.formatar` (pt-BR, as mesmas casas do xlsx e do pdf),
ou da máscara nas colunas de dinheiro quando o olho do topo esconde os valores (`mascara`); o
valor bruto vai junto, escondido, para ordenar números e datas e pintar negativos de vermelho.
Qualquer `Secao` de relatório vira tabela sem código próprio.
"""

from collections.abc import Callable, Iterable, Sequence
from datetime import date
from decimal import Decimal
from typing import Any

from nicegui import ui

from coir.domain.formato import quantos
from coir.reports.modelo import NUMERICAS, Coluna, Secao, TipoColuna, Valor
from coir.ui.mascara import celula

Linha = Sequence[Valor]
POUCAS_LINHAS = 20
LARGURA_DATA = 88  # "31/12/2025" inteira
# o que a grade diz ao leitor de tela (de fábrica, em inglês)
TEXTOS = {
    "ariaRowSelect": "Aperte espaço para escolher esta linha",
    "ariaRowDeselect": "Aperte espaço para deixar de escolher esta linha",
    "ariaRowToggleSelection": "Aperte espaço para escolher ou deixar de escolher a linha",
    "ariaSortableColumn": "Aperte Enter para ordenar",
}
# operações por dia e ativo (reports.agrupar): cabe na tela sem cortar a data e os títulos
LARGURAS_POR_ATIVO = (84, 74, 80, 82, 48, 96, 48, 92, 92, 100, 72, 96)


def _bruto(valor: Valor) -> str | None:
    if valor is None or isinstance(valor, str):
        return None
    if isinstance(valor, date):
        return valor.isoformat()
    return str(Decimal(valor))


def _coluna(i: int, c: Coluna, largura: int | None) -> dict[str, Any]:
    definicao: dict[str, Any] = {
        "headerName": c.nome,
        "wrapHeaderText": True,  # título maior que a coluna quebra a linha, não é cortado
        "autoHeaderHeight": True,
        "field": f"c{i}",
        "tooltipField": f"c{i}",
        "sortable": True,
        "resizable": True,
    }
    if largura:
        definicao["width"] = largura
    if c.tipo in NUMERICAS:
        definicao |= {
            "type": "rightAligned",
            ":comparator": f"(a, b, x, y) => (+x.data.n{i} || 0) - (+y.data.n{i} || 0)",
            "cellClassRules": {"coir-negativo": f"Number(data.n{i}) < 0"},
        }
    elif c.tipo is TipoColuna.DATA:
        definicao["minWidth"] = min(largura or LARGURA_DATA, LARGURA_DATA)
        definicao[":comparator"] = (
            f"(a, b, x, y) => String(x.data.n{i} || '').localeCompare(String(y.data.n{i} || ''))"
        )
    return definicao


def _linha(colunas: Sequence[Coluna], linha: Linha, chave: object = None) -> dict[str, Any]:
    dados: dict[str, Any] = {"_chave": chave}
    for i, (c, v) in enumerate(zip(colunas, linha, strict=True)):
        dados[f"c{i}"] = celula(v, c.tipo)  # dinheiro com o olho fechado: a máscara
        dados[f"n{i}"] = _bruto(v)
    return dados


def linhas(
    colunas: Sequence[Coluna], valores: Sequence[Linha], chaves: Sequence[object] | None = None
) -> list[dict[str, Any]]:
    """As linhas no formato da grade (`chaves`: o que volta ao clicar numa linha)."""
    return [_linha(colunas, v, chaves[k] if chaves else None) for k, v in enumerate(valores)]


def grade(
    colunas: Sequence[Coluna],
    valores: Sequence[Linha],
    *,
    chaves: Sequence[object] | None = None,
    total: Linha | None = None,
    larguras: Sequence[int | None] | None = None,
    minimas: Sequence[int] | None = None,
    altura: str = "h-[520px]",
    ao_clicar: Callable[[object], object] | None = None,
    pelo_conteudo: bool = False,
) -> ui.aggrid:
    """Grade com ordenação, colunas redimensionáveis, total fixo no rodapé e clique na linha.
    `minimas`: largura mínima de cada coluna; a grade continua preenchendo o espaço e, sem lugar
    para todas, rola para o lado em vez de cortar a data.
    `pelo_conteudo`: colunas na largura do conteúdo, com rolagem lateral (tabelas largas)."""
    definicoes = [_coluna(i, c, larguras[i] if larguras else None) for i, c in enumerate(colunas)]
    for definicao, minima in zip(definicoes, minimas or (), strict=minimas is not None):
        definicao["minWidth"] = minima
    opcoes: dict[str, Any] = {
        "columnDefs": definicoes,
        "rowData": linhas(colunas, valores, chaves),
        "rowSelection": {"mode": "singleRow", "checkboxes": False, "enableClickSelection": True},
        "rowHeight": 30,
        "headerHeight": 32,
        "tooltipShowDelay": 600,
        "suppressCellFocus": True,
        "pinnedBottomRowData": [_linha(colunas, total)] if total else [],
        "localeText": TEXTOS,
        "overlayNoRowsTemplate": "Nada para mostrar com estes filtros.",
    }
    if len(valores) <= POUCAS_LINHAS:  # a grade cresce com as linhas, sem área vazia
        opcoes["domLayout"] = "autoHeight"
        altura = "h-auto"
    if pelo_conteudo:
        opcoes["autoSizeStrategy"] = {"type": "fitCellContents"}
    tabela = ui.aggrid(opcoes, theme="balham", auto_size_columns=not (larguras or pelo_conteudo))
    tabela.classes(f"coir-grade w-full {altura}")
    if ao_clicar is not None:
        clicar = ao_clicar
        tabela.on("rowClicked", lambda e: clicar(e.args["data"]["_chave"]), args=["data"])
    return tabela


def largura(texto: str, inteiro: bool = False) -> int:
    """Pixels para o valor caber sem reticências: um número cortado engana."""
    if inteiro:
        texto = texto.split(",")[0]
    estreitos = sum(texto.count(c) for c in ".,-")
    return max(42, 14 + 4 * estreitos + 7 * (len(texto) - estreitos))


def esconder(tabela: ui.aggrid, colunas: Iterable[int]) -> None:
    """Tira da tela as colunas nessas posições (antes de a grade ser desenhada)."""
    for i in colunas:
        tabela.options["columnDefs"][i]["hide"] = True


def atualizar(
    tabela: ui.aggrid,
    colunas: Sequence[Coluna],
    valores: Sequence[Linha],
    *,
    chaves: Sequence[object] | None = None,
    total: Linha | None = None,
) -> None:
    tabela.options["rowData"] = linhas(colunas, valores, chaves)
    tabela.options["pinnedBottomRowData"] = [_linha(colunas, total)] if total else []
    tabela.update()


MUITAS_COLUNAS = 6  # acima disso, a seção ganha o botão para esconder colunas


def _sem_valor(s: Secao) -> set[int]:
    """As colunas de número ou texto vazias ou zeradas em todas as linhas e no total (ex.: as dos
    futuros para quem só opera ações). Tabela sem linhas ou toda zerada mostra tudo."""
    linhas = [*s.linhas, *([s.total] if s.total else [])]
    vazias = {i for i, c in enumerate(s.colunas)
              if s.linhas and not c.sempre and all(not x[i] for x in linhas)}  # fmt: skip
    com_numero = [i for i, c in enumerate(s.colunas) if c.tipo in NUMERICAS]
    return set() if vazias.issuperset(com_numero) else vazias


def secao(s: Secao, altura: str = "h-[520px]") -> ui.aggrid:
    """Uma seção de relatório (reports.modelo) na tela; com muitas colunas, um menu para
    escolher quais mostrar (só na tela: os arquivos exportados continuam completos). As colunas
    sem valor no ano começam escondidas, e a tela diz quantas são."""
    muitas = len(s.colunas) > MUITAS_COLUNAS
    vazias = _sem_valor(s) if muitas else set[int]()
    with ui.row().classes("w-full items-center gap-2"):
        if s.titulo:
            ui.label(s.titulo).classes("coir-titulo text-base")
        ui.space()
        if vazias:
            escondidas = ("coluna sem valor escondida", "colunas sem valor escondidas")
            ui.label(quantos(len(vazias), *escondidas)).classes(
                "coir-subtitulo text-xs").mark("colunas-escondidas")  # fmt: skip
        botao = ui.button("Colunas", icon="view_column").props("flat dense")
        botao.set_visibility(muitas)
    tabela = grade(s.colunas, s.linhas, total=s.total, altura=altura, pelo_conteudo=True)
    if muitas:
        esconder(tabela, vazias)
        with botao, ui.menu().props("auto-close=false"), ui.column().classes("gap-0 p-2"):
            for i, c in enumerate(s.colunas):
                caixa = ui.checkbox(c.nome, value=i not in vazias)
                caixa.on_value_change(lambda e, i=i: tabela.run_grid_method(
                    "setColumnsVisible", [f"c{i}"], bool(e.value)))  # fmt: skip
    if s.nota:
        ui.label(s.nota).classes("coir-subtitulo text-xs")
    return tabela
