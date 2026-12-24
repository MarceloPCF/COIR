"""Tela 14 — Declaração anual (IRPF): as fichas na ordem do programa da Receita, cada valor com
botão de copiar e cada item com a marcação "lançado no programa" (gravada por titular e ano), e a
conferência com a declaração entregue quando o PDF está em <dados>/_dirpf (critério do COIR de
20/10/2026: alternativa COIR, ficha a ficha)."""

import asyncio
from collections.abc import Awaitable, Callable
from decimal import Decimal

from nicegui import run, ui

from coir.domain.cpf import formatar_cnpj
from coir.domain.irpf import (
    FichasIrpf,
    LinhaFicha,
    MapeamentoIrpf,
    MesFichaIrpf,
    RendimentoIrpf,
    codigo_bem,
)
from coir.erros import CoirError
from coir.reports.irpf import ALIQUOTA, MESES, aliquota
from coir.reports.modelo import Coluna, TipoColuna, formatar
from coir.servicos.declaracao import Conferencia
from coir.servicos.estado import Estado
from coir.ui import clique, mascara, tabela
from coir.ui.aviso import aviso

T = TipoColuna
FICHAS = (
    ("bens", "Bens e Direitos"),
    ("dividas", "Dívidas e ônus reais"),
    ("pf", "Rendimentos de PF/Exterior"),
    ("isentos", "Rendimentos isentos"),
    ("exclusivos", "Tributação exclusiva"),
    ("rv", "Renda variável"),
    ("fii", "FII e Fiagro"),
    ("pago", "Imposto pago/retido"),
    ("conferencia", "Conferir com a DIRPF"),
)


def _programa(valor: Decimal) -> str:
    """Valor como se digita no programa: sem separador de milhar ("1234,56")."""
    return formatar(valor, T.DINHEIRO, milhar=False)


def _mostrar(valor: Decimal) -> str:
    """O mesmo valor na tela: com o olho fechado, a máscara (o botão copia o valor real)."""
    return mascara.dinheiro(valor, milhar=False)


def _copiar(texto: str, rotulo: str = "") -> None:
    """Botão de copiar `texto`; o aviso repete o `rotulo` (mascarado com o olho fechado)."""

    def copiar() -> None:
        ui.clipboard.write(texto)
        ui.notify(f"Copiado: {(rotulo or texto)[:60]}", type="positive", timeout=1500)

    with ui.row().classes("items-center gap-1 no-wrap"):
        if rotulo:
            ui.label(rotulo).classes("coir-numero")
        ui.button(icon="content_copy", on_click=copiar).props(
            'flat dense round size=sm aria-label="Copiar"'
        ).tooltip("Copiar para colar no programa IRPF")


def montar(estado: Estado, ao_mudar: Callable[[], object]) -> None:
    ui.label("Declaração anual (IRPF)").classes("coir-titulo-pagina")
    ui.label(
        f"As fichas de renda variável do ano-calendário {estado.ano} na ordem do programa da "
        "Receita: copie cada valor e marque o que já lançou. Os valores são calculados pelo COIR "
        "(custo médio do titular, apuração mensal, proventos)."
    ).classes("coir-subtitulo")
    if frase := estado.situacao_b3():  # de quando são os eventos e proventos da bolsa em uso
        ui.label(frase).classes("coir-subtitulo text-sm").mark("dados-b3")
    corpo = ui.column().classes("w-full gap-3")

    async def carregar() -> None:
        corpo.clear()
        with corpo:
            espera = ui.spinner(size="lg")
        try:
            resultado = await run.io_bound(estado.fichas_irpf)
            feitos = await run.io_bound(estado.lancados)
        except CoirError as erro:
            if espera.is_deleted:
                return
            corpo.clear()
            with corpo:
                ui.label(f"Não foi possível montar a declaração: {erro}").classes("coir-negativo")
            return
        f, mapa = resultado
        if espera.is_deleted:
            return  # a tela foi refeita (titular, ano) ou fechada durante o cálculo
        espera.delete()
        with corpo:
            if f is None or mapa is None:
                exercicio = (estado.ano or 0) + 1
                ui.label(
                    f"Sem o mapeamento das fichas do programa IRPF {exercicio} "
                    f"(data/irpf/{exercicio}.yaml)."
                ).classes("coir-vazio w-full")
                return
            _tela(estado, f, mapa, feitos)

    ui.timer(0.01, carregar, once=True)


def _tela(estado: Estado, f: FichasIrpf, mapa: MapeamentoIrpf, feitos: set[str]) -> None:
    provisorio = " · mapeamento provisório" if f.provisorio else ""
    ui.label(f"Exercício {f.exercicio}, ano-calendário {f.ano}{provisorio}").classes(
        "coir-titulo text-lg"
    )
    for texto in f.avisos:
        aviso(mascara.texto(texto))

    gravando = asyncio.Lock()  # marcar e desmarcar depressa: grava na ordem dos cliques

    @clique.longo
    async def marcar(chave: str, valor: bool) -> None:
        try:
            async with gravando:
                await run.io_bound(estado.marcar_lancado, chave, valor)
        except CoirError as erro:
            ui.notify(f"Não gravado: {erro}", type="negative")
            return
        if valor:
            feitos.add(chave)
        else:
            feitos.discard(chave)

    def lancado(chave: str) -> None:
        ui.checkbox(
            "lançado", value=chave in feitos, on_change=lambda e: marcar(chave, bool(e.value))
        ).mark(f"lancado-{chave}")

    # janela larga: fichas numa coluna à esquerda; estreita: numa faixa acima, e o conteúdo
    # fica com a largura toda (os rótulos das fichas mensais não se espremem)
    with ui.element("div").classes("w-full flex flex-col xl:flex-row items-stretch "
                                   "xl:items-start gap-4"):  # fmt: skip
        with ui.element("div").classes("xl:w-[220px] shrink-0 coir-folha p-1 flex flex-row "
                                       "flex-wrap xl:flex-col gap-0"):  # fmt: skip
            itens = {chave: ui.item(rotulo).props("clickable dense").classes("rounded")
                     .mark(f"ficha-{chave}") for chave, rotulo in FICHAS}  # fmt: skip
        painel = ui.column().classes("grow min-w-0 max-w-full gap-2")

    def mostrar(chave: str) -> Callable[[], Awaitable[None] | None]:
        async def abrir() -> None:
            for c, item in itens.items():
                item.classes(add="coir-item-ativo" if c == chave else "",
                             remove="" if c == chave else "coir-item-ativo")  # fmt: skip
            painel.clear()
            with painel:
                if chave == "conferencia":
                    await _conferencia(estado)
                else:
                    _ficha(chave, f, mapa, lancado)

        return abrir

    for chave, item in itens.items():
        item.on_click(mostrar(chave))
    ui.timer(0.01, mostrar("bens"), once=True)


def _ficha(chave: str, f: FichasIrpf, mapa: MapeamentoIrpf,
           lancado: Callable[[str], None]) -> None:  # fmt: skip
    if chave == "bens":
        if not f.bens:
            ui.label("Nenhum bem de renda variável no ano.").classes("coir-vazio w-full")
        for b in f.bens:
            codigo = codigo_bem(b.grupo, b.codigo)
            item = b.ticker or f"{codigo} {b.cnpj or b.discriminacao[:40]}"
            with ui.column().classes("coir-folha w-full gap-1").mark(f"bem-{item}"):
                with ui.row().classes("items-center gap-3 w-full"):
                    ui.label(codigo).classes("coir-titulo")
                    if b.ticker:
                        _copiar(b.ticker, f"código {b.ticker}")
                    if b.cnpj:
                        _copiar(formatar_cnpj(b.cnpj), f"CNPJ {formatar_cnpj(b.cnpj)}")
                    ui.space()
                    lancado(f"bens:{item}")
                with ui.row().classes("items-center gap-6"):
                    _copiar(_programa(b.anterior), f"31/12/{f.ano - 1}: {_mostrar(b.anterior)}")
                    _copiar(_programa(b.atual), f"31/12/{f.ano}: {_mostrar(b.atual)}")
                with ui.row().classes("items-start gap-2 no-wrap w-full"):
                    ui.label(b.discriminacao).classes("coir-subtitulo text-sm grow")
                    _copiar(b.discriminacao)
    elif chave == "dividas":
        if not f.dividas:
            ui.label("Nenhuma posição vendida em 31/12.").classes("coir-vazio w-full")
        for x in f.dividas:
            with ui.column().classes("coir-folha w-full gap-1"):
                with ui.row().classes("items-center gap-3 w-full"):
                    ui.label(f"{x.codigo} · {x.ticker}").classes("coir-titulo")
                    ui.space()
                    lancado(f"dividas:{x.ticker}")
                with ui.row().classes("items-center gap-6"):
                    _copiar(_programa(x.anterior), f"31/12/{f.ano - 1}: {_mostrar(x.anterior)}")
                    _copiar(_programa(x.atual), f"31/12/{f.ano}: {_mostrar(x.atual)}")
                with ui.row().classes("items-start gap-2 no-wrap w-full"):
                    ui.label(x.discriminacao).classes("coir-subtitulo text-sm grow")
                    _copiar(x.discriminacao)
    elif chave == "pf":
        _pf_exterior(f, mapa, lancado)
    elif chave in ("isentos", "exclusivos", "pago"):
        ficha = "imposto_pago" if chave == "pago" else chave
        _rendimentos([r for r in f.rendimentos if r.ficha == ficha], chave, mapa, lancado)
    elif chave == "rv":
        _meses(f.renda_variavel, "rv", lancado, duas=True)
    elif chave == "fii":
        if not f.fii:
            ui.label("Sem operações com FII ou Fiagro no ano.").classes("coir-vazio w-full")
        _meses(f.fii, "fii", lancado, duas=False)


def _pf_exterior(f: FichasIrpf, mapa: MapeamentoIrpf, lancado: Callable[[str], None]) -> None:
    """Dividendos de BDR (carnê-leão): coluna Exterior no mês do recebimento e o principal da
    DARF 0190 paga na coluna Carnê-Leão."""
    if not f.pf_exterior or mapa.pf_exterior is None:
        ui.label("Nenhum dividendo de BDR com o carnê-leão calculado no ano.").classes(
            "coir-vazio w-full")  # fmt: skip
        return
    ui.label(f"Ficha {mapa.pf_exterior.ficha}, pelo titular. O cálculo de cada mês está na tela "
             "Proventos; o imposto pago no exterior vai na ficha Imposto pago/retido."
             ).classes("coir-subtitulo text-xs")  # fmt: skip
    for x in f.pf_exterior:
        with ui.row().classes("coir-folha w-full items-center gap-6").mark(f"pf-{x.mes:02d}"):
            ui.label(MESES[x.mes - 1]).classes("coir-titulo w-[100px]")
            with ui.column().classes("gap-0"):
                ui.label("Exterior").classes("coir-campo-rotulo")
                _copiar(_programa(x.exterior), _mostrar(x.exterior))
            with ui.column().classes("gap-0"):
                ui.label("Carnê-Leão (DARF 0190 pago)").classes("coir-campo-rotulo")
                _copiar(_programa(x.carne_leao), _mostrar(x.carne_leao))
            ui.space()
            lancado(f"pf:{x.mes:02d}")


def _rendimentos(rs: list[RendimentoIrpf], chave: str, mapa: MapeamentoIrpf,
                 lancado: Callable[[str], None]) -> None:  # fmt: skip
    if not rs:
        ui.label("Nada nesta ficha no ano.").classes("coir-vazio w-full")
    secao = {"isentos": mapa.isentos, "exclusivos": mapa.exclusivos,
             "pago": mapa.imposto_pago}[chave]  # fmt: skip
    for r in rs:
        descricao = secao.linha(r.chave).descricao
        with ui.row().classes("coir-folha w-full items-center gap-3"):
            ui.label(r.codigo).classes("coir-titulo w-[36px]")
            with ui.column().classes("grow gap-0"):
                ui.label(r.fonte).classes("text-sm")
                ui.label(descricao).classes("coir-subtitulo text-xs")
            if r.cnpj:
                _copiar(formatar_cnpj(r.cnpj), formatar_cnpj(r.cnpj))
            _copiar(_programa(r.valor), _mostrar(r.valor))
            lancado(f"{chave}:{r.codigo}:{r.cnpj or r.chave}")


def _meses(meses: tuple[MesFichaIrpf, ...], chave: str, lancado: Callable[[str], None],
           duas: bool) -> None:  # fmt: skip
    """Um mês por aba; só as linhas que se digitam no programa têm botão de copiar (o resto o
    programa calcula: serve para conferir)."""
    if not meses:
        return
    with ui.tabs().props("outside-arrows mobile-arrows").classes("w-full") as abas:
        tabs = {m.mes: ui.tab(MESES[m.mes - 1][:3]) for m in meses}
    with ui.tab_panels(abas, value=tabs[meses[0].mes]).classes("w-full"):
        for m in meses:
            with ui.tab_panel(tabs[m.mes]):
                with ui.row().classes("w-full items-center"):
                    ui.label(MESES[m.mes - 1]).classes("coir-titulo")
                    ui.space()
                    lancado(f"{chave}:{m.mes:02d}")
                # grade de colunas fixas: os valores ficam alinhados mesmo com a janela estreita
                # (o rótulo é que quebra a linha, sem empurrar os números)
                colunas = "minmax(160px, 1fr) 140px" + (" 140px" if duas else "")
                with ui.element("div").classes("w-full grid items-center gap-x-3 gap-y-1").style(
                    f"grid-template-columns: {colunas}"
                ):  # fmt: skip
                    ui.label("")
                    for titulo in ("Operações comuns", "Day trade")[: 2 if duas else 1]:
                        ui.label(titulo).classes("coir-campo-rotulo text-right")
                    for x in m.linhas:
                        _linha_mes(x, x.digita, duas)


def _linha_mes(x: LinhaFicha, digita: bool, duas: bool) -> None:
    """Uma linha da ficha nas células da grade (rótulo e uma ou duas colunas de valor)."""

    def texto(v: Decimal) -> str:
        return aliquota(v) if x.rotulo == ALIQUOTA else _programa(v)

    def na_tela(v: Decimal) -> str:
        return aliquota(v) if x.rotulo == ALIQUOTA else _mostrar(v)

    ui.label(x.rotulo).classes("text-sm leading-tight" if digita
                               else "text-sm leading-tight coir-subtitulo")  # fmt: skip
    valores = (x.comuns, *((x.day_trade,) if duas else ()))
    for v in valores:
        with ui.row().classes("justify-end items-center no-wrap"):
            if v is None:
                continue
            if digita and v:
                _copiar(texto(v), na_tela(v))
            else:
                ui.label(na_tela(v)).classes("coir-numero text-right coir-subtitulo")


COLUNAS_CONFERENCIA = (
    Coluna("Ficha"), Coluna("Item"), Coluna("Coluna"), Coluna("COIR"), Coluna("DIRPF"),
    Coluna("Diferença", T.DINHEIRO), Coluna("Situação"), Coluna("Explicação"),
)  # fmt: skip


@clique.longo
async def _conferencia(estado: Estado) -> None:
    ui.label(
        'Compara as fichas com a declaração entregue (PDF "Imprimir > Declaração" do programa '
        "IRPF, salvo em _dirpf na pasta de dados). As divergências já analisadas ficam em "
        "gabarito/dirpf-explicadas.csv, com o ano-calendário de cada uma."
    ).classes("coir-subtitulo text-xs")
    espera = ui.spinner()
    try:
        conferencia: Conferencia | None = await run.io_bound(estado.conferir_dirpf)
    except CoirError as erro:
        if espera.is_deleted:
            return  # a tela foi refeita (titular, ano) ou fechada durante a leitura
        espera.delete()
        ui.label(f"Não foi possível ler a declaração: {erro}").classes("coir-negativo")
        return
    if espera.is_deleted:
        return
    espera.delete()
    if conferencia is None:
        ui.label("Nenhuma DIRPF deste ano-calendário em _dirpf.").classes("coir-vazio w-full")
        return
    total = len(conferencia.linhas)
    abertas = conferencia.abertas
    ui.label(f"{conferencia.arquivo}: {total - len(abertas)} de {total} itens conferem ou estão "
             f"explicados; {len(abertas)} divergências em aberto.").classes(
        "coir-titulo text-base").mark("resumo-conferencia")  # fmt: skip
    valores = [
        (
            x.secao,
            x.item,
            x.coluna,
            str(x.coir if x.coir is not None else ""),
            str(x.dirpf if x.dirpf is not None else ""),
            x.diferenca,
            x.classe,
            x.explicacao,
        )
        for x in conferencia.linhas
        if x.classe != "confere"
    ]
    tabela.grade(COLUNAS_CONFERENCIA, valores, altura="h-[520px]").mark("grade-conferencia")
