"""Tela 10 — Proventos do ano: cartões pelas linhas do IRPF, gráfico mensal e a tabela dos
lançamentos (da movimentação da B3), com os avisos (Lei 15.270, BDR, a classificar)."""

import asyncio
from collections.abc import Awaitable, Callable
from datetime import date, datetime
from decimal import Decimal

from nicegui import run, ui
from nicegui.events import ValueChangeEventArguments

from coir.domain.carne_leao import InformeBdr, MesCarneLeao
from coir.domain.fiscal import ZERO
from coir.domain.proventos import FundoNaoIsento, MotivoNaoIsento, Provento, TipoProvento
from coir.erros import CoirError
from coir.reports.fiscais import MESES, NOME_PROVENTO
from coir.reports.modelo import Coluna, TipoColuna, Valor
from coir.servicos import carne_leao as servico_carne_leao
from coir.servicos.estado import Estado
from coir.servicos.proventos import (
    apagar_fundo_nao_isento,
    fundos_nao_isentos,
    informar_credito,
    informar_origem_reembolso,
    marcar_fundo_nao_isento,
)
from coir.ui import clique, mascara, tabela, tema
from coir.ui.telas import carne_leao

T = TipoColuna
COLUNAS = (
    Coluna("Pagamento", T.DATA),
    Coluna("Ativo"),
    Coluna("Tipo"),
    Coluna("Instituição"),
    Coluna("Quantidade", T.QUANTIDADE),
    Coluna("Líquido", T.DINHEIRO),
    Coluna("Bruto", T.DINHEIRO),
    Coluna("IRRF", T.DINHEIRO),
    Coluna("Observação"),
)
CARTOES = (
    (TipoProvento.DIVIDENDO, "Dividendos · isentos (09)"),
    (TipoProvento.JCP, "JCP · exclusiva (10)"),
    (TipoProvento.RENDIMENTO_FII, "Rendimentos de FII · isentos"),
    (TipoProvento.RENDIMENTO_FII_TRIBUTADO, "FII e Fiagro sem isenção · exclusiva (06)"),
    (TipoProvento.RENDIMENTO_FUNDO_INFRA, "FI-Infra e FIP-IE · exclusiva (06)"),
    (TipoProvento.REEMBOLSO_BTC, "Reembolsos de BTC"),
    (TipoProvento.ATUALIZACAO, "Atualização (Selic) · exclusiva"),
    (TipoProvento.RENDIMENTO_ETF, "Rendimentos de ETF · exclusiva (06)"),
    (TipoProvento.RENDIMENTO_ETF_RF, "Rendimentos de ETF de renda fixa · exclusiva (06)"),
    (TipoProvento.DIVIDENDO_BDR, "Dividendos de BDR · carnê-leão (líquido da B3)"),
)
COM_IRRF = (TipoProvento.JCP, TipoProvento.ATUALIZACAO, TipoProvento.RENDIMENTO_ETF,
            TipoProvento.RENDIMENTO_ETF_RF, TipoProvento.RENDIMENTO_FII_TRIBUTADO)  # fmt: skip
# cores do tema que a janela mostra (tema.cor_js), pelo nome na paleta; os ETFs, sem par na
# paleta, pegam da série de gráficos o oliva e o magenta, que não se confundem com as outras
SERIES: tuple[tuple[TipoProvento, dict[str, str]], ...] = (
    (TipoProvento.DIVIDENDO, {":color": tema.cor_js("caneta")}),
    (TipoProvento.JCP, {":color": tema.cor_js("carimbo")}),
    (TipoProvento.RENDIMENTO_FII, {":color": tema.cor_js("positivo")}),
    (TipoProvento.RENDIMENTO_FUNDO_INFRA, {":color": tema.cor_js("destaque")}),
    (TipoProvento.REEMBOLSO_BTC, {":color": tema.cor_js("tinta_suave")}),
    (TipoProvento.ATUALIZACAO, {":color": tema.cor_js("negativo")}),
    (TipoProvento.RENDIMENTO_ETF, {"color": tema.CORES_GRAFICO[7]}),
    (TipoProvento.RENDIMENTO_ETF_RF, {"color": tema.CORES_GRAFICO[8]}),
    (TipoProvento.RENDIMENTO_FII_TRIBUTADO, {"color": tema.CORES_GRAFICO[9]}),
    (TipoProvento.DIVIDENDO_BDR, {"color": tema.CORES_GRAFICO[4]}),
)


def _r(v: Decimal) -> str:
    return mascara.dinheiro(v)


def montar(estado: Estado, ao_mudar: Callable[[], object]) -> None:
    ui.label("Proventos").classes("coir-titulo-pagina")
    ui.label(
        f"Os proventos de {estado.ano} pela movimentação da B3 (Importar > Planilhas da B3), "
        "separados como no IRPF. O JCP creditado num ano e pago no seguinte entra no ano do "
        "crédito. Bruto e IRRF do JCP são estimados: vale o informe de rendimentos da empresa."
    ).classes("coir-subtitulo")
    if aviso_b3 := estado.sem_fonte_b3("proventos"):
        ui.label(aviso_b3).classes("coir-carimbo text-sm").mark("sem-fonte-b3")
    corpo = ui.column().classes("w-full gap-4")

    async def carregar() -> None:
        with corpo:
            espera = ui.spinner(size="lg")
        try:
            resultado = await run.io_bound(estado.proventos)
        except CoirError as erro:
            if espera.is_deleted:
                return
            corpo.clear()
            with corpo:
                ui.label(f"Não foi possível calcular: {erro}").classes("coir-negativo")
            return
        if espera.is_deleted:
            return  # a tela foi refeita (titular, ano) ou fechada durante o cálculo
        espera.delete()
        todos, avisos = resultado
        marcados = None
        if estado.titular is not None and any(p.tipo in FII for p in todos):
            marcados = await run.io_bound(fundos_nao_isentos, estado.banco, estado.titular)
            if corpo.is_deleted:
                return
        bdr = [p for p in todos if p.tipo is TipoProvento.DIVIDENDO_BDR
               and p.data.year == estado.ano]  # fmt: skip
        dados_bdr, erro_bdr = None, ""
        if bdr and estado.titular is not None:
            try:
                dados_bdr = await run.io_bound(_dados_bdr, estado, estado.titular)
            except CoirError as erro:
                erro_bdr = f"Carnê-leão do BDR: não foi possível calcular: {erro}"
            if corpo.is_deleted:
                return
        do_ano = [p for p in todos if p.ano_declaracao == estado.ano]
        with corpo:
            if not do_ano:
                ui.label("Nenhum provento neste ano. Importe a movimentação da B3 em Importar.",
                         ).classes("coir-vazio w-full")  # fmt: skip
            else:
                _conteudo(do_ano)
            for aviso in (a for a in avisos if str(estado.ano) in a[:10]):
                ui.label(mascara.texto(aviso)).classes("coir-carimbo text-sm")
            jcp = [p for p in todos if p.tipo is TipoProvento.JCP and estado.ano in (
                p.ano_declaracao, p.data.year)]  # fmt: skip
            if jcp:
                _creditos(estado, jcp, recarregar)
            reembolsos = [p for p in do_ano if p.tipo is TipoProvento.REEMBOLSO_BTC
                          and (not p.reembolso_de or p.reembolso_informado)]  # fmt: skip
            if reembolsos:
                _reembolsos(estado, reembolsos, recarregar)
            fundos = sorted({p.codigo for p in todos if p.tipo in FII})
            if fundos:
                _fundos_nao_isentos(estado, fundos, marcados or [], recarregar)
            if erro_bdr:
                ui.label(erro_bdr).classes("coir-negativo")
            if dados_bdr is not None and estado.ano is not None:
                meses, informados, outros = dados_bdr
                carne_leao.secao(estado, estado.ano, bdr,
                                 [m for m in meses if m.ano == estado.ano], informados, outros,
                                 recarregar)  # fmt: skip

    async def recarregar() -> None:
        ao_mudar()
        if corpo.is_deleted:
            return  # chamado depois de gravar: a tela foi refeita enquanto gravava
        corpo.clear()
        await carregar()

    ui.timer(0.01, carregar, once=True)


FII = (TipoProvento.RENDIMENTO_FII, TipoProvento.RENDIMENTO_FII_TRIBUTADO)


DadosBdr = tuple[list[MesCarneLeao], dict[str, InformeBdr], dict[tuple[int, int, int], Decimal]]


def _dados_bdr(estado: Estado, titular: int) -> DadosBdr:
    """Carnê-leão, informes do depositário e outros rendimentos do titular (uma ida ao banco)."""
    return (
        estado.carne_leao(),
        servico_carne_leao.informes(estado.banco, titular),
        servico_carne_leao.outros(estado.banco, titular),
    )


MOTIVOS = {
    MotivoNaoIsento.DEZ_POR_CENTO: "Tenho 10% ou mais das cotas ou dos rendimentos",
    MotivoNaoIsento.PESSOAS_LIGADAS: "Pessoas ligadas somam 30% ou mais (desde 2024)",
    MotivoNaoIsento.COTISTAS: "Fundo com menos cotistas que o mínimo",
    MotivoNaoIsento.FORA_DE_BOLSA: "Cotas negociadas fora de bolsa",
    MotivoNaoIsento.OUTRO: "Outro (informe do fundo)",
}


def _data(texto: str | None) -> date | None:
    texto = (texto or "").strip()
    return datetime.strptime(texto, "%d/%m/%Y").date() if texto else None


def _fundos_nao_isentos(estado: Estado, fundos: list[str], marcados: list[FundoNaoIsento],
                        recarregar: Callable[[], Awaitable[None]]) -> None:  # fmt: skip
    """FII e Fiagro sem a isenção dos rendimentos num período: os requisitos (cotistas, 10% das
    cotas, 30% das pessoas ligadas, cotas só em bolsa) dependem do que só o usuário sabe (Lei
    11.033/2004 art. 3º §1º); o rendimento do período vai para a tributação exclusiva."""
    titular = estado.titular
    if titular is None:
        return
    gravando = asyncio.Lock()

    @clique.unico
    async def salvar() -> None:
        try:
            desde, ate = _data(inicio.value), _data(fim.value)
        except ValueError:
            ui.notify("Data inválida: use dd/mm/aaaa.", type="warning")
            return
        if not fundo.value or desde is None or not motivo.value:
            ui.notify("Escolha o fundo, a data inicial e o motivo.", type="warning")
            return
        try:
            async with gravando:
                await run.io_bound(marcar_fundo_nao_isento, estado.banco, estado.fiscais.tipos,
                                   titular, str(fundo.value), desde, ate,
                                   MotivoNaoIsento(motivo.value), estado.agora())  # fmt: skip
        except CoirError as erro:
            ui.notify(f"Não gravado: {erro}", type="negative")
            return
        ui.notify("Marcação gravada.", type="positive")
        await recarregar()

    @clique.unico
    async def apagar(f: FundoNaoIsento) -> None:
        try:
            async with gravando:
                await run.io_bound(apagar_fundo_nao_isento, estado.banco, titular, f.codigo,
                                   f.desde)  # fmt: skip
        except CoirError as erro:
            ui.notify(f"Não apagado: {erro}", type="negative")
            return
        ui.notify("Marcação apagada.", type="positive")
        await recarregar()

    def ao_apagar(f: FundoNaoIsento) -> Callable[[], Awaitable[None]]:
        return lambda: apagar(f)

    with ui.column().classes("coir-folha w-full gap-2").mark("fundos-nao-isentos"):
        ui.label("Fundos sem isenção dos rendimentos").classes("coir-titulo text-base")
        ui.label(
            "O rendimento de FII e Fiagro é isento só se o fundo tem o mínimo de cotistas, as "
            "cotas são negociadas só em bolsa e você (com as pessoas ligadas, desde 2024) não "
            "passa dos limites de cotas e rendimentos. O rendimento com imposto retido na B3 já "
            "vai sozinho para a tributação exclusiva (código 06). Se você sabe que não cumpre um "
            "requisito, marque o fundo e o período, a partir do primeiro rendimento anunciado "
            "quando o requisito já não era cumprido: o rendimento sai dos isentos e vai para a "
            "exclusiva, pelo valor líquido. O ganho na venda das cotas não muda."
        ).classes("coir-subtitulo text-xs")
        for f in marcados:
            with ui.row().classes("items-center gap-3 w-full"):
                fim_txt = f"{f.ate:%d/%m/%Y}" if f.ate else "em aberto"
                ui.label(f"{f.codigo}: {f.desde:%d/%m/%Y} a {fim_txt}").classes(
                    "coir-numero w-[280px]")  # fmt: skip
                ui.label(MOTIVOS[f.motivo]).classes("coir-subtitulo text-xs w-[260px]")
                ui.button("Apagar", on_click=ao_apagar(f)).props("flat dense").mark(
                    f"apagar-nao-isento-{f.codigo}-{f.desde:%Y%m%d}")  # fmt: skip
        with ui.row().classes("items-center gap-3 w-full"):
            fundo = ui.select(fundos, label="Fundo").props("outlined dense options-dense").classes(
                "w-[150px]").mark("fundo-nao-isento")  # fmt: skip
            inicio = ui.input("De", placeholder="dd/mm/aaaa").props("outlined dense").classes(
                "w-[150px]").mark("desde-nao-isento")  # fmt: skip
            fim = ui.input("Até (opcional)", placeholder="dd/mm/aaaa").props(
                "outlined dense").classes("w-[150px]").mark("ate-nao-isento")  # fmt: skip
            motivo = ui.select(MOTIVOS, label="Motivo").props(
                "outlined dense options-dense").classes("w-[280px]").mark(
                "motivo-nao-isento")  # fmt: skip
            ui.button("Salvar", on_click=salvar).props("flat dense").mark("salvar-nao-isento")


ORIGENS = {"": "não sei", "DIVIDENDO": "Dividendos", "JCP": "JCP"}


def _reembolsos(estado: Estado, lista: list[Provento],
                recarregar: Callable[[], Awaitable[None]]) -> None:  # fmt: skip
    """Reembolsos de BTC cuja origem o valor não identificou (ou que o usuário já informou): a
    origem pelo informe da empresa ou extrato da corretora prevalece (parecer do especialista)."""

    gravando = asyncio.Lock()  # trocar a origem depressa: grava na ordem das escolhas

    @clique.unico
    async def salvar(p: Provento, origem: str) -> None:
        try:
            async with gravando:
                await run.io_bound(informar_origem_reembolso, estado.banco, p.chave,
                                   origem or None, estado.agora())  # fmt: skip
        except CoirError as erro:
            ui.notify(f"Não gravado: {erro}", type="negative")
            return
        ui.notify("Origem gravada." if origem else "Origem informada apagada.", type="positive")
        await recarregar()

    def ao_mudar(p: Provento) -> Callable[[ValueChangeEventArguments], Awaitable[None]]:
        return lambda e: salvar(p, str(e.value or ""))

    with ui.column().classes("coir-folha w-full gap-2").mark("origens-reembolso"):
        ui.label("Origem dos reembolsos de BTC").classes("coir-titulo text-base")
        ui.label(
            "O reembolso que o tomador paga ao doador substitui um dividendo ou um JCP. Quando o "
            "valor não diz qual (sem o provento do dia nas tabelas, ou mais de uma conta que "
            "fecha), informe pelo informe de rendimentos da empresa ou pelo extrato da corretora. "
            "Os dois são isentos para o doador; a origem muda a ficha e o limite da Lei 15.270."
        ).classes("coir-subtitulo text-xs")
        for p in sorted(lista, key=lambda p: (p.data, p.codigo)):
            with ui.row().classes("items-center gap-3 w-full"):
                ui.label(f"{p.data:%d/%m/%Y} {p.codigo}").classes("coir-numero w-[180px]")
                ui.label(_r(p.liquido)).classes("coir-numero w-[110px] text-right")
                situacao = "informada" if p.reembolso_informado else "não identificada"
                ui.label(situacao).classes("coir-subtitulo text-xs w-[120px]")
                ui.select(ORIGENS, value=p.reembolso_de if p.reembolso_informado else "",
                          label="Origem", on_change=ao_mudar(p),
                          ).props("outlined dense options-dense").classes("w-[170px]").mark(
                    f"origem-{p.chave[:12]}")  # fmt: skip


def _creditos(estado: Estado, jcp: list[Provento],
              recarregar: Callable[[], Awaitable[None]]) -> None:  # fmt: skip
    """Data do crédito de cada JCP: a da B3 (a mais tarde entre a aprovação e a data com) ou a
    informada pelo usuário, que decide o ano da declaração (IN SRF 41/1998 art. 3º)."""

    gravando = asyncio.Lock()  # gravar e apagar depressa: na ordem dos cliques

    @clique.unico
    async def salvar(p: Provento, campo: ui.input, apagar: bool) -> None:
        try:
            texto = (campo.value or "").strip()
            dia = None if apagar else datetime.strptime(texto, "%d/%m/%Y").date()
        except ValueError:
            ui.notify("Data inválida: use dd/mm/aaaa.", type="warning")
            return
        try:
            async with gravando:
                await run.io_bound(informar_credito, estado.banco, p.chave, dia, estado.agora())
        except CoirError as erro:
            ui.notify(f"Não gravado: {erro}", type="negative")
            return
        ui.notify("Data do crédito gravada." if dia else "Data informada apagada.",
                  type="positive")  # fmt: skip
        await recarregar()

    def ao_salvar(p: Provento, campo: ui.input, apagar: bool = False
                  ) -> Callable[[], Awaitable[None]]:  # fmt: skip
        return lambda: salvar(p, campo, apagar)

    @clique.unico
    async def propor() -> None:
        ui.notify("Lendo as declarações entregues em _dirpf...", type="ongoing", timeout=2000)
        try:
            resultado = await run.io_bound(estado.propor_creditos_dirpf)
        except CoirError as erro:
            ui.notify(f"Não foi possível ler as declarações: {erro}", type="negative")
            return
        propostas, avisos = resultado
        for aviso in avisos:
            ui.notify(mascara.texto(aviso), type="warning", multi_line=True)
        if not propostas:
            pasta = estado.dados / "_dirpf"
            tem_pdf = pasta.is_dir() and any(pasta.glob("*.pdf"))
            motivo = ("Nenhum JCP pago no ano seguinte fecha com o JCP a receber (99.07) das "
                      "declarações: as datas atuais ficam como estão." if tem_pdf else
                      f"Nenhuma declaração em PDF em {pasta}. Salve lá o PDF da declaração "
                      "entregue (programa IRPF: Imprimir > Declaração) e clique de novo."
                      )  # fmt: skip
            with ui.dialog() as aviso, ui.card().classes("max-w-[560px]").mark("sem-propostas"):
                ui.label("Nada a propor pela DIRPF").classes("coir-titulo text-base")
                ui.label(mascara.texto(motivo)).classes("text-sm")
                ui.button("OK", on_click=aviso.close).props("flat").classes("self-end")
            aviso.open()
            return
        with ui.dialog() as janela, ui.card().classes("min-w-[560px]").mark("propostas-credito"):
            ui.label("Créditos propostos pela DIRPF entregue").classes("coir-titulo text-base")
            ui.label(
                "JCP a receber em 31/12 (Bens e Direitos 99.07) cuja soma fecha com os JCP pagos "
                "no ano seguinte pela mesma empresa: creditados no ano anterior. A data fica "
                "31/12 do ano do crédito (a declaração só diz o ano)."
            ).classes("coir-subtitulo text-xs")
            caixas = [
                (ui.checkbox(f"{x.pagamento:%d/%m/%Y} {x.codigo} {_r(x.liquido)} -> creditado em "
                             f"{x.credito.year}", value=True), x)
                for x in propostas
            ]  # fmt: skip

            @clique.unico
            async def confirmar() -> None:
                escolhidas = [x for caixa, x in caixas if caixa.value]
                try:
                    await run.io_bound(estado.confirmar_creditos, escolhidas)
                except CoirError as erro:
                    ui.notify(f"Não gravado: {erro}", type="negative")
                    return
                if not janela.is_deleted:
                    janela.close()
                ui.notify(f"{len(escolhidas)} data(s) de crédito gravada(s).", type="positive")
                await recarregar()

            with ui.row().classes("justify-end w-full"):
                ui.button("Cancelar", on_click=janela.close).props("flat")
                ui.button("Confirmar", on_click=confirmar).mark("confirmar-propostas")
        janela.open()

    with ui.column().classes("coir-folha w-full gap-2").mark("creditos-jcp"):
        with ui.row().classes("w-full items-center"):
            ui.label("Data do crédito do JCP").classes("coir-titulo text-base")
            ui.space()
            ui.button("Propor pela DIRPF", icon="auto_fix_high", on_click=propor).props(
                "flat dense").mark("propor-dirpf")  # fmt: skip
        ui.label(
            "O JCP é declarado no ano do crédito. A data vem do pacote público da B3 (aprovação) "
            "quando ele cobre o pagamento; sem ela, o COIR só percebe o crédito no ano anterior "
            "pela mudança de alíquota. Corrija pelo informe de rendimentos da empresa, ou use a "
            "DIRPF entregue (99.07) em _dirpf na pasta de dados."
        ).classes("coir-subtitulo text-xs")
        ordenados = sorted(jcp, key=lambda p: (p.data, p.codigo))
        atencao = [p for p in ordenados if not (p.credito_origem or "").startswith("B3")]
        pela_b3 = [p for p in ordenados if (p.credito_origem or "").startswith("B3")]
        if not atencao:
            ui.label("Todos os JCP do ano têm a data do crédito pela B3: nada a informar.",
                     ).classes("coir-positivo text-sm")  # fmt: skip
        for p in atencao:
            _linha_credito(p, ao_salvar)
        if pela_b3:
            titulo = f"Ver os {len(pela_b3)} JCP com a data da B3 (para corrigir algum)"
            with ui.expansion(titulo, icon="expand_more").props("dense").classes("w-full text-sm"):
                for p in pela_b3:
                    _linha_credito(p, ao_salvar)


def _linha_credito(p: Provento, ao_salvar: Callable[..., Callable[[], Awaitable[None]]]) -> None:
    with ui.row().classes("items-center gap-3 w-full"):
        ui.label(f"{p.data:%d/%m/%Y} {p.codigo}").classes("coir-numero w-[180px]")
        ui.label(_r(p.liquido)).classes("coir-numero w-[110px] text-right")
        origem = p.credito_origem or "sem data"
        ui.label(f"declarado em {p.ano_declaracao} · {origem}").classes(
            "coir-subtitulo text-xs w-[200px]")  # fmt: skip
        campo = ui.input("Creditado em", placeholder="dd/mm/aaaa",
                         value=f"{p.credito:%d/%m/%Y}" if p.credito else "",
                         ).props("outlined dense").classes("w-[150px]").mark(
            f"credito-{p.chave[:12]}")  # fmt: skip
        ui.button("Salvar", on_click=ao_salvar(p, campo)).props("flat dense").mark(
            f"salvar-credito-{p.chave[:12]}")  # fmt: skip
        if origem == "informada":
            ui.button("Limpar", on_click=ao_salvar(p, campo, apagar=True)).props(
                "flat dense")  # fmt: skip


def _conteudo(do_ano: list[Provento]) -> None:
    @ui.refreshable
    def cartoes(mes: tuple[int, int] | None = None) -> None:
        """Totais do ano, ou só do mês da barra clicada."""
        lista_mes = [p for p in do_ano if mes is None or (p.data.year, p.data.month) == mes]
        _cartoes(lista_mes)

    cartoes()
    _grafico_e_grade(do_ano, cartoes)


def _cartoes(do_ano: list[Provento]) -> None:
    with ui.row().classes("w-full items-stretch gap-3").mark("cartoes-proventos"):
        for tipo, rotulo in CARTOES:
            lista = [p for p in do_ano if p.tipo is tipo]
            if not lista and tipo not in (TipoProvento.DIVIDENDO, TipoProvento.JCP):
                continue
            with ui.column().classes("coir-folha gap-0 min-w-[190px] flex-1"):
                ui.label(rotulo).classes("coir-campo-rotulo")
                ui.label(_r(sum((p.liquido for p in lista), ZERO))).classes("coir-numero text-2xl")
                if tipo in COM_IRRF and lista:
                    irrf = sum((p.irrf for p in lista), ZERO)
                    ui.label(f"IRRF {_r(irrf)} (estimado)").classes("coir-subtitulo text-xs")
        a_receber = [p for p in do_ano if p.a_receber_em_31_12]
        if a_receber:
            with ui.column().classes("coir-folha gap-0 min-w-[190px] flex-1"):
                ui.label("JCP a receber em 31/12 (99.07)").classes("coir-campo-rotulo")
                ui.label(_r(sum((p.liquido for p in a_receber), ZERO))).classes(
                    "coir-numero text-2xl")  # fmt: skip


def _grafico_e_grade(do_ano: list[Provento], cartoes: ui.refreshable[..., None]) -> None:
    meses = sorted({(p.data.year, p.data.month) for p in do_ano})
    tipos = {p.tipo for p in do_ano}
    ui.echart(mascara.grafico({
        "animation": False,
        "grid": {"left": 70, "right": 20, "top": 40, "bottom": 30},
        "legend": {"top": 0, "textStyle": tema.texto_grafico()},
        "tooltip": {**tema.dica_grafico(), "trigger": "axis", ":valueFormatter":
                    "v => v.toLocaleString('pt-BR', {minimumFractionDigits: 2})"},
        "xAxis": {"type": "category", "axisLabel": tema.texto_grafico(),
                  "axisLine": {"lineStyle": tema.texto_grafico()},
                  "data": [f"{MESES[m - 1][:3]}/{a % 100:02d}" for a, m in meses]},
        "yAxis": {"type": "value", "axisLabel": {**tema.texto_grafico(), ":formatter":
                  "v => v.toLocaleString('pt-BR')"},
                  "splitLine": {"lineStyle": {":color": tema.cor_js("linha")}}},
        "series": [
            {"name": NOME_PROVENTO[tipo], "type": "bar", "stack": "total", "itemStyle": cor,
             "data": [float(sum((p.liquido for p in do_ano if p.tipo is tipo
                                 and (p.data.year, p.data.month) == am), ZERO))  # só desenho
                      for am in meses]}
            for tipo, cor in SERIES
            if tipo in tipos  # só as espécies do ano: a legenda não lista série vazia
        ],
    }), on_point_click=lambda e: filtrar(meses[e.data_index])).classes(
        "w-full h-[300px] coir-folha cursor-pointer").mark("grafico-proventos")  # fmt: skip

    def valores(mes: tuple[int, int] | None) -> list[tuple[Valor, ...]]:
        return [
            (p.data, p.codigo, NOME_PROVENTO[p.tipo], p.instituicao, p.quantidade, p.liquido,
             p.bruto, p.irrf, p.observacao)
            for p in sorted(do_ano, key=lambda p: (p.data, p.codigo))
            if mes is None or (p.data.year, p.data.month) == mes
        ]  # fmt: skip

    todos_os_meses = "Todos os meses do ano (clique numa barra para ver só aquele mês)"
    with ui.row().classes("items-center gap-3"):
        filtro = ui.label(todos_os_meses)
        filtro.classes("coir-subtitulo text-sm").mark("filtro-proventos")
        todos = ui.button("Ver o ano todo", icon="filter_alt_off", on_click=lambda: filtrar(None))
        todos.props("flat dense").set_visibility(False)
    grade = tabela.grade(COLUNAS, valores(None), altura="h-[480px]", pelo_conteudo=True)
    grade.mark("grade-proventos")

    def filtrar(mes: tuple[int, int] | None) -> None:
        cartoes.refresh(mes)
        tabela.atualizar(grade, COLUNAS, valores(mes))
        todos.set_visibility(mes is not None)
        filtro.set_text(todos_os_meses if mes is None
                        else f"Só {MESES[mes[1] - 1].lower()} de {mes[0]}")  # fmt: skip
