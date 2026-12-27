"""Tela 2 — Painel do ano do titular: a DARF da vez, as pendências, o resultado mês a mês por
categoria (gráfico) e os números do ano, com atalhos para importar e exportar."""

import asyncio
import logging
from collections.abc import Callable
from decimal import Decimal

from nicegui import run, ui
from nicegui.events import GenericEventArguments

from coir.domain.fiscal import Apuracao, Categoria, MesApurado
from coir.erros import CoirError
from coir.reports.fiscais import MESES
from coir.servicos import atualizacao, darf, painel, versao
from coir.servicos.estado import Estado, Pendencia
from coir.ui import mascara, ocupado, preferencias, tema

log = logging.getLogger(__name__)

# cores do tema que a janela mostra (tema.cor_js): no escuro, as versões claras de cada uma
SERIES: tuple[tuple[str, dict[str, object], Callable[[painel.MesEvolucao], Decimal]], ...] = (
    ("Comum", {":color": tema.cor_js("caneta")}, lambda x: x.comum),
    # o azul do comum, mais apagado: também é ganho de ações, só que isento (no escuro, menos
    # transparente, para não sumir no fundo)
    ("Isento", {":color": tema.cor_js("caneta"), ":opacity": tema.numero_js(0.65, 0.6)},
     lambda x: x.isento),
    ("Day trade", {":color": tema.cor_js("carimbo")}, lambda x: x.day_trade),
    ("FII", {":color": tema.cor_js("positivo")}, lambda x: x.fii),
)  # fmt: skip


def _r(valor: Decimal) -> str:
    return mascara.dinheiro(valor)


def _cartao(titulo: str) -> ui.column:
    with ui.column().classes("coir-folha gap-2 min-w-[300px] flex-1") as cartao:
        ui.label(titulo).classes("coir-campo-rotulo")
    return cartao


def montar(estado: Estado, ao_mudar: Callable[[], object]) -> None:
    nome = next((t.nome for t in estado.titulares() if t.id == estado.titular), "")
    ui.label(f"Painel de {estado.ano}").classes("coir-titulo-pagina")
    ui.label(nome).classes("coir-subtitulo")
    if estado.migracao is not None:
        m = estado.migracao
        copia = f" Cópia de antes: {m.backup}." if m.backup else ""
        with ui.row().classes("w-full items-center gap-2").mark("aviso-migracao"):
            ui.icon("upgrade").classes("coir-positivo")
            ui.label(f"Banco atualizado para esta versão do COIR (revisão {m.de} → {m.para})."
                     f"{copia}").classes("text-sm")  # fmt: skip
    aviso = ui.row().classes("w-full items-center gap-3").mark("aviso-tabelas-novas")
    corpo = ui.column().classes("w-full gap-4")

    async def tabelas_novas() -> None:
        """Opção "ao abrir" da tela Atualizações: uma consulta por execução do app; erro de rede
        vai só para o registro (o botão daquela tela mostra o motivo)."""
        modo = preferencias.ao_abrir()
        if modo is preferencias.AoAbrir.NADA:
            return
        if not estado.verificado:
            try:
                await run.io_bound(estado.verificar_tabelas)
            except CoirError as erro:
                log.info("verificação das tabelas ao abrir sem resposta: %s", erro)
        agora_sabe = not estado.versao_verificada
        if agora_sabe:
            try:
                await run.io_bound(estado.verificar_versao)
            except CoirError as erro:  # sem rede: o botão da tela Atualizações mostra o motivo
                log.info("verificação de versão nova sem resposta: %s", erro)
        if aviso.is_deleted:
            return  # a tela foi refeita (titular, ano) ou fechada durante a consulta
        if agora_sabe:
            ao_mudar()  # o sino conta (ou deixa de contar) a versão
        if estado.versao_nova is not None:
            _aviso_versao(aviso, estado.versao_nova)
        if estado.remoto is None or not atualizacao.mais_novo(estado.dados, estado.remoto):
            return
        nova = f"{estado.remoto.data:%d/%m/%Y}"
        trocou = modo is preferencias.AoAbrir.ATUALIZAR and await trocar_tabelas()
        if aviso.is_deleted:
            return
        with aviso:
            if trocou:
                ui.label(f"Tabelas da CVM e do Banco Central atualizadas ({nova}).").classes(
                    "coir-positivo text-sm").mark("tabelas-atualizadas")  # fmt: skip
            else:
                ui.label(f"Há tabelas de referência novas ({nova}).").classes(
                    "coir-carimbo text-sm")  # fmt: skip
                ui.button("Ver em Atualizações", on_click=lambda: ui.navigate.to(
                    "/atualizacoes")).props("flat dense")  # fmt: skip

    async def trocar_tabelas() -> bool:
        """Baixa as tabelas novas sem segurar a janela, passa a usá-las e refaz o Painel. Uma vez
        por execução: se não der, valem as de antes e fica o aviso com o botão."""
        if estado.trocou_tabelas:
            return False
        estado.trocou_tabelas = True
        try:
            try:
                with estado.segundo_plano.tarefa("Baixando as tabelas da CVM e do Banco Central"):
                    await run.io_bound(estado.baixar_tabelas)
            except asyncio.CancelledError:  # saiu do Painel: fica para a próxima visita
                estado.trocou_tabelas = False
                raise
            with ocupado.processando("Atualizando as tabelas e refazendo os cálculos"):
                await run.io_bound(estado.usar_tabelas)
        except (CoirError, OSError) as erro:
            log.warning("tabelas não atualizadas ao abrir: %s", erro)
            return False
        ao_mudar()
        if not corpo.is_deleted:
            await carregar()
        return True

    async def carregar() -> None:
        corpo.clear()
        with corpo:
            espera = ui.spinner(size="lg")
        try:
            apuracao = await run.io_bound(estado.apuracao, estado.fim_do_ano())
            darfs = await run.io_bound(estado.darfs)
            todas = await run.io_bound(estado.darfs_todos_os_anos)
            pendencias = await run.io_bound(estado.pendencias)
        except CoirError as erro:
            if espera.is_deleted:
                return
            corpo.clear()
            with corpo:
                ui.label(f"Não foi possível apurar: {erro}").classes("coir-negativo")
            return
        if espera.is_deleted:
            return  # a tela foi refeita (titular, ano) ou fechada durante o cálculo
        espera.delete()
        with corpo:
            _conteudo(estado, apuracao, darfs, todas, pendencias, ao_mudar)

    ui.timer(0.01, carregar, once=True)
    ui.timer(0.05, tabelas_novas, once=True)


def _aviso_versao(aviso: ui.row, nova: versao.VersaoRemota) -> None:
    with aviso:
        ui.label(f"Há uma versão nova do COIR: {nova.versao}.").classes("coir-carimbo text-sm")
        mudou = ui.link("Ver o que mudou", nova.novidades, new_tab=True)
        mudou.classes("text-sm").mark("versao-novidades")
        atualizar = ui.link("Como atualizar sem perder os dados", nova.como_atualizar, new_tab=True)
        atualizar.classes("text-sm").mark("versao-como-atualizar")


def _conteudo(
    estado: Estado,
    apuracao: Apuracao,
    darfs: list[darf.LinhaDarf],
    todas: list[darf.LinhaDarf],
    pendencias: list[Pendencia],
    ao_mudar: Callable[[], object],
) -> None:
    """`darfs`: as do ano escolhido (números); `todas`: as de todos os anos (pendências)."""

    def ir_para(linha: darf.LinhaDarf | None) -> None:
        """Abre a tela de DARF no ano da competência (a atrasada pode ser de outro ano)."""
        if linha is not None and linha.ano != estado.ano:
            estado.ano = linha.ano
            ao_mudar()
        estado.darf_escolhida = (linha.ano, linha.mes) if linha else None
        ui.navigate.to("/darf")

    def abrir_item(p: Pendencia) -> Callable[[], None]:
        """Abre a tela da pendência no ano dela (pode não ser o escolhido)."""

        def abrir() -> None:
            estado.darf_escolhida = p.darf
            if p.ano is not None and p.ano != estado.ano:
                estado.ano = p.ano
                ao_mudar()
            ui.navigate.to(p.rota)

        return abrir

    def abrir_mes(ano: int, mes: int) -> None:
        """Abre a memória de cálculo do mês (no gráfico desde o início, pode ser de outro ano)."""
        estado.apuracao_escolhida = (ano, mes)
        if ano != estado.ano:
            estado.ano = ano
            ao_mudar()
        ui.navigate.to("/apuracao")

    meses = [m for m in apuracao.meses if m.titular == estado.titular and m.ano == estado.ano]
    atrasadas = [x for x in todas if x.situacao is darf.Situacao.EM_ATRASO]
    with ui.row().classes("w-full items-stretch gap-4"):
        with _cartao("DARF da vez").mark("cartao-darf"):
            vez = painel.da_vez(todas)
            if vez is None:
                ui.label("Nada a pagar.").classes("coir-titulo text-xl")
            else:
                classe = "coir-negativo" if vez in atrasadas else "coir-carimbo"
                ui.label(_r(vez.total)).classes(f"coir-numero text-3xl {classe}")
                vence = f"{vez.vencimento:%d/%m/%Y}" if vez.vencimento else ""
                juros = " (com multa e juros até hoje)" if vez.multa and vez.multa.valor else ""
                ui.label(
                    f"Competência {vez.mes:02d}/{vez.ano} · vence {vence} · "
                    f"{vez.situacao.value}{juros}"
                ).classes("text-sm")
            ui.button(
                "Ver esta DARF" if vez else "Ver as DARFs",
                icon="request_quote",
                on_click=lambda: ir_para(vez),
            ).props("flat dense").mark("ver-darf")
        with _cartao("Pendências").mark("cartao-pendencias"):
            if not pendencias:
                ui.label("Nenhuma pendência.").classes("coir-positivo")
            for p in pendencias:  # as mesmas do sino do topo, de todos os anos
                with ui.row().classes("items-center gap-2 no-wrap"):
                    ui.icon("error_outline", size="18px").classes("coir-carimbo")
                    ui.label(p.rotulo).classes(
                        "text-sm cursor-pointer underline").on("click", abrir_item(p))  # fmt: skip
        with _cartao("Atalhos"):
            ui.button(
                "Importar notas", icon="upload_file", on_click=lambda: ui.navigate.to("/importar")
            ).props("outline")
            ui.button(
                "Exportar relatórios",
                icon="description",
                on_click=lambda: ui.navigate.to("/relatorios"),
            ).props("outline")
    if not meses:
        ui.label("Nada apurado neste ano: importe as notas.").classes("coir-vazio w-full")
        return
    _numeros(painel.resumo(meses, darfs), MESES[meses[-1].mes - 1].lower())
    _grafico([m for m in apuracao.meses if m.titular == estado.titular], meses[-1].ano,
             abrir_mes)  # fmt: skip


def _numeros(r: painel.ResumoAno, ultimo_mes: str) -> None:
    curtas = {Categoria.COMUM: "comum", Categoria.DAY_TRADE: "DT", Categoria.FII: "FII"}
    with ui.row().classes("w-full gap-8 coir-folha").mark("numeros-ano"):
        for rotulo, valor in (
            ("Resultado do ano, antes da compensação (sem o isento)",
             " · ".join(f"{curtas[c]} {_r(v)}" for c, v in r.resultado.items())),
            ("Imposto devido no ano (depois do IRRF)", _r(r.imposto_devido)),
            ("DARFs pagas", f"{r.darfs_pagas} de {r.darfs_emitidas}"),
            (f"Prejuízo a compensar em {ultimo_mes}",
             " · ".join(f"{curtas[c]} {_r(v)}" for c, v in r.prejuizo_a_compensar.items())),
        ):  # fmt: skip
            with ui.column().classes("gap-0"):
                ui.label(valor).classes("coir-numero text-lg")
                ui.label(rotulo).classes("coir-campo-rotulo")


PERIODOS = {"ano": "Ano escolhido", "inicio": "Desde o início"}


def _grafico(todos: list[MesApurado], ano: int, abrir_mes: Callable[[int, int], None]) -> None:
    """Resultado realizado mês a mês (barras empilhadas por categoria, com o isento à parte) e a
    linha do acumulado do período; a legenda liga e desliga cada série. Clicar num mês abre a
    apuração dele."""
    with ui.row().classes("w-full items-center gap-3"):
        ui.label("Resultado realizado mês a mês e acumulado").classes("coir-titulo text-base")
        periodo = ui.toggle(PERIODOS, value="ano").props("dense no-caps").mark("periodo-resultado")
    area = ui.column().classes("w-full gap-1")

    def desenhar() -> None:
        do_ano = periodo.value == "ano"
        meses = [m for m in todos if m.ano == ano] if do_ano else todos
        area.clear()
        with area:
            _barras(painel.evolucao(meses), do_ano, abrir_mes)
            ui.label(
                "Resultado apurado de cada mês, antes da compensação de prejuízos: o tributável "
                "por categoria e, à parte, o ganho isento (ações até o limite e PME). A linha soma "
                "os meses do período. Clique num mês para ver a apuração dele."
            ).classes("coir-subtitulo text-xs")

    periodo.on_value_change(lambda _: desenhar())
    desenhar()


# A coluna inteira do mês, até o nome dele no eixo (24 px abaixo): o clique do próprio gráfico só
# vale em cima da barra ou do ponto, e o mês sem resultado não tem barra.
MES_CLICADO = """(e) => {
    const grafico = getElement(%d).chart, x = e.offsetX, y = e.offsetY;
    if (grafico.containPixel('grid', [x, y]) || grafico.containPixel('grid', [x, y - 24]))
        emit(grafico.convertFromPixel({xAxisIndex: 0}, x));
}"""


def _barras(
    evolucao: list[painel.MesEvolucao], do_ano: bool, abrir_mes: Callable[[int, int], None]
) -> None:
    def clicar(e: GenericEventArguments) -> None:
        mes = evolucao[int(e.args)]
        abrir_mes(mes.ano, mes.mes)

    curto = [(MESES[x.mes - 1][:3], x.ano % 100) for x in evolucao]
    rotulos = [mes if do_ano else f"{mes.lower()}/{ano:02d}" for mes, ano in curto]
    barras = [
        {"name": nome, "type": "bar", "stack": "mes", "itemStyle": estilo,
         "data": [float(valor(x)) for x in evolucao]}  # só para desenhar
        for nome, estilo, valor in SERIES
    ]  # fmt: skip
    linha = {"name": "Acumulado", "type": "line", "symbol": "circle", "symbolSize": 5,
             "showSymbol": do_ano, "itemStyle": {":color": tema.cor_js("eixo")},
             "lineStyle": {"width": 2}, "data": [float(x.acumulado) for x in evolucao]}  # fmt: skip
    grafico = ui.echart(mascara.grafico({
        "animation": False,
        "grid": {"left": 80, "right": 20, "top": 40, "bottom": 30},
        "legend": {"top": 0, "textStyle": tema.texto_grafico()},
        "tooltip": {**tema.dica_grafico(), "trigger": "axis", ":valueFormatter":
                    "v => v.toLocaleString('pt-BR', {minimumFractionDigits: 2, "
                    "maximumFractionDigits: 2})"},
        "xAxis": {"type": "category", "data": rotulos, "axisLabel": tema.texto_grafico(),
                  "axisLine": {"lineStyle": tema.texto_grafico()}},
        "yAxis": {"type": "value", "axisLabel": {**tema.texto_grafico(), ":formatter":
                  "v => v.toLocaleString('pt-BR')"},
                  "splitLine": {"lineStyle": {":color": tema.cor_js("linha")}}},
        "series": [*barras, linha],
    })).classes("w-full h-[360px] coir-folha").mark("grafico-resultado")  # fmt: skip
    grafico.on("click", clicar, js_handler=MES_CLICADO % grafico.id)
