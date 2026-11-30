"""Tela 6 — Carteira e preço médio: a posição numa data (visão por titular, corretora ou conta)
e, ao escolher um ativo, a trilha do PM ao lado (cada passo com a regra e a nota de origem)."""

from collections.abc import Callable
from dataclasses import dataclass
from datetime import date

from nicegui import run, ui

from coir.domain.fiscal import ZERO, Movimento, Visao
from coir.erros import CoirError
from coir.reports.modelo import Coluna, TipoColuna, Valor, formatar
from coir.servicos import carteira, relatorios
from coir.servicos.estado import Estado
from coir.ui import mascara, tabela, tema

T = TipoColuna
VISOES = {Visao.TITULAR: "Titular (fiscal)", Visao.CORRETORA: "Corretora", Visao.CONTA: "Conta"}
AGRUPAMENTOS = {
    carteira.Agrupamento.ATIVO: "Ativo",
    carteira.Agrupamento.TIPO: "Tipo",
    carteira.Agrupamento.SETOR: "Setor",
    carteira.Agrupamento.CORRETORA: "Corretora",
}
COLUNAS_TRILHA = (
    Coluna("Data", T.DATA),
    Coluna("C/V"),
    Coluna("Qtd.", T.QUANTIDADE),
    Coluna("Valor", T.DINHEIRO),
    Coluna("Resultado", T.DINHEIRO),
    Coluna("Qtd. após", T.QUANTIDADE),
    Coluna("PM após", T.PM),
    Coluna("Regra"),
)


def _colunas(visao: Visao) -> tuple[Coluna, ...]:
    onde = {
        Visao.TITULAR: (),
        Visao.CORRETORA: (Coluna("Corretora"),),
        Visao.CONTA: (Coluna("Corretora"), Coluna("Conta")),
    }[visao]
    return (
        Coluna("Ativo"),
        Coluna("Tipo"),
        *onde,
        Coluna("Quantidade", T.QUANTIDADE),
        Coluna("PM", T.PM),
        Coluna("Custo", T.DINHEIRO),
    )


def _valores(linhas: list[carteira.LinhaPosicao], visao: Visao) -> list[tuple[Valor, ...]]:
    def onde(p: carteira.LinhaPosicao) -> tuple[Valor, ...]:
        if visao is Visao.TITULAR:
            return ()
        return (p.corretora,) if visao is Visao.CORRETORA else (p.corretora, p.numero_conta)

    return [(p.ticker, p.tipo, *onde(p), p.quantidade, p.pm, p.custo) for p in linhas]


def _total(linhas: list[carteira.LinhaPosicao], visao: Visao) -> tuple[Valor, ...]:
    # o termo em aberto ainda não está na carteira: fica fora do total, como fora do PM
    posicoes = [p for p in linhas if p.liquidacao is None]
    compradas = sum((p.custo for p in posicoes if p.custo > 0), ZERO)
    vazias = {Visao.TITULAR: 0, Visao.CORRETORA: 1, Visao.CONTA: 2}[visao]
    return (f"{len(posicoes)} posições", "", *([""] * vazias), None, None, compradas)


def _resumo(linhas: list[carteira.LinhaPosicao], ate: date) -> str:
    compras = sum(1 for p in linhas if p.liquidacao is not None and not p.venda_a_termo)
    vendas = sum(1 for p in linhas if p.venda_a_termo)
    texto = f"{len(linhas) - compras - vendas} posições em {ate:%d/%m/%Y}"
    if compras:
        texto += f" e {compras} compra{'s' if compras > 1 else ''} a termo a liquidar"
    if vendas:
        texto += f"; {vendas} venda{'s' if vendas > 1 else ''} a termo a liquidar"
    return texto


@dataclass
class _Escolha:
    data: date
    visao: Visao
    agrupar: carteira.Agrupamento = carteira.Agrupamento.ATIVO


def montar(estado: Estado, ao_mudar: Callable[[], object]) -> None:
    ui.label("Carteira e preço médio").classes("coir-titulo-pagina")
    ui.label(
        "A posição numa data e a trilha do preço médio de cada ativo. O PM fiscal é o da visão "
        "por titular: um custo médio por ativo, somando todas as corretoras e contas (IN RFB "
        "1.585/2015 art. 58). As visões por corretora e conta servem para conferir a custódia."
    ).classes("coir-subtitulo")
    escolha = _Escolha(estado.fim_do_ano(), Visao.TITULAR)

    with ui.row().classes("w-full items-center gap-3"):
        campo_data = (
            ui.input("Posição em", value=escolha.data.isoformat())
            .props("outlined dense type=date")
            .classes("w-[170px]")
            .mark("data-carteira")
        )
        ui.select(
            {v: r for v, r in VISOES.items()},
            value=Visao.TITULAR,
            label="Visão",
            on_change=lambda e: mudar("visao", Visao(e.value)),
        ).props("outlined dense options-dense").classes("w-[190px]").mark("visao")
        resumo = ui.label("").classes("coir-subtitulo text-sm")
        botao_exportar = (
            ui.button("Exportar esta posição", icon="download")
            .props("flat")
            .mark("exportar-carteira")
        )
    campo_data.on_value_change(lambda e: mudar("data", e.value))

    async def exportar() -> None:
        if estado.titular is None:
            return
        pasta = estado.dados / "relatorios" / "carteira"
        botao_exportar.set_enabled(False)
        try:
            arquivos = await run.io_bound(
                relatorios.exportar_carteira, estado.banco, estado.refs, estado.fiscais,
                estado.titular, escolha.data, escolha.visao, estado.agora(), pasta,
            )  # fmt: skip
        except (CoirError, OSError) as erro:
            ui.notify(f"Exportação não feita: {erro}", type="negative", multi_line=True)
            return
        finally:
            if not botao_exportar.is_deleted:  # a tela pode ter sido refeita durante a exportação
                botao_exportar.set_enabled(True)
        if arquivos:
            ui.notify(f"Posição de {escolha.data:%d/%m/%Y} exportada: {len(arquivos)} arquivo(s) "
                      f"em {pasta}", type="positive", multi_line=True)  # fmt: skip

    botao_exportar.on_click(exportar)

    with ui.row().classes("w-full items-center gap-3"):
        ui.label("Distribuição pelo custo").classes("coir-titulo text-base")
        ui.toggle(
            AGRUPAMENTOS, value=escolha.agrupar, on_change=lambda e: mudar("agrupar", e.value)
        ).props("dense no-caps").mark("agrupar-distribuicao")
    rosca = ui.column().classes("w-full gap-1")

    with ui.row().classes("w-full items-start gap-4"):
        lista = ui.column().classes("min-w-[440px] flex-[0.8] gap-2")
        lado = ui.column().classes("min-w-[520px] flex-[1.2] gap-2")
    linhas: list[carteira.LinhaPosicao] = []
    aberta: list[carteira.LinhaPosicao] = []  # a última posição clicada (trilha do PM)

    async def carregar() -> None:
        ate, visao = escolha.data, escolha.visao
        if lista.is_deleted:
            return
        lista.clear()
        with lista:
            ui.spinner(size="lg")
        try:
            resultado = await run.io_bound(estado.carteira, ate, visao)
            termos = await run.io_bound(estado.termos, ate)
        except CoirError as erro:
            if lista.is_deleted or (ate, visao) != (escolha.data, escolha.visao):
                return
            lista.clear()
            with lista:
                ui.label(f"Não foi possível calcular a carteira: {erro}").classes("coir-negativo")
            return
        if resultado is None or lista.is_deleted:
            return  # a tela foi refeita (titular, ano) ou fechada durante o cálculo
        if (ate, visao) != (escolha.data, escolha.visao):
            return  # data ou visão trocada durante o cálculo: vale a carga da escolha atual
        posicoes, contas = resultado
        linhas[:] = carteira.posicoes(posicoes, contas, estado.titular, termos or (), visao)
        lista.clear()
        with lista:
            if not linhas:
                ui.label("Nenhuma posição aberta nesta data.").classes("coir-vazio w-full")
            else:
                tabela.grade(
                    _colunas(visao),
                    _valores(linhas, visao),
                    chaves=list(range(len(linhas))),
                    total=_total(linhas, visao),
                    altura="h-[620px]",
                    ao_clicar=lambda i: abrir(int(str(i))),
                ).mark("grade-carteira")
        resumo.set_text(_resumo(linhas, ate))
        lado.clear()
        with lado:
            ui.label("Escolha um ativo para ver a trilha do preço médio.").classes(
                "coir-vazio w-full"
            )

    async def carregar_rosca() -> None:
        """A rosca segue a data da tela; por ativo, tipo e setor usa o custo fiscal (visão por
        titular), por corretora o custo de cada corretora."""
        ate, agrupar = escolha.data, escolha.agrupar
        visao = Visao.CORRETORA if agrupar is carteira.Agrupamento.CORRETORA else Visao.TITULAR
        linhas_rosca: list[carteira.LinhaPosicao] = []
        setores: dict[str, str] = {}
        try:
            resultado = await run.io_bound(estado.carteira, ate, visao)
            termos = await run.io_bound(estado.termos, ate)
            if resultado is not None:
                posicoes, contas = resultado
                linhas_rosca = carteira.posicoes(posicoes, contas, estado.titular, termos or (),
                                                 visao)  # fmt: skip
                if agrupar is carteira.Agrupamento.SETOR:
                    tickers = carteira.tickers_com_setor(linhas_rosca)
                    setores = await run.io_bound(estado.setores, tickers) or {}
        except CoirError:
            # a grade, carregada junto, mostra o motivo; a rosca não fica com a escolha anterior
            if not rosca.is_deleted and (ate, agrupar) == (escolha.data, escolha.agrupar):
                rosca.clear()
                with rosca:
                    ui.label("Não foi possível calcular a distribuição.").classes("coir-vazio")
            return
        if resultado is None or rosca.is_deleted:
            return  # a tela foi refeita (titular, ano) ou fechada durante o cálculo
        if (ate, agrupar) != (escolha.data, escolha.agrupar):
            return  # data ou agrupamento trocado durante o cálculo
        rosca.clear()
        with rosca:
            _rosca(carteira.distribuicao(linhas_rosca, agrupar, setores=setores), agrupar)

    async def abrir(indice: int) -> None:
        p = linhas[indice]
        ate, visao = escolha.data, escolha.visao
        aberta[:] = [p]
        if p.liquidacao is not None:
            lado.clear()
            with lado:
                _termo(p)
            return
        movs = await run.io_bound(estado.movimentos, ate, visao)
        mapa = await run.io_bound(estado.notas_das_operacoes)
        if movs is None or mapa is None or lado.is_deleted:
            return
        if (ate, visao) != (escolha.data, escolha.visao) or aberta[0] is not p:
            return  # outra data, visão ou posição escolhida durante o cálculo
        passos = carteira.trilha(movs, estado.titular, p, ate)
        lado.clear()
        with lado:
            _trilha(p, passos, mapa)

    def mudar(chave: str, valor: object) -> None:
        if chave == "agrupar":
            escolha.agrupar = carteira.Agrupamento(str(valor))
            ui.timer(0.01, carregar_rosca, once=True)
            return
        if chave == "data":
            try:
                dia = date.fromisoformat(str(valor))
            except ValueError:
                return
            if not relatorios.ANO_MINIMO <= dia.year <= relatorios.ANO_MAXIMO:  # ex.: ano 1
                ui.notify(f"Data fora do intervalo: use um ano entre {relatorios.ANO_MINIMO} e "
                          f"{relatorios.ANO_MAXIMO}.", type="warning")  # fmt: skip
                return
            escolha.data = dia
        else:
            escolha.visao = Visao(str(valor))
        ui.timer(0.01, carregar, once=True)
        if chave == "data":
            ui.timer(0.02, carregar_rosca, once=True)

    ui.timer(0.01, carregar, once=True)
    ui.timer(0.02, carregar_rosca, once=True)


def _rosca(d: carteira.Distribuicao, agrupar: carteira.Agrupamento) -> None:
    """Rosca do custo de aquisição, com o total no centro e o percentual de cada fatia na
    legenda (percentual fica à mostra com o olho; o R$ do centro e da dica, não)."""
    if not d.fatias:
        ui.label("Nenhuma posição comprada nesta data.").classes("coir-vazio w-full")
    else:
        ui.echart(mascara.grafico({
            "animation": False,
            "color": list(tema.CORES_GRAFICO),
            # cores do tema que a janela mostra (tema.cor_js): o total com a tinta do texto
            "title": {"text": mascara.dinheiro(d.total), "subtext": "custo total em R$",
                      "left": "24%", "top": "middle", "textAlign": "center",
                      "textStyle": {":color": tema.cor_js("tinta"), "fontSize": 15},
                      "subtextStyle": {**tema.texto_grafico(), "fontSize": 11}},
            "tooltip": {**tema.dica_grafico(), "trigger": "item", ":valueFormatter":
                        "v => 'R$ ' + v.toLocaleString('pt-BR', {minimumFractionDigits: 2, "
                        "maximumFractionDigits: 2})"},
            "legend": {"type": "scroll", "orient": "vertical", "left": "50%", "top": "middle",
                       "textStyle": tema.texto_grafico(), "pageTextStyle": tema.texto_grafico(),
                       ":pageIconColor": tema.cor_js("caneta"),
                       ":pageIconInactiveColor": tema.cor_js("linha")},
            "series": [{"name": "Custo", "type": "pie", "radius": ["50%", "78%"],
                        "center": ["25%", "50%"], "label": {"show": False},
                        # a borda da cor do fundo separa as fatias vizinhas nos dois temas
                        "itemStyle": {":borderColor": tema.cor_js("superficie"),
                                      "borderWidth": 1},
                        "data": [{"name": f"{f.nome}  {formatar(f.fracao, T.PERCENTUAL)}",
                                  "value": float(f.custo)}  # só para desenhar
                                 for f in d.fatias]}],
        })).classes("w-full h-[280px] coir-folha").mark("grafico-distribuicao")  # fmt: skip
    notas = ["Pelo custo de aquisição, o mesmo da grade (sem cotação de mercado)."]
    if agrupar is carteira.Agrupamento.CORRETORA:
        notas.append(
            "Por corretora vale o custo médio de cada uma (visão Corretora); a soma pode diferir "
            "do custo fiscal, que é um só por ativo."
        )
    if agrupar is carteira.Agrupamento.SETOR:
        notas.append(
            "Ação e unit pelo setor de atividade da companhia no cadastro da CVM (dados abertos), "
            "em grupos do COIR; fundos, ETF, BDR, opções e direitos entram pelo tipo."
        )
        if n := d.sem_setor:
            quais, ficam = ("ação ou unit", "fica") if n == 1 else ("ações ou units", "ficam")
            notas.append(f"{n} {quais} sem setor encontrado no cadastro da CVM: {ficam} em "
                         f"\"{carteira.SEM_SETOR}\".")  # fmt: skip
    fora = [
        f"{n} {um if n == 1 else varios}"
        for n, um, varios in (
            (d.vendidas, "posição vendida", "posições vendidas"),
            (d.termos, "termo a liquidar", "termos a liquidar"),
            (d.custo_zero, "posição com custo zero", "posições com custo zero"),
        )
        if n
    ]
    if fora:
        juntas = fora[0] if len(fora) == 1 else f"{', '.join(fora[:-1])} e {fora[-1]}"
        notas.append(f"Fora do gráfico: {juntas}.")
    ui.label(" ".join(notas)).classes("coir-subtitulo text-xs").mark("nota-distribuicao")


def _venda_a_termo(p: carteira.LinhaPosicao, onde: str) -> None:
    """Venda a termo em aberto: as ações continuam na carteira até a entrega, na liquidação."""
    with ui.row().classes("items-baseline gap-3"):
        ui.label(f"Venda a termo: {p.ticker}").classes("coir-titulo text-lg")
        if onde:
            ui.label(onde).classes("coir-subtitulo text-sm")
    ui.label(
        f"{formatar(p.quantidade, T.QUANTIDADE)} ações · preço a termo sem custos "
        f"{formatar(p.pm, T.PM)} · valor {mascara.dinheiro(p.custo)}"
    ).classes("coir-numero")
    assert p.liquidacao is not None
    ui.label(
        f"Ações comprometidas com a venda a termo: continuam na carteira e no preço médio até "
        f"{p.liquidacao:%d/%m/%Y}, data da liquidação (pregão + prazo do contrato). Nesse dia "
        "saem pelo preço médio, e o ganho entra na apuração do mês, sem isenção (IN RFB "
        "1.585/2015 art. 59 §2º IV e art. 62). Se o contrato foi liquidado antes do vencimento, "
        "o COIR ainda não sabe: a data usada é a do vencimento."
    ).classes("coir-subtitulo").mark("venda-a-termo-aberta")
    if p.nota is not None:
        nota = p.nota
        ui.button("Abrir a nota da venda", icon="description",
                  on_click=lambda: ui.navigate.to(f"/notas/{nota}")).props("flat")  # fmt: skip


def _termo(p: carteira.LinhaPosicao) -> None:
    """Compra a termo em aberto: ainda não tem trilha, porque só entra no PM na liquidação."""
    onde = " · ".join(x for x in (p.corretora, p.numero_conta and f"conta {p.numero_conta}") if x)
    if p.venda_a_termo:
        _venda_a_termo(p, onde)
        return
    with ui.row().classes("items-baseline gap-3"):
        ui.label(f"Compra a termo: {p.ticker}").classes("coir-titulo text-lg")
        if onde:
            ui.label(onde).classes("coir-subtitulo text-sm")
    ui.label(
        f"{formatar(p.quantidade, T.QUANTIDADE)} ações · preço a termo com custos "
        f"{formatar(p.pm, T.PM)} · custo {mascara.dinheiro(p.custo)}"
    ).classes("coir-numero")
    assert p.liquidacao is not None
    ui.label(
        f"Ainda não estão na carteira nem no preço médio. Entram em {p.liquidacao:%d/%m/%Y}, data "
        "da liquidação (pregão + prazo do contrato), pelo preço a termo mais os custos da nota de "
        "compra; a partir daí aparecem na trilha do ativo (IN RFB 1.585/2015 art. 62)."
    ).classes("coir-subtitulo")
    if p.nota is not None:
        nota = p.nota
        ui.button("Abrir a nota da compra", icon="description",
                  on_click=lambda: ui.navigate.to(f"/notas/{nota}")).props("flat")  # fmt: skip


# parecer do especialista de 16/11/2026: não há norma de "preço médio de venda"; a ordem dos
# negócios é o único critério de ordem escrito (IN RFB 1.585/2015 art. 65 §3º)
NOTA_ORDEM_DOS_NEGOCIOS = (
    "Vendas no mesmo pregão que passam de zero: vale a ordem dos negócios da nota. As primeiras "
    "vendas zeram a posição pelo preço médio de compra, e o que vem depois abre uma venda a "
    "descoberto pelo preço de cada negócio. A corretora costuma mostrar a média das vendas do "
    "dia; por isso o resultado de cada parte pode diferir do dela, mas a soma é a mesma."
)


def _trilha(p: carteira.LinhaPosicao, passos: list[Movimento], mapa: dict[int, int]) -> None:
    onde = " · ".join(x for x in (p.corretora, p.numero_conta and f"conta {p.numero_conta}") if x)
    with ui.row().classes("items-baseline gap-3"):
        ui.label(f"Trilha do PM: {p.ticker}").classes("coir-titulo text-lg")
        if onde:
            ui.label(onde).classes("coir-subtitulo text-sm")
    ui.label(
        f"Posição: {formatar(p.quantidade, T.QUANTIDADE)} · PM {formatar(p.pm, T.PM)} · "
        f"custo {mascara.dinheiro(p.custo)}"
    ).classes("coir-numero")
    valores: list[tuple[Valor, ...]] = [
        (
            m.data,
            m.cv or "",
            m.quantidade,
            m.valor,
            m.resultado or None,
            m.quantidade_apos,
            m.pm_apos,
            m.regra,
        )
        for m in passos
    ]
    notas = [carteira.nota_de(m.origem, mapa) for m in passos]
    tabela.grade(
        COLUNAS_TRILHA,
        valores,
        chaves=notas,
        altura="h-[560px]",
        pelo_conteudo=True,
        ao_clicar=lambda n: n is not None and ui.navigate.to(f"/notas/{n}"),
    ).mark("trilha")
    ui.label("Clique num passo para abrir a nota de origem (eventos não têm nota).").classes(
        "coir-subtitulo text-xs"
    )
    ui.label(NOTA_ORDEM_DOS_NEGOCIOS).classes("coir-subtitulo text-xs").mark("nota-ordem-negocios")
