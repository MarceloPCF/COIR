"""Tela Resultados: quanto cada ativo deu em cada mês, onde o usuário ganha e onde perde, e quanto
rendeu cada mercadoria de futuro e cada etiqueta de estratégia, em abas com os mesmos filtros;
clicar num valor abre as operações que o formam. O resumo do mês (``resumo_mes``) não os usa."""

from collections.abc import Callable
from dataclasses import dataclass
from decimal import Decimal
from typing import Any

from nicegui import run, ui
from nicegui.events import ValueChangeEventArguments

from coir.domain.fiscal import ZERO
from coir.domain.formato import quantos
from coir.erros import CoirError
from coir.reports.fiscais import MESES
from coir.reports.modelo import Coluna, TipoColuna, Valor, formatar
from coir.servicos import resultados as servico
from coir.servicos.carteira import nota_de
from coir.servicos.estado import Estado
from coir.servicos.etiquetas import A_DEFINIR, SEM_ETIQUETA
from coir.servicos.resultados import Encerramento, Parte, Resultados
from coir.servicos.resumo_mes import ResumoMes
from coir.ui import mascara, numeros, tabela, tema
from coir.ui.telas import resumo_mes

T = TipoColuna
SOMADAS, SEPARADAS = "", "separadas"
SELOS = {"Day trade": "DT", "FII": "FII", servico.FORA: "fora"}  # a comum vai sem selo
PENDENTE = "pendente"
LIMITE_CENTAVOS = Decimal(10_000)  # daí em diante, e com mais de 12 colunas, só reais inteiros
COLUNAS_OPERACOES = (
    Coluna("Data", T.DATA),
    Coluna("Ativo"),
    Coluna("Categoria"),
    Coluna("Corretora"),
    Coluna("Qtd.", T.QUANTIDADE),
    Coluna("Resultado", T.DINHEIRO),
)
COLUNAS_FUTUROS = (
    Coluna("Mercadoria"),
    Coluna("Contrato"),
    Coluna("Day trade", T.DINHEIRO),
    Coluna("Comum", T.DINHEIRO),
    Coluna("Custos do encerramento", T.DINHEIRO),
    Coluna("Resultado", T.DINHEIRO),
)
COLUNAS_ETIQUETAS = (
    Coluna("Etiqueta"),
    Coluna("Ganhos", T.DINHEIRO),
    Coluna("Perdas", T.DINHEIRO),
    Coluna("Resultado", T.DINHEIRO),
    Coluna("Operações", T.INTEIRO),
    Coluna("Com lucro", T.PERCENTUAL),
)
COLUNAS_MAIORES = (
    Coluna("Ativo"),
    Coluna("Operações", T.INTEIRO),
    Coluna("Resultado", T.DINHEIRO),
)
# o código do ativo e, separado por categoria, o selo dela ao lado
NOME_COM_SELO = """p => {
    const e = document.createElement('span'), selo = p.data.selo;
    e.textContent = selo ? p.value.slice(0, -selo.length - 1) : p.value;
    if (selo) {
        const s = document.createElement('span');
        s.className = 'coir-selo-mini'; s.textContent = selo; e.append(' ', s);
    }
    return e;
}"""


@dataclass
class _Escolha:
    """Os filtros valem para todas as abas, menos o resumo."""

    todos_os_anos: bool = False
    corretora: str = ""
    categoria: str = SOMADAS  # ou SEPARADAS, ou o nome de uma categoria
    mercado: str = ""
    por_empresa: bool = False
    aba: str = "ativo"  # continua a mesma ao trocar o período

    def filtrar(self, itens: tuple[Encerramento, ...]) -> list[Encerramento]:
        categoria = "" if self.categoria == SEPARADAS else self.categoria
        return servico.filtrar(itens, self.corretora, categoria, self.mercado)

    @property
    def filtrada(self) -> bool:
        return bool(self.corretora or self.mercado or self.categoria not in (SOMADAS, SEPARADAS))


def montar(estado: Estado, ao_mudar: Callable[[], object]) -> None:
    ui.label("Resultados").classes("coir-titulo-pagina")
    ui.label(
        "O resultado realizado de cada ativo, com os custos das notas já descontados e o ganho "
        "isento incluído, antes da compensação de prejuízos."
    ).classes("coir-subtitulo")
    escolha = _Escolha()
    fora = ui.column().classes("w-full gap-3")
    with fora:
        corpo = ui.column().classes("w-full gap-3")

    async def carregar() -> None:
        todos = escolha.todos_os_anos
        corpo.clear()
        with corpo:
            espera = ui.spinner(size="lg")
        try:
            dados = await run.io_bound(estado.resultados, todos)
            notas = await run.io_bound(estado.notas_das_operacoes) if dados else {}
        except CoirError as erro:
            if espera.is_deleted:
                return
            corpo.clear()
            with corpo:
                ui.label(f"Não foi possível calcular: {erro}").classes("coir-negativo")
            return
        resumo, erro_resumo = [], ""
        try:  # à parte: usa os proventos, e um erro neles não pode esconder as outras abas
            resumo = await run.io_bound(estado.resumo_meses, todos)
        except CoirError as erro:
            erro_resumo = f"Não foi possível calcular o resumo: {erro}"
        if espera.is_deleted:
            return  # a tela foi refeita (titular, ano, período) ou fechada durante o cálculo
        corpo.clear()
        with corpo:
            _conteudo(estado, escolha, dados, notas, resumo, erro_resumo, trocar_periodo)

    def trocar_periodo(todos: bool) -> None:
        escolha.todos_os_anos = todos
        # a corretora ou o mercado escolhido pode não existir no outro período
        escolha.corretora, escolha.categoria, escolha.mercado = "", SOMADAS, ""
        corpo.clear()  # já: um filtro mexido antes do cálculo valeria para o outro período
        with fora:  # o temporizador criado no corpo seria apagado junto com ele, no meio do cálculo
            ui.timer(0.01, carregar, once=True)

    ui.timer(0.01, carregar, once=True)


def _conteudo(
    estado: Estado, escolha: _Escolha, dados: Resultados | None, notas: dict[int, int],
    resumo: list[ResumoMes], erro_resumo: str, trocar_periodo: Callable[[bool], None],
) -> None:  # fmt: skip
    itens = dados.itens if dados else ()
    vazio = dados is None or not (itens or dados.custos or dados.pendentes)
    with ui.row().classes("w-full items-center gap-3"):
        ui.toggle(
            {False: str(estado.ano), True: "Desde o início"}, value=escolha.todos_os_anos,
            on_change=lambda e: trocar_periodo(bool(e.value)),
        ).props("dense no-caps").mark("periodo-resultados")  # fmt: skip
        filtros = ui.row().classes("items-center gap-3")
        if not vazio:
            with filtros:
                _filtros(escolha, itens, lambda: abas.refresh())
    if vazio and not (resumo or erro_resumo):
        ui.label("Nenhuma operação encerrada neste período.").classes("coir-vazio w-full")
        return
    operacoes = _Operacoes(notas)

    @ui.refreshable
    def abas() -> None:
        filtrados = escolha.filtrar(itens)
        with ui.tab_panels(guia, value=guia.value).classes("w-full bg-transparent").props(
            "animated=false"
        ):  # fmt: skip
            for nome, espaco, desenhar in (
                ("ativo", "gap-2", lambda d: _ativo_por_mes(d, filtrados, escolha, abas.refresh,
                                                            operacoes)),
                ("ganhos", "gap-3", lambda d: _ganhos_e_perdas(d, filtrados, operacoes)),
                ("futuros", "gap-3", lambda d: _futuros(filtrados, operacoes)),
                ("etiquetas", "gap-3", lambda d: _por_etiqueta(
                    d, escolha.filtrar(d.por_etiqueta), escolha.filtrada, operacoes)),
            ):  # fmt: skip
                with ui.tab_panel(nome).classes(f"p-0 pt-2 {espaco}"):
                    if dados is None or vazio:
                        ui.label("Nenhuma operação encerrada neste período.").classes(
                            "coir-vazio w-full")  # fmt: skip
                    else:
                        desenhar(dados)
            with ui.tab_panel("resumo").classes("p-0 pt-2 gap-3"):
                if erro_resumo:
                    ui.label(erro_resumo).classes("coir-negativo")
                else:
                    resumo_mes.montar(resumo, escolha.todos_os_anos)

    por_ano = escolha.todos_os_anos
    with ui.tabs().props("no-caps align=left dense").classes("w-full coir-abas") as guia:
        ui.tab("ativo", "Ativo por ano" if por_ano else "Ativo por mês").mark("aba-ativo")
        ui.tab("ganhos", "Ganhos e perdas").mark("aba-ganhos")
        ui.tab("futuros", "Futuros por mercadoria").mark("aba-futuros")
        ui.tab("resumo", "Resumo por ano" if por_ano else "Resumo do mês").mark("aba-resumo")
        ui.tab("etiquetas", "Por etiqueta").mark("aba-etiquetas")
    # quem só comprou ainda não tem resultado, mas já tem o que ver no resumo
    guia.set_value(escolha.aba if not vazio else "resumo")
    guia.on_value_change(lambda e: setattr(escolha, "aba", str(e.value)))
    # os filtros são do encerramento; custo, IRRF e líquido são da nota inteira
    filtros.bind_visibility_from(guia, "value", lambda aba: aba != "resumo")
    abas()


def _filtros(
    escolha: _Escolha, itens: tuple[Encerramento, ...], redesenhar: Callable[[], object]
) -> None:
    def ao_escolher(atributo: str) -> Callable[[ValueChangeEventArguments], None]:
        def mudar(e: ValueChangeEventArguments) -> None:
            setattr(escolha, atributo, e.value)
            redesenhar()

        return mudar

    def opcoes(valores: set[str]) -> dict[str, str]:
        return {x: x for x in sorted(valores)}

    for atributo, rotulo, lista, largura in (
        ("corretora", "Corretora", {"": "Todas", **opcoes({x.corretora for x in itens})},
         "w-[170px]"),
        ("categoria", "Categoria", {SOMADAS: "Todas, somadas", SEPARADAS: "Todas, separadas",
                                    **opcoes({x.categoria for x in itens})}, "w-[190px]"),
        ("mercado", "Mercado", {"": "Todos", **opcoes({x.mercado for x in itens})}, "w-[140px]"),
    ):  # fmt: skip
        ui.select(
            lista, value=getattr(escolha, atributo), label=rotulo, on_change=ao_escolher(atributo)
        ).props("outlined dense options-dense").classes(largura).mark(f"filtro-{atributo}")


class _Operacoes:
    """A janela com as operações de um valor; clicar numa linha abre a nota."""

    def __init__(self, notas: dict[int, int]) -> None:
        self._notas = notas
        with ui.dialog() as self._janela, ui.card().classes("w-[760px] max-w-full gap-3"):
            self._corpo = ui.column().classes("w-full gap-2").mark("operacoes-do-valor")
            ui.button("Fechar", on_click=self._janela.close).props("flat").classes("self-end")

    def abrir(self, titulo: str, itens: list[Encerramento]) -> None:
        if not itens:
            return
        self._corpo.clear()
        with self._corpo:
            ui.label(titulo).classes("coir-titulo text-lg")
            ui.label("Clique numa linha para abrir a nota do encerramento.").classes(
                "coir-subtitulo text-sm")  # fmt: skip
            linhas: list[tuple[Valor, ...]] = [
                (x.data, x.ativo, x.categoria, x.corretora, x.quantidade or None, x.resultado)
                for x in itens
            ]
            tabela.grade(
                COLUNAS_OPERACOES, linhas, chaves=[self._nota(x) for x in itens],
                total=(None, quantos(len(itens), "resultado", "resultados"), "", "", None,
                       servico.soma(itens)),
                altura="h-[420px]", ao_clicar=self._ir,
            ).mark("grade-operacoes-do-valor")  # fmt: skip
        self._janela.open()

    def _nota(self, x: Encerramento) -> int | None:
        return next((n for o in x.origens if (n := nota_de(o, self._notas)) is not None), None)

    def _ir(self, nota: object) -> None:
        if nota is None:  # vencimento de opção, evento
            ui.notify("Este resultado não veio de uma nota: é de um vencimento ou evento.")
            return
        self._janela.close()
        ui.navigate.to(f"/notas/{nota}")


# --------------------------------------------------------------------------- ativo por mês (ou ano)
def _ativo_por_mes(
    dados: Resultados, itens: list[Encerramento], escolha: _Escolha,
    redesenhar: Callable[[], object], operacoes: _Operacoes,
) -> None:  # fmt: skip
    por_ano, por_empresa = dados.ano is None, escolha.por_empresa
    separar = escolha.categoria == SEPARADAS
    m = servico.matriz(itens, () if escolha.filtrada else dados.custos, por_ano=por_ano,
                       por_empresa=por_empresa, separar=separar,
                       pendentes=dados.pendentes)  # fmt: skip

    def agrupar(e: ValueChangeEventArguments) -> None:
        escolha.por_empresa = bool(e.value)
        redesenhar()

    with ui.row().classes("w-full items-center gap-3"):
        ui.toggle({False: "Por ativo", True: "Por empresa"}, value=por_empresa,
                  on_change=agrupar).props("dense no-caps").mark("agrupar-resultados")  # fmt: skip
        ui.label("Clique num valor para ver as operações dele.").classes("coir-subtitulo text-sm")

    # sem centavos, os 12 meses (ou muitos anos) cabem na janela sem rolar para o lado; o valor
    # inteiro fica na dica e nas operações
    maior = max((abs(v) for x in (*m.linhas, m.total) for v in x.valores.values()), default=ZERO)
    centavos = maior < LIMITE_CENTAVOS and len(m.colunas) <= 12
    grade = _grade_da_matriz(dados, m, centavos, por_empresa)

    def clicar(e: Any) -> None:
        chave, coluna = e.args["data"]["_chave"], int(e.args["colId"][1:])
        if chave == PENDENTE:
            ui.navigate.to("/eventos")
        elif isinstance(chave, int):
            x = m.linhas[chave]
            quando = m.colunas[coluna - 1] if 0 < coluna <= len(m.colunas) else None
            operacoes.abrir(
                _titulo(x.nome, x.categoria, quando, por_ano),
                [y for y in itens
                 if (y.empresa if por_empresa else y.ativo) == x.nome
                 and (not separar or y.categoria == x.categoria)
                 and quando in (None, y.data.year if por_ano else y.data.month)],
            )  # fmt: skip

    grade.on("cellClicked", clicar, args=["data", "colId"])
    _notas_da_matriz(dados, itens, escolha, centavos or mascara.ocultos())


def _grade_da_matriz(
    dados: Resultados, m: servico.Matriz, centavos: bool, por_empresa: bool
) -> ui.aggrid:
    """Os ativos, os pendentes e os custos lançados, com o total no rodapé. O nome e o total ficam
    fixos: só com valores de milhões, ou muitos anos, o meio rola entre os dois."""
    por_ano = dados.ano is None
    nomes = [str(c) if por_ano else MESES[c - 1][:3] for c in m.colunas]
    tipo = T.DINHEIRO
    colunas = (Coluna("Empresa" if por_empresa else "Ativo"), *(Coluna(n, tipo) for n in nomes),
               Coluna("Total", tipo))  # fmt: skip

    def linha(x: servico.LinhaMatriz) -> tuple[Valor, ...]:
        selo = SELOS.get(x.categoria, "")
        return (f"{x.nome} {selo}".strip(), *(x.valores.get(c) for c in m.colunas), x.total)

    corpo = [linha(x) for x in m.linhas]
    chaves: list[object] = list(range(len(corpo)))
    selos = [SELOS.get(x.categoria, "") for x in m.linhas]
    for i in dados.pendentes:
        meses = (PENDENTE if c in i.colunas else None for c in m.colunas)
        corpo.append((i.ativo, *meses, PENDENTE))
        chaves.append(PENDENTE)
        selos.append("")
    if m.custos is not None:
        corpo.append(linha(m.custos))
        chaves.append(None)
        selos.append("")
    grade = tabela.grade(
        colunas, corpo, chaves=chaves, total=linha(m.total), altura="h-[600px]",
    )  # fmt: skip
    grade.classes("coir-matriz").mark("grade-matriz")
    definicoes: list[dict[str, Any]] = grade.options["columnDefs"]
    definicoes[0] |= {":cellRenderer": NOME_COM_SELO, "pinned": "left",
                      "minWidth": 150 if por_empresa else 96}  # fmt: skip
    for dados_linha, selo in zip(grade.options["rowData"], selos, strict=True):
        dados_linha["selo"] = selo
    definicoes[-1]["pinned"] = "right"
    todas = [*grade.options["rowData"], *grade.options["pinnedBottomRowData"]]
    for i in range(1, len(colunas)):
        inteiro = not centavos and i < len(colunas) - 1  # o total leva sempre os centavos
        definicoes[i]["minWidth"] = max(tabela.largura(x[f"c{i}"], inteiro) for x in todas)
        definicoes[i]["cellClassRules"] |= {
            "coir-carimbo": f"data.c{i} === '{PENDENTE}'",
        }
        if i < len(colunas) - 1 and m.maior:
            definicoes[i][":cellStyle"] = _fundo(i, m.maior)
            if not centavos and not mascara.ocultos():
                definicoes[i][":valueFormatter"] = (
                    f"p => p.data.n{i} == null ? p.value : "
                    f"(Math.round(Number(p.data.n{i})) + 0).toLocaleString('pt-BR')"
                )
    return grade


def _fundo(i: int, maior: Decimal) -> str:
    """Fundo azul no ganho e laranja na perda, mais forte quanto maior o valor; os números são
    lidos do mesmo jeito sem ele."""
    ganho, perda = tema.serie_js(0), tema.serie_js(5)
    return (
        f"p => {{ const v = Number(p.data.n{i}); if (!v || p.node.rowPinned) return null; "
        f"const f = Math.round(8 + 22 * Math.min(1, Math.abs(v) / {maior})); "
        f"const cor = v < 0 ? ({perda}) : ({ganho}); "
        "return {backgroundColor: `color-mix(in srgb, ${cor} ${f}%, transparent)`}; }"
    )


def _titulo(nome: str, categoria: str, quando: int | None, por_ano: bool) -> str:
    partes = [nome, categoria]
    if quando is not None:
        partes.append(str(quando) if por_ano else MESES[quando - 1])
    return " · ".join(p for p in partes if p)


def _notas_da_matriz(
    dados: Resultados, itens: list[Encerramento], escolha: _Escolha, centavos: bool
) -> None:
    onde = "de todos os anos" if dados.ano is None else "do ano"
    if escolha.filtrada:
        ui.label("Com filtro, o total não se compara com a Apuração mensal, e os custos lançados "
                 "fora das notas ficam de fora.").classes("coir-subtitulo text-sm").mark(
            "conferencia-apuracao")  # fmt: skip
    elif dados.confere:
        ui.label(f"Confere com a Apuração mensal {onde}.").classes("coir-positivo text-sm").mark(
            "conferencia-apuracao")  # fmt: skip
    else:
        ui.label(
            f"Não confere com a Apuração mensal {onde}: diferença de "
            f"R$ {mascara.dinheiro(dados.diferenca)}. Avise o suporte pela tela Suporte."
        ).classes("coir-negativo text-sm").mark("conferencia-apuracao")
    notas: list[str] = []
    if dados.pendentes:
        notas.append("Pendente: falta um evento, e as operações do ativo estão fora do cálculo. "
                     "Clique nele para resolver em Eventos.")  # fmt: skip
    if any(x.categoria == servico.FORA for x in itens):
        notas.append("ETF de renda fixa e fundo de alíquota zero estão na tabela, mas não passam "
                     "pela Apuração mensal: a conferência os desconta.")  # fmt: skip
    if dados.custos_sem_mes:
        notas.append("Há custo lançado em Outros custos num mês anterior à primeira nota: a "
                     "Apuração não o usa, e ele fica fora do total.")  # fmt: skip
    if not centavos:
        notas.append("Valores em reais, sem os centavos; pare o mouse sobre um deles para ver o "
                     "valor exato.")  # fmt: skip
    if notas:
        ui.label(" ".join(notas)).classes("coir-subtitulo text-sm").mark("notas-matriz")


# -------------------------------------------------------------------------------- ganhos e perdas
def _ganhos_e_perdas(dados: Resultados, itens: list[Encerramento], operacoes: _Operacoes) -> None:
    if not itens:
        ui.label("Nenhuma operação encerrada com estes filtros.").classes("coir-vazio w-full")
        return
    g = servico.ganhos_e_perdas(itens)
    acerto = formatar(g.total.acerto, T.PERCENTUAL)
    numeros.linha((
        ("Ganhos", f"R$ {mascara.dinheiro(g.total.ganhos)}", "coir-positivo"),
        ("Perdas", f"R$ {mascara.dinheiro(g.total.perdas)}", "coir-negativo"),
        ("Resultado das operações", f"R$ {mascara.dinheiro(g.total.liquido)}", ""),
        ("Operações com lucro", f"{g.total.com_lucro} de {g.total.quantos} ({acerto})", ""),
    )).mark("resumo-ganhos")  # fmt: skip
    with ui.element("div").classes("w-full grid grid-cols-1 lg:grid-cols-3 gap-3"):
        for titulo, partes, marca, chave in (
            ("Por tipo de ativo", g.por_tipo, "tipo", lambda x: x.tipo),
            ("Por mercado", g.por_mercado, "mercado", lambda x: x.mercado),
            ("Por dia da semana", g.por_dia, "dia", servico.dia_da_semana),
        ):
            _barras(titulo, partes, marca, itens, chave, operacoes)
    with ui.element("div").classes("w-full grid grid-cols-1 lg:grid-cols-2 gap-3"):
        for titulo, partes, marca in (
            ("Ativos com maior ganho", g.maiores_ganhos, "maiores-ganhos"),
            ("Ativos com maior perda", g.maiores_perdas, "maiores-perdas"),
        ):
            with ui.column().classes("coir-folha w-full gap-2"):
                ui.label(titulo).classes("coir-titulo text-base")
                if not partes:
                    ui.label("Nenhum.").classes("coir-subtitulo text-sm")
                    continue
                tabela.grade(
                    COLUNAS_MAIORES, [(p.nome, p.quantos, p.liquido) for p in partes],
                    chaves=[p.nome for p in partes],
                    ao_clicar=lambda nome: operacoes.abrir(
                        str(nome), [x for x in itens if x.ativo == nome]),
                ).mark(marca)  # fmt: skip
    notas = [
        "Uma operação é o encerramento de um ativo num dia: a venda feita em vários negócios conta "
        "uma vez. O dia da semana é o do encerramento. O prêmio da opção exercida entra no "
        "resultado da ação. Taxa e ajuste de futuro sem encerramento entram no valor, mas não na "
        "contagem."
    ]
    if dados.custos:
        notas.append("Os custos lançados fora das notas não entram aqui.")
    ui.label(" ".join(notas)).classes("coir-subtitulo text-sm")


def _barras(
    titulo: str, partes: list[Parte], marca: str, itens: list[Encerramento],
    chave: Callable[[Encerramento], str], operacoes: _Operacoes, rotulos: int = 92,
) -> None:  # fmt: skip
    """Ganhos para a direita e perdas para a esquerda do zero; o resultado de cada grupo vai
    escrito à direita, para a leitura não depender da cor."""
    with ui.column().classes("coir-folha w-full gap-1"):
        ui.label(titulo).classes("coir-titulo text-base")
        nomes = [p.nome for p in partes]

        def abrir(nome: str) -> None:
            operacoes.abrir(nome, [x for x in itens if chave(x) == nome])

        eixo = {"type": "category", "data": nomes, "inverse": True, "axisTick": {"show": False}}
        rotulo = {**tema.texto_grafico(), "width": rotulos, "overflow": "truncate"}
        liquidos = [mascara.dinheiro(p.liquido) for p in partes]
        series = [
            {"name": nome, "type": "bar", "stack": "resultado", "barMaxWidth": 14,
             "itemStyle": {":color": tema.serie_js(cor), "borderRadius": raio},
             "data": [float(valor(p)) for p in partes]}  # só para desenhar
            for nome, cor, raio, valor in (
                ("Ganhos", 0, [0, 3, 3, 0], lambda p: p.ganhos),
                ("Perdas", 5, [3, 0, 0, 3], lambda p: p.perdas),
            )
        ]  # fmt: skip
        ui.echart(mascara.grafico({
            "animation": False,
            "grid": {"left": rotulos + 8, "right": 84, "top": 28, "bottom": 4},
            "legend": {"top": 0, "left": 0, "itemWidth": 10, "itemHeight": 10,
                       "textStyle": tema.texto_grafico()},
            "tooltip": {**tema.dica_grafico(), "trigger": "axis",
                        "axisPointer": {"type": "shadow"}, ":valueFormatter":
                        "v => v.toLocaleString('pt-BR', {minimumFractionDigits: 2, "
                        "maximumFractionDigits: 2})"},
            "xAxis": {"type": "value", "axisLabel": {"show": False}, "splitLine": {"show": False}},
            "yAxis": [
                {**eixo, "axisLabel": rotulo, "axisLine": {"lineStyle": tema.texto_grafico()}},
                {**eixo, "data": liquidos, "position": "right", "axisLine": {"show": False},
                 "axisLabel": {":color": tema.cor_js("tinta")}},
            ],
            "series": series,
        }), on_point_click=lambda e: abrir(nomes[e.data_index])).classes("w-full").style(
            f"height: {44 + 28 * len(partes)}px").mark(f"grafico-{marca}")  # fmt: skip


# ----------------------------------------------------------------------------------- por etiqueta
def _por_etiqueta(
    dados: Resultados, itens: list[Encerramento], filtrada: bool, operacoes: _Operacoes
) -> None:
    if not itens:
        ui.label("Nenhuma operação encerrada com estes filtros.").classes("coir-vazio w-full")
        return
    partes = servico.por_etiqueta(itens)
    if [p.nome for p in partes] == [SEM_ETIQUETA]:
        with ui.column().classes("coir-vazio w-full items-center gap-2"):
            ui.label("Nenhum resultado deste período tem etiqueta. Marque as operações de cada "
                     "estratégia para ver quanto ela rendeu.")  # fmt: skip
            ui.button("Ir para Operações", icon="list_alt",
                      on_click=lambda: ui.navigate.to("/operacoes")).props("flat").mark(
                "ir-operacoes")  # fmt: skip
        return
    _barras("Resultado por etiqueta", partes, "etiquetas", itens, lambda x: x.etiqueta, operacoes,
            rotulos=190)  # fmt: skip

    def linha(p: Parte) -> tuple[Valor, ...]:
        return (p.nome, p.ganhos, p.perdas, p.liquido, p.quantos, p.acerto if p.quantos else None)

    corpo = [linha(p) for p in partes]
    chaves: list[object] = [p.nome for p in partes]
    [soma] = servico.por(itens, lambda _: "Total")
    total = list(linha(soma))
    if dados.custos and not filtrada:  # como em Ativo por mês: assim o total é o mesmo
        custos = sum((v for _, v in dados.custos), ZERO)
        corpo.append(("Outros custos lançados", None, None, custos, None, None))
        chaves.append(None)
        total[3] = soma.liquido + custos
    tabela.grade(
        COLUNAS_ETIQUETAS, corpo, chaves=chaves, total=total, altura="h-[420px]",
        ao_clicar=lambda nome: operacoes.abrir(
            str(nome), [x for x in itens if x.etiqueta == nome]),
    ).mark("grade-etiquetas")  # fmt: skip
    notas = ["A etiqueta da compra acompanha a posição até ela zerar; se a venda tiver a sua, vale "
             "a da venda. No exercício, o prêmio da opção entra no resultado da ação e segue a "
             "etiqueta dela."]  # fmt: skip
    if any(p.nome == A_DEFINIR for p in partes):
        notas.append(f'"{A_DEFINIR}": a posição foi aberta com etiquetas diferentes, ou só parte '
                     "das compras tem uma. Para resolver, ponha a etiqueta na venda, em "
                     "Operações.")  # fmt: skip
    ui.label(" ".join(notas)).classes("coir-subtitulo text-sm").mark("notas-etiquetas")


# ------------------------------------------------------------------------- futuros por mercadoria
def _futuros(itens: list[Encerramento], operacoes: _Operacoes) -> None:
    linhas = servico.mercadorias(itens)
    if not linhas:
        ui.label("Nenhum futuro encerrado com estes filtros.").classes("coir-vazio w-full")
        return
    futuros = [x for x in itens if x.mercado == servico.FUTUROS]
    corpo: list[tuple[Valor, ...]] = []
    chaves: list[str] = []
    for m in linhas:
        for x in (m, *m.contratos):
            contrato = x is not m
            corpo.append((
                "" if contrato else m.nome,
                x.nome if contrato else quantos(len(m.contratos), "contrato", "contratos"),
                x.day_trade or None, x.comum or None, x.custos, x.resultado,
            ))  # fmt: skip
            chaves.append(x.nome)

    total = servico.total_futuros(linhas)
    grade = tabela.grade(
        COLUNAS_FUTUROS, corpo, chaves=chaves,
        total=(total.nome, "", total.day_trade, total.comum, total.custos, total.resultado),
        minimas=(150, 100, 90, 90, 100, 90), altura="h-[560px]",
        ao_clicar=lambda chave: operacoes.abrir(
            str(chave), [x for x in futuros if chave in (x.ativo, x.empresa)]),
    ).mark("grade-mercadorias")  # fmt: skip
    for d in grade.options["columnDefs"]:
        d["sortable"] = False  # ordenar separaria os contratos da mercadoria deles
    grade.options[":getRowStyle"] = "p => p.data.c0 ? {fontWeight: 600} : null"
    ui.label("O resultado sai no encerramento ou no vencimento do contrato; o de day trade, no "
             "dia. Os custos do encerramento já estão descontados dele, assim como os da "
             "abertura, que não aparecem à parte. Posições abertas e ajustes diários estão na tela "
             "Futuros.").classes(
        "coir-subtitulo text-sm")  # fmt: skip
