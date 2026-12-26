"""Tela 17 — Relatórios: os relatórios fiscais do ano na tela (cada seção numa grade) e a
exportação em xlsx, csv e pdf para a pasta de dados (o nome dos arquivos não leva CPF)."""

from collections.abc import Awaitable, Callable
from datetime import date
from decimal import Decimal
from pathlib import Path

from nicegui import run, ui

from coir.domain.formato import quantos
from coir.domain.relatorio import DadosRelatorio
from coir.erros import CoirError
from coir.reports.agrupar import COLUNAS_POR_ATIVO, chave_da_linha, por_mes, total_por_ativo
from coir.reports.fiscais import ABAS, MESES, TODOS, itens_finalizadas, relatorios
from coir.reports.modelo import Coluna, Relatorio, Secao, TipoColuna, Valor
from coir.servicos import acesso
from coir.servicos.estado import Estado
from coir.servicos.relatorios import FORMATOS, exportar
from coir.ui import clique, tabela
from coir.ui.abrir import abrir

T = TipoColuna

MAX_SECOES = 8  # acima disso, uma seção por vez


def montar(estado: Estado, ao_mudar: Callable[[], object]) -> None:
    ui.label("Relatórios").classes("coir-titulo-pagina")
    ui.label(
        f"Os relatórios de {estado.ano}: escolha um para ver na tela, ou exporte todos em xlsx, "
        "csv e pdf (sem precisar do Excel)."
    ).classes("coir-subtitulo")
    destino_padrao = estado.dados / "relatorios" / str(estado.ano)
    dados: list[DadosRelatorio] = []

    with ui.row().classes("coir-folha w-full items-center gap-4"):
        ui.label("Exportar todos").classes("coir-titulo text-base")
        formatos = {f: ui.checkbox(f, value=True).mark(f"formato-{f}") for f in FORMATOS}
        pasta = (
            ui.input("Pasta", value=str(destino_padrao))
            .props("outlined dense")
            .classes("grow min-w-[320px]")
            .mark("pasta-relatorios")
        )
        botao = ui.button("Exportar", icon="download").mark("exportar")
        ui.button(
            "Abrir a pasta",
            icon="folder_open",
            on_click=lambda: abrir_pasta(),
        ).props("flat")
        if acesso.situacao(estado.banco) is acesso.Situacao.ABERTO:
            ui.label(
                "A senha do COIR não protege os arquivos exportados: guarde-os com cuidado."
            ).classes("coir-subtitulo text-sm w-full").mark("exportado-sem-senha")

    def abrir_pasta() -> None:
        pasta_escolhida = escolhida()
        if pasta_escolhida is not None:  # caminho incompleto: só o aviso, sem abrir outra pasta
            abrir(pasta_escolhida)

    def escolhida() -> Path | None:
        """A pasta digitada; vazia volta à padrão. Caminho relativo seria gravado na pasta do
        programa (onde o COIR.exe foi aberto), então é recusado."""
        texto = (pasta.value or "").strip()
        if not texto:
            pasta.set_value(str(destino_padrao))
            return destino_padrao
        caminho = Path(texto)
        if not caminho.is_absolute():
            ui.notify(r"Informe o caminho completo da pasta (ex.: C:\Users\voce\Documentos).",
                      type="warning")  # fmt: skip
            return None
        return caminho

    def ao_escolher(chave: str) -> Callable[[], Awaitable[None]]:
        return lambda: mostrar(chave)

    with ui.row().classes("w-full items-start gap-4 no-wrap"):
        with ui.column().classes("w-[240px] shrink-0 gap-0 coir-folha p-1"):
            itens = {
                chave: ui.item(ABAS[chave], on_click=ao_escolher(chave))
                .props("clickable dense")
                .classes("rounded")
                .mark(f"relatorio-{chave}")
                for chave in TODOS
            }
        corpo = ui.column().classes("grow min-w-0 gap-3")

    @clique.longo
    async def preparar() -> DadosRelatorio | None:
        if dados:
            return dados[0]
        try:
            d = await run.io_bound(estado.dados_relatorio)
        except CoirError as erro:
            ui.notify(f"Não foi possível gerar: {erro}", type="negative", multi_line=True)
            return None
        dados[:] = [d]
        return d

    async def mostrar(chave: str) -> None:
        for c, item in itens.items():
            item.classes(
                add="coir-item-ativo" if c == chave else "",
                remove="" if c == chave else "coir-item-ativo",
            )
        corpo.clear()
        with corpo:
            espera = ui.spinner(size="lg")
        d = await preparar()
        if espera.is_deleted:  # outro relatório foi escolhido enquanto este carregava
            return
        if d is None:
            corpo.clear()
            return
        gerados = await run.io_bound(relatorios, d, [chave])
        if espera.is_deleted:
            return
        [rel] = gerados
        espera.delete()
        with corpo:
            _relatorio(rel, Path(pasta.value or str(destino_padrao)))

    @clique.unico
    async def gravar() -> None:
        escolhidos = tuple(f for f, caixa in formatos.items() if caixa.value)
        if not escolhidos:
            ui.notify("Escolha ao menos um formato.", type="warning")
            return
        destino = escolhida()
        if destino is None:
            return
        d = await preparar()
        if d is None or botao.is_deleted:
            return
        botao.set_enabled(False)
        try:
            arquivos = await run.io_bound(exportar, d, destino, escolhidos)
        except (CoirError, OSError) as erro:
            ui.notify(f"Exportação não feita: {erro}", type="negative", multi_line=True)
            return
        finally:
            if not botao.is_deleted:  # a tela pode ter sido refeita durante a gravação
                botao.set_enabled(True)
        ui.notify(
            f"{quantos(len(arquivos), 'arquivo gravado', 'arquivos gravados')} em {destino}",
            type="positive",
        )

    botao.on_click(gravar)
    ui.timer(0.01, lambda: mostrar("resumo-fiscal"), once=True)


def _relatorio(rel: Relatorio, pasta: Path) -> None:
    c = rel.cabecalho
    with ui.row().classes("items-baseline gap-3"):
        ui.label(rel.titulo).classes("coir-titulo text-xl")
        ui.label(f"{c.titular} · {c.periodo}").classes("coir-subtitulo")
    secoes = [s for s in rel.secoes if s.linhas]
    if not secoes:
        ui.label("Nada neste relatório para o ano.").classes("coir-vazio w-full")
    elif rel.chave == "operacoes-finalizadas":
        _finalizadas(secoes)
    elif len(secoes) > MAX_SECOES:
        _uma_por_vez(rel, secoes, pasta)
    else:
        for s in secoes:
            tabela.secao(s, altura="h-[480px]")
    for nota in rel.notas:
        ui.label(nota).classes("coir-subtitulo text-xs")


def _uma_por_vez(rel: Relatorio, secoes: list[Secao], pasta: Path) -> None:
    """Relatório com muitas seções (a conferência do PM tem uma por ativo; a renda variável, uma
    por mês): uma grade por vez, escolhida na lista. Para imprimir, o PDF do relatório inteiro
    (dezenas de grades de uma vez travam a página)."""
    rotulo = "Ativo" if rel.chave == "conferencia-pm" else "Seção"
    nomes = {i: s.titulo or f"{rotulo} {i + 1}" for i, s in enumerate(secoes)}

    @clique.unico
    async def imprimir() -> None:
        from coir.reports.saida_pdf import escrever_pdf

        destino = pasta / f"coir-{rel.chave}.pdf"
        try:
            pasta.mkdir(parents=True, exist_ok=True)
            await run.io_bound(escrever_pdf, rel, destino)
        except OSError as erro:
            ui.notify(f"PDF não gravado: {erro}", type="negative")
            return
        abrir(destino)
        ui.notify(f"PDF gravado: {destino}", type="positive")

    with ui.row().classes("items-center gap-4"):
        escolha = ui.select(nomes, value=0, label=f"{rotulo} ({len(secoes)})", with_input=True)
        escolha.props("outlined dense options-dense").classes("min-w-[260px]")
        escolha.mark("secao-relatorio")
        ui.button("Abrir em PDF (para imprimir)", icon="print", on_click=imprimir).props(
            "flat").mark("imprimir-secoes")  # fmt: skip
    area = ui.column().classes("w-full gap-2")

    def ver() -> None:
        area.clear()
        with area:
            tabela.secao(secoes[int(escolha.value or 0)], altura="h-[520px]")

    escolha.on_value_change(lambda _: ver())
    ver()


def _finalizadas(secoes: list[Secao]) -> None:
    """Operações finalizadas do ano numa grade só, com filtros (meses, corretora, ativo,
    categoria e tipo) e o resultado somado por categoria e tipo, como nos controles de IR. Duas
    vistas: cada mês com uma linha por dia e ativo, ou operação a operação. Clicar numa linha abre
    só as operações daquele ativo naquele dia."""
    colunas = secoes[0].colunas
    secoes = [s for s in secoes if s.colunas == colunas]  # a seção por ativo é refeita pelo filtro
    nome = [c.nome for c in colunas]
    i_data, i_ativo, i_corretora = nome.index("Data"), nome.index("Ativo"), nome.index("Corretora")
    i_cat, i_tipo, i_res = nome.index("Categoria"), nome.index("Tipo"), nome.index("Resultado")
    todas = [linha for s in secoes for linha in s.linhas]
    filtro: dict[str, object] = {"de": 1, "ate": 12, "corretora": "", "ativo": "", "cat": "",
                                 "tipo": "", "clicado": ""}  # fmt: skip

    def vistas() -> list[tuple[Valor, ...]]:
        ativo = str(filtro["ativo"]).strip().upper()
        de, ate = int(str(filtro["de"])), int(str(filtro["ate"]))
        saida: list[tuple[Valor, ...]] = []
        for x in todas:
            dia = x[i_data]
            if not (isinstance(dia, date) and de <= dia.month <= ate):
                continue
            if ativo not in str(x[i_ativo]) or any(
                filtro[k] and x[i] != filtro[k]
                for k, i in (("corretora", i_corretora), ("cat", i_cat), ("tipo", i_tipo))
            ):
                continue
            saida.append(tuple(x))
        return saida

    def detalhe(linhas: list[tuple[Valor, ...]]) -> list[tuple[Valor, ...]]:
        clicado = filtro["clicado"]
        return [x for x in linhas if not clicado or f"{x[i_data]}|{x[i_ativo]}" == clicado]

    def soma(linhas: list[tuple[Valor, ...]]) -> Decimal:
        return sum((v for x in linhas if isinstance(v := x[i_res], Decimal)), Decimal(0))

    def total(linhas: list[tuple[Valor, ...]]) -> tuple[Valor, ...]:
        rodape: list[Valor] = [None] * len(colunas)
        rodape[0], rodape[i_res] = f"{len(linhas)} operações", soma(linhas)
        return tuple(rodape)

    def resumo(linhas: list[tuple[Valor, ...]]) -> list[tuple[Valor, ...]]:
        grupos: dict[tuple[str, str], list[tuple[Valor, ...]]] = {}
        for x in linhas:
            grupos.setdefault((str(x[i_cat]), str(x[i_tipo])), []).append(x)
        return [(c, t, len(g), soma(g)) for (c, t), g in sorted(grupos.items())]

    meses = {i + 1: m for i, m in enumerate(MESES)}
    with ui.row().classes("w-full items-center gap-3"):
        for chave, rotulo, valor in (("de", "De", 1), ("ate", "Até", 12)):
            ui.select(meses, value=valor, label=rotulo, on_change=lambda e, k=chave: mudar(
                k, e.value)).props("outlined dense options-dense").classes("w-[140px]")  # fmt: skip
        ui.input("Ativo", on_change=lambda e: mudar("ativo", e.value or "")).props(
            "outlined dense clearable").classes("w-[130px]").mark("finalizadas-ativo")  # fmt: skip
        selecoes = (("corretora", "Corretora", i_corretora), ("cat", "Categoria", i_cat),
                    ("tipo", "Tipo", i_tipo))  # fmt: skip
        for chave, rotulo, i in selecoes:
            opcoes = sorted({str(x[i]) for x in todas})
            ui.select({"": "Todas", **{o: o for o in opcoes}}, value="", label=rotulo,
                      on_change=lambda e, k=chave: mudar(k, e.value or ""),
                      ).props("outlined dense options-dense").classes("w-[160px]").mark(
                f"finalizadas-{chave}")  # fmt: skip
    ui.label("Resultado por categoria e tipo").classes("coir-titulo text-base")
    colunas_resumo = (Coluna("Categoria"), Coluna("Tipo"), Coluna("Operações", T.INTEIRO),
                      Coluna("Resultado", T.DINHEIRO))  # fmt: skip
    linhas = vistas()
    grade_resumo = tabela.grade(colunas_resumo, resumo(linhas), total=("Total", "", len(linhas),
                                soma(linhas)))  # fmt: skip
    grade_resumo.mark("finalizadas-resumo")

    vista = ui.toggle({"ativo": "Por ativo, mês a mês", "operacao": "Operação a operação"},
                      value="ativo", on_change=lambda e: trocar_vista(e.value),
                      ).props("no-caps dense").mark("finalizadas-vista")  # fmt: skip
    meses_por_ativo = ui.column().classes("w-full gap-3")
    grade = tabela.grade(colunas, linhas, total=total(linhas), altura="h-[560px]",
                         pelo_conteudo=True)  # fmt: skip
    grade.mark("finalizadas")
    grade.set_visibility(False)

    def abrir_ativo(chave: object) -> None:
        filtro["clicado"] = chave
        mostradas = detalhe(vistas())
        tabela.atualizar(grade, colunas, mostradas, total=total(mostradas))
        vista.set_value("operacao")

    def desenhar_meses(linhas: list[tuple[Valor, ...]]) -> None:
        meses_por_ativo.clear()
        with meses_por_ativo:
            for (ano, mes, mercado), do_mes in por_mes(itens_finalizadas(colunas, linhas)).items():
                ui.label(f"{ano} - {MESES[mes - 1]} - {mercado}").classes("coir-titulo text-base")
                tabela.grade(COLUNAS_POR_ATIVO, do_mes, chaves=[chave_da_linha(x) for x in do_mes],
                             total=total_por_ativo(do_mes),
                             larguras=tabela.LARGURAS_POR_ATIVO, ao_clicar=abrir_ativo,
                             ).mark("finalizadas-por-ativo")  # fmt: skip

    def trocar_vista(valor: object) -> None:
        por_ativo_visivel = valor == "ativo"
        meses_por_ativo.set_visibility(por_ativo_visivel)
        grade.set_visibility(not por_ativo_visivel)
        if por_ativo_visivel and filtro["clicado"]:
            filtro["clicado"] = ""  # volta a mostrar todas as operações do filtro
            mostradas = vistas()
            tabela.atualizar(grade, colunas, mostradas, total=total(mostradas))

    desenhar_meses(linhas)

    def mudar(chave: str, valor: object) -> None:
        filtro[chave] = valor
        filtro["clicado"] = ""  # filtro novo: volta a mostrar todas as operações do filtro
        linhas = vistas()
        tabela.atualizar(grade, colunas, linhas, total=total(linhas))
        tabela.atualizar(grade_resumo, colunas_resumo, resumo(linhas),
                         total=("Total", "", len(linhas), soma(linhas)))  # fmt: skip
        desenhar_meses(linhas)
