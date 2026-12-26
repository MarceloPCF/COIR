"""Janela do COIR: barra lateral, topo com titular e ano, e as telas como sub-páginas.

A interface só apresenta: os dados vêm de `coir.servicos` (que chamam o motor) e os relatórios
do modelo neutro de `coir.reports`.
"""

from collections.abc import Callable
from dataclasses import dataclass

from nicegui import run, ui
from nicegui.events import ValueChangeEventArguments

from coir import auditoria
from coir.config import ARQUIVO_REGISTRO, VERSAO
from coir.erros import BancoBloqueadoError, CoirError
from coir.servicos import acesso
from coir.servicos.estado import Estado, Pendencia
from coir.servicos.versao import chave
from coir.ui import (
    ajuda,
    andamento,
    autorizacao_b3,
    cabecalho,
    inatividade,
    janelas,
    mascara,
    ocupado,
    pasta_dados,
    preferencias,
    recuperacao,
    senha,
    tema,
)
from coir.ui.telas import (
    apuracao,
    assistente,
    atualizacoes,
    cadastros,
    carteira,
    conciliacao,
    configuracoes,
    darf,
    declaracao,
    eventos,
    futuros,
    importar,
    notas,
    opcoes,
    operacoes,
    outros_custos,
    painel,
    proventos,
    relatorios,
    resultados,
    simulacao,
    suporte,
)

Avisar = Callable[[], object]  # a tela mudou o banco: o topo (titulares, anos) se refaz
Montar = Callable[[Estado, Avisar], None]


@dataclass(frozen=True)
class Tela:
    rota: str
    rotulo: str
    icone: str
    montar: Montar
    exige_dados: bool = True  # sem banco ou titular, abre o assistente no lugar
    nova_na: str = ""  # versão em que a tela chega: o menu mostra "novo" ao lado (``nova``)


GRUPOS: tuple[tuple[str, tuple[Tela, ...]], ...] = (
    ("", (
        Tela("/", "Painel", "space_dashboard", painel.montar),
        Tela("/resultados", "Resultados", "leaderboard", resultados.montar, nova_na="3.3.0"),
    )),
    ("Lançamentos", (
        Tela("/importar", "Importar", "upload_file", importar.montar),
        Tela("/notas", "Notas", "receipt_long", notas.montar),
        Tela("/operacoes", "Operações", "list_alt", operacoes.montar),
        Tela("/simulacao", "Simulação", "science", simulacao.montar),
    )),
    ("Imposto", (
        Tela("/apuracao", "Apuração mensal", "calculate", apuracao.montar),
        Tela("/darf", "DARF", "request_quote", darf.montar),
        Tela("/proventos", "Proventos", "payments", proventos.montar),
        Tela("/outros-custos", "Outros custos", "receipt", outros_custos.montar),
        Tela("/declaracao", "Declaração anual", "assignment", declaracao.montar),
        Tela("/relatorios", "Relatórios", "description", relatorios.montar),
    )),
    ("Carteira", (
        Tela("/carteira", "Carteira e preço médio", "account_balance_wallet", carteira.montar),
        Tela("/eventos", "Eventos", "event_repeat", eventos.montar),
        Tela("/opcoes", "Opções", "swap_vert", opcoes.montar),
        Tela("/futuros", "Futuros", "show_chart", futuros.montar),
        Tela("/conciliacao", "Conciliação com a B3", "fact_check", conciliacao.montar),
    )),
    ("Sistema", (
        Tela("/cadastros", "Cadastros", "badge", cadastros.montar, exige_dados=False),
        Tela("/atualizacoes", "Atualizações", "update", atualizacoes.montar, exige_dados=False,
             nova_na="3.3.0"),
        Tela("/configuracoes", "Configurações", "settings", configuracoes.montar,
             exige_dados=False),
        Tela("/suporte", "Suporte", "support_agent", suporte.montar, exige_dados=False),
    )),
)  # fmt: skip
TELAS = tuple(t for _, telas in GRUPOS for t in telas)
INICIO = Tela("/inicio", "Primeiros passos", "flag", assistente.montar, exige_dados=False)


def _ir(rota: str) -> Callable[[], None]:
    return lambda: ui.navigate.to(rota)


def _construtor(tela: Tela, estado: Estado, avisar: Avisar) -> Callable[[], None]:
    def construir() -> None:
        auditoria.evento("ui.tela", rota=tela.rota)
        if tela.exige_dados and not estado.pronto:
            assistente.montar(estado, avisar)
        else:
            ajuda.botao(tela.rota)
            tela.montar(estado, avisar)

    return construir


def _nota(estado: Estado, avisar: Avisar) -> Callable[[str], None]:
    """Uma nota direto pelo endereço (/notas/<id>), vinda da tela de operações."""

    def construir(nota: str) -> None:
        if not estado.pronto:
            assistente.montar(estado, avisar)
        elif nota.isdecimal() and len(nota) <= 18:  # cabe no inteiro do SQLite
            notas.montar(estado, avisar, int(nota))
        else:
            ui.label(f"Nota {nota!r} inválida.").classes("coir-vazio w-full")

    return construir


def _erro_inesperado(erro: Exception) -> None:
    """Erro não previsto numa tela: avisa na própria janela (o detalhe vai para o registro de
    atividades) em vez de deixar a tela calada ou girando."""
    if isinstance(erro, BancoBloqueadoError):
        ui.navigate.reload()  # bloqueado aqui, ou protegido por outro processo: a senha primeiro
        return
    ui.notify(
        f"Erro inesperado: {erro!r}. O detalhe está em Configurações > Registro de atividades. "
        "Para mandar ao suporte, sem dados pessoais: Suporte > Enviar o registro.",
        type="negative", multi_line=True, timeout=0, close_button="Fechar",
    )  # fmt: skip


def nova(tela: Tela, versao: str = VERSAO) -> bool:
    """O "novo" acompanha a versão em que a tela chega e as correções dela (3.3.0, 3.3.1...), e sai
    sozinho na versão seguinte com novidades (3.4.0)."""
    return bool(tela.nova_na) and chave(versao)[:2] <= chave(tela.nova_na)[:2]


def _itens(telas: tuple[Tela, ...]) -> dict[str, ui.item]:
    """Os itens do menu, pela rota da tela de cada um."""
    itens: dict[str, ui.item] = {}
    for t in telas:
        itens[t.rota] = ui.item(on_click=_ir(t.rota)).props("clickable").mark(f"menu{t.rota}")
        with itens[t.rota]:
            with ui.item_section().props("avatar").classes("min-w-0 pr-3"):
                ui.icon(t.icone, size="20px")
            ui.item_section(t.rotulo)
            if nova(t):
                with ui.item_section().props("side").classes("pl-2"):
                    ui.label("novo").classes("coir-novo").mark(f"novo{t.rota}")
    return itens


def _marcar_menu(itens: dict[str, ui.item], caminho: str) -> None:
    """Destaca no menu a tela aberta (``/notas/12`` é a de Notas)."""
    aberta = "/" + caminho.partition("?")[0].strip("/").partition("/")[0]
    for rota, item in itens.items():
        if rota == aberta:
            item.props("active aria-current=page")
        else:
            item.props(remove="active aria-current")


def pagina_raiz(estado: Estado) -> None:
    """A porta de entrada de cada janela: sem a senha, nada do banco é lido (ADR 0007)."""

    if estado.bloqueado:
        senha.desbloquear(estado)
    elif estado.erro_abertura is not None:
        montar_erro(estado, estado.erro_abertura, janelas.recarregar_todas)
    elif estado.falta_senha:
        senha.criar_senha(estado)
    else:
        montar(estado)


def montar_erro(
    estado: Estado, mensagem: str, resolvido: Callable[[], object] | None = None
) -> None:
    """O banco não abriu (ex.: gravado por uma versão mais nova do COIR, ou a migração falhou):
    a janela explica o que houve e onde estão os dados e os backups, em vez de não abrir.
    ``resolvido``: abre as telas depois de o usuário voltar a um backup ou trocar de pasta."""
    cabecalho.pagina_simples()
    with ui.column().classes("w-full max-w-[900px] mx-auto px-6 py-8 gap-4"):
        ui.label("O banco de dados não pôde ser aberto").classes("coir-titulo-pagina")
        ui.label(mensagem).classes("coir-negativo").mark("erro-abertura")
        with ui.column().classes("coir-folha w-full gap-1"):
            ui.label(f"Pasta de dados: {estado.dados}").classes("coir-numero")
            ui.label(f"Backups do banco: {estado.dados / 'backups'}").classes("coir-numero")
            ui.label(f"Registro de atividades: {estado.dados / ARQUIVO_REGISTRO}").classes(
                "coir-numero")  # fmt: skip
        if acesso.situacao(estado.banco) is acesso.Situacao.ILEGIVEL:
            pergunta = "O banco tinha senha e o arquivo da chave (coir.db.chave) sumiu?"
            with ui.expansion(pergunta, icon="key").classes("coir-folha w-full").mark(
                "tenho-chave"
            ):  # fmt: skip
                ui.label("Com a chave de recuperação, crie uma senha nova.").classes(
                    "coir-subtitulo text-sm")  # fmt: skip
                senha.formulario_recuperacao(estado)
        if resolvido is not None:
            recuperacao.opcoes(estado, resolvido)
        ui.label(
            "Nada foi alterado no banco. Se você instalou uma versão mais antiga por cima de uma "
            "mais nova, volte a usar a mais nova. O guia de atualização do manual explica como "
            "restaurar um backup."
        ).classes("coir-subtitulo")
        # talvez o banco que o usuário espera abrir esteja na outra pasta
        faixa = ui.refreshable(lambda: pasta_dados.faixa(estado, None))
        faixa()

        async def conferir_pasta() -> None:
            await run.io_bound(estado.conferir_pasta_escolhida)  # unidade fora do ar demora
            faixa.refresh()

        ui.timer(0.01, conferir_pasta, once=True)


def montar(estado: Estado) -> None:
    """Página raiz (uma por janela)."""
    tema.aplicar()
    ui.on_exception(_erro_inesperado)
    inatividade.montar(estado)
    preferencias.aplicar_tema()  # sistema, claro ou escuro (Configurações)
    estado.escolher_padrao(estado.agora().date())
    paginas: ui.sub_pages | None = None

    def recarregar() -> None:
        if paginas is not None:
            paginas.refresh()
        sino.refresh()

    def mudou() -> None:
        """Uma tela gravou no banco: o topo (titulares, anos e o sino) se refaz."""
        seletores.refresh()
        sino.refresh()
        faixa_da_pasta.refresh()

    def trocou_a_pasta() -> None:
        mudou()
        if paginas is not None:
            paginas.refresh()

    @ui.refreshable
    def faixa_da_pasta() -> None:
        pasta_dados.faixa(estado, trocou_a_pasta)

    async def conferir_pasta() -> None:
        await run.io_bound(estado.conferir_pasta_escolhida)  # unidade fora do ar demora
        faixa_da_pasta.refresh()

    async def coletar_b3() -> None:
        if estado.coletar_b3_ao_abrir() is not None:
            ui.notify("Consultando a B3 em segundo plano. Pode continuar usando o COIR.")

    def escolher(atributo: str) -> Callable[[ValueChangeEventArguments], None]:
        def mudar(e: ValueChangeEventArguments) -> None:
            setattr(estado, atributo, e.value)
            recarregar()

        return mudar

    @ui.refreshable
    def seletores() -> None:
        hoje = estado.agora().date()
        estado.escolher_padrao(hoje)
        titulares = {t.id: t.nome for t in estado.titulares()}
        if titulares:
            ui.select(titulares, label="Titular", value=estado.titular,
                      on_change=escolher("titular"),
                      ).props("outlined dense options-dense").classes("min-w-[220px]")  # fmt: skip
        ui.select(estado.anos(hoje), label="Ano", value=estado.ano, on_change=escolher("ano"),
                  ).props("outlined dense options-dense").classes("w-[110px]")  # fmt: skip

    @ui.refreshable
    def sino() -> None:
        """Sino com as pendências do titular (as mesmas do Painel); calcula depois de desenhar,
        sem travar a janela."""
        botao = (
            ui.button(icon="notifications_none")
            .props('flat round color=white aria-label="Pendências"')
            .tooltip("Pendências")
            .mark("sino")
        )
        with botao:
            selo = ui.badge("", color="negative").props("floating").mark("sino-quantidade")
            selo.set_visibility(False)
            with ui.menu().props("anchor='bottom right' self='top right'") as menu:
                lista = ui.column().classes("gap-1 p-3 min-w-[300px]")
        with lista:
            ui.label("Calculando…").classes("coir-subtitulo text-sm")

        def ir_para(p: Pendencia, menu: ui.menu) -> Callable[[], None]:
            def ir() -> None:
                menu.close()
                estado.darf_escolhida = p.darf  # a tela DARF abre esta competência
                if p.ano is not None and p.ano != estado.ano:  # o item pode ser de outro ano
                    estado.ano = p.ano
                    seletores.refresh()
                    recarregar()  # já na tela do item: ela se refaz no ano novo
                ui.navigate.to(p.rota)

            return ir

        async def contar() -> None:
            if not estado.pronto:
                lista.clear()
                with lista:
                    ui.label("Nenhuma pendência.").classes("coir-positivo text-sm")
                return
            try:
                itens = await run.io_bound(estado.pendencias)
            except CoirError as erro:
                itens, falha = [], str(erro)
            else:
                falha = ""
            if lista.is_deleted:
                return  # o topo foi refeito (titular, ano, gravação) durante a contagem
            lista.clear()
            with lista:
                ui.label("Pendências").classes("coir-campo-rotulo")
                if falha:
                    ui.label(f"Não foi possível calcular: {falha}").classes("coir-negativo text-sm")
                elif not itens:
                    ui.label("Nenhuma pendência.").classes("coir-positivo text-sm")
                for p in itens or []:
                    ui.item(p.rotulo, on_click=ir_para(p, menu)).props(
                        "clickable dense").classes("text-sm")  # fmt: skip
            if itens:
                botao.props("icon=notifications")
                selo.set_text(str(len(itens)))
                selo.set_visibility(True)

        ui.timer(0.3, contar, once=True)

    @ui.refreshable
    def olho() -> None:
        """Esconde ou mostra os valores em R$ de todas as telas (fica gravado, como o tema)."""
        oculto = mascara.ocultos()
        dica = "Mostrar os valores" if oculto else "Ocultar os valores em R$"
        ui.button(icon="visibility_off" if oculto else "visibility", on_click=alternar_olho).props(
            f'flat round color=white aria-label="{dica}"').tooltip(dica).mark("olho")  # fmt: skip

    def alternar_olho() -> None:
        mascara.alternar()
        olho.refresh()
        recarregar()  # a tela se refaz já com (ou sem) a máscara

    with ui.header().classes("coir-topo items-center gap-4 pl-6 pr-4 py-2"):
        ui.button(icon="menu", on_click=lambda: gaveta.toggle()).props(
            'flat round dense color=white aria-label="Mostrar ou ocultar o menu"'
        ).tooltip("Mostrar ou ocultar o menu").mark(
            "alternar-menu")  # fmt: skip
        cabecalho.marca()
        ui.space()
        andamento.montar(estado.segundo_plano, lambda: sino.refresh())
        with ui.row().classes("items-center gap-4"):
            seletores()
        olho()
        sino()
        if acesso.situacao(estado.banco) is acesso.Situacao.ABERTO:
            ui.button(icon="lock", on_click=lambda: inatividade.bloquear(estado)).props(
                'flat round color=white aria-label="Bloquear o COIR"'
            ).tooltip("Bloquear o COIR").mark("bloquear")
        ui.button(icon="contrast", on_click=preferencias.alternar_tema).props(
            'flat round color=white aria-label="Tema claro ou escuro"'
        ).tooltip("Tema claro ou escuro").mark(
            "alternar-tema")  # fmt: skip

    with (
        ui.left_drawer(value=True, fixed=True, bordered=False)
        .props("width=232 breakpoint=700 show-if-above")
        .classes("coir-lateral p-0") as gaveta
    ):
        menu: dict[str, ui.item] = {}
        for grupo, telas in GRUPOS:
            if not grupo:
                menu |= _itens(telas)
                continue
            # grupo retrátil: clicar no título oculta ou mostra as telas dele
            with ui.expansion(grupo, value=True).props("dense header-class=coir-grupo").mark(
                f"grupo-{grupo}"
            ):  # fmt: skip
                menu |= _itens(telas)
    roteador = ui.context.client.sub_pages_router
    roteador.on_path_changed(lambda caminho: _marcar_menu(menu, caminho))
    _marcar_menu(menu, roteador.current_path)

    with ui.column().classes("w-full max-w-[1400px] mx-auto px-6 py-5 gap-4"):
        faixa_da_pasta()
        ui.timer(0.01, conferir_pasta, once=True)
        if estado.pronto:  # sem titular ainda, a pergunta vem depois da primeira importação
            autorizacao_b3.perguntar_uma_vez(estado, coletar_b3, recarregar)
        for aviso, marca in ((estado.aviso_banco, "aviso-banco"),
                             (estado.aviso_pacote, "aviso-pacote"),
                             (estado.aviso_tabelas, "aviso-tabelas"),
                             (estado.aviso_fonte_b3, "aviso-fonte-b3")):  # fmt: skip
            if aviso:
                ui.label(aviso).classes("coir-carimbo text-sm").mark(marca)
        rotas: dict[str, Callable[..., None]] = {
            t.rota: _construtor(t, estado, mudou) for t in (*TELAS, INICIO)
        }
        rotas["/notas/{nota}"] = _nota(estado, mudou)
        paginas = ui.sub_pages(rotas).classes("w-full relative")
    ocupado.montar()  # "Processando dados, aguarde": cobre o menu e a tela enquanto o COIR grava
