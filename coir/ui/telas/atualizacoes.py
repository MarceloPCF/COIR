"""Tela Atualizações: o que está em dia e o que está velho, com o botão que resolve. Programa,
tabelas da CVM e do Banco Central, tabelas da B3 coletadas neste computador (ADR 0006) e o histórico
antigo da B3, que só uma versão anterior do COIR tem. Os mesmos avisos vão ao sino e ao Painel."""

from collections.abc import Callable
from pathlib import Path
from typing import Literal

from nicegui import events, run, ui

from coir.config import VERSAO, AutorizacaoB3, autorizacao_b3
from coir.domain.formato import quantos
from coir.erros import CoirError
from coir.servicos import atualizacao, coleta_b3, historico_b3
from coir.servicos.estado import Estado
from coir.ui import autorizacao_b3 as pergunta_b3
from coir.ui import clique, dialogos, ocupado, preferencias
from coir.ui.preferencias import AoAbrir
from coir.ui.secao import Selo, secao_com_selo

EVENTO_NOVO = ("evento novo", "eventos novos")

Linha = tuple[str, str]  # a classe da cor e o texto de uma linha do resultado
AO_ABRIR = {
    AoAbrir.NADA: "Não consultar",
    AoAbrir.AVISAR: "Só avisar se houver novidade",
    AoAbrir.ATUALIZAR: "Atualizar as tabelas sozinho",
}


def montar(estado: Estado, ao_mudar: Callable[[], object]) -> None:
    ui.label("Atualizações").classes("coir-titulo-pagina")
    ui.label("A versão do programa e de quando são as tabelas que entram nos cálculos.").classes(
        "coir-subtitulo"
    )
    selos: dict[str, Selo] = {}
    redesenhar: list[Callable[[], None]] = []  # o que cada seção mostra, relido depois de mudar

    def mostrar_selos() -> None:
        situacao = estado.atualizacoes()
        for nome, selo in selos.items():
            if (item := getattr(situacao, nome)) is not None:
                selo.mostrar(item)

    def mudou() -> None:
        """Os selos e as seções desta tela, o sino e o topo mostram a situação nova."""
        mostrar_selos()
        for mostrar in redesenhar:
            mostrar()
        ao_mudar()

    _tudo(estado, mudou, redesenhar)
    selos["programa"] = _programa(estado, redesenhar)
    selos["publicas"] = _publicas(estado, mudou, redesenhar)
    if estado.fonte_b3:  # desligada em fontes.b3, a tela não fala da B3
        selos["bolsa"] = _bolsa(estado, mudou, redesenhar)
        selos["historico"] = _historico(estado, mudou, redesenhar)
    for mostrar in redesenhar:
        mostrar()
    mostrar_selos()


def _data(d: object) -> str:
    return f"{d:%d/%m/%Y}" if d is not None else "sem data"


# ------------------------------------------------------------------------------- atualizar tudo
def _tudo(estado: Estado, mudou: Callable[[], object],
          redesenhar: list[Callable[[], None]]) -> None:  # fmt: skip
    """Um botão para tudo o que dá para atualizar sozinho e a escolha do que fazer ao abrir."""
    with ui.column().classes("coir-folha w-full gap-3"):
        with ui.row().classes("w-full items-center gap-4"):
            botao = ui.button("Atualizar tudo", icon="sync").mark("atualizar-tudo")
            escolha = (
                ui.select(
                    AO_ABRIR,
                    label="Programa, CVM e Banco Central ao abrir",
                    value=preferencias.ao_abrir(),
                    on_change=lambda e: preferencias.escolher_ao_abrir(e.value),
                )
                .props("outlined dense options-dense")
                .classes("w-[340px]")
                .mark("ao-abrir")
            )
        ui.label(
            "O programa não se instala sozinho: quando há versão nova, o COIR avisa. A B3 só é "
            "consultada com a sua autorização."
        ).classes("coir-subtitulo text-sm")
        resultado = ui.column().classes("w-full gap-1").mark("resultado-atualizacao")

    @clique.unico
    async def atualizar() -> None:
        botao.set_enabled(False)
        resultado.clear()
        try:
            # a cortina cobre também as consultas: uma importação começada no meio delas gravaria
            # no banco junto com a troca das tabelas
            with ocupado.processando("Consultando o que há de novo"):
                # uma parte sem resposta não impede as outras
                linhas = [await _verificar_programa(estado), await _atualizar_publicas(estado)]
                if estado.fonte_b3:
                    linhas.append(await _atualizar_b3(estado))
        finally:
            if not botao.is_deleted:  # a tela pode ter sido refeita durante a consulta
                botao.set_enabled(True)
        mudou()
        if resultado.is_deleted:
            return
        with resultado:
            for cor, texto in linhas:
                ui.label(texto).classes(f"{cor} text-sm")

    def mostrar() -> None:
        if not escolha.is_deleted:  # voltar às tabelas de antes muda a escolha
            escolha.set_value(preferencias.ao_abrir())

    botao.on_click(atualizar)
    redesenhar.append(mostrar)


async def _verificar_programa(estado: Estado) -> Linha:
    try:
        nova = await run.io_bound(estado.verificar_versao)
    except CoirError as erro:
        return "coir-negativo", f"Programa: não foi possível verificar: {erro}"
    if nova is None:
        return "coir-positivo", "Programa: você já tem a versão mais nova."
    return "coir-carimbo", f"Programa: há a versão {nova.versao}. Veja abaixo como atualizar."


async def _atualizar_publicas(estado: Estado) -> Linha:
    try:
        if not await run.io_bound(estado.verificar_tabelas):
            return "coir-positivo", "CVM e Banco Central: as tabelas em uso já são as mais novas."
        with ocupado.processando("Atualizando as tabelas e refazendo os cálculos"):
            m = await run.io_bound(estado.baixar_tabelas)
            await run.io_bound(estado.usar_tabelas)
    except (CoirError, OSError) as erro:  # OSError: pasta de dados sem permissão, disco
        return "coir-negativo", f"CVM e Banco Central: tabelas não atualizadas: {erro}"
    selic = f" · Selic de {', '.join(m.selic_nova)}" if m.selic_nova else ""
    return "coir-positivo", ("CVM e Banco Central: tabelas atualizadas · "
                             f"{quantos(m.eventos_novos, *EVENTO_NOVO)}{selic}. "
                             "Cálculos refeitos.")  # fmt: skip


async def _atualizar_b3(estado: Estado) -> Linha:
    if autorizacao_b3() is not AutorizacaoB3.AUTORIZADO:
        return "coir-subtitulo", "B3: nada foi consultado, falta a sua autorização (abaixo)."
    s = coleta_b3.situacao(estado.dados)
    if s.data == estado.agora().date() and not s.falhas and not s.fontes:
        return "coir-positivo", "B3: já coletada hoje (Coletar agora consulta de novo)."
    cor, texto = await _coletar(estado)
    return cor, f"B3: {texto[:1].lower()}{texto[1:]}"


async def _coletar(estado: Estado) -> Linha:
    """A coleta da B3, com a cortina; quem chama mostra o resultado."""
    try:
        with ocupado.processando("Consultando as tabelas públicas da B3"):
            r = await run.io_bound(estado.coletar_b3, (), ocupado.detalhar)
            if r is not None and r.mudou:
                await run.io_bound(estado.preparar, estado.agora())  # renormaliza as notas
    except CoirError as erro:
        return "coir-negativo", f"Tabelas da B3 não atualizadas (seguem as de antes): {erro}"
    novos = f", {quantos(r.eventos_novos, *EVENTO_NOVO)}" if r and r.eventos_novos else ""
    if r is not None and r.fontes:
        faltou = coleta_b3.aviso_fontes(r.fontes)
        return "coir-carimbo", f"Tabelas da B3 atualizadas em parte{novos}. Não vieram: {faltou}"
    return "coir-positivo", f"Tabelas da B3 atualizadas{novos}."


# -------------------------------------------------------------------------------------- seções
def _programa(estado: Estado, redesenhar: list[Callable[[], None]]) -> Selo:
    folha, selo = secao_com_selo(
        "Programa",
        "Para atualizar, baixe o .zip novo e troque a pasta do programa. Os seus dados ficam em "
        "outra pasta e não se perdem.",
        "selo-programa",
    )
    with folha:
        instalada = ui.label("").classes("coir-numero").mark("versao-instalada")
        resultado = ui.row().classes("items-center gap-3").mark("versao-resultado")

    def mostrar() -> None:
        if instalada.is_deleted:
            return
        dia = estado.versao_verificada_em()
        quando = f"verificada em {_data(dia)}" if dia else "ainda não verificada neste computador"
        instalada.set_text(f"Versão {VERSAO} · {quando}")
        resultado.clear()
        if (nova := estado.versao_nova) is None:
            return
        with resultado:
            ui.label(f"Versão nova: {nova.versao}.").classes("coir-carimbo text-sm")
            ui.link("Ver o que mudou", nova.novidades, new_tab=True).mark("versao-novidades")
            ui.link("Como atualizar sem perder os dados", nova.como_atualizar, new_tab=True).mark(
                "versao-como-atualizar"
            )

    redesenhar.append(mostrar)
    return selo


def _publicas(estado: Estado, ao_mudar: Callable[[], object],
              redesenhar: list[Callable[[], None]]) -> Selo:  # fmt: skip
    folha, selo = secao_com_selo(
        "CVM e Banco Central",
        "Eventos dos documentos da CVM, CNPJ das companhias e dos fundos, setores, Selic e dólar.",
        "selo-publicas",
    )
    with folha, ui.row().classes("items-center gap-3"):
        em_uso = ui.label("").classes("coir-numero").mark("tabelas-em-uso")
        voltar = (
            ui.button("Voltar à anterior", icon="undo").props("flat dense").mark("voltar-tabelas")
        )

    def mostrar() -> None:
        if em_uso.is_deleted:
            return
        s = atualizacao.situacao(estado.dados)
        origem = "baixado" if s.baixado else "o da instalação"
        em_uso.set_text(f"Em uso: pacote de {_data(s.em_uso)} ({origem})")
        voltar.set_visibility(s.anterior is not None)

    @clique.unico
    async def desfazer() -> None:
        # o aviso sai na página, não no botão: a tela pode ser refeita (ou trocada) enquanto as
        # tabelas voltam, e avisar pelo botão apagado dava RuntimeError (registro de 11/2026)
        pagina = ui.context.client
        try:
            with ocupado.processando("Voltando às tabelas anteriores"):
                await run.io_bound(estado.voltar_tabelas)
        except CoirError as erro:
            with pagina:
                ui.notify(str(erro), type="negative")
            return
        texto = "Voltou ao pacote anterior."
        with pagina:
            if preferencias.ao_abrir() is AoAbrir.ATUALIZAR:
                # senão a próxima abertura traria de novo as tabelas que acabaram de sair
                preferencias.escolher_ao_abrir(AoAbrir.AVISAR)
                texto += " Ao abrir, o COIR agora só avisa quando houver tabelas novas."
            ui.notify(texto, type="positive", multi_line=True)
        ao_mudar()

    voltar.on_click(desfazer)
    redesenhar.append(mostrar)
    return selo


TIPO_DO_AVISO: dict[str, Literal["negative", "warning", "positive"]] = {
    "coir-negativo": "negative",
    "coir-carimbo": "warning",
    "coir-positivo": "positive",
}
ESCOLHA_B3 = {
    AutorizacaoB3.AUTORIZADO: "Consulta à B3: autorizada por você",
    AutorizacaoB3.RECUSADO: "Consulta à B3: não autorizada",
    AutorizacaoB3.NAO_PERGUNTADO: "Consulta à B3: ainda sem a sua resposta (nada é consultado)",
}


def _bolsa(estado: Estado, ao_mudar: Callable[[], object],
           redesenhar: list[Callable[[], None]]) -> Selo:  # fmt: skip
    """Tabelas da B3 coletadas neste computador (ADR 0006): de quando são, coletar agora, voltar à
    coleta anterior, a autorização, a coleta ao abrir e o cadastro de ativos, que entra por
    arquivo."""
    folha, selo = secao_com_selo(
        "B3, coletada neste computador",
        "Ativos, eventos e proventos das páginas públicas da B3. Só com a sua autorização, vão à "
        "B3 os códigos das empresas e dos fundos das suas notas e planilhas. CPF, conta, "
        "quantidades e valores não saem do computador.",
        "selo-b3",
    )
    with folha:
        with ui.row().classes("items-center gap-3"):
            escolha = ui.label("").classes("text-sm").mark("b3-autorizacao")
            retirar = (ui.button("Retirar a autorização").props("flat dense")
                       .mark("retirar-b3"))  # fmt: skip
            autorizar = ui.button("Autorizar…").props("flat dense").mark("autorizar-b3-abrir")
        em_uso = ui.label("").classes("coir-numero").mark("b3-em-uso")
        faltas = ui.label("").classes("coir-subtitulo text-sm").mark("b3-sem-resposta")
        with ui.row().classes("items-center gap-3"):
            botao = ui.button("Coletar agora", icon="sync").props("outline").mark("coletar-b3")
            voltar = ui.button("Voltar à anterior", icon="undo").props("flat").mark("voltar-b3")
        ui.checkbox(
            f"Coletar ao abrir o app, se a última coleta tiver mais de {coleta_b3.DIAS_AO_ABRIR} "
            "dias",
            value=preferencias.coletar_b3_ao_abrir(),
            on_change=lambda e: preferencias.escolher_coletar_b3_ao_abrir(bool(e.value)),
        ).mark("coletar-b3-ao-abrir")
        cadastro = ui.label("").classes("coir-numero").mark("cadastro-b3")
        fora = ui.label("").classes("coir-negativo text-sm").mark("cadastro-b3-faltam")
        # o passo a passo só aparece quando há o que fazer; o manual da tela o tem sempre
        como = (
            ui.label(
                "No site da B3, abra o Boletim Diário do Mercado, vá em Renda variável > Resumo de "
                "ações, baixe em CSV a tabela Cadastro de instrumentos e escolha o arquivo aqui, "
                "sem abrir no Excel nem mudar o nome."
            )
            .classes("coir-subtitulo text-sm")
            .mark("cadastro-b3-como")
        )
        envio = (
            ui.upload(label="Importar cadastro de ativos (.csv)", auto_upload=True)
            .props('accept=".csv,text/csv" flat')
            .classes("coir-envio min-w-[340px]")
            .mark("enviar-cadastro-b3")
        )

    def mostrar() -> None:
        if em_uso.is_deleted:
            return
        autorizada = autorizacao_b3() is AutorizacaoB3.AUTORIZADO
        escolha.set_text(ESCOLHA_B3[autorizacao_b3()])
        retirar.set_visibility(autorizada)
        autorizar.set_visibility(not autorizada)
        s = coleta_b3.situacao(estado.dados)
        if s.data is None:
            de_antes = f" · em uso: {s.semente}, da versão anterior do COIR" if s.semente else ""
            em_uso.set_text(f"Nenhuma coleta neste computador ainda{de_antes}")
        else:
            em_uso.set_text(
                f"Em uso: coleta de {_data(s.data)} · "
                f"{quantos(s.emissores, 'emissor', 'emissores')}"
            )
        sem = [f"Sem resposta na última coleta: {', '.join(s.falhas)} (a próxima tenta de "
               "novo)."] if s.falhas else []  # fmt: skip
        if s.fontes:
            sem.append(f"Não vieram na última tentativa: {coleta_b3.aviso_fontes(s.fontes)}. "
                       "Nelas valem os dados de antes.")  # fmt: skip
        faltas.set_text(" ".join(sem))
        faltas.set_visibility(bool(sem))
        voltar.set_visibility(s.anterior is not None)
        c = coleta_b3.cadastro(estado.dados, estado.banco)
        cadastro.set_text(f"Cadastro de ativos: {_data(c.data)}" if c.data
                          else "Cadastro de ativos: nenhum")  # fmt: skip
        fora.set_text(f"Ativos das suas notas fora do cadastro: {', '.join(c.faltam)}. Eventos "
                      "deles podem faltar.")  # fmt: skip
        fora.set_visibility(bool(c.faltam))
        como.set_visibility(bool(c.faltam) or c.data is None)

    recusa: list[ui.notification] = []  # a da última tentativa, enquanto não for fechada

    @clique.longo
    async def importar_cadastro(e: events.UploadEventArguments) -> None:
        pagina = ui.context.client
        while recusa:
            recusa.pop().dismiss()
        try:
            conteudo = await e.file.read()
            with ocupado.processando("Conferindo o cadastro de ativos da B3"):
                r = await run.io_bound(estado.importar_cadastro_b3, conteudo, e.file.name)
                if r is not None and r.mudou:
                    await run.io_bound(estado.preparar, estado.agora())  # renormaliza as notas
        except CoirError as erro:
            with pagina:
                # fica até fechar: a data em uso não muda, e a recusa passaria despercebida
                recusa.append(ui.notification(
                    f"Cadastro não importado: {erro}", type="negative", multi_line=True,
                    timeout=None, close_button="Fechar"))  # fmt: skip
            return
        finally:
            if not envio.is_deleted:
                envio.reset()  # o mesmo arquivo pode ser escolhido de novo
        if r is None:
            return
        if r.mudou:
            ao_mudar()
        with pagina:
            if r.mudou:
                ui.notify(f"Cadastro de ativos de {_data(r.data)} em uso: "
                          f"{quantos(r.novos, 'ativo novo', 'ativos novos')}.",
                          type="positive")  # fmt: skip
            else:
                ui.notify(f"O cadastro de {_data(r.data)} já estava em uso.")
        if not em_uso.is_deleted:
            mostrar()

    async def pedir() -> None:
        if autorizacao_b3() is AutorizacaoB3.AUTORIZADO:
            await coletar()
        else:
            pergunta_b3.perguntar(estado, coletar, mostrar)

    async def so_autorizar() -> None:
        ui.notify("Consulta à B3 autorizada.", type="positive")

    def cancelar_autorizacao() -> None:
        if pergunta_b3.gravar(False):
            ui.notify("Autorização retirada: o COIR não consulta mais a B3.")
        mostrar()

    @clique.unico
    async def coletar() -> None:
        pagina = ui.context.client
        cor, texto = await _coletar(estado)
        with pagina:
            ui.notify(texto, type=TIPO_DO_AVISO[cor], multi_line=True)
        if cor != "coir-negativo":
            ao_mudar()

    @clique.unico
    async def desfazer() -> None:
        try:
            with ocupado.processando("Voltando às tabelas da B3 da coleta anterior"):
                await run.io_bound(coleta_b3.voltar, estado.dados)
                estado.recarregar_referencias()
                await run.io_bound(estado.preparar, estado.agora())
        except CoirError as erro:
            ui.notify(str(erro), type="negative")
            return
        ao_mudar()
        ui.notify("Voltou às tabelas da B3 da coleta anterior.", type="positive")
        if not em_uso.is_deleted:
            mostrar()

    botao.on_click(pedir)
    retirar.on_click(cancelar_autorizacao)
    autorizar.on_click(lambda: pergunta_b3.perguntar(estado, so_autorizar, mostrar))
    voltar.on_click(desfazer)
    envio.on_upload(importar_cadastro)
    redesenhar.append(mostrar)
    return selo


def _milhar(n: int) -> str:
    return f"{n:,}".replace(",", ".")


def _historico(estado: Estado, ao_mudar: Callable[[], object],
               redesenhar: list[Callable[[], None]]) -> Selo:  # fmt: skip
    """O histórico que a B3 não lista mais, da pasta ou do zip de uma versão anterior que o usuário
    ainda tem. A tela não manda baixar versão antiga: seria distribuir de novo dados da B3."""
    folha, selo = secao_com_selo(
        "Histórico antigo da B3",
        "Sem ele, um desdobramento ou grupamento antigo pode faltar no preço médio. A B3 não o "
        "lista mais: vem de uma versão do COIR da 3.1.1 à 3.1.9 que ainda esteja neste computador.",
        "selo-historico",
    )
    with folha:
        em_uso = ui.label("").classes("coir-numero").mark("historico-em-uso")
        with ui.row().classes("items-center gap-3"):
            ui.button(
                "Escolher a pasta ou o zip…",
                icon="folder_open",
                on_click=lambda: _trazer(estado, ao_mudar),
            ).props("outline").mark("trazer-historico")
            nao_tenho = ui.checkbox(
                "Não tenho versão anterior (não avisar mais)",
                value=estado.sem_versao_anterior(),
                on_change=lambda e: dispensar(bool(e.value)),
            ).mark("sem-versao-anterior")

    def dispensar(sim: bool) -> None:
        try:
            estado.dispensar_historico_b3(sim)
        except (CoirError, OSError) as erro:
            ui.notify(f"A escolha não foi gravada: {erro}", type="negative")
            return
        ao_mudar()

    def mostrar() -> None:
        if em_uso.is_deleted:
            return
        semente = coleta_b3.situacao(estado.dados).semente
        em_uso.set_text(f"Em uso: {semente}" if semente else "")
        em_uso.set_visibility(bool(semente))
        nao_tenho.set_visibility(not semente)

    redesenhar.append(mostrar)
    return selo


def _trazer(estado: Estado, ao_mudar: Callable[[], object]) -> None:
    """Escolher, conferir o que foi achado e só então trazer."""
    achado: list[historico_b3.Achado] = []
    with ui.dialog() as janela, ui.card().classes("w-[620px] max-w-full gap-3"):
        ui.label("Trazer o histórico da versão anterior").classes("coir-titulo text-base")
        ui.label(
            "Escolha a pasta do programa antigo (a que tem o COIR.exe) ou o zip que você baixou "
            "dele. Só as tabelas da B3 são lidas; as suas notas e o que você lançou não mudam."
        ).classes("text-sm")
        with ui.row().classes("items-center gap-3"):
            ui.button("Escolher a pasta", icon="folder", on_click=lambda: procurar(False)).props(
                "outline").mark("historico-pasta")  # fmt: skip
            ui.button("Escolher o zip", icon="folder_zip", on_click=lambda: procurar(True)).props(
                "outline").mark("historico-zip")  # fmt: skip
        campo = (ui.input("Ou cole o caminho aqui e aperte Enter").props("outlined dense")
                 .classes("w-full").mark("historico-caminho"))  # fmt: skip
        resultado = ui.label("").classes("text-sm").mark("historico-achado")
        with ui.row().classes("w-full justify-end"):
            ui.button("Cancelar", on_click=janela.close).props("flat")
            trazer = ui.button("Trazer").mark("historico-confirmar")
    trazer.disable()

    def esquecer() -> None:
        """O caminho mudou: o que foi achado no anterior não vale mais."""
        achado.clear()
        trazer.disable()
        resultado.set_text("")

    @clique.longo
    async def procurar(zip_: bool) -> None:
        escolher = dialogos.escolher_zip if zip_ else dialogos.escolher_pasta
        escolhido = await escolher(None)
        if escolhido is not None and not campo.is_deleted:
            campo.set_value(str(escolhido))
            await conferir()

    async def conferir() -> None:
        esquecer()
        texto = str(campo.value or "").strip().strip('"')
        if not texto or not Path(texto).is_absolute():
            _dizer("Informe o caminho completo da pasta ou do zip.", ok=False)
            return
        try:
            novo = await run.io_bound(historico_b3.procurar, Path(texto))
        except CoirError as erro:
            _dizer(f"{str(erro)[:1].upper()}{str(erro)[1:]}.", ok=False)
            return
        if novo is None or resultado.is_deleted:
            return  # o programa está fechando, ou a tela foi refeita durante a leitura
        achado.append(novo)
        de = f"Tabelas de {_data(novo.data)}" if novo.data else "Tabelas encontradas"
        _dizer(f"{de}: {_milhar(novo.eventos)} eventos e {_milhar(novo.proventos)} proventos.",
               ok=True)  # fmt: skip
        trazer.enable()

    def _dizer(texto: str, ok: bool) -> None:
        if resultado.is_deleted:
            return
        resultado.set_text(texto)
        resultado.classes(add="coir-positivo" if ok else "coir-negativo",
                          remove="coir-negativo" if ok else "coir-positivo")  # fmt: skip

    @clique.unico
    async def confirmar() -> None:
        if not achado:
            return
        escolhido = achado[0]
        pagina = ui.context.client
        janela.close()
        try:
            with ocupado.processando("Trazendo o histórico antigo da B3 e refazendo os cálculos"):
                trazidas = await run.io_bound(estado.trazer_historico_b3, escolhido)
                await run.io_bound(estado.preparar, estado.agora())  # renormaliza as notas
        except (CoirError, OSError) as erro:
            with pagina:
                ui.notify(f"Histórico não trazido: {erro}", type="negative", multi_line=True)
            return
        ao_mudar()
        if trazidas is None:
            return
        fora = ""
        if trazidas.divergentes:
            antigos = quantos(
                trazidas.divergentes, "evento antigo ficou", "eventos antigos ficaram"
            )
            fora = (f" {antigos} de fora por contradizer um em uso (detalhe no registro de "
                    "atividades).")  # fmt: skip
        with pagina:
            ui.notify(
                f"Histórico em uso: {quantos(trazidas.eventos, 'evento', 'eventos')} e "
                f"{quantos(trazidas.proventos, 'provento', 'proventos')} a mais. Carteira e "
                f"apuração refeitas.{fora}",
                type="positive", multi_line=True,
            )  # fmt: skip

    campo.on("keydown.enter", conferir)
    campo.on_value_change(lambda _: esquecer())
    trazer.on_click(confirmar)
    janela.open()
