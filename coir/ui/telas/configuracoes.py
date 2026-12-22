"""Tela 18 — Configurações, em seções: pasta de dados, aparência, backups (fazer agora e
restaurar, com cópia do banco atual antes) e o registro de atividades (sem CPF nem nome)."""

from collections.abc import Callable

from nicegui import events, run, ui

from coir.config import ARQUIVO_REGISTRO, VERSAO, AutorizacaoB3, autorizacao_b3
from coir.erros import CoirError
from coir.reports.modelo import Coluna
from coir.servicos import atualizacao, coleta_b3, importacao, manutencao, versao
from coir.servicos.estado import Estado
from coir.ui import autorizacao_b3 as pergunta_b3
from coir.ui import clique, ocupado, pasta_variavel, preferencias, tabela
from coir.ui.abrir import abrir

COLUNAS_REGISTRO = (Coluna("Data e hora"), Coluna("Tipo"), Coluna("Área"), Coluna("O que houve"))


def _tamanho(n: int) -> str:
    return f"{n / 1_048_576:.1f} MB".replace(".", ",") if n >= 1_048_576 else f"{n // 1024} KB"


def _secao(titulo: str, texto: str) -> ui.column:
    with ui.column().classes("coir-folha w-full gap-2") as coluna:
        ui.label(titulo).classes("coir-titulo text-base")
        ui.label(texto).classes("coir-subtitulo text-sm")
    return coluna


def montar(estado: Estado, ao_mudar: Callable[[], object]) -> None:
    ui.label("Configurações").classes("coir-titulo-pagina")
    ui.label("Onde ficam os dados, a aparência, os backups e o registro de atividades.").classes(
        "coir-subtitulo"
    )
    with _secao("Pasta de dados", "Notas em PDF, banco, backups, comprovantes e relatórios."):
        with ui.row().classes("items-center gap-3"):
            ui.label(str(estado.dados)).classes("coir-numero").mark("pasta-atual")
            ui.button(
                "Trocar a pasta", icon="folder", on_click=lambda: ui.navigate.to("/inicio")
            ).props("flat")
        pasta_variavel.avisar(estado)

    with _secao("Aparência", "O tema segue o Windows ou fica fixo; vale nas próximas aberturas."):
        ui.radio(
            {"sistema": "Como o sistema", "claro": "Claro", "escuro": "Escuro"},
            value=preferencias.tema(),
            on_change=lambda e: preferencias.escolher_tema(e.value),
        ).props("inline").mark("tema")

    _programa(estado)
    _tabelas_b3(estado, ao_mudar)
    _tabelas(estado, ao_mudar)
    _corretoras(estado)

    with _secao(
        "Backups",
        "O COIR copia o banco antes de importar e de migrar (os 10 mais recentes ficam). "
        "Restaurar volta o banco àquele momento; o banco atual vira um backup antes, para "
        "poder desfazer.",
    ):
        ui.button("Fazer backup agora", icon="backup", on_click=lambda: fazer()).mark(
            "fazer-backup"
        )
        lista = ui.column().classes("w-full gap-0")

    def mostrar_backups() -> None:
        if lista.is_deleted:
            return  # chamado depois do backup: a tela foi refeita enquanto ele era feito
        lista.clear()
        with lista:
            copias = manutencao.backups(estado.banco)
            if not copias:
                ui.label("Nenhum backup ainda.").classes("coir-subtitulo text-sm")
            for b in copias:
                with ui.row().classes("coir-item-lista w-full items-center gap-4 py-1"):
                    quando = f"{b.feito_em:%d/%m/%Y %H:%M:%S}" if b.feito_em else b.caminho.name
                    ui.label(quando).classes("coir-numero w-[170px]")
                    ui.label(_tamanho(b.tamanho)).classes("coir-subtitulo text-sm w-[80px]")
                    ui.space()
                    ui.button("Restaurar", icon="restore", on_click=_confirmar(b, restaurar)).props(
                        "flat dense"
                    ).mark(f"restaurar-{b.caminho.name}")

    @clique.unico
    async def fazer() -> None:
        try:
            destino = await run.io_bound(manutencao.fazer_agora, estado.banco, estado.agora())
        except CoirError as erro:
            ui.notify(str(erro), type="negative")
            return
        ui.notify(f"Backup feito: {destino.name}", type="positive")
        mostrar_backups()

    @clique.unico
    async def restaurar(b: manutencao.Backup) -> None:
        try:
            with ocupado.processando("Restaurando o backup"):
                await run.io_bound(manutencao.restaurar, estado.banco, b.caminho, estado.agora())
        except CoirError as erro:
            ui.notify(f"Restauração não feita: {erro}", type="negative", multi_line=True)
            return
        estado.invalidar()
        estado.escolher_padrao(estado.agora().date())
        ao_mudar()
        ui.notify("Banco restaurado. O anterior ficou na lista de backups.", type="positive")
        mostrar_backups()

    mostrar_backups()

    _registro(estado)
    _licenca()


def _licenca() -> None:
    """Avisos legais da AGPL (seção 0, "Appropriate Legal Notices"): copyright, sem garantia,
    licença e onde está o código-fonte desta versão."""
    with (
        _secao(
            "Licença e código-fonte",
            "Copyright © MarceloPCF. O COIR é software livre: você pode usar, copiar, estudar, "
            "modificar e redistribuir nos termos da GNU Affero General Public License, versão 3 "
            "ou posterior (AGPL-3.0-or-later). É oferecido sem nenhuma garantia, nos termos da "
            "licença. O texto da licença (LICENSE.txt) e os avisos das bibliotecas de terceiros "
            "(AVISOS-DE-TERCEIROS.txt) estão na pasta do programa.",
        ),
        ui.row().classes("items-center gap-4 text-sm"),
    ):
        ui.link(
            "Código-fonte desta versão",
            f"https://github.com/{atualizacao.REPOSITORIO}/tree/v{VERSAO}",
            new_tab=True,
        ).mark("codigo-fonte")
        ui.link(
            "Texto da licença", "https://www.gnu.org/licenses/agpl-3.0.html", new_tab=True
        ).mark("texto-licenca")


def _registro(estado: Estado) -> None:
    with _secao(
        "Registro de atividades",
        "O que o COIR fez e os problemas que encontrou (importações, backups, migrações, "
        "atualizações e erros), o mais recente primeiro. Clique numa linha com detalhe técnico "
        "para vê-lo. O registro mascara CPF e não grava os dados das consultas.",
    ):
        with ui.row().classes("items-center gap-4"):
            problemas = ui.switch("Só avisos e erros", value=False).mark("registro-problemas")
            ui.button("Ler de novo", icon="refresh", on_click=lambda: ler()).props(
                "flat dense"
            ).tooltip("Mostra o que foi registrado depois que esta tela abriu")
            ui.button("Abrir a pasta", icon="folder_open",
                      on_click=lambda: abrir(estado.dados / ARQUIVO_REGISTRO.parent),
                      ).props("flat dense")  # fmt: skip
        entradas: list[manutencao.EntradaRegistro] = []
        grade = tabela.grade(COLUNAS_REGISTRO, [], larguras=(150, 100, 190, None),
                             altura="h-[360px]", ao_clicar=lambda i: detalhe(i))  # fmt: skip
        grade.mark("registro")
        grade.options["columnDefs"][-1]["flex"] = 1  # a mensagem ocupa o resto da largura
        grade.options["overlayNoRowsTemplate"] = "Nada registrado ainda."

        def ler() -> None:
            entradas[:] = [e for e in manutencao.registro(estado.dados)
                           if e.problema or not problemas.value]  # fmt: skip
            tabela.atualizar(grade, COLUNAS_REGISTRO, [
                (f"{e.quando:%d/%m/%Y %H:%M:%S}", e.tipo, e.area,
                 e.mensagem + (" (ver detalhe)" if e.detalhe else ""))
                for e in entradas
            ], chaves=list(range(len(entradas))))  # fmt: skip

        def detalhe(indice: object) -> None:
            if not isinstance(indice, int) or not entradas[indice].detalhe:
                return
            e = entradas[indice]
            with ui.dialog() as janela, ui.card().classes("w-[900px] max-w-full"):
                ui.label(f"{e.tipo} · {e.area} · {e.quando:%d/%m/%Y %H:%M:%S}").classes(
                    "coir-titulo text-base")  # fmt: skip
                ui.label(e.mensagem)
                ui.label("Detalhe técnico (para enviar junto com o pedido de ajuda):").classes(
                    "coir-subtitulo text-xs")  # fmt: skip
                ui.code(e.detalhe, language="text").classes("w-full max-h-[50vh] overflow-auto")
                ui.button("Fechar", on_click=janela.close).props("flat")
            janela.open()

        problemas.on_value_change(lambda _: ler())
        ler()


def _data(d: object) -> str:
    return f"{d:%d/%m/%Y}" if d is not None else "sem data"


def _programa(estado: Estado) -> None:
    with _secao(
        "Versão do programa",
        "Consulta a área de downloads do site do COIR e só avisa: nada é baixado nem instalado "
        "sozinho. Para atualizar, baixe o .zip novo e troque a pasta do programa; os dados ficam "
        "na pasta de dados e o banco é migrado com backup na primeira abertura.",
    ):
        with ui.row().classes("items-center gap-3"):
            ui.label(f"Instalada: {VERSAO}").classes("coir-numero").mark("versao-instalada")
            botao = ui.button("Verificar nova versão", icon="update").mark("verificar-versao")
        resultado = ui.row().classes("items-center gap-3").mark("versao-resultado")

    async def verificar() -> None:
        botao.set_enabled(False)
        resultado.clear()
        try:
            nova = await run.io_bound(versao.nova, obter=estado.baixar)
        except CoirError as erro:
            if not resultado.is_deleted:
                with resultado:
                    ui.label(f"Não foi possível verificar: {erro}").classes(
                        "coir-negativo text-sm")  # fmt: skip
            return
        finally:
            if not botao.is_deleted:  # a tela pode ter sido refeita durante a consulta
                botao.set_enabled(True)
            estado.versao_verificada = True
        estado.versao_nova = nova
        if resultado.is_deleted:
            return
        with resultado:
            if nova is None:
                ui.label("Você já tem a versão mais nova.").classes("coir-positivo text-sm")
            else:
                ui.label(f"Versão nova: {nova.versao}.").classes("coir-carimbo text-sm")
                ui.link("Ver o que mudou", nova.novidades, new_tab=True).mark("versao-novidades")
                ui.link("Como atualizar sem perder os dados", nova.como_atualizar,
                        new_tab=True).mark("versao-como-atualizar")  # fmt: skip

    botao.on_click(verificar)


def _tabelas(estado: Estado, ao_mudar: Callable[[], object]) -> None:
    with _secao(
        "Pacote público (eventos da CVM, CNPJ e Selic)",
        "Eventos dos documentos da CVM, CNPJ das companhias e dos fundos, setores e Selic, do "
        "pacote público do COIR (área de downloads do site do COIR). Só baixa dados públicos: "
        "nada da sua carteira sai do computador. Sem internet, vale o pacote que já está em uso.",
    ):
        em_uso = ui.label("").classes("coir-numero").mark("tabelas-em-uso")
        with ui.row().classes("items-center gap-3"):
            botao = ui.button("Verificar e atualizar", icon="sync").mark("verificar-tabelas")
            voltar = (
                ui.button("Voltar à anterior", icon="undo").props("flat").mark("voltar-tabelas")
            )
        ui.checkbox(
            "Verificar ao abrir o app se há tabelas ou versão do COIR novas (só consulta)",
            value=preferencias.verificar_tabelas(),
            on_change=lambda e: preferencias.escolher_verificar_tabelas(bool(e.value)),
        ).mark("verificar-ao-abrir")
        novo = ui.column().classes("w-full gap-1").mark("pacote-novo")

    def mostrar() -> None:
        s = atualizacao.situacao(estado.dados)
        origem = "baixado" if s.baixado else "o da instalação"
        em_uso.set_text(f"Em uso: pacote de {_data(s.em_uso)} ({origem}) · instalação: "
                        f"{_data(s.instalacao)}")  # fmt: skip
        voltar.set_visibility(s.anterior is not None)

    @clique.longo
    async def verificar() -> None:
        botao.set_enabled(False)
        novo.clear()
        try:
            remoto = await run.io_bound(atualizacao.verificar, estado.baixar)
            estado.remoto, estado.verificado = remoto, True
            if remoto is None or not atualizacao.mais_novo(estado.dados, remoto):
                if novo.is_deleted:
                    return
                with novo:
                    ui.label("As tabelas em uso já são as mais novas.").classes("coir-subtitulo")
                return
            mudancas = await run.io_bound(atualizacao.preparar, estado.dados, remoto,
                                          estado.baixar)  # fmt: skip
        except CoirError as erro:
            ui.notify(str(erro), type="negative", multi_line=True)
            return
        finally:
            if not botao.is_deleted:  # a tela pode ter sido refeita durante a consulta
                botao.set_enabled(True)
        if novo.is_deleted:  # a tela foi refeita durante a consulta
            return
        selic = f" · Selic de {', '.join(mudancas.selic_nova)}" if mudancas.selic_nova else ""
        with novo, ui.row().classes("items-center gap-3"):
            texto = f"Novo: {_data(remoto.data)} · {mudancas.eventos_novos} evento(s){selic}"
            ui.label(texto).classes("coir-numero")
            ui.button("Aplicar", icon="download_done", on_click=aplicar).props("unelevated").mark(
                "aplicar-tabelas")  # fmt: skip

    @clique.unico
    async def aplicar() -> None:
        # o aviso sai na página, não no botão: a tela pode ser refeita (ou trocada) durante a
        # aplicação, e avisar pelo botão apagado dava RuntimeError (registro de 11/2026)
        pagina = ui.context.client
        try:
            with ocupado.processando("Atualizando as tabelas e refazendo os cálculos"):
                await run.io_bound(atualizacao.aplicar, estado.dados)
                estado.recarregar_referencias()
                # renormaliza as notas, se preciso
                await run.io_bound(estado.preparar, estado.agora())
        except (CoirError, OSError) as erro:  # OSError: pasta de dados sem permissão, disco
            with pagina:
                ui.notify(f"Tabelas não aplicadas: {erro}", type="negative", multi_line=True)
            return
        ao_mudar()
        with pagina:
            ui.notify("Tabelas atualizadas. Carteira e apuração refeitas.", type="positive")
        if not novo.is_deleted:  # a tela pode ter sido refeita durante a aplicação
            novo.clear()
            mostrar()

    @clique.unico
    async def desfazer() -> None:
        try:
            with ocupado.processando("Voltando às tabelas anteriores"):
                await run.io_bound(atualizacao.voltar, estado.dados)
                estado.recarregar_referencias()
                await run.io_bound(estado.preparar, estado.agora())
        except CoirError as erro:
            ui.notify(str(erro), type="negative")
            return
        ao_mudar()
        ui.notify("Voltou ao pacote anterior.", type="positive")
        if not em_uso.is_deleted:
            mostrar()

    botao.on_click(verificar)
    voltar.on_click(desfazer)
    mostrar()


ESCOLHA_B3 = {
    AutorizacaoB3.AUTORIZADO: "Consulta à B3: autorizada por você",
    AutorizacaoB3.RECUSADO: "Consulta à B3: não autorizada",
    AutorizacaoB3.NAO_PERGUNTADO: "Consulta à B3: ainda sem a sua resposta (nada é consultado)",
}


def _tabelas_b3(estado: Estado, ao_mudar: Callable[[], object]) -> None:
    """Tabelas da B3 coletadas neste computador (ADR 0006): de quando são, coletar agora, voltar à
    coleta anterior, a autorização, a coleta ao abrir e o cadastro de ativos, que entra por
    arquivo. Some com a fonte da bolsa desligada (fontes.b3)."""
    if not estado.fonte_b3:
        return
    with _secao(
        "Tabelas da B3 (coletadas neste computador)",
        "Ativos, nomes de pregão, eventos e proventos, das páginas públicas da B3. Só com a sua "
        "autorização, vão à B3 os códigos das empresas e dos fundos das suas notas e planilhas "
        "(PETR, por exemplo). Nenhum CPF, conta, quantidade ou valor sai do computador. Sem "
        "internet, valem as da última coleta.",
    ):
        with ui.row().classes("items-center gap-3"):
            escolha = ui.label("").classes("text-sm").mark("b3-autorizacao")
            retirar = (ui.button("Retirar a autorização").props("flat dense")
                       .mark("retirar-b3"))  # fmt: skip
            autorizar = ui.button("Autorizar…").props("flat dense").mark("autorizar-b3-abrir")
        em_uso = ui.label("").classes("coir-numero").mark("b3-em-uso")
        faltas = ui.label("").classes("coir-subtitulo text-sm").mark("b3-sem-resposta")
        with ui.row().classes("items-center gap-3"):
            botao = ui.button("Coletar agora", icon="sync").mark("coletar-b3")
            voltar = ui.button("Voltar à anterior", icon="undo").props("flat").mark("voltar-b3")
        ui.checkbox(
            f"Coletar ao abrir o app, se a última coleta tiver mais de {coleta_b3.DIAS_AO_ABRIR} "
            "dias",
            value=preferencias.coletar_b3_ao_abrir(),
            on_change=lambda e: preferencias.escolher_coletar_b3_ao_abrir(bool(e.value)),
        ).mark("coletar-b3-ao-abrir")
        cadastro = ui.label("").classes("coir-numero").mark("cadastro-b3")
        ui.label(
            "O cadastro diz de que ativo é cada evento. A B3 não o entrega ao COIR: quando faltar "
            "um ativo das suas notas, baixe o CSV Cadastro de Instrumentos (Listado) no Boletim "
            "Diário do Mercado, no site da B3, e escolha o arquivo aqui, sem abrir no Excel."
        ).classes("coir-subtitulo text-sm")
        fora = ui.label("").classes("coir-negativo text-sm").mark("cadastro-b3-faltam")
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
            em_uso.set_text("Nenhuma coleta neste computador ainda")
        else:
            em_uso.set_text(f"Em uso: coleta de {_data(s.data)} · {s.emissores} emissor(es)")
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

    recusa: list[ui.notification] = []  # a da última tentativa, enquanto não for fechada

    @clique.longo
    async def importar_cadastro(e: events.UploadEventArguments) -> None:
        pagina = ui.context.client
        while recusa:
            recusa.pop().dismiss()
        try:
            conteudo = await e.file.read()
            with ocupado.processando("Conferindo o cadastro de ativos da B3"):
                r = await run.io_bound(estado.importar_cadastro_b3, conteudo)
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
                ui.notify(f"Cadastro de ativos de {_data(r.data)} em uso: {r.novos} ativo(s) "
                          "novo(s).", type="positive")  # fmt: skip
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
        try:
            with ocupado.processando("Consultando as tabelas públicas da B3"):
                r = await run.io_bound(estado.coletar_b3, (), ocupado.detalhar)
                if r is not None and r.mudou:
                    await run.io_bound(estado.preparar, estado.agora())  # renormaliza as notas
        except CoirError as erro:
            with pagina:
                ui.notify(f"Tabelas da B3 não atualizadas (seguem as de antes): {erro}",
                          type="negative", multi_line=True)  # fmt: skip
            return
        if r is not None and r.mudou:
            ao_mudar()
        with pagina:
            novos = f", {r.eventos_novos} evento(s) novo(s)" if r and r.eventos_novos else ""
            if r is not None and r.fontes:
                ui.notify(f"Tabelas da B3 atualizadas em parte{novos}. Não vieram: "
                          f"{coleta_b3.aviso_fontes(r.fontes)}",
                          type="warning", multi_line=True)  # fmt: skip
            else:
                ui.notify(f"Tabelas da B3 atualizadas{novos}.", type="positive")
        if not em_uso.is_deleted:
            mostrar()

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
    mostrar()


def _corretoras(estado: Estado) -> None:
    """As corretoras que o usuário disse quais são (notas que nenhum perfil reconhece); só
    aparece se houver alguma. Esquecer faz a pergunta voltar na próxima importação."""
    escolhas = importacao.escolhas_de_corretora(estado.banco)
    if not escolhas:
        return
    with _secao(
        "Corretoras escolhidas",
        "Notas de corretora que o COIR não identifica sozinho são lidas pela corretora que você "
        "escolheu. Esquecer faz a pergunta voltar na próxima importação; as notas já gravadas "
        "ficam como entraram.",
    ).mark("corretoras-escolhidas"):
        lista = ui.column().classes("w-full gap-0")

    def mostrar() -> None:
        if lista.is_deleted:
            return
        lista.clear()
        atuais = importacao.escolhas_de_corretora(estado.banco)
        with lista:
            if not atuais:
                ui.label("Nenhuma escolha guardada.").classes("coir-subtitulo text-sm")
            for e in atuais:
                nome = (
                    "outra (nenhuma das conhecidas)"
                    if e.corretora == importacao.OUTRA
                    else e.corretora
                )
                with ui.row().classes("coir-item-lista w-full items-center gap-4 py-1"):
                    ui.label(e.impresso).classes("coir-numero w-[260px]")
                    ui.label(nome + (" · já gravou notas" if e.usada else "")).classes("text-sm")
                    ui.space()
                    botao = ui.button("Esquecer", icon="delete_outline",
                                      on_click=_esquecer(e.chave)).props("flat dense")  # fmt: skip
                    botao.mark(f"esquecer-{e.chave}")
                    if e.usada:  # relidas por outro nome, as notas gravadas entrariam em dobro
                        botao.disable()
                        botao.tooltip("Já gravou notas: para trocar, desfaça antes a importação")

    def _esquecer(chave: str) -> Callable[[], object]:
        @clique.unico
        async def esquecer() -> None:
            try:
                await run.io_bound(importacao.esquecer_corretora, estado.banco, chave)
            except CoirError as erro:
                ui.notify(str(erro), type="negative")
                return
            ui.notify("Escolha esquecida: a pergunta volta na próxima importação.")
            mostrar()

        return esquecer

    mostrar()


def _confirmar(
    b: manutencao.Backup, restaurar: Callable[[manutencao.Backup], object]
) -> Callable[[], None]:
    def abrir() -> None:
        quando = f"{b.feito_em:%d/%m/%Y %H:%M:%S}" if b.feito_em else b.caminho.name
        with ui.dialog() as janela, ui.card().classes("max-w-[480px]"):
            ui.label("Restaurar o backup?").classes("coir-titulo text-base")
            ui.label(
                f"O banco volta a {quando}. O que foi importado ou lançado depois some do "
                "banco (o banco atual vira um backup antes, para desfazer).",
            ).classes("text-sm")

            async def sim() -> None:
                janela.close()
                resultado = restaurar(b)
                if hasattr(resultado, "__await__"):
                    await resultado  # type: ignore[misc]

            with ui.row().classes("w-full justify-end"):
                ui.button("Cancelar", on_click=janela.close).props("flat")
                ui.button("Restaurar", on_click=sim).props("color=negative").mark(
                    "confirmar-restaurar"
                )
        janela.open()

    return abrir
