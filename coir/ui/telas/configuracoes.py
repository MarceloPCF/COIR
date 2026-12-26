"""Tela 18 — Configurações, em seções: pasta de dados, aparência, senha, corretoras escolhidas,
backups (fazer agora e restaurar, com cópia do banco atual antes), registro de atividades (sem
CPF nem nome) e licença. Programa e tabelas ficam na tela Atualizações."""

from collections.abc import Callable

from nicegui import run, ui

from coir.config import ARQUIVO_REGISTRO, VERSAO
from coir.erros import CoirError
from coir.reports.modelo import Coluna
from coir.servicos import atualizacao, importacao, manutencao
from coir.servicos.estado import Estado
from coir.ui import clique, ocupado, pasta_variavel, preferencias, tabela
from coir.ui.abrir import abrir
from coir.ui.secao import secao
from coir.ui.telas import secao_senha

COLUNAS_REGISTRO = (Coluna("Data e hora"), Coluna("Tipo"), Coluna("Área"), Coluna("O que houve"))


def _tamanho(n: int) -> str:
    return f"{n / 1_048_576:.1f} MB".replace(".", ",") if n >= 1_048_576 else f"{n // 1024} KB"


def montar(estado: Estado, ao_mudar: Callable[[], object]) -> None:
    ui.label("Configurações").classes("coir-titulo-pagina")
    ui.label(
        "Onde ficam os dados, a aparência, a senha, os backups e o registro de atividades."
    ).classes("coir-subtitulo")
    with secao("Pasta de dados", "Notas em PDF, banco, backups, comprovantes e relatórios."):
        with ui.row().classes("items-center gap-3"):
            ui.label(str(estado.dados)).classes("coir-numero").mark("pasta-atual")
            ui.button(
                "Trocar a pasta", icon="folder", on_click=lambda: ui.navigate.to("/inicio")
            ).props("flat")
        pasta_variavel.avisar(estado)

    with secao("Aparência", "O tema segue o Windows ou fica fixo; vale nas próximas aberturas."):
        ui.radio(
            {"sistema": "Como o sistema", "claro": "Claro", "escuro": "Escuro"},
            value=preferencias.tema(),
            on_change=lambda e: preferencias.escolher_tema(e.value),
        ).props("inline").mark("tema")

    secao_senha.montar(estado)

    _corretoras(estado)

    with secao(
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
                await run.io_bound(estado.preparar, estado.agora())  # tira o aviso de danificado
        except (CoirError, OSError) as erro:
            ui.notify(f"Restauração não feita: {erro}", type="negative", multi_line=True)
            return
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
        secao(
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
    with secao(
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


def _corretoras(estado: Estado) -> None:
    """As corretoras que o usuário disse quais são (notas que nenhum perfil reconhece); só
    aparece se houver alguma. Esquecer faz a pergunta voltar na próxima importação."""
    escolhas = importacao.escolhas_de_corretora(estado.banco)
    if not escolhas:
        return
    with secao(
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
