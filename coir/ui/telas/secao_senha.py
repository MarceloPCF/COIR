"""Configurações > Senha e proteção: criar, trocar ou tirar a senha, rever a chave de
recuperação, o bloqueio por falta de uso e o que a senha não protege (ADR 0007)."""

from pathlib import Path

from nicegui import run, ui

from coir.erros import CoirError
from coir.servicos import acesso
from coir.servicos.estado import Estado
from coir.ui import clique, inatividade, janelas, ocupado, senha
from coir.ui.secao import secao


def montar(estado: Estado) -> None:
    protegido = acesso.situacao(estado.banco) is acesso.Situacao.ABERTO
    with secao("Senha e proteção", acesso.NAO_COBERTO).mark("secao-senha"):
        if not protegido:
            ui.label(f"O banco está sem senha: {senha.QUEM_LE}").classes(
                "coir-carimbo text-sm").mark("banco-sem-senha")  # fmt: skip
            ui.button("Criar a senha", icon="lock", on_click=lambda: _criar(estado)).mark(
                "criar-senha"
            )
            return
        with ui.row().classes("items-center gap-3"):
            ui.button("Trocar a senha", icon="password", on_click=lambda: _trocar(estado)).mark(
                "trocar-senha"
            )
            ui.button("Ver a chave de recuperação", icon="key",
                      on_click=lambda: _ver_chave(estado)).props("flat").mark(
                "ver-chave")  # fmt: skip
            ui.button("Bloquear agora", icon="lock",
                      on_click=lambda: inatividade.bloquear(estado)).props("flat")  # fmt: skip
            ui.button("Tirar a senha", icon="no_encryption",
                      on_click=lambda: _tirar(estado)).props("flat").mark(
                "tirar-senha")  # fmt: skip
        ui.select(inatividade.OPCOES, label="Bloquear sozinho depois de ficar sem uso por",
                  value=inatividade.minutos(),
                  on_change=lambda e: inatividade.escolher_minutos(int(e.value)),
                  ).props("outlined dense options-dense").classes("w-[340px]").mark(
            "bloquear-apos")  # fmt: skip
        abertos = acesso.sem_protecao(estado.banco)
        if abertos:
            senha.lista_sem_protecao(abertos)


def _criar(estado: Estado) -> None:
    estado.quer_senha = True  # a porta de entrada mostra a criação (app.pagina_raiz)
    janelas.recarregar_todas()


def _tirar(estado: Estado) -> None:
    with ui.dialog() as janela, ui.card().classes("w-[500px] max-w-full gap-3"):
        ui.label("Tirar a senha").classes("coir-titulo text-base")
        with ui.column().classes("w-full gap-3") as pedido:
            ui.label(
                "O banco e os backups voltam a ser arquivos comuns, sem criptografia, e o COIR "
                f"abre direto. Sem senha, {senha.QUEM_LE}"
            ).classes("text-sm")
            ui.label(
                "Antes, o COIR faz um backup e confere tudo; se o banco não puder ser "
                "convertido, a senha continua. "
                "Uma cópia do banco guardada fora desta pasta continua com a senha: não jogue fora "
                "a chave de recuperação se tiver uma."
            ).classes("coir-subtitulo text-sm")
            campo = senha.campo_senha("Senha atual", "senha-para-tirar")
            erro = ui.label("").classes("coir-negativo text-sm").mark("erro-tirar")
        feito = ui.column().classes("w-full gap-2")

        @clique.unico
        async def tirar() -> None:
            erro.set_text("")
            janela.props("persistent")  # com o Esc, a lista do que restou se perderia
            try:
                with ocupado.processando("Tirando a senha do banco e dos backups"):
                    restam = await run.io_bound(estado.tirar_senha, campo.value or "")
            except (CoirError, OSError) as falha:
                janela.props(remove="persistent")
                erro.set_text(str(falha))
                return
            campo.set_value("")
            if not restam:
                janela.close()
                janelas.recarregar_todas()
                return
            for parte in (pedido, botoes):
                parte.set_visibility(False)
            with feito:
                _ainda_com_senha(restam)
                ui.button("Fechar", on_click=janelas.recarregar_todas).mark("tirar-senha-fim")

        with ui.row().classes("w-full justify-end gap-2") as botoes:
            ui.button("Cancelar", on_click=janela.close).props("flat")
            ui.button("Tirar a senha", on_click=tirar).mark("tirar-senha-sim")
    janela.on_value_change(lambda e: None if e.value else janela.delete())
    janela.open()


def _ainda_com_senha(arquivos: list[Path]) -> None:
    ui.label("O banco está sem senha, mas estes backups não puderam ser convertidos.").classes(
        "coir-carimbo text-sm").mark("ainda-com-senha")  # fmt: skip
    for arquivo in arquivos:
        ui.label(str(arquivo)).classes("coir-numero text-sm break-all")
    ui.label(
        "Eles continuam abrindo com a senha de até agora ou com a chave de recuperação; guarde as "
        "duas."
    ).classes("coir-subtitulo text-sm")


def _trocar(estado: Estado) -> None:
    with ui.dialog() as janela, ui.card().classes("w-[460px] max-w-full gap-3"):
        ui.label("Trocar a senha").classes("coir-titulo text-base")
        atual = senha.campo_senha("Senha atual", "senha-atual")
        nova = senha.SenhaNova()
        ui.label("A chave de recuperação e os backups continuam valendo.").classes(
            "coir-subtitulo text-sm"
        )
        erro = ui.label("").classes("coir-negativo text-sm").mark("erro-trocar")

        @clique.unico
        async def trocar() -> None:
            erro.set_text("")
            try:
                valor = nova.valor()
                await run.io_bound(acesso.trocar_senha, estado.banco, atual.value or "", valor)
            except (CoirError, OSError) as falha:
                erro.set_text(str(falha))
                return
            atual.set_value("")
            nova.limpar()
            janela.close()
            ui.notify("Senha trocada.", type="positive")

        with ui.row().classes("w-full justify-end gap-2"):
            ui.button("Cancelar", on_click=janela.close).props("flat")
            ui.button("Trocar", on_click=trocar).mark("trocar-senha-sim")
    janela.on_value_change(lambda e: None if e.value else janela.delete())
    janela.open()


def _ver_chave(estado: Estado) -> None:
    with ui.dialog() as janela, ui.card().classes("w-[520px] max-w-full gap-3"):
        ui.label("Chave de recuperação").classes("coir-titulo text-base")
        ui.label(
            "Quem tem esta chave abre o banco sem a senha. Guarde-a fora do computador."
        ).classes("coir-subtitulo text-sm")
        campo = senha.campo_senha("Senha", "senha-da-chave")
        erro = ui.label("").classes("coir-negativo text-sm").mark("erro-chave")
        area = ui.column().classes("w-full")

        @clique.unico
        async def ver() -> None:
            erro.set_text("")
            try:
                texto = await run.io_bound(
                    acesso.chave_de_recuperacao, estado.banco, campo.value or ""
                )
            except (CoirError, OSError) as falha:
                erro.set_text(str(falha))
                return
            campo.set_value("")
            area.clear()
            with area:
                senha.mostrar(texto)

        with ui.row().classes("w-full justify-end gap-2"):
            ui.button("Fechar", on_click=janela.close).props("flat")
            ui.button("Mostrar", on_click=ver).mark("mostrar-chave")
    janela.on_value_change(lambda e: None if e.value else janela.delete())
    janela.open()
