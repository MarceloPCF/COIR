"""Configurações > Senha e proteção: trocar a senha, rever a chave de recuperação, o bloqueio por
falta de uso e o que a senha não protege (ADR 0007)."""

from nicegui import run, ui

from coir.erros import CoirError
from coir.servicos import acesso
from coir.servicos.estado import Estado
from coir.ui import clique, inatividade, senha
from coir.ui.secao import secao


def montar(estado: Estado) -> None:
    protegido = acesso.situacao(estado.banco) is acesso.Situacao.ABERTO
    with secao("Senha e proteção", acesso.NAO_COBERTO).mark("secao-senha"):
        if not protegido:
            ui.label(
                "O banco está sem senha nesta abertura. O COIR pede para criá-la na próxima vez "
                "que abrir."
            ).classes("coir-carimbo text-sm").mark("banco-sem-senha")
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
        ui.select(inatividade.OPCOES, label="Bloquear sozinho depois de ficar sem uso por",
                  value=inatividade.minutos(),
                  on_change=lambda e: inatividade.escolher_minutos(int(e.value)),
                  ).props("outlined dense options-dense").classes("w-[340px]").mark(
            "bloquear-apos")  # fmt: skip
        abertos = acesso.sem_protecao(estado.banco)
        if abertos:
            senha.lista_sem_protecao(abertos)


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
