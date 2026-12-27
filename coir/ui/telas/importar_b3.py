"""Importação das planilhas da Área do Investidor da B3 (movimentação, negociação e relatórios
consolidados), guardadas na pasta da B3 (``<dados>/_relatorios-b3`` ou a escolhida)."""

from collections.abc import Callable, Sequence
from pathlib import Path

from nicegui import events, run, ui

from coir.domain.formato import quantos
from coir.erros import CoirError
from coir.servicos.b3 import RelatorioB3, conferir_planilhas, importar_planilhas
from coir.servicos.estado import Estado
from coir.servicos.importacao import copiar_para_pasta
from coir.ui import clique, ocupado, pastas, perguntas_importacao

TIPOS = {"movimentacao": "movimentação", "negociacao": "negociação", "posicao": "posição"}


def _planilhas(pasta: Path) -> list[Path]:
    if not pasta.is_dir():
        return []
    return sorted(p for p in pasta.glob("*.xlsx") if not p.name.startswith("~$"))


def area(estado: Estado, ao_mudar: Callable[[], object]) -> None:
    pasta_b3 = estado.pasta_b3
    lote = {"ativo": False}

    @clique.longo
    async def importar(arquivos: Sequence[Path]) -> None:
        if lote["ativo"] or estado.titular is None:
            if estado.titular is None:
                ui.notify("Cadastre ou escolha o titular primeiro.", type="warning")
            return
        if not arquivos:
            ui.notify("Nenhuma planilha .xlsx para importar.", type="warning")
            return
        lote["ativo"] = True
        try:
            with ocupado.processando("Importando as planilhas da B3"):
                rel = await run.io_bound(
                    importar_planilhas,
                    estado.banco,
                    list(arquivos),
                    estado.titular,
                    estado.agora(),
                )
        except CoirError as erro:
            ui.notify(
                f"Importação cancelada, nada foi gravado: {erro}",
                type="negative",
                multi_line=True,
                timeout=0,
                close_button="OK",
            )
            return
        finally:
            lote["ativo"] = False
        estado.invalidar()
        if rel.mudou:
            linhas = "linha nova" if rel.novas == 1 else "linhas novas"
            texto = f"{rel.novas} {linhas}" if rel.novas else "preços"
            await run.io_bound(
                estado.importou, rel.backup, "planilhas", f"{texto} das planilhas"
            )  # fmt: skip
        ao_mudar()
        if rel.recusadas:
            quantas = ("1 planilha foi recusada" if rel.recusadas == 1
                       else f"{rel.recusadas} planilhas foram recusadas")  # fmt: skip
            ui.notify(f"{quantas}, sem gravar nada. Veja o motivo na lista.",
                      type="warning", multi_line=True, timeout=0, close_button="OK")  # fmt: skip
        mostrar(rel)
        mostrar_desfazer()

    @clique.longo
    async def ao_enviar(e: events.MultiUploadEventArguments) -> None:
        recebidos = [(f.name, await f.read()) for f in e.files]
        if not envio.is_deleted:  # a tela pode ter sido refeita durante o envio
            envio.reset()
        try:
            copias = await run.io_bound(copiar_para_pasta, recebidos, pasta_b3, ".xlsx")
        except CoirError as erro:
            ui.notify(str(erro), type="negative")
            return
        await importar(copias or [])

    @clique.unico
    async def importar_pasta() -> None:
        """Nunca importa direto: mostra qual é a pasta, o que há de novo nela e o titular (as
        planilhas não trazem o CPF: entram no que está escolhido no topo)."""
        dono = next((t.nome for t in estado.titulares() if t.id == estado.titular), None)
        if dono is None:
            ui.notify("Cadastre ou escolha o titular primeiro.", type="warning")
            return
        arquivos = _planilhas(pasta_b3)
        try:
            with ocupado.processando("Conferindo a pasta das planilhas"):
                conferencia = await run.io_bound(conferir_planilhas, estado.banco, arquivos,
                                                 estado.titular)  # fmt: skip
        except CoirError as erro:
            ui.notify(str(erro), type="negative", multi_line=True)
            return
        perguntas_importacao.confirmar_pasta(
            pasta_b3, conferencia, lambda: importar(arquivos), trocar_pasta, planilhas=True,
            destino=f"Titular: {dono} (o escolhido no topo; a planilha não traz o CPF)",
        )  # fmt: skip

    with ui.column().classes("coir-folha w-full gap-3"):
        ui.label(
            "Na Área do Investidor da B3, exporte em Excel a Movimentação, a Negociação e os "
            "relatórios consolidados (anual de cada ano e o mensal mais recente). Os proventos "
            "e os eventos vêm da movimentação; a posição do consolidado é a base da conciliação."
        ).classes("coir-subtitulo text-sm")
        with ui.row().classes("w-full items-center gap-3"):
            envio = (
                ui.upload(
                    multiple=True,
                    auto_upload=True,
                    on_multi_upload=ao_enviar,
                    label="Escolher planilhas (.xlsx) ou arrastar para cá",
                )
                .props('accept=".xlsx" flat')
                .classes("coir-envio min-w-[340px]")
                .mark("enviar-planilhas")
            )
            qtd = len(_planilhas(pasta_b3))
            ui.button(
                f"Importar a pasta da B3 ({qtd} planilhas)",
                icon="folder_open",
                on_click=importar_pasta,
            ).props("outline").mark("importar-pasta-b3")
        trocar_pasta = pastas.seletor(estado, "pasta_b3", "Pasta das planilhas", pasta_b3,
                                      ui.navigate.reload)  # fmt: skip

    def desfez() -> None:
        if not resultado.is_deleted:
            resultado.clear()
        ao_mudar()

    mostrar_desfazer = perguntas_importacao.faixa_desfazer(estado, "planilhas", pasta_b3, desfez)
    resultado = ui.column().classes("w-full gap-0")

    def mostrar(rel: RelatorioB3) -> None:
        if resultado.is_deleted:
            return  # o usuário saiu da tela (ou ela foi refeita) durante a importação
        resultado.clear()
        with resultado, ui.column().classes("coir-folha w-full gap-0 p-0"):
            for a in rel.arquivos:
                with ui.row().classes("coir-item-lista w-full items-start gap-3 px-4 py-2"):
                    gravou = a.novas > 0 or a.completada
                    if a.recusada:
                        icone = "error"
                    elif a.tipo is None:
                        icone = "info"  # não é planilha da B3 reconhecida, ou já importada
                    else:
                        icone = "check_circle" if gravou else "drag_handle"
                    cor = "coir-positivo" if gravou else "coir-negativo" if a.recusada else ""
                    ui.icon(icone, size="20px").classes(cor)
                    with ui.column().classes("gap-0 grow min-w-0"):
                        ui.label(a.arquivo).classes("font-medium break-all")
                        ui.label(a.detalhe).classes("coir-subtitulo text-sm")
                    tipo = TIPOS.get(a.tipo.value, a.tipo.value) if a.tipo else "ignorado"
                    situacao = f"{tipo} · {quantos(a.novas, 'nova', 'novas')} de {a.linhas}"
                    ui.label("recusada" if a.recusada else situacao).classes(
                        "text-sm whitespace-nowrap"
                    )
