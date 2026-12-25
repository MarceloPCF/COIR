"""As perguntas da tela Importar (notas e planilhas): confirmar a pasta, criar titular novo, nota
que já está em outra conta e desfazer a última importação. As contagens e a restauração vêm dos
serviços."""

from collections.abc import Awaitable, Callable, Sequence
from pathlib import Path

from nicegui import run, ui

from coir.erros import CoirError
from coir.servicos import manutencao
from coir.servicos.estado import Estado
from coir.servicos.lote import Conferencia, TitularNovo
from coir.servicos.repetidas import Repetidas
from coir.ui import clique, ocupado

Acao = Callable[[], Awaitable[None]]


def _n(quantidade: int, singular: str, plural: str) -> str:
    return f"{quantidade} {singular if quantidade == 1 else plural}"


# --------------------------------------------------------------------- antes: qual é a pasta
def confirmar_pasta(
    pasta: Path, c: Conferencia, importar: Acao, trocar: Acao, *, planilhas: bool = False,
    reprocessar: bool = False, destino: str = "",
) -> None:  # fmt: skip
    """Mostra o caminho e o que há nele antes de importar; sem nada a fazer, só diz isso."""
    tipo = ("planilha", "planilhas") if planilhas else ("PDF", "PDFs")
    relidos = c.importados if reprocessar else 0
    ha_o_que_importar = c.a_importar + relidos > 0
    if ha_o_que_importar:
        titulo = "Importar esta pasta?"
    else:
        titulo = f"Nada novo para importar ({_n(c.total, *tipo)})" if c.total else (
            f"Nenhum{'a' if planilhas else ''} {tipo[0]} nesta pasta")  # fmt: skip
    novo, ja = (("nova", "novas"), ("já importada", "já importadas")) if planilhas else (
        ("novo", "novos"), ("já importado", "já importados"))  # fmt: skip
    linhas: list[str] = []
    if c.novos:
        linhas.append(f"{_n(c.novos, *tipo)} {novo[c.novos != 1]}")
    if c.incompletos:
        linhas.append(f"{_n(c.incompletos, *tipo)} com nota recusada ou deixada de fora antes: o "
                      "COIR tenta de novo")  # fmt: skip
    if relidos:
        linhas.append(f"{relidos} {ja[relidos != 1]}: com Reprocessar marcado, o COIR lê de novo, "
                      "e a releitura vale sobre o que está gravado")  # fmt: skip
    elif c.importados:
        linhas.append(f"{c.importados} {ja[c.importados != 1]}: não "
                      f"{'entra' if c.importados == 1 else 'entram'} de novo")  # fmt: skip
    if c.estranhos:
        linhas.append(f"{_n(c.estranhos, 'arquivo que não é', 'arquivos que não são')} "
                      "planilha da B3: fora da importação")  # fmt: skip
    with ui.dialog() as janela, ui.card().classes("w-[620px] max-w-full gap-3").mark(
        "confirmar-pasta"
    ):  # fmt: skip
        ui.label(titulo).classes("coir-titulo text-base")
        ui.label(str(pasta)).classes("coir-numero break-all").mark("pasta-a-importar")
        with ui.column().classes("gap-1"):
            for linha in linhas:
                ui.label(linha).classes("text-sm")
            if ha_o_que_importar and destino:
                ui.label(destino).classes("text-sm")
            if c.total and not ha_o_que_importar and not planilhas:
                ui.label(
                    'Para ler as notas de novo, marque "Reprocessar notas já importadas" antes.'
                ).classes("coir-subtitulo text-sm")

        async def sim() -> None:
            janela.close()
            await importar()

        async def outra() -> None:
            janela.close()
            await trocar()

        with ui.row().classes("w-full justify-end"):
            ui.button("Cancelar" if ha_o_que_importar else "Fechar", on_click=janela.close).props(
                "flat").mark("cancelar-pasta")  # fmt: skip
            ui.button("Trocar a pasta", icon="folder", on_click=outra).props("flat").mark(
                "trocar-pasta")  # fmt: skip
            if ha_o_que_importar:
                ui.button("Importar", icon="upload_file", on_click=sim).mark("confirmar-importar")
    janela.open()


# ----------------------------------------------------------------- no meio: de quem são as notas
def titulares_novos(
    novos: Sequence[TitularNovo], primeiro_uso: bool,
    continuar: Callable[[tuple[TitularNovo, ...]], Awaitable[None]],
) -> None:  # fmt: skip
    """Um a um: criar o titular ou deixar as notas dele de fora. ``continuar`` recebe os recusados;
    cancelar não grava nada."""
    with (
        ui.dialog().props("persistent") as janela,
        ui.card().classes("w-[620px] max-w-full gap-3").mark("titular-novo"),
    ):
        ui.label("Há notas de mais de um titular" if primeiro_uso
                 else "Há notas de um titular que não está cadastrado" if len(novos) == 1
                 else "Há notas de titulares que não estão cadastrados",
                 ).classes("coir-titulo text-base")  # fmt: skip
        ui.label(
            "O titular sai do CPF impresso na nota. Cada um tem carteira, imposto e declaração "
            "separados. Se você não esperava notas de outra pessoa, cancele e confira a pasta ou "
            "os arquivos escolhidos."
        ).classes("coir-subtitulo text-sm")
        escolhas: list[tuple[TitularNovo, ui.radio]] = []
        for i, t in enumerate(novos):
            with ui.column().classes("coir-item-lista w-full gap-0 py-2"):
                ui.label(t.nome or "Nome não impresso na nota").classes("font-medium")
                ui.label(f"CPF {t.cpf} · {_n(t.notas, 'nota', 'notas')} em "
                         f"{_n(t.arquivos, 'arquivo', 'arquivos')}",
                         ).classes("coir-subtitulo text-sm")  # fmt: skip
                opcao = ui.radio({"criar": "Criar o titular e importar as notas dele",
                                  "fora": "Deixar as notas dele de fora"})  # fmt: skip
                escolhas.append((t, opcao.props("dense").mark(f"titular-novo-{i}")))

        def cancelar() -> None:
            janela.close()
            ui.notify("Importação cancelada: nada foi gravado.")

        async def seguir() -> None:
            if any(opcao.value is None for _, opcao in escolhas):
                ui.notify("Escolha o que fazer com as notas de cada titular.", type="warning")
                return
            janela.close()
            await continuar(tuple(t for t, opcao in escolhas if opcao.value == "fora"))

        with ui.row().classes("w-full justify-end"):
            ui.button("Cancelar a importação", on_click=cancelar).props("flat").mark(
                "cancelar-titular-novo")  # fmt: skip
            ui.button("Continuar", on_click=seguir).mark("continuar-titular-novo")
    janela.open()


# ------------------------------------------------------------ no meio: já está em outra conta
def notas_repetidas(
    repetidas: Sequence[Repetidas],
    continuar: Callable[[tuple[Repetidas, ...]], Awaitable[None]],
) -> None:
    """Por corretora e par de contas: não importar (já marcado) ou importar mesmo assim.
    ``continuar`` recebe as aceitas; cancelar não grava nada."""
    total = sum(r.notas for r in repetidas)
    if all(r.lida_como and r.no_banco for r in repetidas):
        antigo = ("com outro nome da corretora" if any(r.sem_perfil for r in repetidas)
                  else "com o nome antigo da corretora")  # fmt: skip
        titulo = (f"1 nota já está no COIR, {antigo}" if total == 1
                  else f"{total} notas já estão no COIR, {antigo}")  # fmt: skip
    elif any(r.no_banco for r in repetidas):
        titulo = ("1 nota já está no COIR, em outra conta" if total == 1
                  else f"{total} notas já estão no COIR, em outra conta")  # fmt: skip
    else:
        como = ("com nomes de corretora diferentes" if any(r.lida_como for r in repetidas)
                else "em contas diferentes")  # fmt: skip
        titulo = (f"1 nota veio duas vezes, {como}" if total == 1
                  else f"{total} notas vieram duas vezes, {como}")  # fmt: skip
    with (
        ui.dialog().props("persistent") as janela,
        ui.card().classes("w-[620px] max-w-full gap-3").mark("nota-repetida"),
    ):
        ui.label(titulo).classes("coir-titulo text-base")
        muda = "só muda a conta impressa no PDF"
        if any(r.lida_como for r in repetidas):
            muda = "muda a conta impressa no PDF ou o nome com que a corretora foi gravada"
        ui.label(
            f"O número, a data e as operações são os mesmos; {muda}. Se entrar de novo, as "
            "operações contam duas vezes na carteira e no imposto."
        ).classes("coir-subtitulo text-sm")
        escolhas: list[tuple[Repetidas, ui.radio]] = []
        for i, r in enumerate(repetidas):
            periodo = (f"{r.de:%d/%m/%Y}" if r.de == r.ate
                       else f"{r.de:%d/%m/%Y} a {r.ate:%d/%m/%Y}")  # fmt: skip
            uma = r.notas == 1
            onde = "Já está na conta" if uma else "Já estão na conta"
            if not r.no_banco:  # as duas contas vieram neste lote: a primeira entra
                onde = "Também neste lote, na conta"
            with ui.column().classes("coir-item-lista w-full gap-0 py-2"):
                quantas = (
                    f"{_n(r.notas, 'nota', 'notas')} em {_n(r.arquivos, 'arquivo', 'arquivos')}"
                )
                ui.label(f"{r.corretora} · {quantas}").classes("font-medium")
                ui.label(periodo).classes("coir-subtitulo text-sm")
                entraria = "entraria" if uma else "entrariam"
                if r.lida_como:
                    gravada = "Já está gravada" if uma else "Já estão gravadas"
                    if not r.no_banco:
                        gravada = "Também neste lote,"
                    # gravada antes de a corretora ter perfil no COIR, ou ainda sem perfil
                    perfil_novo = f", lida antes de o COIR ter o perfil da {r.corretora}"
                    antes = "" if r.sem_perfil else perfil_novo
                    texto = (f"{gravada} como {r.lida_como}, conta {r.conta}{antes}; {entraria} "
                             f"como {r.corretora}, conta {r.conta_nova}.")  # fmt: skip
                else:
                    texto = f"{onde} {r.conta}; {entraria} na conta {r.conta_nova}."
                ui.label(texto).classes("text-sm break-words")
                opcao = ui.radio(
                    {"fora": "Não importar a repetida" if uma else "Não importar as repetidas",
                     "importar": "Importar mesmo assim"}, value="fora"
                )  # fmt: skip
                escolhas.append((r, opcao.props("dense").mark(f"nota-repetida-{i}")))
        ui.label(
            "O COIR lembra da escolha de não importar. Para mudar depois, importe de novo com "
            '"Reprocessar notas já importadas" marcado.'
        ).classes("coir-subtitulo text-sm")

        def cancelar() -> None:
            janela.close()
            ui.notify("Importação cancelada: nada foi gravado.")

        async def seguir() -> None:
            janela.close()
            await continuar(tuple(r for r, opcao in escolhas if opcao.value == "importar"))

        with ui.row().classes("w-full justify-end"):
            ui.button("Cancelar a importação", on_click=cancelar).props("flat").mark(
                "cancelar-nota-repetida")  # fmt: skip
            ui.button("Continuar", on_click=seguir).mark("continuar-nota-repetida")
    janela.open()


# --------------------------------------------------------------------------- depois: desfazer
def faixa_desfazer(
    estado: Estado, origem: str, pasta: Path, ao_desfazer: Callable[[], object]
) -> Callable[[], None]:
    """A última importação e o botão de desfazer, enquanto ainda dá para voltar sem perder o que foi
    gravado depois. Devolve a função que redesenha a faixa."""
    area = ui.column().classes("w-full gap-0")
    arquivos = "Os PDFs continuam" if origem == "notas" else "As planilhas continuam"

    @clique.unico
    async def desfazer(feita: manutencao.ImportacaoFeita) -> None:
        try:
            with ocupado.processando("Desfazendo a importação"):
                await run.io_bound(estado.desfazer_importacao, feita)
        except CoirError as erro:
            _avisar(str(erro))
            return
        mostrar()
        ao_desfazer()
        ui.notify("Importação desfeita. O banco de antes ficou nos backups, em Configurações.",
                  type="positive")  # fmt: skip

    def perguntar(feita: manutencao.ImportacaoFeita) -> None:
        if motivo := manutencao.por_que_nao_desfaz(estado.banco, feita):
            _avisar(motivo)
            return
        with ui.dialog() as janela, ui.card().classes("w-[560px] max-w-full gap-3"):
            ui.label("Desfazer esta importação?").classes("coir-titulo text-base")
            ui.label(
                f"O banco volta a como estava antes da importação de {feita.quando:%d/%m/%Y} às "
                f"{feita.quando:%H:%M}. Sai tudo o que ela gravou: {feita.texto}."
            ).classes("text-sm")
            ui.label(
                f"Só o banco muda: nenhum arquivo é apagado. {arquivos} na pasta {pasta}. "
                "Se você importar essa pasta de novo, tudo entra outra vez."
            ).classes("text-sm break-words").mark("desfazer-arquivos")

            async def sim() -> None:
                janela.close()
                await desfazer(feita)

            with ui.row().classes("w-full justify-end"):
                ui.button("Cancelar", on_click=janela.close).props("flat")
                ui.button("Desfazer", icon="undo", on_click=sim).props("color=negative").mark(
                    "confirmar-desfazer")  # fmt: skip
        janela.open()

    def mostrar() -> None:
        if area.is_deleted:
            return  # a tela foi refeita durante a gravação
        area.clear()
        feita = estado.importacao
        if feita is None or feita.origem != origem:
            return
        if manutencao.por_que_nao_desfaz(estado.banco, feita):
            return  # algo foi gravado depois: resta o backup, em Configurações
        with (
            area,
            ui.row().classes("coir-folha w-full items-center gap-4 no-wrap").mark("faixa-desfazer"),
        ):
            ui.label(f"Importação de {feita.quando:%d/%m/%Y} às {feita.quando:%H:%M}: "
                     f"{feita.texto}.").classes("text-sm grow")  # fmt: skip
            ui.button("Desfazer esta importação", icon="undo",
                      on_click=lambda: perguntar(feita)).props("outline").classes(
                "shrink-0 whitespace-nowrap").mark("desfazer-importacao")  # fmt: skip

    mostrar()
    return mostrar


def _avisar(motivo: str) -> None:
    ui.notify(motivo, type="warning", multi_line=True, timeout=0, close_button="OK")
