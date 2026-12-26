"""Tela Importar: o que fazer com as notas que o COIR não leu.

Uma tabela com um grupo por linha (corretora, segmento e layout); clicar abre o detalhe campo a
campo da primeira nota e, das outras, só o que muda. Do detalhe sai o esqueleto para o suporte,
mostrado inteiro antes de gravar. Corretora que nenhum perfil reconhece ganha um aviso depois de
gravar, com a pergunta de qual é (vale nas próximas leituras).
"""

import webbrowser
from collections.abc import Callable, Sequence
from pathlib import Path

from nicegui import run, ui

from coir.config import VERSAO
from coir.domain.formato import quantos
from coir.erros import CoirError
from coir.reports.modelo import Coluna, TipoColuna
from coir.servicos import diagnostico
from coir.servicos.diagnostico import Campo, GrupoRecusa, Rejeitada, Situacao
from coir.servicos.estado import Estado
from coir.servicos.importacao import OUTRA, corretoras_conhecidas, escolher_corretora
from coir.servicos.lote import CorretoraAPerguntar
from coir.servicos.suporte import EMAIL_SUPORTE
from coir.ui import clique, tabela
from coir.ui.abrir import abrir

COLUNAS = (Coluna("Corretora"), Coluna("Layout mais próximo"), Coluna("Notas", TipoColuna.INTEIRO),
           Coluna("O que faltou"))  # fmt: skip
LARGURAS = (190, 140, 64, None)  # o que faltou fica com o resto e quebra a linha
ICONES = {
    Situacao.LIDO: ("check_circle", "coir-positivo"),
    Situacao.NAO_LIDO: ("cancel", "coir-negativo"),
    Situacao.NAO_FECHA: ("error", "coir-negativo"),
}


# ------------------------------------------------------------------------------ os grupos
def grupos(estado: Estado, rejeitadas: Sequence[Rejeitada]) -> None:
    """As notas não lidas, um grupo por linha; nada se todas as recusas forem de outra ordem."""
    lista = diagnostico.grupos(rejeitadas)
    if not lista:
        return
    with ui.column().classes("coir-folha w-full gap-2").mark("notas-nao-lidas"):
        ui.label("Notas não lidas, por corretora e layout").classes("coir-titulo text-base")
        ui.label(
            "Notas do mesmo jeito ficam juntas: o COIR lê a primeira de cada grupo campo a campo "
            "e, das outras, mostra só o que muda. Clique no grupo para ver o detalhe e, se "
            "quiser, preparar para o suporte só o esqueleto das linhas com problema."
        ).classes("coir-subtitulo text-sm")
        valores = [
            (g.primeiro.corretora,
             f"{diagnostico.NOMES_LAYOUT.get(g.primeiro.layout, g.primeiro.layout)} "
             f"({diagnostico.NOMES_SEGMENTO.get(g.primeiro.segmento.value, '')})",
             g.quantas, g.primeiro.resumo())
            for g in lista
        ]  # fmt: skip
        grade = tabela.grade(COLUNAS, valores, chaves=list(range(len(lista))), larguras=LARGURAS,
                             ao_clicar=lambda i: _detalhe(estado, lista[int(str(i))]))  # fmt: skip
        grade.options["columnDefs"][-1].update(wrapText=True, autoHeight=True, flex=1)
        grade.mark("grupos-nao-lidos")


def _campo(c: Campo) -> None:
    icone, classe = ICONES[c.situacao]
    with ui.row().classes("items-start gap-2 no-wrap"):
        ui.icon(icone, size="18px").classes(classe)
        ui.label(diagnostico.detalhe(c)).classes("text-sm")


def _detalhe(estado: Estado, grupo: GrupoRecusa) -> None:
    d = grupo.primeiro
    with ui.dialog() as janela, ui.card().classes("w-[720px] max-w-[95vw]"):
        ui.label(grupo.titulo()).classes("coir-titulo text-base").mark("titulo-grupo")
        if d.motivo and not d.problemas:
            ui.label(d.motivo).classes("coir-subtitulo text-sm")
        primeira, _ = grupo.itens[0]
        paginas = ", ".join(map(str, primeira.paginas))
        ui.label(
            f"Primeira nota: {primeira.arquivo}, "
            f"{'página' if len(primeira.paginas) == 1 else 'páginas'} {paginas}"
        ).classes("font-medium text-sm")
        with ui.column().classes("gap-1 max-h-[45vh] overflow-auto w-full"):
            for c in diagnostico.campos_visiveis(d):
                _campo(c)
        if grupo.quantas > 1:
            ui.label("Outras notas do grupo (só o que muda)").classes("font-medium text-sm")
            with ui.column().classes("gap-1 max-h-[25vh] overflow-auto w-full"):
                for r, outra in grupo.itens[1:]:
                    novos = grupo.novidades(outra)
                    texto = ("; ".join(diagnostico.detalhe(c) for c in novos)
                             if novos else "igual à primeira")  # fmt: skip
                    ui.label(f"{r.arquivo}, p. {', '.join(map(str, r.paginas))}: {texto}").classes(
                        "coir-subtitulo text-sm")  # fmt: skip
        with ui.row().classes("w-full justify-end"):
            ui.button("Fechar", on_click=janela.close).props("flat")
            if grupo.problemas:
                ui.button(
                    "Preparar esqueleto para o suporte",
                    icon="description",
                    on_click=lambda: (janela.close(), _esqueleto(estado, grupo)),
                ).mark("preparar-esqueleto")
    janela.open()


# ------------------------------------------------------------------------------ o esqueleto
def _esqueleto(estado: Estado, grupo: GrupoRecusa) -> None:
    try:
        pessoais = diagnostico.palavras_pessoais(estado.dados, estado.banco)
        esqueleto = diagnostico.montar(grupo, VERSAO, pessoais.palavras)
    except CoirError as erro:
        ui.notify(f"Esqueleto não preparado: {erro}", type="negative", multi_line=True)
        return
    with ui.dialog() as janela, ui.card().classes("w-[760px] max-w-[95vw]"):
        ui.label("Esqueleto para o suporte").classes("coir-titulo text-base")
        ui.label(
            "É exatamente o arquivo que vai sair: só os rótulos das notas ficam, cada dígito "
            "virou 9 e cada outra palavra virou x. Nome, CPF, conta e endereço não saem. Confira "
            "antes de gravar; depois de gravado, o COIR abre a mensagem para o suporte e você "
            "anexa o arquivo e envia."
        ).classes("coir-subtitulo text-sm")
        if pessoais.aviso:
            ui.label(pessoais.aviso).classes("coir-negativo text-sm").mark("aviso-esqueleto")
        ui.code(esqueleto.texto, language="text").classes(
            "w-full max-h-[55vh] overflow-auto").mark("texto-esqueleto")  # fmt: skip

        @clique.unico
        async def gravar() -> None:
            try:
                arquivo = await run.io_bound(diagnostico.gravar, estado.dados, esqueleto, grupo,
                                             estado.agora())  # fmt: skip
            except CoirError as erro:
                ui.notify(f"Esqueleto não gravado: {erro}", type="negative", multi_line=True)
                return
            janela.close()
            _gravado(arquivo)

        with ui.row().classes("w-full justify-end"):
            ui.button("Cancelar", on_click=janela.close).props("flat")
            ui.button("Gravar e abrir o e-mail", icon="mail", on_click=gravar).mark(
                "gravar-esqueleto"
            )
    janela.open()


def _gravado(arquivo: Path) -> None:
    webbrowser.open(diagnostico.endereco_email(arquivo, VERSAO))
    with ui.dialog() as janela, ui.card().classes("max-w-[520px]"):
        ui.label("Esqueleto gravado").classes("coir-titulo text-base")
        ui.label(
            f"O arquivo {arquivo.name} está na pasta suporte, dentro da pasta de dados. A "
            "mensagem para o suporte foi aberta no seu programa de e-mail: anexe o arquivo e "
            f"envie. Se ela não abriu, escreva para {EMAIL_SUPORTE}."
        ).classes("text-sm")
        with ui.row().classes("w-full justify-end"):
            ui.button("Abrir a pasta", icon="folder", on_click=lambda: abrir(arquivo.parent)).props(
                "flat")  # fmt: skip
            ui.button("OK", on_click=janela.close)
    janela.open()


# --------------------------------------------------------------- corretora não identificada
def corretoras(estado: Estado, lista: Sequence[CorretoraAPerguntar]) -> None:
    """Depois de gravar: a corretora que nenhum perfil reconhece, com a pergunta de qual é."""
    if not lista:
        return
    with ui.column().classes("coir-folha w-full gap-2").mark("corretora-nao-identificada"):
        ui.label("Corretora não identificada").classes("coir-titulo text-base")
        ui.label(
            "O nome, o CNPJ e o código impressos não batem com nenhuma corretora que o COIR "
            "conhece. As notas que fecharam pelo layout padrão entraram com o nome abaixo; as que "
            "não fecharam não foram gravadas. Diga qual é a corretora para as próximas leituras."
        ).classes("coir-subtitulo text-sm")
        for c in lista:
            with ui.row().classes("coir-item-lista w-full items-center gap-3 px-2 py-1"):
                ui.label(f"{c.impresso}: {quantos(c.paginas, 'página', 'páginas')} em "
                         f"{quantos(c.arquivos, 'arquivo', 'arquivos')}; "
                         f"gravadas como {c.nome}").classes("text-sm grow")  # fmt: skip
                ui.button("Dizer qual é", icon="help",
                          on_click=_perguntar(estado, c)).props("flat dense").mark(
                    f"dizer-{c.chave}")  # fmt: skip


def _perguntar(estado: Estado, c: CorretoraAPerguntar) -> Callable[[], None]:
    return lambda: _qual_e(estado, c)


def _qual_e(estado: Estado, c: CorretoraAPerguntar) -> None:
    opcoes = {n: n for n in corretoras_conhecidas()} | {OUTRA: "Outra (nenhuma destas)"}
    with ui.dialog() as janela, ui.card().classes("max-w-[520px]"):
        ui.label(f"Qual é a corretora de {c.impresso}?").classes("coir-titulo text-base")
        ui.label(
            "A escolha fica guardada e vale a partir da próxima importação: as notas desta "
            "corretora passam a ser lidas pelo jeito dela, e a conferência dos totais continua "
            "a mesma. Notas já gravadas ficam como entraram."
        ).classes("coir-subtitulo text-sm")
        escolha = ui.radio(opcoes).props("inline").mark("escolha-corretora")

        @clique.unico
        async def guardar() -> None:
            if not escolha.value:
                ui.notify("Marque uma das opções.", type="warning")
                return
            try:
                await run.io_bound(escolher_corretora, estado.banco, c.chave, str(escolha.value),
                                   estado.agora())  # fmt: skip
            except CoirError as erro:
                ui.notify(f"Escolha não guardada: {erro}", type="negative", multi_line=True,
                          timeout=0, close_button="OK")  # fmt: skip
                return
            janela.close()
            ui.notify(f"Guardado: {c.impresso} = {opcoes[str(escolha.value)]}. Vale a partir da "
                      "próxima importação.", type="positive", multi_line=True)  # fmt: skip

        with ui.row().classes("w-full justify-end"):
            ui.button("Decidir depois", on_click=janela.close).props("flat")
            ui.button("Guardar", icon="check", on_click=guardar).mark("guardar-corretora")
    janela.open()
