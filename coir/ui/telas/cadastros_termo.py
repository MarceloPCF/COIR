"""Aba Termo da tela Cadastros: os contratos a termo, a data de liquidação que o COIR usou e, para
quem não tem a movimentação da B3, a data que o usuário informa."""

from collections.abc import Awaitable, Callable
from datetime import date

from nicegui import run, ui

from coir.domain.formato import quantos
from coir.erros import CoirError
from coir.reports.modelo import Coluna, TipoColuna, Valor, formatar
from coir.servicos import termo_informado
from coir.servicos.estado import Estado
from coir.servicos.termo_informado import ContratoTermo, ParteInformada
from coir.ui import clique, tabela
from coir.ui.entrada import DATA_INVALIDA, invalido, valor_br

T = TipoColuna
COLUNAS = (
    Coluna("Pregão", T.DATA),
    Coluna("Ativo"),
    Coluna("C/V"),
    Coluna("Conta"),
    Coluna("Quantidade", T.QUANTIDADE),
    Coluna("Vencimento", T.DATA),
    Coluna("Liquidação usada"),
    Coluna("De onde veio"),
)
MINIMAS = (90, 80, 60, 130, 90, 90, 150, 170)
LADO = {"C": "Compra", "V": "Venda"}
LINHAS = 4  # partes em branco no diálogo


def _linha(c: ContratoTermo) -> tuple[Valor, ...]:
    if not c.quantidade:
        usada, fonte = "nenhuma", "nota fora do COIR"
    else:
        varias = len(c.usadas) > 1
        usada = "; ".join(f"{formatar(u.quantidade, T.INTEIRO)} em {u.data:%d/%m/%Y}" if varias
                          else f"{u.data:%d/%m/%Y}" for u in c.usadas)  # fmt: skip
        fonte = "; ".join(dict.fromkeys(u.fonte for u in c.usadas))
    return (c.chave.pregao, c.chave.ticker, LADO[c.chave.cv], f"{c.corretora} {c.numero_conta}",
            c.quantidade, c.vencimento, usada, fonte)  # fmt: skip


def aba(estado: Estado, ao_mudar: Callable[[], object]) -> None:
    ui.label(
        "O custo e o resultado do termo são da data em que ele foi liquidado. O COIR usa a data "
        "da movimentação da B3 importada e, sem ela, o vencimento. Se você liquidou antes e não "
        "tem essa planilha, clique no contrato e informe a data."
    ).classes("coir-subtitulo text-sm")
    if not estado.existe or estado.titular is None:
        ui.label("Escolha ou cadastre um titular primeiro.").classes("coir-vazio w-full")
        return
    titular = estado.titular

    area = ui.column().classes("w-full gap-2")
    with area:
        ui.label("Lendo os contratos...").classes("coir-subtitulo text-sm")

    def mostrar(contratos: list[ContratoTermo]) -> None:
        if not contratos:
            ui.label("Nenhuma operação a termo nas notas.").classes("coir-vazio w-full")
            return

        def abrir(indice: object) -> None:
            if isinstance(indice, int):
                _dialogo(estado, titular, contratos[indice], recarregar)

        tabela.grade(COLUNAS, [_linha(c) for c in contratos], chaves=range(len(contratos)),
                     minimas=MINIMAS, ao_clicar=abrir).mark("grade-termo")  # fmt: skip

    @clique.longo
    async def carregar() -> None:
        try:
            contratos = await run.io_bound(_ler, estado, titular)
        except CoirError as erro:
            if not area.is_deleted:
                area.clear()
                with area:
                    ui.label(f"Não foi possível ler os contratos: {erro}").classes(
                        "coir-vazio w-full"
                    )
            return
        if area.is_deleted:  # a tela foi trocada durante a leitura
            return
        area.clear()
        with area:
            mostrar(contratos)

    async def recarregar() -> None:
        estado.invalidar()
        ao_mudar()
        await carregar()

    ui.timer(0.01, carregar, once=True)


def _ler(estado: Estado, titular: int) -> list[ContratoTermo]:
    return termo_informado.contratos(estado.banco, titular, estado.entradas(),
                                     estado.fiscais.calendario)  # fmt: skip


def _dialogo(
    estado: Estado, titular: int, c: ContratoTermo, recarregar: Callable[[], Awaitable[None]]
) -> None:
    chave = c.chave
    with ui.dialog() as janela, ui.card().classes("w-[560px] max-w-full gap-2"):
        ui.label(f"{LADO[chave.cv]} a termo de {chave.ticker} em {chave.pregao:%d/%m/%Y}").classes(
            "coir-titulo text-base"
        )
        linhas: list[tuple[ui.input, ui.input]] = []
        if c.quantidade:
            ui.label(
                f"{c.corretora} {c.numero_conta} · {formatar(c.quantidade, T.INTEIRO)} ações · "
                f"vence em {c.vencimento:%d/%m/%Y}"
            ).classes("text-sm")
            ui.label(
                "Informe a data em que o termo foi liquidado, e não a do pedido: na movimentação "
                "da B3 é a linha \"Liquidação Termo\"; no extrato da corretora, o dia em que as "
                "ações entraram ou saíram da custódia e o valor passou pela conta. Na liquidação "
                "por diferença, é a data da liquidação do termo, não a da venda à vista."
            ).classes("coir-subtitulo text-xs")  # fmt: skip
            for i in range(max(LINHAS, len(c.informadas) + 1)):
                parte = c.informadas[i] if i < len(c.informadas) else None
                with ui.row().classes("items-center gap-2 no-wrap w-full"):
                    dia = ui.input("Data", value=parte.data.isoformat() if parte else "")
                    dia.props("outlined dense type=date stack-label").classes("w-[180px]")
                    q = ui.input("Quantidade", value=(formatar(parte.quantidade, T.INTEIRO)
                                                      if parte else ""))  # fmt: skip
                    q.props("outlined dense input-class=text-right").classes("w-[150px]")
                linhas.append((dia.mark(f"termo-data-{i}"), q.mark(f"termo-quantidade-{i}")))
            ui.label(
                "Liquidou tudo de uma vez? Preencha só a data. O que faltar para a quantidade do "
                "contrato fica no vencimento."
            ).classes("coir-subtitulo text-xs")
        else:
            datas = ", ".join(f"{p.data:%d/%m/%Y}" for p in c.informadas)
            ui.label(
                f"A nota deste contrato não está mais no COIR. A data informada ({datas}) não é "
                "usada e pode ser apagada."
            ).classes("text-sm")

        def ler_partes() -> list[ParteInformada] | str:
            """As partes digitadas ou o aviso do que está errado."""
            cheias = [(d.value or "", q.value or "") for d, q in linhas if d.value or q.value]
            partes: list[ParteInformada] = []
            for dia, quantidade in cheias:
                try:
                    data = date.fromisoformat(dia)
                except ValueError:
                    return DATA_INVALIDA
                toda = len(cheias) == 1 and not quantidade.strip()
                numero = c.quantidade if toda else valor_br(quantidade)
                if numero is None:
                    return invalido("Quantidade")
                partes.append(ParteInformada(data, numero))
            return partes or "Informe ao menos uma data."

        @clique.unico
        async def gravar(apagar: bool = False) -> None:
            partes = [] if apagar else ler_partes()
            if isinstance(partes, str):
                ui.notify(partes, type="warning")
                return
            try:
                await run.io_bound(termo_informado.gravar, estado.banco, titular, chave, partes,
                                   estado.refs, estado.fiscais, estado.agora())  # fmt: skip
            except CoirError as erro:
                ui.notify(f"Não gravado: {erro}", type="negative", multi_line=True)
                return
            if not janela.is_deleted:
                janela.close()
            ui.notify("Data apagada." if apagar else
                      f"{quantos(len(partes), 'data gravada', 'datas gravadas')}.",
                      type="positive")  # fmt: skip
            await recarregar()

        with ui.row().classes("w-full justify-end gap-2"):
            ui.button("Cancelar", on_click=janela.close).props("flat")
            if c.informadas:
                ui.button("Apagar", icon="delete_outline",
                          on_click=lambda: gravar(apagar=True)).props("flat").mark(
                    "termo-apagar")  # fmt: skip
            if c.quantidade:
                ui.button("Salvar", icon="save", on_click=gravar).mark("termo-salvar")
    janela.on_value_change(lambda e: None if e.value else janela.delete())
    janela.open()
