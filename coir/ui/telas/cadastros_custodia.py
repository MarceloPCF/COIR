"""Custódia em 31/12 (eventos "Custódia inicial") na aba Saldos iniciais da tela Cadastros: os
lançados e linhas para lançar vários ativos de uma vez, conferidos juntos pelo motor."""

from collections.abc import Callable
from dataclasses import dataclass
from datetime import date
from decimal import Decimal
from typing import Any, Literal

from nicegui import run, ui

from coir.domain.fiscal import TipoEvento
from coir.domain.formato import quantos
from coir.erros import CoirError
from coir.reports.modelo import TipoColuna, formatar
from coir.servicos import eventos
from coir.servicos.estado import Estado
from coir.servicos.eventos import Especie, especie_da_custodia
from coir.ui import clique, mascara
from coir.ui.entrada import DATA_INVALIDA, invalido, valor_br

LINHAS = 5  # linhas em branco por vez
LADOS = {"C": "Comprado", "V": "Vendido"}
RESPOSTAS = {"": "Não sei", "S": "Sim", "N": "Não"}
RESPOSTA = {"": None, "S": True, "N": False}
AJUDA = (
    ("Opções", "Código da série, quantidade de opções e o prêmio total: comprada, o que você "
     "pagou, com os custos; vendida (lançada), o que recebeu, menos os custos. O vencimento sai do "
     "código; preencha só se a série vence mais de um ano depois. As ações que cobrem a opção "
     "vendida entram numa linha própria."),
    ("Futuros", "Código do contrato (ex.: WINJ26), quantidade de contratos, o vencimento e a soma "
     "dos ajustes diários desde a abertura, menos os custos, com sinal de menos se for perda. Vale "
     "só a parte ainda aberta. O resultado é apurado quando a posição encerra; se você já pagou "
     "imposto mês a mês sobre esses ajustes, informe 0."),
    ("Ações vendidas a descoberto", "A quantidade vendida e o valor recebido, menos os custos. Na "
     "pergunta sobre as vendas, responda Sim só se, em todos os meses em que você vendeu a "
     "descoberto, a soma das suas vendas de ações à vista, em todas as corretoras, ficou no "
     "limite de isenção (R$ 20 mil). Se a posição veio de exercício de opção ou de termo, é Não. "
     "Sem saber, o COIR considera o ganho tributado."),
    ("Comprado numa conta e vendido em outra", "Lance só o que sobra. Comprado: a quantidade que "
     "sobra vezes o preço médio das compras. Vendido: vezes o preço médio das vendas."),
    ("Termo em aberto", "Não entra aqui: importe ou digite a nota do contrato. Na venda a termo, "
     "as ações que você ainda tinha em 31/12 entram na custódia."),
)  # fmt: skip


@dataclass(frozen=True)
class _Linha:
    conta: ui.select
    ticker: ui.input
    lado: ui.select
    quantidade: ui.input
    valor: ui.input
    vencimento: ui.input
    limite: ui.select

    def limpar(self) -> None:
        for campo in (self.ticker, self.quantidade, self.valor, self.vencimento):
            if not campo.is_deleted:  # a tela pode ter sido refeita durante a gravação
                campo.set_value("")
        for escolha, valor in ((self.lado, "C"), (self.limite, "")):
            if not escolha.is_deleted:
                escolha.set_value(valor)


def _descricao(d: eventos.DadosEvento) -> str:
    quantidade = formatar(d.quantidade, TipoColuna.INTEIRO)
    vendida = d.cv == "V"
    if d.futuro and d.vencimento:
        return (f"{quantidade} contratos {'vendidos' if vendida else 'comprados'}, vencimento em "
                f"{d.vencimento:%d/%m/%Y} · ajustes acumulados "
                f"{mascara.dinheiro(d.valor)}")  # fmt: skip
    nome = "opções" if d.opcao else "ações"
    texto = f"{quantidade} {nome}{' vendidas' if vendida else ''}"
    if d.vencimento:
        texto += f", vencimento em {d.vencimento:%d/%m/%Y}"
    texto += f" · {'recebido' if vendida else 'custo'} {mascara.dinheiro(d.valor)}"
    if d.vendas_no_limite is not None:
        texto += f" · vendas {'no' if d.vendas_no_limite else 'acima do'} limite de isenção"
    return texto


def custodia(estado: Estado, titular: int, ano: ui.select, ao_mudar: Callable[[], object]) -> None:
    contas = eventos.contas_do_titular(estado.banco, titular)

    @ui.refreshable
    def lancados() -> None:
        lista = [e for e in eventos.listar(estado.banco, titular)
                 if e.dados.tipo is TipoEvento.CUSTODIA_INICIAL]  # fmt: skip
        if not lista:
            ui.label("Nenhuma custódia inicial lançada.").classes("coir-subtitulo text-sm")
        for e in lista:
            d = e.dados
            with ui.row().classes("items-center gap-3 no-wrap"):
                ui.label(f"{d.data:%d/%m/%Y} {e.conta_nome} {d.ticker}").classes(
                    "coir-numero w-[260px]")  # fmt: skip
                ui.label(_descricao(d)).classes("coir-numero")
                ui.button(icon="delete_outline", on_click=lambda _, i=e.id: excluir(i)).props(
                    'flat dense round aria-label="Excluir"').tooltip("Excluir")  # fmt: skip

    @clique.unico
    async def excluir(evento_id: int) -> None:
        try:
            excluidos = await run.io_bound(eventos.excluir, estado.banco, titular, evento_id,
                                           estado.refs, estado.fiscais)  # fmt: skip
        except CoirError as erro:
            ui.notify(f"Não excluído: {erro}", type="negative", multi_line=True)
            return
        if excluidos > 1:
            ui.notify("Excluído, junto com o da outra conta: um não fecha sem o outro.",
                      type="positive")  # fmt: skip
        estado.invalidar()
        ao_mudar()
        lancados.refresh()  # refreshable: ignora sozinho a tela que já foi apagada

    with ui.column().classes("coir-folha gap-2 w-full").mark("form-custodia"):
        ui.label("Custódia em 31/12").classes("coir-titulo text-base")
        ui.label(
            "Cada ativo que você tinha no fim de 31/12 do ano acima: conta, ticker, quantidade e "
            "custo total (o do Bens e Direitos da declaração). Também entram opções, contratos "
            "futuros e posição vendida."
        ).classes("coir-subtitulo text-xs")
        if not contas:
            ui.label("Importe ao menos uma nota para criar a conta da corretora.").classes(
                "coir-vazio")  # fmt: skip
            return
        lancados()
        titulo_ajuda = "Como preencher opções, futuros e posição vendida"
        with ui.expansion(titulo_ajuda, icon="help_outline").classes("w-full"):
            for titulo, texto in AJUDA:
                ui.label(titulo).classes("text-sm font-medium")
                ui.label(texto).classes("coir-subtitulo text-xs pb-2")

        def especie(ticker: str) -> Especie:
            return especie_da_custodia(ticker, date(int(ano.value), 12, 31), estado.refs,
                                       estado.fiscais)  # fmt: skip

        linhas = [_campos(i, contas, ano, especie) for i in range(LINHAS)]

        @clique.unico
        async def gravar() -> None:
            dia = date(int(ano.value), 12, 31)
            lote: list[tuple[eventos.DadosEvento, int | None]] = []
            for linha in linhas:
                if not (linha.ticker.value or "").strip():
                    continue
                lido = _ler(linha, dia, especie(linha.ticker.value))
                if isinstance(lido, str):
                    ui.notify(lido, type="warning")
                    return
                lote.append((lido, None))
            if not lote:
                ui.notify("Preencha ao menos um ticker.", type="warning")
                return
            try:
                await run.io_bound(eventos.salvar_lote, estado.banco, titular, lote, estado.refs,
                                   estado.fiscais)  # fmt: skip
            except CoirError as erro:
                ui.notify(f"Nada gravado: {erro}", type="negative", multi_line=True)
                return
            for linha in linhas:
                linha.limpar()
            estado.invalidar()
            ao_mudar()
            lancados.refresh()
            ui.notify(f"{quantos(len(lote), 'ativo lançado', 'ativos lançados')} na custódia de "
                      f"31/12/{dia.year}.",
                      type="positive")  # fmt: skip

        ui.button("Gravar a custódia", icon="save", on_click=gravar).mark("gravar-custodia")


def _campos(i: int, contas: dict[int, str], ano: ui.select,
            especie: Callable[[str], Especie]) -> _Linha:  # fmt: skip
    """Uma linha do formulário. O rótulo do valor, o vencimento e a pergunta das vendas mudam com o
    que se digita: quem lança uma ação comprada vê só os quatro campos de sempre."""
    direita = "outlined dense input-class=text-right"
    with ui.row().classes("items-center gap-2 w-full"):
        linha = _Linha(
            conta=ui.select(contas, value=next(iter(contas)), label="Conta")
            .props("outlined dense").classes("w-[190px]"),
            ticker=ui.input("Ticker").props("outlined dense").classes("w-[120px]")
            .mark(f"custodia-ticker-{i}"),
            lado=ui.select(LADOS, value="C", label="Posição").props("outlined dense")
            .classes("w-[145px]").mark(f"custodia-lado-{i}"),
            quantidade=ui.input("Quantidade").props(direita).classes("w-[120px]")
            .mark(f"custodia-quantidade-{i}"),
            valor=ui.input("Custo total (R$)").props(direita).classes("w-[190px]")
            .mark(f"custodia-valor-{i}"),
            vencimento=ui.input("Vencimento").props("outlined dense type=date stack-label")
            .classes("w-[160px]").mark(f"custodia-vencimento-{i}"),
            limite=ui.select(RESPOSTAS, value="", label="Vendas do mês no limite?")
            .props("outlined dense").classes("w-[190px]").mark(f"custodia-limite-{i}"),
        )  # fmt: skip

    def ajustar(_: Any = None) -> None:
        tipo = especie(linha.ticker.value or "")
        vendida = linha.lado.value == "V"
        linha.valor.set_label(_rotulo_do_valor(tipo, vendida))
        linha.vencimento.set_visibility(tipo in ("opcao", "futuro"))
        linha.vencimento.set_label("Vencimento" if tipo == "futuro" else "Vencimento (opcional)")
        linha.limite.set_visibility(tipo == "acao" and vendida)

    linha.ticker.on_value_change(ajustar)
    linha.lado.on_value_change(ajustar)
    ano.on_value_change(ajustar)  # o contrato aberto num ano já venceu no outro
    ajustar()
    return linha


def _rotulo_do_valor(tipo: Especie, vendida: bool) -> str:
    if tipo == "futuro":
        return "Ajustes acumulados (R$)"
    return "Valor recebido (R$)" if vendida else "Custo total (R$)"


def _ler(linha: _Linha, dia: date, tipo: Especie) -> eventos.DadosEvento | str:
    """O que a linha traz ou o aviso do campo errado."""
    ticker = linha.ticker.value.strip().upper()
    cv: Literal["C", "V"] = "V" if linha.lado.value == "V" else "C"
    numeros: list[Decimal] = []
    rotulo = _rotulo_do_valor(tipo, cv == "V").removesuffix(" (R$)").lower()
    for campo, nome in ((linha.quantidade, "quantidade"), (linha.valor, rotulo)):
        numero = valor_br(campo.value or "")
        if numero is None:
            return invalido(f"{ticker}, {nome}")
        numeros.append(numero)
    vencimento = None
    if tipo in ("opcao", "futuro") and linha.vencimento.value:
        try:
            vencimento = date.fromisoformat(linha.vencimento.value)
        except ValueError:
            return f"{ticker}, vencimento: {DATA_INVALIDA}"
    return eventos.DadosEvento(
        tipo=TipoEvento.CUSTODIA_INICIAL, data=dia, conta=int(linha.conta.value), ticker=ticker,
        cv=cv, quantidade=numeros[0], valor=numeros[1], vencimento=vencimento,
        vendas_no_limite=RESPOSTA[linha.limite.value or ""] if tipo == "acao" else None,
    )  # fmt: skip
