"""Tela 11 — Outros custos dedutíveis (ex.: corretagem e tarifas da B3 do BTC): a grade do ano, mês
por categoria, editável; cada valor reduz o resultado da categoria no mês."""

from collections.abc import Callable
from decimal import Decimal

from nicegui import run, ui

from coir.domain.fiscal import ZERO, Categoria
from coir.erros import CoirError
from coir.reports.fiscais import MESES
from coir.reports.modelo import TipoColuna, formatar
from coir.servicos import outros_custos
from coir.servicos.estado import Estado
from coir.ui import clique, mascara
from coir.ui.entrada import invalido, valor_br

NOMES = {Categoria.COMUM: "Comum", Categoria.DAY_TRADE: "Day trade"}


def _r(v: Decimal) -> str:
    return mascara.dinheiro(v)


def montar(estado: Estado, ao_mudar: Callable[[], object]) -> None:
    ui.label("Outros custos dedutíveis").classes("coir-titulo-pagina")
    ui.label(
        f"Custos de {estado.ano} que não estão nas notas e reduzem o resultado, como a corretagem "
        "e as tarifas da B3 de ações que você tomou emprestadas (BTC), no mês da recompra. Digite "
        "o total do mês; zero apaga. Não lance a taxa de aluguel paga ao doador: a Receita não "
        "aceita a dedução."
    ).classes("coir-subtitulo")
    if not estado.existe or estado.titular is None or estado.ano is None:
        ui.label("Cadastre o titular primeiro.").classes("coir-vazio w-full")
        return
    titular, ano = estado.titular, estado.ano
    atuais = {
        (c.mes, c.categoria): c for c in outros_custos.listar(estado.banco, titular) if c.ano == ano
    }
    if any("aluguel" in c.descricao.lower() for c in atuais.values() if c.descricao):
        ui.label(
            "Há lançamento com aluguel na descrição. Confira este e os outros meses: segundo a "
            "Receita, a taxa paga ao doador não é dedutível; só a corretagem e as tarifas da B3 "
            "do empréstimo."
        ).classes("coir-carimbo text-sm").mark("aviso-aluguel")
    total = ui.label("").classes("coir-numero")

    def somar() -> None:
        soma = sum((c.valor for c in atuais.values()), ZERO)
        total.set_text(f"Total do ano: {_r(soma)}")

    @clique.unico
    async def gravar(mes: int, categoria: Categoria, texto: str, descricao: str) -> None:
        valor = valor_br(texto or "0")
        if valor is None:
            ui.notify(invalido(f"{MESES[mes - 1]}, {NOMES[categoria].lower()}"), type="warning")
            return
        try:
            await run.io_bound(
                outros_custos.gravar, estado.banco, titular, ano, mes, categoria, valor, descricao
            )
        except CoirError as erro:
            ui.notify(str(erro), type="negative")
            return
        estado.invalidar()
        ao_mudar()
        # a tela pode ter sido refeita durante a gravação: então não há total a atualizar
        lista = None if total.is_deleted else await run.io_bound(
            outros_custos.listar, estado.banco, titular)  # fmt: skip
        if lista is not None and not total.is_deleted:
            atuais.clear()
            atuais.update({(c.mes, c.categoria): c for c in lista if c.ano == ano})
            somar()
        if valor:
            ui.notify(
                f"{MESES[mes - 1]}: reduz o resultado {NOMES[categoria].lower()} em {_r(valor)}.",
                type="positive",
            )

    with (
        ui.grid(columns="120px 160px 160px 1fr")
        .classes("coir-folha w-full gap-x-4 gap-y-1 items-center")
        .mark("grade-outros")
    ):
        for rotulo in ("Mês", "Comum", "Day trade", "Descrição"):
            ui.label(rotulo).classes("coir-campo-rotulo")
        for mes in range(1, 13):
            ui.label(MESES[mes - 1])
            campos = {}
            for categoria in (Categoria.COMUM, Categoria.DAY_TRADE):
                atual = atuais.get((mes, categoria))
                campos[categoria] = mascara.campo(
                    ui.input(value=formatar(atual.valor, TipoColuna.DINHEIRO) if atual else "")
                    .props("outlined dense input-class=text-right")
                    .props(f'aria-label="{MESES[mes - 1]}, {NOMES[categoria].lower()}"')
                    .mark(f"custo-{mes}-{categoria.value}")
                )
            descricao_atual = next(
                (c.descricao for c in (atuais.get((mes, k)) for k in NOMES) if c and c.descricao),
                "",
            )
            descricao = (
                ui.input(value=descricao_atual, placeholder="ex.: corretagem e tarifa B3 do BTC")
                .props(f'outlined dense aria-label="{MESES[mes - 1]}, descrição"')
                .mark(f"descricao-{mes}")
            )
            for categoria, campo in campos.items():
                campo.on("blur", _salvar(gravar, mes, categoria, campo, descricao))
    somar()


def _salvar(
    gravar: Callable[[int, Categoria, str, str], object],
    mes: int,
    categoria: Categoria,
    campo: ui.input,
    descricao: ui.input,
) -> Callable[[], object]:
    return lambda: gravar(mes, categoria, campo.value or "", descricao.value or "")
