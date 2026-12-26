"""Seção da tela Proventos: carnê-leão do dividendo de BDR. O usuário digita, por crédito da B3, o
bruto e o imposto retido em US$ do informe do banco depositário; o COIR mostra o carnê-leão de
cada mês com os passos do cálculo (regra 12) e aceita os outros rendimentos do carnê-leão do mês
para a DARF 0190 sair com o total (alternativa escolhida pelo usuário em 06/12/2026)."""

from collections.abc import Awaitable, Callable
from decimal import Decimal

from nicegui import run, ui

from coir.domain.carne_leao import InformeBdr, MesCarneLeao
from coir.domain.fiscal import ZERO
from coir.domain.proventos import Provento
from coir.erros import CoirError
from coir.reports.fiscais import MESES
from coir.reports.modelo import TipoColuna, formatar
from coir.servicos import carne_leao as servico
from coir.servicos.estado import Estado
from coir.ui import clique, mascara
from coir.ui.entrada import invalido, valor_br

PAISES = {
    "sim": "EUA ou outro país com acordo ou reciprocidade",
    "nao": "país sem acordo nem reciprocidade",
}
AVISOS = (
    "O dividendo de BDR é rendimento de fonte no exterior e não é isento: vai ao carnê-leão no "
    "mês do recebimento e à declaração anual (Lei 7.713/1988 art. 8º; IN RFB 1.500/2014 art. 53 "
    "II; AD SRF 25/2000). O valor da B3 é o líquido, já sem o imposto retido no exterior, o IOF e "
    "a tarifa: digite o bruto e o imposto retido em US$, do informe do banco depositário. O COIR "
    "converte pelo dólar de compra do último dia útil da 1ª quinzena do mês anterior (RIR/2018 "
    "art. 119) e compensa o imposto pago nos EUA (reciprocidade, AD SRF 28/2000).",
    "O carnê-leão sai só com os dividendos de BDR e os outros rendimentos do carnê-leão que você "
    "informar no mês, com o desconto simplificado e sem as demais deduções (dependentes, pensão, "
    "previdência, livro-caixa): com elas, use o Carnê-Leão Web da Receita. Carnê-leão devido e "
    "não pago está sujeito à multa isolada de 50% (Lei 9.430/1996 art. 44 II a).",
)
AVISO_2024 = (
    "Desde 2024 há quem defenda 15% na declaração anual (Lei 14.754/2023); o COIR segue o "
    "carnê-leão, porque a lei só alcança aplicações fora do País e trata o BDR como ativo no País "
    "(art. 21 I d)."
)


def _usd(valor: Decimal) -> str:
    return formatar(valor, TipoColuna.DINHEIRO)


def secao(estado: Estado, ano: int, bdr: list[Provento], meses: list[MesCarneLeao],
          informados: dict[str, InformeBdr], outros: dict[tuple[int, int, int], Decimal],
          recarregar: Callable[[], Awaitable[None]]) -> None:  # fmt: skip
    """``bdr``: os dividendos de BDR recebidos no ano; ``meses``: o carnê-leão do ano."""

    @clique.unico
    async def salvar_informe(p: Provento, bruto: str, imposto: str, pais: str) -> None:
        valor, retido = valor_br(bruto or ""), valor_br(imposto or "0")
        if valor is None or retido is None:
            ui.notify(invalido("Bruto (US$)" if valor is None else "Imposto retido (US$)"),
                      type="warning")  # fmt: skip
            return
        informe = InformeBdr(bruto_usd=valor, imposto_usd=retido, compensa=pais == "sim")
        await _gravar(servico.informar, estado.banco, estado.fiscais, p.chave, informe,
                      estado.agora(), mensagem="Informe gravado.")  # fmt: skip

    @clique.unico
    async def apagar_informe(p: Provento) -> None:
        await _gravar(servico.informar, estado.banco, estado.fiscais, p.chave, None,
                      estado.agora(), mensagem="Informe apagado.")  # fmt: skip

    @clique.unico
    async def salvar_outros(mes: int, texto: str) -> None:
        valor = valor_br(texto or "0")
        if valor is None:
            ui.notify(invalido(f"Outros rendimentos de {MESES[mes - 1].lower()}"), type="warning")
            return
        await _gravar(
            servico.informar_outros,
            estado.banco,
            estado.titular or 0,
            ano,
            mes,
            valor or None,
            estado.agora(),
            mensagem="Outros rendimentos gravados.",
        )

    @clique.longo
    async def _gravar(funcao: Callable[..., object], *args: object, mensagem: str) -> None:
        try:
            await run.io_bound(funcao, *args)
        except CoirError as erro:
            ui.notify(f"Não gravado: {erro}", type="negative")
            return
        estado.invalidar()
        ui.notify(mensagem, type="positive")
        await recarregar()

    with ui.column().classes("coir-folha w-full gap-2").mark("carne-leao-bdr"):
        ui.label("Dividendos de BDR · carnê-leão (DARF 0190)").classes("coir-titulo text-base")
        for texto in (*AVISOS, *((AVISO_2024,) if ano >= 2024 else ())):
            ui.label(texto).classes("coir-subtitulo text-xs")
        ui.label("Informe do banco depositário").classes("coir-campo-rotulo")
        for p in sorted(bdr, key=lambda p: (p.data, p.codigo)):
            informe = informados.get(p.chave)
            with ui.row().classes("items-center gap-3 w-full").mark(f"informe-{p.chave[:12]}"):
                ui.label(f"{p.data:%d/%m/%Y} {p.codigo}").classes("coir-numero w-[160px]")
                ui.label(f"líquido {mascara.dinheiro(p.liquido)}").classes(
                    "coir-subtitulo text-xs w-[130px]")  # fmt: skip
                bruto = ui.input("Bruto (US$)", value=_usd(informe.bruto_usd) if informe else ""
                                 ).props("outlined dense").classes("w-[130px]")  # fmt: skip
                imposto = ui.input("Imposto retido (US$)",
                                   value=_usd(informe.imposto_usd) if informe else "",
                                   ).props("outlined dense").classes("w-[160px]")  # fmt: skip
                pais = ui.select(PAISES, value="sim" if informe is None or informe.compensa
                                 else "nao", label="País da fonte").props(
                    "outlined dense options-dense").classes("w-[300px]")  # fmt: skip
                ui.button("Salvar", icon="save", on_click=lambda _, p=p, b=bruto, i=imposto,
                          s=pais: salvar_informe(p, b.value, i.value, str(s.value))).props(
                    "flat dense")  # fmt: skip
                if informe is not None:
                    ui.button(icon="delete", on_click=lambda _, p=p: apagar_informe(p)).props(
                        'flat dense round aria-label="Apagar o informe"'
                    ).tooltip("Apagar o informe")
                else:
                    ui.label("sem informe").classes("coir-carimbo text-xs")
        for m in meses:
            _mes(m, outros.get((m.titular, m.ano, m.mes), ZERO), salvar_outros)


def _mes(m: MesCarneLeao, outros: Decimal,
         salvar: Callable[[int, str], Awaitable[None]]) -> None:  # fmt: skip
    rotulo = f"{MESES[m.mes - 1]}/{m.ano}"
    if not m.calculado:
        resumo = "sem cálculo"
    elif m.darf:
        resumo = (f"carnê-leão {mascara.dinheiro(m.carne_leao)} · DARF 0190 "
                  f"{mascara.dinheiro(m.darf)} até {m.vencimento:%d/%m/%Y}")  # fmt: skip
    else:
        resumo = f"carnê-leão {mascara.dinheiro(m.carne_leao)} · sem DARF"
    with ui.expansion(f"{rotulo}: {resumo}", icon="calculate").classes("w-full").mark(
            f"carne-leao-{m.ano}-{m.mes:02d}"):  # fmt: skip
        if m.pendencia:
            ui.label(mascara.texto(m.pendencia)).classes("coir-negativo text-sm")
        if m.calculado:
            ui.label("Como foi calculado").classes("coir-campo-rotulo")
            for passo in m.passos:
                ui.label(mascara.texto(passo)).classes("text-sm")
            ui.label(f"Ficha PF/Exterior da declaração: coluna Exterior de "
                     f"{MESES[m.mes - 1].lower()} {mascara.dinheiro(m.rendimento)}.").classes(
                "coir-subtitulo text-xs")  # fmt: skip
        with ui.row().classes("items-center gap-3"):
            campo = mascara.campo(ui.input(
                "Outros rendimentos do carnê-leão no mês (R$)",
                value=formatar(outros, TipoColuna.DINHEIRO) if outros else "",
            ).props("outlined dense").classes("w-[320px]"))  # fmt: skip
            ui.button(
                "Salvar", icon="save", on_click=lambda _: salvar(m.mes, campo.value or "")
            ).props("flat dense")
        ui.label("Aluguel, pensão, trabalho sem vínculo e outros rendimentos de pessoa física ou "
                 "do exterior do mesmo mês: a DARF 0190 é uma só por mês.").classes(
            "coir-subtitulo text-xs")  # fmt: skip
