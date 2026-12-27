"""Aba "FIIs" da Carteira: quanto cada FII ou Fiagro pesa, quanto pagou em 12 meses e quanto isso
representa do que foi investido (``servicos.fiis``)."""

from collections.abc import Awaitable, Callable

from nicegui import ui

from coir.reports.fiscais import MESES
from coir.reports.modelo import Coluna, TipoColuna, Valor, formatar
from coir.servicos.estado import Estado
from coir.servicos.fiis import LinhaFii, PainelFii
from coir.ui import aba_por_data, mascara, numeros, tabela, tema
from coir.ui.aba_por_data import Datas, Dia
from coir.ui.aviso import aviso
from coir.ui.telas.carteira_mercado import ajustar

T = TipoColuna
COLUNAS = (
    Coluna("Fundo"),
    Coluna("Cotas", T.QUANTIDADE),
    Coluna("PM", T.PM),
    Coluna("Custo", T.DINHEIRO),
    Coluna("Valor na data", T.DINHEIRO),
    Coluna("Peso", T.PERCENTUAL),
    Coluna("Recebido", T.DINHEIRO),
    Coluna("Meses pagos", T.INTEIRO),
    Coluna("Sobre o custo médio", T.PERCENTUAL),
)
VALOR = 4  # some quando nenhum fundo tem valor de mercado
NOTA = (
    "Recebido: o líquido que a B3 creditou nos 12 meses. Sobre o custo médio: o recebido dividido "
    "pela média do custo nos meses em que você tinha o fundo. Não é projeção para um ano: o fundo "
    "que você tem há seis meses mostra o que rendeu em seis meses. A amortização fica de fora, "
    "porque devolve parte do custo."
)


def montar(estado: Estado, dia: Dia) -> Callable[[], Awaitable[None]]:
    """Desenha a aba e devolve o que a calcula (ao abrir)."""
    ui.label(
        "Quanto cada FII ou Fiagro pesa e quanto pagou nos 12 meses até a data, sobre o que você "
        "investiu."
    ).classes("coir-subtitulo")

    def datas() -> Datas:
        """As dos relatórios e o fim do ano escolhido no topo (ou hoje). Sugere o último relatório
        desse ano; sem ele, o fim do ano."""
        relatorios, fim = estado.datas_valor_mercado(), estado.fim_do_ano()
        rotulos = {fim: f"{fim:%d/%m/%Y} (sem relatório da B3)"}
        rotulos |= {d: f"{d:%d/%m/%Y}" for d in relatorios}
        do_ano = (d for d in relatorios if d.year == fim.year and d <= fim)
        return Datas(rotulos, max(do_ano, default=fim))

    return aba_por_data.montar("Posição em", "data-fiis", dia, datas, estado.painel_fiis,
                               _conteudo)  # fmt: skip


def _conteudo(p: PainelFii | None) -> None:
    if p is None or not p.linhas:
        ui.label(
            "Nenhum FII ou Fiagro na carteira nesta data, nem rendimento nos 12 meses até ela."
        ).classes("coir-vazio w-full")
        return
    _numeros(p)
    _avisos(p)
    if p.recebido:
        _grafico(p)
    _grade(p)
    ui.label(f"{NOTA} O peso é a parte de cada fundo {_base(p)} dos FIIs.").classes(
        "coir-subtitulo text-sm").mark("nota-fiis")  # fmt: skip


def _base(p: PainelFii) -> str:
    return "no valor de mercado" if p.pelo_mercado else "no custo"


def _numeros(p: PainelFii) -> None:
    itens: list[tuple[str, str, str]] = []
    if p.valor is not None:
        itens.append(("Valor na data", f"R$ {mascara.dinheiro(p.valor)}", ""))
    custo = f"R$ {mascara.dinheiro(p.custo)}" if p.tem_custo else "sem custo"
    itens += [("Custo", custo, ""),
              ("Recebido em 12 meses", f"R$ {mascara.dinheiro(p.recebido)}", "")]  # fmt: skip
    if p.rendimento is not None:
        itens.append(("Sobre o custo médio", formatar(p.rendimento, T.PERCENTUAL), ""))
    if p.parte_da_carteira is not None:
        nome = "Parte da carteira" if p.pelo_mercado else "Parte da carteira, pelo custo"
        itens.append((nome, formatar(p.parte_da_carteira, T.PERCENTUAL), ""))
    numeros.linha(itens).mark("numeros-fiis")


def _avisos(p: PainelFii) -> None:
    if not p.recebido:
        aviso("Nenhum rendimento nos 12 meses até a data. Se os fundos pagaram, importe a "
              "movimentação da B3 em Importar > Planilhas da B3.")  # fmt: skip
    sem_valor = [x.ticker for x in p.linhas if x.quantidade and x.valor is None]
    if p.com_relatorio and sem_valor:
        aviso(f"Peso pelo custo: {', '.join(sem_valor)} sem preço no relatório da B3, ou com "
              "quantidade diferente dele.")  # fmt: skip
    if p.pelo_mercado and p.parte_da_carteira is None:
        aviso("A parte dos FIIs na carteira não aparece porque há outro ativo sem preço no "
              "relatório da B3; veja a aba Valor de mercado.")  # fmt: skip
    if isolados := [x.ticker for x in p.linhas if x.isolado]:
        aviso(f"Falta um evento em {', '.join(isolados)}: fora do cálculo da carteira até você "
              "resolver em Eventos.")  # fmt: skip
    if sem_custo := [x.ticker for x in p.sem_custo if not x.isolado]:
        aviso(f"Sem custo em nenhum dos 12 meses: {', '.join(sem_custo)}. O que pagou entra no "
              "recebido, mas não no rendimento. Pode faltar uma nota de compra.")  # fmt: skip


def _grafico(p: PainelFii) -> None:
    primeiro, ultimo = p.meses[0], p.meses[-1]
    with ui.column().classes("coir-folha w-full gap-1"):
        ui.label(
            f"Recebido por mês, de {MESES[primeiro.mes - 1].lower()} de {primeiro.ano} a "
            f"{MESES[ultimo.mes - 1].lower()} de {ultimo.ano}"
        ).classes("coir-titulo text-base")
        ui.echart(mascara.grafico({
            "animation": False,
            "grid": {"left": 70, "right": 20, "top": 12, "bottom": 26},
            "tooltip": {**tema.dica_grafico(), "trigger": "axis", ":valueFormatter":
                        "v => 'R$ ' + v.toLocaleString('pt-BR', {minimumFractionDigits: 2, "
                        "maximumFractionDigits: 2})"},
            "xAxis": {"type": "category", "axisLabel": tema.texto_grafico(),
                      "axisLine": {"lineStyle": tema.texto_grafico()},
                      "data": [f"{MESES[m.mes - 1][:3]}/{m.ano % 100:02d}" for m in p.meses]},
            "yAxis": {"type": "value", "axisLabel": {**tema.texto_grafico(), ":formatter":
                      "v => v.toLocaleString('pt-BR')"},
                      "splitLine": {"lineStyle": {":color": tema.cor_js("linha")}}},
            "series": [{"name": "Recebido", "type": "bar", "barMaxWidth": 48,
                        "itemStyle": {":color": tema.cor_js("positivo")},
                        "data": [float(m.recebido) for m in p.meses]}],  # só para desenhar
        })).classes("w-full h-[180px]").mark("grafico-fiis")  # fmt: skip


def _grade(p: PainelFii) -> None:
    def valores(x: LinhaFii) -> tuple[Valor, ...]:
        if x.quantidade:
            nome, posicao = x.ticker, (x.quantidade, x.pm, x.custo, x.valor, x.peso)
        else:
            nome = f"{x.ticker} ({'falta evento' if x.isolado else 'fora da carteira'})"
            posicao = (None,) * 5
        rendimento = x.rendimento if x.rendimento is not None or not x.recebido else "sem custo"
        return (nome, *posicao, x.recebido, x.meses_pagos, rendimento)

    grade = tabela.grade(
        COLUNAS, [valores(x) for x in p.linhas], altura="h-[600px]",
        total=("Total", None, None, p.custo if p.tem_custo else None, p.valor,
               1 if p.custo else None, p.recebido, None, p.rendimento),
    ).mark("grade-fiis")  # fmt: skip
    ajustar(grade, 190)
    if all(x.valor is None for x in p.linhas):
        tabela.esconder(grade, [VALOR])
