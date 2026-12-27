"""Aba "Valor de mercado" da Carteira: quanto cada ativo valia na data de um relatório consolidado
da B3 e quanto se ganharia ou perderia sobre o preço médio. O preço é o do relatório: o COIR não
baixa cotação, e o ativo sem preço aparece assim, nunca com zero."""

from collections.abc import Awaitable, Callable

from nicegui import ui

from coir.domain.formato import quantos
from coir.reports.modelo import Coluna, TipoColuna, Valor, formatar
from coir.servicos.estado import Estado
from coir.servicos.valor_mercado import CarteiraMercado, LinhaMercado, Situacao
from coir.ui import aba_por_data, mascara, numeros, rosca, tabela
from coir.ui.aba_por_data import Datas, Dia
from coir.ui.aviso import aviso

T = TipoColuna
COLUNAS = (
    Coluna("Ativo"),
    Coluna("Tipo"),
    Coluna("Quantidade", T.QUANTIDADE),
    Coluna("Qtd. na B3", T.QUANTIDADE),
    Coluna("PM", T.PM),
    Coluna("Custo", T.DINHEIRO),
    Coluna("Preço na data", T.PRECO),
    Coluna("Valor", T.DINHEIRO),
    Coluna("Ganho ou perda", T.DINHEIRO),
    Coluna("Sobre o custo", T.PERCENTUAL),
    Coluna("Parte", T.PERCENTUAL),
)
QTD_B3 = 3  # só aparece se alguma quantidade difere
NOTA = (
    "Preço de fechamento e valor impressos pela B3 no relatório da data. O ganho ou a perda não "
    "realizado não paga imposto: ele só existe quando você vende. Para o imposto de uma venda, use "
    "a Simulação. O custo e o valor do rodapé somam só as posições compradas com preço; o ganho, "
    "só os ativos com a mesma quantidade no COIR e na B3. Futuros e compras a termo em aberto "
    "ficam de fora."
)


def montar(estado: Estado, dia: Dia) -> Callable[[], Awaitable[None]]:
    """Desenha a aba e devolve o que a calcula (ao abrir)."""
    ui.label(
        "Quanto a carteira valia na data de um relatório da B3 que você importou, e quanto você "
        "ganharia ou perderia sobre o preço médio."
    ).classes("coir-subtitulo")

    def datas() -> Datas | None:
        """Sugere o último relatório até o fim do ano escolhido no topo; sem ele, o primeiro."""
        ds = estado.datas_valor_mercado()
        if not ds:
            return None
        sugerida = max((d for d in ds if d <= estado.fim_do_ano()), default=ds[0])
        return Datas({d: f"{d:%d/%m/%Y}" for d in ds}, sugerida)

    return aba_por_data.montar("Relatório da B3 de", "data-mercado", dia, datas,
                               estado.carteira_mercado, _conteudo)  # fmt: skip


def _importar(texto: str) -> None:
    with ui.column().classes("coir-vazio w-full gap-2"):
        ui.label(texto)
        ui.button("Abrir Importar", icon="upload_file",
                  on_click=lambda: ui.navigate.to("/importar")).props("flat dense")  # fmt: skip


def _sem_relatorio() -> None:
    _importar(
        "Nenhum relatório consolidado da B3 com a posição. Baixe o relatório consolidado, mensal "
        "ou anual, na Área do Investidor da B3 e importe em Importar > Planilhas da B3."
    )


def _conteudo(c: CarteiraMercado | None) -> None:
    if c is None:
        _sem_relatorio()
        return
    if c.sem_precos:
        _importar(
            f"O relatório de {c.data:%d/%m/%Y} está no COIR sem os preços: ou foi importado por "
            "uma versão que não os guardava, ou o arquivo não os traz. Importe o mesmo arquivo de "
            "novo em Importar > Planilhas da B3."
        )
        return
    if not c.linhas:
        ui.label("Nenhuma ação, fundo ou opção na carteira nesta data.").classes(
            "coir-vazio w-full")  # fmt: skip
        _avisos(c)
        return
    _numeros(c)
    _avisos(c)
    if (d := c.distribuicao).fatias:
        rosca.desenhar(d, "Valor", "valor em R$").mark("grafico-mercado")
    _grade(c)
    ui.label(NOTA).classes("coir-subtitulo text-sm")


def _numeros(c: CarteiraMercado) -> None:
    valor = f"R$ {mascara.dinheiro(c.comprado)}" if c.tem_valor else "sem preço"
    itens = [("Valor das posições compradas", valor, "")]
    if c.vendido:
        itens.append(("Recomprar as vendidas custaria", f"R$ {mascara.dinheiro(-c.vendido)}", ""))
    if c.comparaveis:
        cor = "coir-negativo" if c.resultado < 0 else "coir-positivo"
        itens.append(("Ganho ou perda não realizado", f"R$ {mascara.dinheiro(c.resultado)}", cor))
        if c.variacao is not None:
            itens.append(("Sobre o custo", formatar(c.variacao, T.PERCENTUAL), cor))
    else:
        itens.append(("Ganho ou perda não realizado", "sem comparação", ""))
    numeros.linha(itens).mark("numeros-mercado")
    if 0 < len(c.comparaveis) < len(c.linhas):
        ui.label(
            f"O ganho ou a perda soma {len(c.comparaveis)} dos {len(c.linhas)} ativos: os outros "
            "estão sem preço ou com quantidade diferente da B3."
        ).classes("coir-subtitulo text-sm").mark("ganho-parcial")


def _avisos(c: CarteiraMercado) -> None:
    def lista(linhas: list[LinhaMercado]) -> str:
        return ", ".join(
            f"{x.ticker} ({formatar(x.quantidade, T.QUANTIDADE)} no COIR e "
            f"{formatar(x.quantidade_b3, T.QUANTIDADE)} na B3)"
            for x in linhas
        )

    sem_igual = (Situacao.DIFERENTE, Situacao.SO_B3, Situacao.SO_COIR)
    diferentes = [x for x in c.linhas if x.situacao in sem_igual]
    if diferentes:
        aviso(f"Quantidade diferente: {lista(diferentes)}. Nesses, o ganho não é calculado.")
        ui.button("Abrir a Conciliação com a B3", icon="fact_check",
                  on_click=lambda: ui.navigate.to("/conciliacao")).props("flat dense")  # fmt: skip
    if a_liquidar := [x for x in c.linhas if x.situacao is Situacao.A_LIQUIDAR]:
        aviso(f"Negócio feito até a data e liquidado depois: {lista(a_liquidar)}. A B3 só muda a "
              "posição na liquidação, e o ganho desses ativos não é calculado.")  # fmt: skip
    if sem_preco := [x.ticker for x in c.linhas if x.valor is None and x.quantidade_b3]:
        aviso(f"Sem preço no relatório: {', '.join(sem_preco)}. O valor "
              f"{'dele' if len(sem_preco) == 1 else 'deles'} não entra nos totais.")  # fmt: skip
    if c.fora:
        valor = f", com valor de R$ {mascara.dinheiro(c.valor_fora)}" if c.valor_fora else ""
        aviso(f"Fora desta tela: {quantos(len(c.fora), 'item', 'itens')} do relatório sem código "
              f"de negociação na bolsa{valor}.")  # fmt: skip


def _grade(c: CarteiraMercado) -> None:
    def valores(x: LinhaMercado) -> tuple[Valor, ...]:
        no_coir = bool(x.quantidade)
        if x.valor is None:
            resultado = None
        else:
            resultado = x.resultado if x.resultado is not None else "sem comparação"
        sem_preco = "sem preço" if x.quantidade_b3 else "fora da B3"
        return (x.ticker, x.tipo, x.quantidade, x.quantidade_b3, x.pm if no_coir else None,
                x.custo if no_coir else None, x.preco if x.valor is not None else sem_preco,
                x.valor, resultado, x.variacao, c.participacao(x))  # fmt: skip

    corpo = [valores(x) for x in c.linhas]
    total = (quantos(len(c.linhas), "ativo", "ativos"), "", None, None, None,
             c.custo_comprado if c.tem_valor else None, None,
             c.comprado if c.tem_valor else None,
             c.resultado if c.comparaveis else None, c.variacao,
             1 if c.comprado else None)  # fmt: skip
    grade = tabela.grade(COLUNAS, corpo, total=total, altura="h-[600px]").mark("grade-mercado")
    ajustar(grade, 92)
    if all(x.quantidade == x.quantidade_b3 for x in c.linhas):
        tabela.esconder(grade, [QTD_B3])


def ajustar(grade: ui.aggrid, nome: int) -> None:
    """Nenhum número cortado: cada coluna numérica tem ao menos a largura do maior valor dela.
    ``nome``: a largura mínima da primeira coluna, para o código do ativo não sumir."""
    todas = [*grade.options["rowData"], *grade.options["pinnedBottomRowData"]]
    for i, definicao in enumerate(grade.options["columnDefs"]):
        if definicao.get("type") == "rightAligned":
            titulo = max(tabela.largura(palavra) for palavra in definicao["headerName"].split())
            maior = max(tabela.largura(x[f"c{i}"]) for x in todas)
            definicao["minWidth"] = 14 + max(titulo, maior)
        else:
            definicao["minWidth"] = 72 if i else nome
