"""Notas fictícias em PDF como a folha impressa: cada campo no seu lugar, gravado no arquivo numa
ordem qualquer. É o que separa a leitura pela posição (``coir.parsing.posicao``) da leitura pela
ordem do texto. Corretora, conta e valores inventados; CPF 000.000.000-00."""

import random
from collections.abc import Sequence
from pathlib import Path

from reportlab.pdfgen.canvas import Canvas

Campo = tuple[float, float, str]  # x, y (de cima para baixo) e o texto
LARGURA, ALTURA = 595.0, 842.0
DIREITA = 330.0  # a coluna do resumo financeiro
VALOR = 470.0
DC = 530.0

NEGOCIOS = (
    ("C", "VISTA", "PETROBRAS PN N2", "", "100", "30,00", "3.000,00", "D"),
    ("V", "VISTA", "VALE ON NM", "", "100", "60,00", "6.000,00", "C"),
)
RESUMO_NEGOCIOS = (
    ("Debêntures", "0,00"), ("Vendas à vista", "6.000,00"), ("Compras à vista", "3.000,00"),
    ("Opções - compras", "0,00"), ("Opções - vendas", "0,00"), ("Operações à termo", "0,00"),
    ("Valor das oper. c/ títulos públ. (v. nom.)", "0,00"), ("Valor das operações", "9.000,00"),
)  # fmt: skip
FINANCEIRO = (
    ("Valor líquido das operações", "3.000,00", "C"),
    ("Taxa de liquidação", "2,25", "D"),
    ("Taxa de Registro", "0,00", "D"),
    ("Total CBLC", "2.997,75", "C"),
    ("Taxa de termo/opções", "0,00", "D"),
    ("Taxa A.N.A.", "0,00", "D"),
    ("Emolumentos", "0,45", "D"),
    ("Total Bovespa / Soma", "0,45", "D"),
    ("Corretagem", "10,00", "D"),
    ("ISS", "0,50", "D"),
    ("I.R.R.F. s/ operações, base R$ 6.000,00", "0,30", ""),
    ("Outras", "0,39", "D"),
    ("Total corretagem / Despesas", "10,89", "D"),
    ("Líquido para 08/01/2026", "2.986,41", "C"),
)


def cabecalho(numero: str = "4321", folha: str = "1", pregao: str = "06/01/2026",
              corretora: str = "CORRETORA INVENTADA S.A.") -> list[Campo]:  # fmt: skip
    return [
        (200, 30, "NOTA DE CORRETAGEM"),
        (400, 45, "Nr. nota"), (460, 45, "Folha"), (500, 45, "Data pregão"),
        (400, 56, numero), (460, 56, folha), (500, 56, pregao),
        (30, 60, corretora), (30, 72, "C.N.P.J.: 00.000.000/0001-91"),
        (30, 95, "Cliente"), (400, 95, "C.P.F./C.N.P.J./C.V.M./C.O.B."),
        (30, 106, "FULANO DE TAL"), (400, 106, "000.000.000-00"),
        (400, 120, "Código cliente"), (480, 120, "Assessor"),
        (400, 131, "999-9"), (425, 131, "1234567 -8"), (480, 131, "77"),
    ]  # fmt: skip


def negocios(linhas: Sequence[Sequence[str]] = NEGOCIOS, praca: str = "1-BOVESPA") -> list[Campo]:
    campos: list[Campo] = [
        (30, 160, "Negociação"), (95, 160, "C/V"), (120, 160, "Tipo mercado"),
        (200, 160, "Especificação do título"), (330, 160, "Obs. (*)"), (370, 160, "Quantidade"),
        (430, 160, "Preço / Ajuste"), (490, 160, "Valor Operação / Ajuste"), (575, 160, "D/C"),
    ]  # fmt: skip
    colunas = (95, 120, 200, 330, 370, 430, 490, 575)
    for i, linha in enumerate(linhas):
        y = 172 + 11 * i
        campos.append((30, y, praca))
        campos += [(x, y, t) for x, t in zip(colunas, linha, strict=True) if t]
    return campos


def resumo(financeiro: Sequence[tuple[str, str, str]] = FINANCEIRO,
           a_vista: Sequence[tuple[str, str]] = RESUMO_NEGOCIOS) -> list[Campo]:  # fmt: skip
    campos: list[Campo] = [(30, 500, "Resumo dos Negócios"), (DIREITA, 500, "Resumo Financeiro")]
    for i, (rotulo, valor) in enumerate(a_vista):
        campos += [(30, 513 + 11 * i, rotulo), (240, 513 + 11 * i, valor)]
    for i, (rotulo, valor, dc) in enumerate(financeiro):
        y = 513 + 11 * i
        campos += [(x, y, t) for x, t in ((DIREITA, rotulo), (VALOR, valor), (DC, dc)) if t]
    return campos


def nota() -> list[Campo]:
    return [*cabecalho(), *negocios(), *resumo()]


def trocar(campos: Sequence[Campo], trocas: dict[str, str]) -> list[Campo]:
    """Os campos com os textos trocados; cada troca precisa achar o campo (senão nada é testado)."""
    textos = [t for _, _, t in campos]
    assert all(de in textos for de in trocas), [de for de in trocas if de not in textos]
    return [(x, y, trocas.get(t, t)) for x, y, t in campos]


def gravar(destino: Path, folhas: Sequence[Sequence[Campo]], semente: int = 1,
           senha: str | None = None, girar: int = 0) -> Path:  # fmt: skip
    """O PDF das folhas, com os campos gravados em ordem embaralhada."""
    tela = Canvas(str(destino), pagesize=(LARGURA, ALTURA), encrypt=senha)
    ordem = random.Random(semente)
    for folha in folhas:
        campos = list(folha)
        ordem.shuffle(campos)
        tela.setFont("Helvetica", 7)
        if girar:
            tela.setPageRotation(girar)
        for x, y, texto in campos:
            tela.drawString(x, ALTURA - y, texto)
        tela.showPage()
    tela.save()
    return destino


# ------------------------------------------------------------------------- outras corretoras
def nota_estilo_bb() -> list[Campo]:
    """Os totais sem D/C, o número com a data do pregão na frente e a conta com pontos."""
    linhas = (
        ("C", "VISTA", "FII KINEA RI CI ER - KNRI11", "H", "3", "90,62", "271,86", "D"),
        ("C", "VISTA", "AMBEV S/A ON - ABEV3", "H", "10", "12,00", "120,00", "D"),
    )
    a_vista = tuple(
        (r, {"Compras à vista": "391,86", "Valor das operações": "391,86"}.get(r, "0,00"))
        for r, _ in RESUMO_NEGOCIOS
    )
    financeiro = (
        ("Valor líquido das operações", "391,86", ""),
        ("Taxa de liquidação", "0,10", ""), ("Taxa de Registro", "0,00", ""),
        ("Total CBLC", "391,96", ""), ("Emolumentos", "0,01", ""),
        ("Total Bovespa / Soma", "0,01", ""), ("Corretagem", "9,89", ""), ("Outras", "0,00", ""),
        ("Total corretagem / Despesas", "9,89", ""), ("Líquido para 08/01/2026", "401,86", ""),
    )  # fmt: skip
    cab = trocar(cabecalho("06012026/4.321"), {"1234567 -8": "1.234.567-8"})
    return [*cab, *negocios(linhas), *resumo(financeiro, a_vista)]


def nota_estilo_inter() -> list[Campo]:
    """O cabeçalho numa linha, a conta na linha do nome, "VIS", rodapés nos rótulos, débito com
    menos além do D, nenhum total de despesas e "IR sobre Corretagem" antes da corretagem."""
    linhas = [("1-Bovespa", *n[:1], "VIS", *n[2:]) for n in NEGOCIOS]
    financeiro = (
        ("Valor Líquido das Operações(1)", "3.000,00", "C"), ("Taxa de Liquidação(2)", "2,25", "D"),
        ("Taxa de Registro(3)", "0,00", "D"), ("Total(1+2+3) A", "2.997,75", "C"),
        ("Taxa de Termo/Opções/Futuro", "0,00", "D"), ("Taxa A.N.A", "0,00", "D"),
        ("Emolumentos", "0,45", "D"), ("Total Bolsa B", "-0,45", "D"),
        ("Corretagem", "10,00", "D"), ("ISS", "0,50", "D"), ("Outras", "0,00", "D"),
        ("Liquido (A+B) para 08/01/2026", "2.986,80", "C"),
    )  # fmt: skip
    return [
        (30, 30, "CORRETORA INVENTADA S.A."), (30, 42, "C.N.P.J.: 00.000.000/0001-91"),
        (30, 60, "Data pregão: 06/01/2026"), (200, 60, "Nº Nota: 4321"), (330, 60, "Folha: 1"),
        (30, 80, "Cliente"), (100, 80, "Nome"), (400, 80, "C.P.F./C.N.P.J./C.V.M./C.O.B."),
        (30, 91, "001234567-8"), (100, 91, "FULANO DE TAL"), (400, 91, "000.000.000-00"),
        *negocios([x[1:] for x in linhas], praca="1-Bovespa"),
        *resumo(financeiro, (*RESUMO_NEGOCIOS, ("IR Sobre Corretagem", "0,00"))),
    ]  # fmt: skip


def nota_bmf() -> list[Campo]:
    """Uma nota de futuros, com o resumo em quadros: o valor embaixo de cada rótulo."""

    def quadro(y: float, *celulas: tuple[float, str, str]) -> list[Campo]:
        return [c for x, r, v in celulas for c in ((x, y, r), (x, y + 10, v))]

    linha = (30, "C"), (45, "WIN G26"), (110, "18/02/2026"), (190, "2")
    return [
        *(c for c in cabecalho() if c[2] != "NOTA DE CORRETAGEM"), (200, 30, "NOTA DE NEGOCIAÇÃO"),
        (30, 160, "C/V"), (45, 160, "Mercadoria"), (110, 160, "Vencimento"),
        (190, 160, "Quantidade"), (250, 160, "Preço/Ajuste"), (330, 160, "Tipo Negócio"),
        (410, 160, "Vlr de Operação/Ajuste"), (500, 160, "D/C"), (520, 160, "Taxa Operacional"),
        *((x, 172, t) for x, t in linha), (250, 172, "137.500,00"), (330, 172, "DAY TRADE"),
        (410, 172, "300,00"), (500, 172, "C"), (520, 172, "0,00"),
        (30, 183, "V"), *((x, 183, t) for x, t in linha[1:]), (250, 183, "138.250,00"),
        (330, 183, "DAY TRADE"), (410, 183, "0,00"), (500, 183, "C"), (520, 183, "0,00"),
        *quadro(600, (30, "Venda disponível", "0,00"), (140, "Compra disponível", "0,00"),
                (250, "Venda Opções", "0,00"), (360, "Compra Opções", "0,00"),
                (470, "Valor dos negócios", "300,00 | C")),
        *quadro(625, (30, "IRRF", "0,00"), (140, "IRRF Day Trade (proj.)", "2,98"),
                (250, "Taxa operacional", "0,00"), (360, "Taxa registro BM&F", "0,40"),
                (470, "Taxas BM&F (emol+f.gar)", "1,00 | D")),
        *quadro(650, (30, "+Outros Custos", "0,00"), (140, "Impostos", "0,00"),
                (250, "Ajuste de posição", "0,00 | C"), (360, "Ajuste day trade", "300,00 | C"),
                (470, "Total de custos operacionais", "1,40 | D")),
        *quadro(675, (30, "Outros", "0,00"), (100, "IRRF operacional", "0,00"),
                (180, "Total Conta Investimento", "0,00 |"),
                (290, "Total Conta Normal", "295,62 | C"),
                (380, "Total liquido (#)", "298,60 | C"),
                (470, "Total líquido da nota", "295,62 | C")),
    ]  # fmt: skip
