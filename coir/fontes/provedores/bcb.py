"""Banco Central do Brasil: Selic mensal (SGS 4390), para os juros do DARF em atraso, e o dólar
da quinzena (PTAX de compra), para o carnê-leão do dividendo de BDR."""

from datetime import date
from decimal import Decimal
from itertools import pairwise
from pathlib import Path

from coir.domain.parametros import CotacaoDolar
from coir.erros import ConfiguracaoError
from coir.fontes.leitura import linhas, opcionais

SELIC = "selic_mensal.csv"
DOLAR = "dolar_quinzena.csv"


def dolar_quinzena(pasta: Path) -> dict[tuple[int, int], CotacaoDolar]:
    """Mês do recebimento -> cotação do último dia útil da primeira quinzena do mês anterior.
    Tabela ausente (pacote antigo): vazio; o motor avisa no mês que precisar dela."""
    arquivo = pasta / DOLAR
    saida: dict[tuple[int, int], CotacaoDolar] = {}
    for x in opcionais(arquivo):
        try:
            mes = (int(x["mes"][:4]), int(x["mes"][5:7]))
            cotacao = CotacaoDolar(data=date.fromisoformat(x["data"]), compra=Decimal(x["compra"]))
        except (ValueError, ArithmeticError) as erro:
            raise ConfiguracaoError(f"{arquivo.name}: linha ilegível {x}") from erro
        anterior = (mes[0] - 1, 12) if mes[1] == 1 else (mes[0], mes[1] - 1)
        dia = cotacao.data
        if (mes in saida or cotacao.compra <= 0 or (dia.year, dia.month) != anterior
                or dia.day > 15):  # fmt: skip
            raise ConfiguracaoError(f"{arquivo.name}: {x['mes']} repetido ou cotação inválida")
        saida[mes] = cotacao
    return saida


def selic(pasta: Path) -> dict[tuple[int, int], Decimal]:
    """Selic mensal (% a.m.): meses completos, contíguos, sem repetição, 2 casas."""
    arquivo = pasta / SELIC
    taxas: dict[tuple[int, int], Decimal] = {}
    for x in linhas(arquivo):
        try:
            mes = (int(x["mes"][:4]), int(x["mes"][5:7]))
            taxa = Decimal(x["taxa"])
        except (ValueError, ArithmeticError) as erro:
            raise ConfiguracaoError(f"{arquivo.name}: linha ilegível {x}") from erro
        if mes in taxas or taxa < 0 or taxa != taxa.quantize(Decimal("0.01")):
            raise ConfiguracaoError(f"{arquivo.name}: {x['mes']} repetido ou taxa inválida")
        taxas[mes] = taxa
    for (a1, m1), (a2, m2) in pairwise(sorted(taxas)):
        if (a2, m2) != ((a1 + 1, 1) if m1 == 12 else (a1, m1 + 1)):
            raise ConfiguracaoError(f"{arquivo.name}: falta a Selic depois de {m1:02d}/{a1}")
    return taxas
