"""Rateio dos custos da nota pelo valor das operações (IN RFB 1.585/2015 art. 56 §§3º e 4º:
custos de corretagem e taxas integram o custo de aquisição e reduzem o valor de alienação).

Rateio em centavos pelo maior resto: as parcelas somam exatamente o total da nota.
"""

from collections.abc import Sequence
from decimal import Decimal

from coir.domain.fiscal import CENTAVO, ZERO
from coir.erros import MotorError


def ratear(total: Decimal, pesos: Sequence[Decimal]) -> list[Decimal]:
    """Divide `total` (em reais, 2 casas) na proporção dos pesos (valores absolutos)."""
    if total < 0 or total != total.quantize(CENTAVO):
        raise MotorError(f"custo da nota inválido para rateio: {total}")
    absolutos = [abs(p) for p in pesos]
    soma = sum(absolutos, ZERO)
    if not absolutos:
        if total != 0:
            raise MotorError(f"custo de {total} numa nota sem operações para ratear")
        return []
    if soma == 0:
        absolutos = [Decimal(1)] * len(absolutos)  # sem valor (ex.: só AJUPOS): partes iguais
        soma = Decimal(len(absolutos))
    # divisão inteira, exata: em dízima, o resto da divisão comum traz o ruído da última casa, e
    # era ele que desempatava
    partes = [divmod(total / CENTAVO * p, soma) for p in absolutos]
    parcelas = [inteiros * CENTAVO for inteiros, _ in partes]
    sobra = int((total - sum(parcelas, ZERO)) / CENTAVO)
    # centavos que faltam vão para os maiores restos (empate: a operação de menor índice)
    ordem = sorted(range(len(partes)), key=lambda i: (-partes[i][1], i))
    for i in ordem[:sobra]:
        parcelas[i] += CENTAVO
    return parcelas
