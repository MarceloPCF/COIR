"""Leitura de valores digitados na tela (formato brasileiro, tolerante ao ponto decimal)."""

import re
from decimal import Decimal, InvalidOperation

from coir.domain.formato import com_ponto_decimal

NUMERO = re.compile(r"[+-]?(\d+(\.\d*)?|\.\d+)")  # "5", "5.", ".5", "+5", "-5"
LIMITE = Decimal(10) ** 15  # acima disso é engano de digitação (e estoura o arredondamento)

DATA_INVALIDA = "Data inválida: use dd/mm/aaaa."


def invalido(campo: str) -> str:
    """O aviso do campo que `valor_br` não leu: qual é e como digitar."""
    return f"{campo}: valor inválido. Digite só o número, com vírgula nos centavos (1.234,56)."


def valor_br(texto: str) -> Decimal | None:
    """ "1.234,56", "1234,56", "1234.56" e "523.47" -> Decimal; "1.234" (milhar) -> 1234.
    O ponto só separa milhar em grupos de três: "0.125" e "12.3456" são decimais, e "1,234.56" não
    é aceito (``com_ponto_decimal``). Texto que não é número -> None, inclusive notação científica
    ("1e400"), "NaN", "Infinity" e "1_000", que o Decimal aceitaria, e valor de 10^15 para cima."""
    t = com_ponto_decimal(texto.replace("R$", "").replace(" ", "").strip())
    if t is None or not NUMERO.fullmatch(t):
        return None
    try:
        valor = Decimal(t)
    except InvalidOperation:
        return None
    return valor if abs(valor) < LIMITE else None
