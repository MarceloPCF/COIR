"""Formatação de valores para os textos que o usuário lê (avisos, mensagens)."""

import re
from decimal import Decimal

MILHAR = re.compile(r"[+-]?[1-9]\d{0,2}(\.\d{3})+")  # "1.234", "12.345.678"


def reais(valor: Decimal) -> str:
    """Valor em reais no padrão brasileiro: ``Decimal("112626.22")`` vira "R$ 112.626,22"."""
    return "R$ " + f"{valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def quantos(n: int, um: str, varios: str) -> str:
    """Quantidade com a palavra no número certo: "1 nota", "2 notas", "1.234 notas"."""
    return f"{n:,} ".replace(",", ".") + (um if n == 1 else varios)


def com_ponto_decimal(texto: str) -> str | None:
    """Um número escrito à brasileira ("1.234,56") com o ponto como decimal ("1234.56"). O ponto só
    separa milhar em grupos de três ("1.234" -> "1234"); em "0.125" e "12.3456" é o decimal. Ponto
    fora do lugar com vírgula ("1,234.56") -> None. Quem chama confere se o resto é número."""
    if "," in texto:
        inteiro, _, decimais = texto.partition(",")
        if "." in decimais or ("." in inteiro and not MILHAR.fullmatch(inteiro)):
            return None
        return f"{inteiro.replace('.', '')}.{decimais}"
    return texto.replace(".", "") if MILHAR.fullmatch(texto) else texto
