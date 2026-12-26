"""Formatação de valores para os textos que o usuário lê (avisos, mensagens)."""

from decimal import Decimal


def reais(valor: Decimal) -> str:
    """Valor em reais no padrão brasileiro: ``Decimal("112626.22")`` vira "R$ 112.626,22"."""
    return "R$ " + f"{valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def quantos(n: int, um: str, varios: str) -> str:
    """Quantidade com a palavra no número certo: "1 nota", "2 notas", "1.234 notas"."""
    return f"{n:,} ".replace(",", ".") + (um if n == 1 else varios)
