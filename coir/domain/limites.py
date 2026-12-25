"""O que é possível num valor, numa data ou num texto digitado ou lido de um arquivo. Fora disso é
engano de digitação ou arquivo estragado: a gravação recusa com uma mensagem clara, em vez de
aceitar calada um dado que depois trava as telas ou os relatórios (regra 5)."""

import unicodedata
from datetime import date
from decimal import Decimal

from coir.erros import ImportacaoError

VALOR_MAXIMO = Decimal(10) ** 12  # nenhuma quantidade, preço ou valor de pessoa física chega aqui
ANOS = range(1990, 2100)
CENTAVO = Decimal("0.01")
CASAS_PRECO = Decimal("1E-8")


def numero(valor: Decimal, nome: str, passo: Decimal | None = None) -> None:
    """``passo``: a menor fração aceita (0,01: centavos; 1: número inteiro)."""
    if not valor.is_finite() or abs(valor) >= VALOR_MAXIMO:
        raise ImportacaoError(f"{nome}: número fora do possível")
    if passo is not None and valor % passo:
        casas = -int(passo.as_tuple().exponent)
        raise ImportacaoError(f"{nome}: informe um número inteiro" if casas == 0 else
                              f"{nome}: informe no máximo {casas} casas decimais")  # fmt: skip


def dia(valor: date, nome: str, hoje: date | None = None) -> None:
    if valor.year not in ANOS:
        raise ImportacaoError(f"{nome}: data fora do possível ({valor:%d/%m}/{valor.year})")
    if hoje is not None and valor > hoje:
        raise ImportacaoError(f"{nome}: {valor:%d/%m/%Y} ainda não chegou (confira a data e o "
                              "relógio do computador)")  # fmt: skip


def ano(valor: int, nome: str, hoje: date | None = None) -> None:
    if valor not in ANOS or (hoje is not None and valor > hoje.year):
        raise ImportacaoError(f"{nome}: ano fora do possível ({valor})")


def texto(valor: str, nome: str, maximo: int) -> str:
    """O texto sem espaços sobrando; recusa o comprido demais e o caractere que não se vê."""
    limpo = " ".join(valor.split())
    if len(limpo) > maximo:
        raise ImportacaoError(f"{nome}: no máximo {maximo} caracteres")
    if any(unicodedata.category(c) in ("Cc", "Cf", "Cs", "Co", "Cn") and c != "\u200d"
           for c in limpo):  # fmt: skip
        raise ImportacaoError(f"{nome}: há um caractere invisível no texto; digite de novo")
    return limpo
