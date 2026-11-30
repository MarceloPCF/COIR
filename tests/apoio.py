"""Utilidades compartilhadas pelos testes."""

import sqlite3
import tempfile
import time
from decimal import Decimal
from pathlib import Path


def cpf_de_teste(base: str = "529982247") -> str:
    """CPF sintético com dígitos verificadores calculados (nenhum CPF real no código)."""
    nums = [int(c) for c in base]
    for pos in (9, 10):
        soma = sum(n * p for n, p in zip(nums, range(pos + 1, 1, -1), strict=False))
        nums.append(soma * 10 % 11 % 10)
    return "".join(map(str, nums))


def calibracao() -> float:
    """Segundos de um trabalho fixo parecido com a gravação de notas (Python, Decimal e SQLite em
    arquivo, numa transação), medido na hora.

    Régua dos testes de tempo: comparar o tempo medido com esta referência, e não com segundos
    fixos, tira do resultado a carga da máquina (outra suíte rodando ao lado, antivírus) e a
    diferença entre máquinas, sem perder a regressão do COIR, que só pesa no tempo medido.
    """
    with tempfile.TemporaryDirectory() as pasta:
        inicio = time.perf_counter()
        con = sqlite3.connect(Path(pasta) / "calibracao.db")
        try:
            con.execute("create table t (id integer primary key, nome text, valor text)")
            with con:
                for i in range(30_000):
                    valor = (Decimal(i) / Decimal(7)).quantize(Decimal("0.00000001"))
                    con.execute("insert into t (nome, valor) values (?, ?)", (f"x{i}", str(valor)))
            con.execute("select count(*), max(valor) from t").fetchone()
        finally:
            con.close()
        return time.perf_counter() - inicio


def em_calibracoes(segundos: float, antes: float, depois: float) -> float:
    """Os ``segundos`` medidos em unidades de :func:`calibracao`, com a calibração medida logo
    antes e logo depois da medição (a média das duas acompanha a carga do momento)."""
    return segundos / ((antes + depois) / 2)
