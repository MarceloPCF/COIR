"""Utilidades compartilhadas pelos testes."""

import logging
import sqlite3
import subprocess
import sys
import tempfile
import time
from collections.abc import Iterator
from contextlib import contextmanager
from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path

_log = logging.getLogger("tests.tempo")


def cpf_de_teste(base: str = "529982247") -> str:
    """CPF sintético com dígitos verificadores calculados (nenhum CPF real no código)."""
    nums = [int(c) for c in base]
    for pos in (9, 10):
        soma = sum(n * p for n, p in zip(nums, range(pos + 1, 1, -1), strict=False))
        nums.append(soma * 10 % 11 % 10)
    return "".join(map(str, nums))


_PRENDER = """
import sqlite3, sys
con = sqlite3.connect(sys.argv[1], isolation_level=None)
con.execute("BEGIN EXCLUSIVE")
print("preso", flush=True)
sys.stdin.read()
con.close()
"""


@contextmanager
def preso_por_outro_programa(banco: Path) -> Iterator[None]:
    """O banco aberto e travado por outro processo enquanto durar o bloco.

    Tem de ser outro processo: fora do Windows, a trava do ``sqlite3`` do Python não vale para o
    SQLCipher do COIR dentro do mesmo processo.
    """
    comando = [sys.executable, "-c", _PRENDER, str(banco)]
    with subprocess.Popen(
        comando, stdin=subprocess.PIPE, stdout=subprocess.PIPE, text=True
    ) as outro:
        assert outro.stdin is not None and outro.stdout is not None
        try:
            assert outro.stdout.readline().strip() == "preso"
            yield
        finally:
            outro.stdin.close()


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


@dataclass
class Medicao:
    """Um tempo medido e a calibração logo antes e logo depois (ver :func:`cronometro`)."""

    o_que: str
    antes: float
    segundos: float = 0.0
    depois: float = 0.0

    @property
    def calibracoes(self) -> float:
        """Os segundos em unidades de calibração (a média das duas acompanha a carga)."""
        return self.segundos / ((self.antes + self.depois) / 2)

    def conferir(self, limite: float) -> None:
        """Falha se a medição passou de ``limite`` calibrações. O valor vai para o log
        (``pytest -o log_cli=true --log-cli-level=INFO``), para recalibrar os limites."""
        resumo = (
            f"{self.o_que}: {self.segundos:.2f} s = {self.calibracoes:.1f} calibrações "
            f"(limite {limite}; calibração {self.antes:.3f} s / {self.depois:.3f} s)"
        )
        _log.info(resumo)
        assert self.calibracoes < limite, resumo


@contextmanager
def cronometro(o_que: str) -> Iterator[Medicao]:
    """Mede o bloco em segundos, com :func:`calibracao` logo antes e logo depois."""
    medicao = Medicao(o_que, antes=calibracao())
    inicio = time.perf_counter()
    yield medicao
    medicao.segundos = time.perf_counter() - inicio
    medicao.depois = calibracao()
