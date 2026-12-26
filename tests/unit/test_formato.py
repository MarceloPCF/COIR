"""Valores em reais nos textos que o usuário lê saem no padrão brasileiro ("R$ 112.626,22")."""

import ast
import re
from datetime import date
from decimal import Decimal
from pathlib import Path

import pytest

from coir.domain.formato import quantos, reais
from coir.engine.obrigatoriedade import aviso_obrigatoriedade
from tests.fiscal_cases.apoio import REFS, Livro

RAIZ = Path(__file__).resolve().parents[2] / "coir"
CAMADAS = ("domain", "engine", "parsing")  # onde nascem os avisos do motor e da leitura das notas


@pytest.mark.parametrize(
    ("valor", "texto"),
    [
        ("112626.22", "R$ 112.626,22"),
        ("40000", "R$ 40.000,00"),
        ("600000.00", "R$ 600.000,00"),
        ("1234567.8", "R$ 1.234.567,80"),
        ("999.99", "R$ 999,99"),
        ("0.05", "R$ 0,05"),
        ("0", "R$ 0,00"),
        ("-1500.5", "R$ -1.500,50"),
    ],
)
def test_reais_no_padrao_brasileiro(valor: str, texto: str) -> None:
    assert reais(Decimal(valor)) == texto


def _reais_crus(caminho: Path) -> list[str]:
    """F-strings com "R$ " seguido de um valor que não passa por ``reais()``."""
    achados: list[str] = []
    for no in ast.walk(ast.parse(caminho.read_text(encoding="utf-8"))):
        if not isinstance(no, ast.JoinedStr):
            continue
        for antes, valor in zip(no.values, no.values[1:], strict=False):
            if not (isinstance(antes, ast.Constant) and str(antes.value).endswith("R$ ")):
                continue
            chamada = valor.value if isinstance(valor, ast.FormattedValue) else None
            if not (isinstance(chamada, ast.Call) and isinstance(chamada.func, ast.Name)
                    and chamada.func.id == "reais"):  # fmt: skip
                achados.append(f"{caminho.relative_to(RAIZ.parent)}:{no.lineno}")
    return achados


def test_avisos_nao_formatam_reais_a_mao() -> None:
    erros = [
        achado
        for camada in CAMADAS
        for caminho in sorted((RAIZ / camada).rglob("*.py"))
        for achado in _reais_crus(caminho)
    ]
    assert not erros, "use coir.domain.formato.reais(): " + ", ".join(erros)


def test_aviso_de_obrigatoriedade_no_padrao_brasileiro() -> None:
    """O caso que apareceu na tela Declaração anual: vendas de 112.626,22 no ano."""
    livro = Livro()
    livro.nota(date(2025, 3, 10), livro.op("C", "PETR4", 10000, "10"))
    livro.nota(date(2025, 6, 10), livro.op("V", "PETR4", 10000, "11.262622"))
    ap = livro.apurar(date(2025, 12, 31))
    aviso = aviso_obrigatoriedade(1, 2025, livro.notas, [], ap.meses, REFS.parametros)
    assert aviso is not None
    assert "vendas em bolsa de R$ 112.626,22 brutos no ano, acima de R$ 40.000,00" in aviso


def test_quantidade_com_a_palavra_no_numero_certo() -> None:
    assert quantos(1, "nota", "notas") == "1 nota"
    assert quantos(0, "nota", "notas") == "0 notas"
    assert quantos(1234, "nota", "notas") == "1.234 notas"


def _plural_entre_parenteses(caminho: Path) -> list[str]:
    """Textos com "nota(s)" fora do registro de atividades (``log``) e das explicações."""
    arvore = ast.parse(caminho.read_text(encoding="utf-8"))
    fora = {id(c) for no in ast.walk(arvore)
            if (isinstance(no, ast.Call) and isinstance(no.func, ast.Attribute)
                and isinstance(no.func.value, ast.Name) and no.func.value.id == "log")
            or (isinstance(no, ast.Expr) and isinstance(no.value, ast.Constant))
            for c in ast.walk(no)}  # fmt: skip
    return [f"{caminho.relative_to(RAIZ.parent)}:{no.lineno}" for no in ast.walk(arvore)
            if isinstance(no, ast.Constant) and isinstance(no.value, str) and id(no) not in fora
            and re.search(r"[a-zç]\((s|es|is|ões)\)", no.value)]  # fmt: skip


def test_telas_dizem_a_quantidade_por_extenso() -> None:
    """ "1 DARF em atraso", e não "1 DARF(s) em atraso": use coir.domain.formato.quantos()."""
    erros = [a for camada in ("ui", "servicos", "parsing", "reports")
             for caminho in sorted((RAIZ / camada).rglob("*.py"))
             for a in _plural_entre_parenteses(caminho)]  # fmt: skip
    # o esqueleto da nota não lida e a cópia anonimizada falam com quem dá o suporte
    assert [e for e in erros if not re.search(r"diagnostico|anonimizar", e)] == []
