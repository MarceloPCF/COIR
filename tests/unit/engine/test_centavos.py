"""O centavo do resultado quando o preço médio é uma dízima."""

from decimal import Decimal as D

import pytest

from coir.engine.apuracao import centavos


@pytest.mark.parametrize("valor, esperado", [
    (D(-1210) / 3 + D("-0.021666666666666666666666667"), "-403.36"),  # -403,355 exatos
    (D("-403.3549999999999999999999999"), "-403.36"),
    (D("0.005"), "0.01"), (D("-0.005"), "-0.01"),
    (D("0.00499"), "0.00"), (D("12.3449999"), "12.34"),  # abaixo do meio centavo de verdade
])  # fmt: skip
def test_meio_centavo_em_dizima(valor: D, esperado: str) -> None:
    assert centavos(valor) == D(esperado)
