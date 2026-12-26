"""A causa provável mostrada na tela Conciliação."""

from datetime import date
from decimal import Decimal

from coir.db.modelos import MovimentacaoB3
from coir.servicos.conciliacao import _causa  # pyright: ignore[reportPrivateUsage]


def test_quantidade_redonda_nao_sai_em_notacao_cientifica() -> None:
    """100 aparecia como "1E+2"."""
    evento = MovimentacaoB3(codigo="ITSA4", movimentacao="Bonificação em Ativos", entrada=True,
                            data=date(2025, 3, 10), quantidade=Decimal("100.000"))  # fmt: skip
    causa = _causa("ITSA4", [evento], None, Decimal(200), Decimal(100))
    assert "Bonificação em Ativos em 10/03/2025 (+100)" in causa
