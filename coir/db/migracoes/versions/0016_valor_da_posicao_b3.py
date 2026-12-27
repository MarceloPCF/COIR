"""Preço de fechamento e valor atualizado da posição da B3 (relatório consolidado).

As posições já importadas ficam sem os dois até o mesmo relatório ser importado de novo.

Revision ID: 0016
Revises: 0015
"""

from collections.abc import Sequence

import sqlalchemy as sa
from alembic import op

revision: str = "0016"
down_revision: str | None = "0015"
branch_labels: str | Sequence[str] | None = None
depends_on: str | Sequence[str] | None = None


def upgrade() -> None:
    with op.batch_alter_table("posicao_b3") as tabela:
        tabela.add_column(sa.Column("preco", sa.Text(), nullable=True))
        tabela.add_column(sa.Column("valor", sa.Text(), nullable=True))


def downgrade() -> None:
    with op.batch_alter_table("posicao_b3") as tabela:
        tabela.drop_column("valor")
        tabela.drop_column("preco")
