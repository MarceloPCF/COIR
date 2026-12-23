"""FII ou Fiagro marcado pelo usuário como sem a isenção dos rendimentos num período (R16).

Revision ID: 0013
Revises: 0012
"""

from collections.abc import Sequence

import sqlalchemy as sa
from alembic import op

revision: str = "0013"
down_revision: str | None = "0012"
branch_labels: str | Sequence[str] | None = None
depends_on: str | Sequence[str] | None = None


def upgrade() -> None:
    op.create_table(
        "fundo_nao_isento",
        sa.Column("id", sa.Integer(), nullable=False),
        sa.Column("titular_id", sa.Integer(), nullable=False),
        sa.Column("codigo", sa.String(length=20), nullable=False),
        sa.Column("desde", sa.Date(), nullable=False),
        sa.Column("ate", sa.Date(), nullable=True),
        sa.Column("motivo", sa.String(length=20), nullable=False),
        sa.Column("registrado_em", sa.DateTime(), nullable=False),
        sa.ForeignKeyConstraint(["titular_id"], ["titular.id"],
                                name=op.f("fk_fundo_nao_isento_titular_id_titular")),
        sa.PrimaryKeyConstraint("id", name=op.f("pk_fundo_nao_isento")),
        sa.UniqueConstraint("titular_id", "codigo", "desde",
                            name=op.f("uq_fundo_nao_isento_titular_id")),
    )  # fmt: skip


def downgrade() -> None:
    op.drop_table("fundo_nao_isento")
