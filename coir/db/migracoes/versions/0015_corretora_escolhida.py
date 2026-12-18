"""Corretora escolhida pelo usuário para notas que nenhum perfil reconhece (pelo código da B3 ou
pelo CNPJ impresso).

Revision ID: 0015
Revises: 0014
"""

from collections.abc import Sequence

import sqlalchemy as sa
from alembic import op

revision: str = "0015"
down_revision: str | None = "0014"
branch_labels: str | Sequence[str] | None = None
depends_on: str | Sequence[str] | None = None


def upgrade() -> None:
    op.create_table(
        "corretora_escolhida",
        sa.Column("id", sa.Integer(), nullable=False),
        sa.Column("chave", sa.String(length=40), nullable=False),
        sa.Column("corretora", sa.String(length=40), nullable=False),
        sa.Column("registrado_em", sa.DateTime(), nullable=False),
        sa.Column("usada_em", sa.DateTime(), nullable=True),
        sa.PrimaryKeyConstraint("id", name=op.f("pk_corretora_escolhida")),
        sa.UniqueConstraint("chave", name=op.f("uq_corretora_escolhida_chave")),
    )


def downgrade() -> None:
    op.drop_table("corretora_escolhida")
