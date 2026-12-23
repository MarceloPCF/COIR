"""Carnê-leão do dividendo de BDR: informe do banco depositário por linha da movimentação, outros
rendimentos do carnê-leão por mês e o código da DARF no pagamento (6015 ou 0190).

Revision ID: 0014
Revises: 0013
"""

from collections.abc import Sequence

import sqlalchemy as sa
from alembic import op

revision: str = "0014"
down_revision: str | None = "0013"
branch_labels: str | Sequence[str] | None = None
depends_on: str | Sequence[str] | None = None


def upgrade() -> None:
    op.create_table(
        "informe_bdr",
        sa.Column("id", sa.Integer(), nullable=False),
        sa.Column("titular_id", sa.Integer(), nullable=False),
        sa.Column("chave", sa.String(length=64), nullable=False),
        sa.Column("bruto_usd", sa.Text(), nullable=False),
        sa.Column("imposto_usd", sa.Text(), nullable=False),
        sa.Column("compensa", sa.Boolean(), nullable=False),
        sa.Column("registrado_em", sa.DateTime(), nullable=False),
        sa.ForeignKeyConstraint(["titular_id"], ["titular.id"],
                                name=op.f("fk_informe_bdr_titular_id_titular")),
        sa.PrimaryKeyConstraint("id", name=op.f("pk_informe_bdr")),
        sa.UniqueConstraint("chave", name=op.f("uq_informe_bdr_chave")),
    )  # fmt: skip
    op.create_table(
        "carne_leao_outros",
        sa.Column("id", sa.Integer(), nullable=False),
        sa.Column("titular_id", sa.Integer(), nullable=False),
        sa.Column("ano", sa.Integer(), nullable=False),
        sa.Column("mes", sa.Integer(), nullable=False),
        sa.Column("valor", sa.Text(), nullable=False),
        sa.Column("registrado_em", sa.DateTime(), nullable=False),
        sa.ForeignKeyConstraint(["titular_id"], ["titular.id"],
                                name=op.f("fk_carne_leao_outros_titular_id_titular")),
        sa.PrimaryKeyConstraint("id", name=op.f("pk_carne_leao_outros")),
        sa.UniqueConstraint("titular_id", "ano", "mes",
                            name=op.f("uq_carne_leao_outros_titular_id")),
    )  # fmt: skip
    with op.batch_alter_table("darf_pagamento") as tabela:
        tabela.add_column(
            sa.Column("codigo", sa.String(length=4), nullable=False, server_default="6015")
        )
        tabela.drop_constraint("uq_darf_pagamento_titular_id", type_="unique")
        tabela.create_unique_constraint("uq_darf_pagamento_titular_id",
                                        ["titular_id", "ano", "mes", "codigo"])  # fmt: skip


def downgrade() -> None:
    op.execute("DELETE FROM darf_pagamento WHERE codigo <> '6015'")
    with op.batch_alter_table("darf_pagamento") as tabela:
        tabela.drop_constraint("uq_darf_pagamento_titular_id", type_="unique")
        tabela.create_unique_constraint("uq_darf_pagamento_titular_id",
                                        ["titular_id", "ano", "mes"])  # fmt: skip
        tabela.drop_column("codigo")
    op.drop_table("carne_leao_outros")
    op.drop_table("informe_bdr")
