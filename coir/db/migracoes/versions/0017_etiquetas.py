"""Etiquetas de estratégia do titular e as operações marcadas com elas.

A marca não aponta para a operação: o reprocessamento apaga e grava de novo as operações da nota.
Ela guarda a chave da nota e o que identifica a operação dentro dela.

Revision ID: 0017
Revises: 0016
"""

from collections.abc import Sequence

import sqlalchemy as sa
from alembic import op

revision: str = "0017"
down_revision: str | None = "0016"
branch_labels: str | Sequence[str] | None = None
depends_on: str | Sequence[str] | None = None


def upgrade() -> None:
    op.create_table(
        "etiqueta",
        sa.Column("id", sa.Integer(), nullable=False),
        sa.Column("titular_id", sa.Integer(), nullable=False),
        sa.Column("nome", sa.String(length=40), nullable=False),
        sa.ForeignKeyConstraint(["titular_id"], ["titular.id"],
                                name=op.f("fk_etiqueta_titular_id_titular")),
        sa.PrimaryKeyConstraint("id", name=op.f("pk_etiqueta")),
        sa.UniqueConstraint("titular_id", "nome", name=op.f("uq_etiqueta_titular_id")),
    )  # fmt: skip
    op.create_table(
        "operacao_etiquetada",
        sa.Column("id", sa.Integer(), nullable=False),
        sa.Column("etiqueta_id", sa.Integer(), nullable=False),
        sa.Column("conta_id", sa.Integer(), nullable=False),
        sa.Column("numero", sa.String(length=40), nullable=False),
        sa.Column("data_pregao", sa.Date(), nullable=False),
        sa.Column("segmento", sa.String(length=10), nullable=False),
        sa.Column("ticker", sa.String(length=20), nullable=False),
        sa.Column("cv", sa.String(length=1), nullable=False),
        sa.Column("categoria", sa.String(length=10), nullable=False),
        sa.ForeignKeyConstraint(["etiqueta_id"], ["etiqueta.id"],
                                name=op.f("fk_operacao_etiquetada_etiqueta_id_etiqueta")),
        sa.ForeignKeyConstraint(["conta_id"], ["conta.id"],
                                name=op.f("fk_operacao_etiquetada_conta_id_conta")),
        sa.PrimaryKeyConstraint("id", name=op.f("pk_operacao_etiquetada")),
        sa.UniqueConstraint("conta_id", "numero", "data_pregao", "segmento", "ticker", "cv",
                            "categoria", name=op.f("uq_operacao_etiquetada_conta_id")),
    )  # fmt: skip
    op.create_index(op.f("ix_operacao_etiquetada_etiqueta_id"), "operacao_etiquetada",
                    ["etiqueta_id"])  # fmt: skip


def downgrade() -> None:
    op.drop_table("operacao_etiquetada")
    op.drop_table("etiqueta")
