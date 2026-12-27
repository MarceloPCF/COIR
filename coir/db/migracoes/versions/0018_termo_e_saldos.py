"""Data de liquidação do termo informada pelo usuário e custódia inicial de opção, futuro e posição
vendida.

A linha da liquidação não aponta para a operação: o reprocessamento apaga e grava de novo as
operações da nota. Ela guarda o que identifica o contrato (conta, pregão, ticker, C/V e prazo).

``evento_corporativo`` ganha o vencimento da opção ou do contrato e a resposta sobre o limite de
isenção da venda a descoberto, vazios nos eventos que já existem.

Revision ID: 0018
Revises: 0017
"""

from collections.abc import Sequence

import sqlalchemy as sa
from alembic import op

revision: str = "0018"
down_revision: str | None = "0017"
branch_labels: str | Sequence[str] | None = None
depends_on: str | Sequence[str] | None = None


def upgrade() -> None:
    op.add_column("evento_corporativo", sa.Column("vencimento", sa.Date(), nullable=True))
    op.add_column("evento_corporativo", sa.Column("vendas_no_limite", sa.Boolean(), nullable=True))
    op.create_table(
        "liquidacao_informada",
        sa.Column("id", sa.Integer(), nullable=False),
        sa.Column("conta_id", sa.Integer(), nullable=False),
        sa.Column("data_pregao", sa.Date(), nullable=False),
        sa.Column("ticker", sa.String(length=20), nullable=False),
        sa.Column("cv", sa.String(length=1), nullable=False),
        sa.Column("prazo_dias", sa.Integer(), nullable=False),
        sa.Column("data", sa.Date(), nullable=False),
        sa.Column("quantidade", sa.Text(), nullable=False),
        sa.Column("informada_em", sa.DateTime(), nullable=False),
        sa.ForeignKeyConstraint(["conta_id"], ["conta.id"],
                                name=op.f("fk_liquidacao_informada_conta_id_conta")),
        sa.PrimaryKeyConstraint("id", name=op.f("pk_liquidacao_informada")),
        sa.UniqueConstraint("conta_id", "data_pregao", "ticker", "cv", "prazo_dias", "data",
                            name=op.f("uq_liquidacao_informada_conta_id")),
    )  # fmt: skip


def downgrade() -> None:
    op.drop_table("liquidacao_informada")
    with op.batch_alter_table("evento_corporativo") as tabela:
        tabela.drop_column("vendas_no_limite")
        tabela.drop_column("vencimento")
