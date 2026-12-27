"""Livro de operações do titular no ano, para a tela (com os custos da nota rateados como no
motor: pelo valor de cada operação, IN RFB 1.585/2015 art. 56 §§3º e 4º)."""

from collections import defaultdict
from dataclasses import dataclass
from datetime import date
from decimal import Decimal
from pathlib import Path
from typing import Any

from sqlalchemy import select

from coir.db.modelos import Conta, Corretora, NotaCorretagem, Operacao
from coir.db.sessao import conectar
from coir.engine.rateio import ratear
from coir.servicos import etiquetas


@dataclass(frozen=True)
class LinhaOperacao:
    id_nota: int
    data: date
    corretora: str
    conta: str
    nota: str
    ativo: str
    mercado: str
    cv: str
    day_trade: bool
    quantidade: Decimal
    preco: Decimal
    total: Decimal
    custos: Decimal | None  # BM&F: os custos entram no resultado do dia (não por negócio)
    id: int  # para pôr a etiqueta
    etiqueta: str  # vazia: sem etiqueta


def livro(banco: Path, titular: int | None, ano: int | None) -> list[LinhaOperacao]:
    """As operações do ano (``ano=None``: de todos os anos, para o histórico de um ativo)."""
    # colunas soltas: um objeto do ORM por operação custava mais que o resto da tela
    notas = (
        select(NotaCorretagem.id, NotaCorretagem.data_pregao, NotaCorretagem.numero,
               NotaCorretagem.segmento, NotaCorretagem.custos_total, Conta.numero.label("conta"),
               Corretora.nome.label("corretora"))
        .join(Conta, NotaCorretagem.conta_id == Conta.id)
        .join(Corretora, Conta.corretora_id == Corretora.id)
        .order_by(NotaCorretagem.data_pregao, NotaCorretagem.id)
    )  # fmt: skip
    operacoes = (
        select(Operacao.id, Operacao.nota_id, Operacao.papel, Operacao.mercado, Operacao.cv,
               Operacao.categoria, Operacao.quantidade, Operacao.preco, Operacao.total)
        .join(NotaCorretagem, Operacao.nota_id == NotaCorretagem.id)
        .join(Conta, NotaCorretagem.conta_id == Conta.id)
        .order_by(Operacao.nota_id, Operacao.ordem)
    )  # fmt: skip
    if ano is not None:
        no_ano = NotaCorretagem.data_pregao.between(date(ano, 1, 1), date(ano, 12, 31))
        notas, operacoes = notas.where(no_ano), operacoes.where(no_ano)
    if titular is not None:
        dele = Conta.titular_id == titular
        notas, operacoes = notas.where(dele), operacoes.where(dele)
    linhas: list[LinhaOperacao] = []
    with conectar(banco) as fabrica, fabrica() as s:
        marcadas = etiquetas.por_operacao(s, titular)
        por_nota: dict[int, list[Any]] = defaultdict(list)
        for o in s.execute(operacoes):
            por_nota[o.nota_id].append(o)
        for nota in s.execute(notas):
            ops = por_nota.get(nota.id, [])
            custos = (
                ratear(nota.custos_total, [o.total for o in ops])
                if nota.segmento == "bovespa" else [None] * len(ops)
            )  # fmt: skip
            for o, custo in zip(ops, custos, strict=True):
                linhas.append(
                    LinhaOperacao(
                        id_nota=nota.id, data=nota.data_pregao, corretora=nota.corretora,
                        conta=nota.conta, nota=nota.numero, ativo=o.papel, mercado=o.mercado,
                        cv=o.cv, day_trade=o.categoria == "DAY_TRADE", quantidade=o.quantidade,
                        preco=o.preco, total=o.total, custos=custo, id=o.id,
                        etiqueta=marcadas.get(o.id, ""),
                    )
                )  # fmt: skip
    return linhas
