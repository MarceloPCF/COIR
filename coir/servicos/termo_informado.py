"""Data de liquidação do termo digitada pelo usuário, para quem não tem a movimentação da B3.

O contrato é o da nota: conta, pregão, ticker, lado e prazo. Cada parte liquidada tem a sua data
(a alienação do vendedor se dá no vencimento ou na liquidação antecipada: IN RFB 1.585/2015 art. 59
§2º IV). A movimentação da B3, quando importada, prevalece (``servicos/termo.liquidacoes``)."""

from collections import defaultdict
from collections.abc import Sequence
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
from typing import NamedTuple

from sqlalchemy import select
from sqlalchemy.orm import Session

from coir import auditoria
from coir.db.modelos import Conta, Corretora, LiquidacaoInformada, NotaCorretagem, Operacao
from coir.db.sessao import conectar
from coir.domain import limites
from coir.domain.fiscal import ZERO
from coir.domain.parametros import Calendario, ReferenciasFiscais
from coir.domain.referencias import Referencias
from coir.engine.calendario import dia_de_pregao, liquidacao_termo
from coir.erros import ImportacaoError
from coir.servicos.apuracao import Entradas
from coir.servicos.eventos import conferir_no_motor, pendencia_antes


class ChaveTermo(NamedTuple):
    """O que identifica o contrato na nota e continua igual depois de reprocessá-la. ``ticker``: o
    impresso, que uma troca de código aplicada depois não altera."""

    conta: int
    pregao: date
    ticker: str
    cv: str
    prazo: int


@dataclass(frozen=True)
class ParteInformada:
    data: date
    quantidade: Decimal


@dataclass(frozen=True)
class ParteUsada:
    data: date
    quantidade: Decimal
    fonte: str


@dataclass(frozen=True)
class ContratoTermo:
    chave: ChaveTermo
    ticker: str  # o código do ativo hoje (o impresso, se a nota não está mais no livro)
    corretora: str
    numero_conta: str
    vencimento: date
    quantidade: Decimal  # zero: a nota do contrato não está mais no livro
    usadas: tuple[ParteUsada, ...]  # como o COIR liquidou
    informadas: tuple[ParteInformada, ...]  # o que o usuário digitou


FONTE_B3 = "movimentação da B3"
FONTE_INFORMADA = "informada por você"
FONTE_VENCIMENTO = "vencimento do contrato"


def _operacoes(s: Session, titular: int) -> dict[int, tuple[ChaveTermo, Decimal, str]]:
    """As operações a termo do titular: id -> contrato, quantidade e código do ativo hoje."""
    linhas = s.execute(
        select(Operacao.id, NotaCorretagem.conta_id, NotaCorretagem.data_pregao,
               Operacao.ticker_impresso, Operacao.cv, Operacao.prazo_termo_dias,
               Operacao.quantidade, Operacao.papel)
        .join(NotaCorretagem, Operacao.nota_id == NotaCorretagem.id)
        .join(Conta, NotaCorretagem.conta_id == Conta.id)
        .where(Conta.titular_id == titular, Operacao.mercado == "TERMO",
               Operacao.prazo_termo_dias.is_not(None))
    )  # fmt: skip
    return {i: (ChaveTermo(conta, pregao, impresso, cv, prazo or 0), quantidade, papel)
            for i, conta, pregao, impresso, cv, prazo, quantidade, papel in linhas}  # fmt: skip


def _digitadas(s: Session, titular: int) -> dict[ChaveTermo, list[LiquidacaoInformada]]:
    saida: dict[ChaveTermo, list[LiquidacaoInformada]] = defaultdict(list)
    for r in s.scalars(
        select(LiquidacaoInformada)
        .join(Conta, LiquidacaoInformada.conta_id == Conta.id)
        .where(Conta.titular_id == titular)
        .order_by(LiquidacaoInformada.data)
    ):
        saida[ChaveTermo(r.conta_id, r.data_pregao, r.ticker, r.cv, r.prazo_dias)].append(r)
    return saida


def sem_contrato(banco: Path, titular: int) -> int:
    """Quantos contratos têm data informada e não estão mais no livro, porque a nota saiu ou foi
    corrigida: o COIR não usa essa data, e o termo volta à da B3 ou ao vencimento."""
    with conectar(banco) as fabrica, fabrica() as s:
        digitadas = _digitadas(s, titular).keys()
        return len(digitadas - {x[0] for x in _operacoes(s, titular).values()}) if digitadas else 0


def contratos(
    banco: Path, titular: int, base: Entradas, calendario: Calendario
) -> list[ContratoTermo]:
    """Os contratos a termo do titular, do mais novo ao mais antigo, com a liquidação usada e a
    fonte dela. A data informada de um contrato que saiu do livro também aparece (quantidade zero),
    para o usuário poder apagá-la."""
    with conectar(banco) as fabrica, fabrica() as s:
        operacoes = _operacoes(s, titular)
        digitadas = {
            chave: tuple(ParteInformada(r.data, r.quantidade) for r in linhas)
            for chave, linhas in _digitadas(s, titular).items()
        }
        contas = {
            i: (corretora, numero)
            for i, corretora, numero in s.execute(
                select(Conta.id, Corretora.nome, Conta.numero)
                .join(Corretora, Conta.corretora_id == Corretora.id)
                .where(Conta.titular_id == titular)
            )
        }
    partes: dict[ChaveTermo, dict[tuple[date, str], Decimal]] = defaultdict(
        lambda: defaultdict(Decimal)
    )
    for nota in base[0]:
        for op in nota.operacoes if nota.titular == titular else ():
            if op.id in operacoes and op.liquidacao_termo is not None:
                fonte = (FONTE_INFORMADA if op.informada else
                         FONTE_VENCIMENTO if op.sem_b3 else FONTE_B3)  # fmt: skip
                partes[operacoes[op.id][0]][op.liquidacao_termo, fonte] += op.quantidade
    totais: dict[ChaveTermo, Decimal] = defaultdict(Decimal)
    codigos: dict[ChaveTermo, str] = {}
    for chave, quantidade, papel in operacoes.values():
        totais[chave] += quantidade
        codigos[chave] = papel
    saida = [
        ContratoTermo(
            chave=chave, ticker=codigos.get(chave, chave.ticker),
            corretora=contas[chave.conta][0], numero_conta=contas[chave.conta][1],
            vencimento=liquidacao_termo(chave.pregao, chave.prazo, calendario),
            quantidade=totais.get(chave, ZERO),
            usadas=tuple(ParteUsada(dia, q, fonte)
                         for (dia, fonte), q in sorted(partes.get(chave, {}).items())),
            informadas=digitadas.get(chave, ()),
        )
        for chave in totais.keys() | digitadas.keys()
    ]  # fmt: skip
    return sorted(saida, key=lambda c: (c.chave.pregao, c.chave.ticker, c.chave), reverse=True)


def gravar(
    banco: Path, titular: int, chave: ChaveTermo, partes: Sequence[ParteInformada],
    refs: Referencias, fiscais: ReferenciasFiscais, agora: datetime,
) -> None:  # fmt: skip
    """Troca o que estava informado para o contrato por ``partes`` (vazio: apaga). O que faltar para
    a quantidade do contrato continua no vencimento. Conferido no motor, como os eventos."""
    with conectar(banco) as fabrica, fabrica.begin() as s:
        conta = s.get(Conta, chave.conta)
        if conta is None or conta.titular_id != titular:
            raise ImportacaoError("conta de outro titular ou inexistente")
        quantidade = sum((q for c, q, _ in _operacoes(s, titular).values() if c == chave), ZERO)
        if partes:
            _validar(chave, partes, quantidade, fiscais.calendario, agora.date())
        antes = pendencia_antes(s, titular, refs, fiscais)
        for registro in _digitadas(s, titular).get(chave, ()):
            s.delete(registro)
        s.flush()  # antes de incluir: a mesma data pode voltar com outra quantidade
        s.add_all(
            LiquidacaoInformada(conta_id=chave.conta, data_pregao=chave.pregao,
                                ticker=chave.ticker, cv=chave.cv, prazo_dias=chave.prazo,
                                data=p.data, quantidade=p.quantidade, informada_em=agora)
            for p in partes
        )  # fmt: skip
        s.flush()
        conferir_no_motor(s, titular, refs, fiscais, antes, "a data de liquidação")
    auditoria.evento("termo.liquidacao_informada", titular=titular, ativo=chave.ticker,
                     data=chave.pregao, linhas=len(partes))  # fmt: skip


def _validar(chave: ChaveTermo, partes: Sequence[ParteInformada], quantidade: Decimal,
             calendario: Calendario, hoje: date) -> None:  # fmt: skip
    if not quantidade:
        raise ImportacaoError("a nota deste contrato não está mais no COIR")
    vencimento = liquidacao_termo(chave.pregao, chave.prazo, calendario)
    for p in partes:
        limites.dia(p.data, "data da liquidação", hoje)
        limites.numero(p.quantidade, "quantidade", Decimal(1))
        if p.quantidade <= 0:
            raise ImportacaoError("a quantidade liquidada tem de ser maior que zero")
        if not chave.pregao < p.data <= vencimento:
            raise ImportacaoError(
                f"a liquidação tem de ser depois do pregão ({chave.pregao:%d/%m/%Y}) e até o "
                f"vencimento ({vencimento:%d/%m/%Y})"
            )
        if not dia_de_pregao(p.data, calendario):
            raise ImportacaoError(f"{p.data:%d/%m/%Y} não é dia de pregão: confira a data")
    if len({p.data for p in partes}) < len(partes):
        raise ImportacaoError("a mesma data aparece duas vezes: some as quantidades")
    total = sum((p.quantidade for p in partes), ZERO)
    if total > quantidade:
        raise ImportacaoError(
            f"as partes somam {total.normalize():f} ações, e o contrato tem "
            f"{quantidade.normalize():f}"
        )
