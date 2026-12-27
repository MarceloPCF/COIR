"""Etiquetas de estratégia: o cadastro do titular e as operações marcadas com cada uma.

Cada operação tem no máximo uma etiqueta, para o resultado por etiqueta somar o total. A marca vale
para todos os negócios do mesmo ativo, sentido (C/V) e tipo (comum ou day trade) numa nota: a venda
executada em dez negócios é marcada uma vez. Não muda o livro nem nenhum cálculo de imposto; como o
resultado chega a cada etiqueta está em ``etiquetas_resultado``.
"""

from collections import defaultdict
from collections.abc import Collection, Iterable
from dataclasses import dataclass
from datetime import date
from decimal import Decimal
from pathlib import Path

from sqlalchemy import func, select
from sqlalchemy.orm import Session

from coir.db.modelos import (
    Conta,
    Corretora,
    Etiqueta,
    NotaCorretagem,
    Operacao,
    OperacaoEtiquetada,
)
from coir.db.repositorio import ChaveOperacao, chave_da_marca
from coir.db.sessao import conectar
from coir.domain import limites
from coir.erros import ImportacaoError

TAMANHO_DO_NOME = 40
SEM_ETIQUETA = "Sem etiqueta"
A_DEFINIR = "A definir"  # a posição foi aberta com mais de uma etiqueta, ou só parte dela tem
RESERVADOS = {SEM_ETIQUETA.casefold(), A_DEFINIR.casefold()}


@dataclass(frozen=True)
class EtiquetaCadastro:
    id: int
    nome: str
    operacoes: int  # marcas (ativo, sentido e tipo numa nota), inclusive as sem operação


@dataclass(frozen=True)
class MarcaSolta:
    """Marca cuja operação não está mais no livro: a nota saiu, ou a releitura leu outra coisa."""

    id: int
    etiqueta: str
    data: date
    corretora: str
    nota: str
    ativo: str
    cv: str
    day_trade: bool


@dataclass(frozen=True)
class OperacaoMarcavel:
    """O que a atribuição do resultado precisa de cada operação do livro."""

    id: int
    nota: int
    data: date
    numero: str
    ativo: str
    day_trade: bool
    quantidade: Decimal
    etiqueta: str  # vazia: sem etiqueta


# ------------------------------------------------------------------------------------- cadastro
def listar(banco: Path, titular: int) -> list[EtiquetaCadastro]:
    with conectar(banco) as fabrica, fabrica() as s:
        linhas = s.execute(
            select(Etiqueta.id, Etiqueta.nome, func.count(OperacaoEtiquetada.id))
            .outerjoin(OperacaoEtiquetada, OperacaoEtiquetada.etiqueta_id == Etiqueta.id)
            .where(Etiqueta.titular_id == titular)
            .group_by(Etiqueta.id)
        ).all()
    return sorted((EtiquetaCadastro(*x) for x in linhas), key=lambda e: e.nome.casefold())


def criar(banco: Path, titular: int, nome: str) -> int:
    with conectar(banco) as fabrica, fabrica.begin() as s:
        nova = Etiqueta(titular_id=titular, nome=_nome_livre(s, titular, nome))
        s.add(nova)
        s.flush()
        return nova.id


def renomear(banco: Path, titular: int, etiqueta: int, nome: str) -> None:
    with conectar(banco) as fabrica, fabrica.begin() as s:
        registro = _etiqueta(s, titular, etiqueta)
        registro.nome = _nome_livre(s, titular, nome, menos=etiqueta)


def remover(banco: Path, titular: int, etiqueta: int) -> int:
    """Apaga a etiqueta e as marcas dela; as operações continuam no livro. Devolve quantas marcas
    saíram."""
    with conectar(banco) as fabrica, fabrica.begin() as s:
        registro = _etiqueta(s, titular, etiqueta)
        marcas = list(s.scalars(
            select(OperacaoEtiquetada).where(OperacaoEtiquetada.etiqueta_id == etiqueta)
        ))  # fmt: skip
        for marca in marcas:
            s.delete(marca)
        s.flush()
        s.delete(registro)
        return len(marcas)


def _etiqueta(s: Session, titular: int, etiqueta: int) -> Etiqueta:
    registro = s.get(Etiqueta, etiqueta)
    if registro is None or registro.titular_id != titular:
        raise ImportacaoError("etiqueta não encontrada")
    return registro


def _nome_livre(s: Session, titular: int, nome: str, menos: int | None = None) -> str:
    nome = limites.texto(nome, "nome da etiqueta", TAMANHO_DO_NOME)
    if not nome:
        raise ImportacaoError("informe o nome da etiqueta")
    if nome.casefold() in RESERVADOS:
        raise ImportacaoError(f'"{nome}" é um nome que o COIR usa: escolha outro')
    outras = s.execute(select(Etiqueta.id, Etiqueta.nome).where(Etiqueta.titular_id == titular))
    if any(i != menos and n.casefold() == nome.casefold() for i, n in outras):
        raise ImportacaoError(f'já existe a etiqueta "{nome}"')
    return nome


# -------------------------------------------------------------------------------------- marcação
def marcar(banco: Path, titular: int, operacoes: Collection[int], etiqueta: int | None) -> int:
    """Põe a etiqueta nas operações (ids do livro) e nas outras do mesmo ativo, sentido e tipo na
    mesma nota; ``None`` tira. Devolve quantos negócios do livro passaram a ter essa marca."""
    escolhidas = set(operacoes)
    with conectar(banco) as fabrica, fabrica.begin() as s:
        if etiqueta is not None:
            _etiqueta(s, titular, etiqueta)
        por_chave: dict[ChaveOperacao, set[int]] = defaultdict(set)
        for op, chave in _chaves(s, titular):
            por_chave[chave].add(op)
        if escolhidas - {op for ops in por_chave.values() for op in ops}:
            raise ImportacaoError("operação não encontrada: a nota pode ter sido relida. Abra a "
                                  "tela de novo")  # fmt: skip
        alvos = {chave for chave, ops in por_chave.items() if ops & escolhidas}
        for marca in _marcas(s, titular):
            chave = chave_da_marca(marca)
            if chave not in alvos:
                continue
            if etiqueta is None:
                s.delete(marca)
            else:
                marca.etiqueta_id = etiqueta
            alvos.discard(chave)
            escolhidas |= por_chave[chave]
        for conta, numero, data, segmento, ticker, cv, categoria in alvos:
            escolhidas |= por_chave[conta, numero, data, segmento, ticker, cv, categoria]
            if etiqueta is not None:
                s.add(OperacaoEtiquetada(
                    etiqueta_id=etiqueta, conta_id=conta, numero=numero, data_pregao=data,
                    segmento=segmento, ticker=ticker, cv=cv, categoria=categoria,
                ))  # fmt: skip
    return len(escolhidas)


def soltas(banco: Path, titular: int) -> list[MarcaSolta]:
    """As marcas sem operação no livro, da mais recente para a mais antiga."""
    with conectar(banco) as fabrica, fabrica() as s:
        marcas = _marcas(s, titular)
        if not marcas:
            return []
        no_livro = {chave for _, chave in _chaves(s, titular)}
        nomes = _nomes(s, titular)
        corretoras = {
            conta: nome
            for conta, nome in s.execute(select(Conta.id, Corretora.nome).join(Corretora))
        }
        achadas = [
            MarcaSolta(m.id, nomes[m.etiqueta_id], m.data_pregao, corretoras[m.conta_id], m.numero,
                       m.ticker, m.cv, m.categoria == "DAY_TRADE")
            for m in marcas if chave_da_marca(m) not in no_livro
        ]  # fmt: skip
    return sorted(achadas, key=lambda m: (m.data, m.id), reverse=True)


def descartar_soltas(banco: Path, titular: int, marcas: Collection[int]) -> int:
    """Apaga marcas sem operação no livro; a que voltou a ter operação fica."""
    with conectar(banco) as fabrica, fabrica.begin() as s:
        no_livro = {chave for _, chave in _chaves(s, titular)}
        saem = [m for m in _marcas(s, titular)
                if m.id in set(marcas) and chave_da_marca(m) not in no_livro]  # fmt: skip
        for marca in saem:
            s.delete(marca)
        return len(saem)


# --------------------------------------------------------------------------------------- leitura
def por_operacao(s: Session, titular: int | None) -> dict[int, str]:
    """Operação do livro -> nome da etiqueta (só as marcadas)."""
    marcas = _marcas(s, titular)
    if not marcas:
        return {}
    nomes = _nomes(s, titular)
    por_chave = {chave_da_marca(m): nomes[m.etiqueta_id] for m in marcas}
    return {op: por_chave[chave] for op, chave in _chaves(s, titular) if chave in por_chave}


def operacoes_marcaveis(banco: Path, titular: int) -> list[OperacaoMarcavel]:
    """As operações do titular com a etiqueta de cada uma; vazio se nenhuma tem."""
    with conectar(banco) as fabrica, fabrica() as s:
        marcadas = por_operacao(s, titular)
        if not marcadas:
            return []
        linhas = s.execute(
            select(Operacao.id, Operacao.nota_id, NotaCorretagem.data_pregao,
                   NotaCorretagem.numero, Operacao.papel, Operacao.categoria, Operacao.quantidade)
            .join(NotaCorretagem, Operacao.nota_id == NotaCorretagem.id)
            .join(Conta, NotaCorretagem.conta_id == Conta.id)
            .where(Conta.titular_id == titular)
        ).all()  # fmt: skip
    return [
        OperacaoMarcavel(op, nota, data, numero, papel, categoria == "DAY_TRADE", quantidade,
                         marcadas.get(op, ""))
        for op, nota, data, numero, papel, categoria, quantidade in linhas
    ]  # fmt: skip


def _nomes(s: Session, titular: int | None) -> dict[int, str]:
    consulta = select(Etiqueta.id, Etiqueta.nome)
    if titular is not None:
        consulta = consulta.where(Etiqueta.titular_id == titular)
    return {i: nome for i, nome in s.execute(consulta)}


def _marcas(s: Session, titular: int | None) -> list[OperacaoEtiquetada]:
    consulta = select(OperacaoEtiquetada).join(Etiqueta)
    if titular is not None:
        consulta = consulta.where(Etiqueta.titular_id == titular)
    return list(s.scalars(consulta))


def _chaves(s: Session, titular: int | None) -> Iterable[tuple[int, ChaveOperacao]]:
    consulta = (
        select(Operacao.id, NotaCorretagem.conta_id, NotaCorretagem.numero,
               NotaCorretagem.data_pregao, NotaCorretagem.segmento, Operacao.ticker_impresso,
               Operacao.cv, Operacao.categoria)
        .join(NotaCorretagem, Operacao.nota_id == NotaCorretagem.id)
    )  # fmt: skip
    if titular is not None:
        consulta = consulta.join(Conta, NotaCorretagem.conta_id == Conta.id).where(
            Conta.titular_id == titular
        )
    return [
        (op, (conta, numero, data, segmento, ticker, cv, categoria))
        for op, conta, numero, data, segmento, ticker, cv, categoria in s.execute(consulta)
    ]
