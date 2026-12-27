"""Gravar e excluir eventos (um a um ou em lote), sempre conferidos no motor, e o lançamento
automático dos eventos seguros."""

import re
from collections.abc import Sequence
from dataclasses import dataclass, replace
from datetime import date, datetime
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path
from typing import NamedTuple

from sqlalchemy import select
from sqlalchemy.exc import IntegrityError
from sqlalchemy.orm import Session

from coir import auditoria
from coir.db import repositorio as repo
from coir.db.modelos import (
    Conta,
    EventoCorporativo,
    PropostaIgnorada,
)
from coir.db.sessao import conectar
from coir.domain import limites
from coir.domain.fiscal import (
    NaturezaEvento,
    TipoEvento,
    Visao,
)
from coir.domain.parametros import ReferenciasFiscais
from coir.domain.referencias import Referencias
from coir.engine.futuros import movimentos_futuros
from coir.engine.movimentos import movimentar
from coir.erros import CoirError, ImportacaoError, MotorError, ReferenciaError
from coir.servicos import trilha
from coir.servicos.apuracao import entradas
from coir.servicos.eventos.contas import DEVE
from coir.servicos.eventos.custodia import completar, conferir_em_dobro
from coir.servicos.eventos.dados import (
    QUANTIDADE_INFORMADA,
    DadosEvento,
    Proposta,
    _ativos_do_ticker,
    _campos_chave,
    _chaves,
    _preencher,
    _validar,
)
from coir.servicos.eventos.sugestoes import propostas


class EventoJaGravado(ImportacaoError):
    """Outra gravação do mesmo evento terminou no meio desta (clique duplo, lançamento automático
    ao mesmo tempo): o evento está no banco, e quem chamou trata como gravado, sem aviso."""


def salvar(
    banco: Path, titular: int, d: DadosEvento, refs: Referencias, fiscais: ReferenciasFiscais,
    evento_id: int | None = None,
) -> int:  # fmt: skip
    """Inclui (ou altera) o evento numa transação e confere com o motor (visão por titular e por
    conta): evento que não fecha com as operações (sem posição, quantidade maior que a posição...)
    não é gravado e o erro diz por quê. Devolve o id."""
    [novo] = salvar_lote(banco, titular, [(d, evento_id)], refs, fiscais)
    return novo


def salvar_lote(
    banco: Path, titular: int, lote: list[tuple[DadosEvento, int | None]], refs: Referencias,
    fiscais: ReferenciasFiscais, hoje: date | None = None, da_proposta: bool = False,
) -> list[int]:  # fmt: skip
    """Vários eventos (novos ou alterados) numa transação, conferidos juntos pelo motor no fim:
    a cisão de uma posição em várias contas só fecha com os eventos de todas. Com ``hoje``, recusa
    o que ainda não aconteceu (a quantidade em carteira pode mudar até lá). A quantidade de um
    evento da B3 mudada à mão (sem ser ``da_proposta``) fica marcada como informada."""
    for d, _ in lote:
        limites.dia(d.data, "data do evento", hoje)
    lote = [(completar(d, refs, fiscais), evento_id) for d, evento_id in lote]
    feitos: list[int] = []
    with conectar(banco) as fabrica, fabrica.begin() as s:
        antes = pendencia_antes(s, titular, refs, fiscais)
        for d, evento_id in lote:
            gravado = None if evento_id is None else s.get(EventoCorporativo, evento_id)
            if (not da_proposta and gravado is not None and gravado.origem == "b3"
                    and gravado.quantidade != d.quantidade):  # fmt: skip
                d = _informada(d)
            feitos.append(_gravar(s, titular, d, evento_id, refs))
        if any(d.tipo is TipoEvento.CUSTODIA_INICIAL for d, _ in lote):
            notas, eventos = entradas(s, refs, fiscais)
            conferir_em_dobro(feitos, [n for n in notas if n.titular == titular],
                              [e for e in eventos if e.titular == titular], fiscais)  # fmt: skip
        conferir_no_motor(s, titular, refs, fiscais, antes)
    for d, evento_id in lote:
        trilha.evento_salvo(titular, d, evento_id is not None)
    return feitos


def salvar_proposta(
    banco: Path, titular: int, proposta: Proposta, lote: list[tuple[DadosEvento, int | None]],
    refs: Referencias, fiscais: ReferenciasFiscais, hoje: date,
) -> list[int]:  # fmt: skip
    """Grava a proposta conferida na tela (``lote``: os campos como o usuário os deixou). Recusa a
    de evento que ainda não aconteceu, mesmo com a data trocada: a quantidade saiu da posição de
    hoje, e uma compra ou venda até lá a deixaria errada. A subscrição, com o direito já fixado na
    data ex, entra com a data do pagamento, que também não pode ser futura. Com uma conta vendida
    a descoberto, os eventos das outras contas (``juntas``) entram na mesma transação."""
    if proposta.so_aviso:
        raise ImportacaoError(f"{proposta.codigo}: este aviso não é um evento a lançar")
    if lote:
        d, evento_id = lote[0]
        if d.quantidade != proposta.dados.quantidade and proposta.dados.quantidade is not None:
            lote = [(_informada(d), evento_id), *lote[1:]]
        lote += [(_da_outra_conta(o, d), None) for o in proposta.juntas]
    dia = max([proposta.data_ex or proposta.data, *(d.data for d, _ in lote)])
    if dia > hoje:
        raise ImportacaoError(f"{proposta.codigo}: evento anunciado para {dia:%d/%m/%Y}; só pode "
                              "ser lançado a partir dessa data")  # fmt: skip
    return salvar_lote(banco, titular, lote, refs, fiscais, da_proposta=True)


def _informada(d: DadosEvento) -> DadosEvento:
    """A quantidade é a do usuário: o COIR não a compara mais com a que as notas dão."""
    observacao = d.observacao.strip().removesuffix(QUANTIDADE_INFORMADA) + QUANTIDADE_INFORMADA
    return replace(d, observacao=observacao)


def _da_outra_conta(outra: DadosEvento, d: DadosEvento) -> DadosEvento:
    """O evento da outra conta com o que o usuário informou nesta: a data e, na bonificação, o custo
    por ação (a conta vendida a descoberto não tem custo)."""
    valor = outra.valor
    if d.cv == outra.cv == "C" and d.valor and d.quantidade and outra.quantidade:
        valor = (d.valor * outra.quantidade / d.quantidade).quantize(
            Decimal("0.01"), ROUND_HALF_UP)  # fmt: skip
    return replace(outra, data=d.data, valor=valor)


# o direito recebido e exercido pode nunca ter passado por uma nota de corretagem
SEM_NEGOCIO_NO_BANCO = frozenset({
    TipoEvento.CUSTODIA_INICIAL, TipoEvento.OFERTA_PUBLICA, TipoEvento.DIREITO_RECEBIDO,
    TipoEvento.EXERCICIO_DIREITO,
})  # fmt: skip


RE_TICKER_CUSTODIA = re.compile(r"^[A-Z0-9]{4}\d{1,2}$")  # ação, unit, ETF, BDR, FII


def _gravar(
    s: Session, titular: int, d: DadosEvento, evento_id: int | None, refs: Referencias
) -> int:
    d = replace(d, ticker=d.ticker.strip().upper(),
                ticker_destino=(d.ticker_destino or "").strip().upper() or None,
                observacao=d.observacao.strip())  # fmt: skip
    _validar(d)
    conta = s.get(Conta, d.conta)
    destino = None if d.conta_destino is None else s.get(Conta, d.conta_destino)
    if conta is None or conta.titular_id != titular:
        raise ImportacaoError("conta de outro titular ou inexistente")
    if d.conta_destino is not None and (destino is None or destino.titular_id != titular):
        raise ImportacaoError("transferência entre titulares diferentes")
    chaves = _chaves(_campos_chave(conta, destino, d), 0)
    repetido = s.scalar(select(EventoCorporativo).where(EventoCorporativo.chave.in_(chaves)))
    if repetido is not None and repetido.id != evento_id:
        raise ImportacaoError(f"evento igual já lançado (id {repetido.id})")
    registro = EventoCorporativo() if evento_id is None else s.get(EventoCorporativo, evento_id)
    if registro is None or (evento_id is not None and registro.conta.titular_id != titular):
        raise ImportacaoError(f"evento {evento_id} não encontrado")
    # código da época (CNTO3 em 2019): é o mesmo ativo do código novo (SBFG3), que é como as notas
    # podem ter entrado; sem isso, a custódia abriria um ativo separado das operações
    atual = refs.ticker_na_data(d.ticker, d.data)
    ativo = (
        (repo.ativo_existente(s, atual, d.data) if atual != d.ticker else None)
        or repo.ativo_existente(s, d.ticker, d.data)
        or repo.ativo_pelo_codigo_antigo(s, d.ticker, d.data)
    )
    outra_classe = d.origem == "b3" and d.natureza is NaturezaEvento.OUTRA_CLASSE
    if ativo is None and (outra_classe or d.tipo in SEM_NEGOCIO_NO_BANCO):
        # quem começa sem as notas antigas, compra na oferta, recebe outra classe da companhia
        # ou recebe e exerce um direito de subscrição lança ativo ainda sem negócio no banco
        # opção e futuro: ``completar`` já conferiu o código
        if d.vencimento is None and not RE_TICKER_CUSTODIA.match(d.ticker):
            raise ImportacaoError(f"{d.ticker}: código de negociação inválido (ex.: PETR4)")
        ativo = repo.Ativos(s).ativo_id(atual, d.data)
    if ativo is None:
        raise ImportacaoError(f"{d.ticker} sem negócio no banco em {d.data:%d/%m/%Y}")
    _preencher(s, registro, d, chaves[0], ativo)
    if evento_id is None:
        s.add(registro)
    try:
        s.flush()
    except IntegrityError as erro:
        # outra gravação do mesmo evento (clique duplo em Gravar, lançamento automático) terminou
        # entre a conferência acima e esta: a chave única do banco barra a cópia
        if "evento_corporativo.chave" not in str(erro.orig):
            raise
        raise EventoJaGravado("evento igual já lançado (gravado agora há pouco)") from erro
    return registro.id


def _erro_do_livro(
    s: Session, titular: int, refs: Referencias, fiscais: ReferenciasFiscais
) -> MotorError | None:  # fmt: skip
    """Onde o motor para com o banco como está na sessão (None: o livro fecha): a pendência mais
    antiga das duas visões. Parar na de titular não pode esconder a de conta (evento lançado na
    conta errada, simulação da 3.1.0 com as notas reais)."""
    notas, eventos = entradas(s, refs, fiscais)
    notas = [n for n in notas if n.titular == titular]
    eventos = [e for e in eventos if e.titular == titular]
    erros: list[MotorError] = []
    for visao in (Visao.TITULAR, Visao.CONTA):
        try:
            movimentar(notas, eventos, fiscais.parametros, date.max, visao)
        except MotorError as erro:
            erros.append(erro)
    try:
        movimentos_futuros(notas, date.max, eventos=eventos)
    except MotorError as erro:
        erros.append(erro)
    return min(erros, key=lambda e: e.data or date.min, default=None)


def pendencia_antes(
    s: Session, titular: int, refs: Referencias, fiscais: ReferenciasFiscais
) -> MotorError | None:  # fmt: skip
    try:
        return _erro_do_livro(s, titular, refs, fiscais)
    except ReferenciaError:
        return None  # o motor recusa de novo depois da mudança, com a mensagem


def conferir_no_motor(
    s: Session, titular: int, refs: Referencias, fiscais: ReferenciasFiscais,
    antes: MotorError | None, o_que: str = "o evento",
) -> None:  # fmt: skip
    """A mudança não pode criar pendência no livro. Com uma pendência de antes (ex.: bonificação
    que falta noutro ativo), o livro pode continuar parando nela ou passar dela e parar numa data
    posterior (a mudança resolveu aquela, a próxima é outra); assim o usuário corrige uma por vez,
    sem a interface travar na primeira."""
    try:
        depois = _erro_do_livro(s, titular, refs, fiscais)
    except ReferenciaError as erro:
        raise ImportacaoError(f"{o_que} não fecha com as operações: {erro}") from erro
    if depois is None or (
        antes is not None
        and (
            str(depois) == str(antes)
            or (antes.data is not None and depois.data is not None and depois.data > antes.data)
        )
    ):
        return  # fmt: skip
    raise ImportacaoError(f"{o_que} não fecha com as operações: {depois}") from depois


def excluir(
    banco: Path, titular: int, evento_id: int, refs: Referencias, fiscais: ReferenciasFiscais,
    pasta: Path | None = None,
) -> int:  # fmt: skip
    """Apaga o evento se o livro continuar fechando sem ele (ex.: venda que dependia de um
    desdobramento impede apagar o desdobramento). Com uma conta comprada e outra vendida a
    descoberto, os das duas saem juntos: um só deixaria a posição líquida errada. Devolve quantos
    saíram."""
    pares = _da_conta_oposta(banco, evento_id)
    excluir_lote(banco, titular, [evento_id, *pares], refs, fiscais, pasta=pasta)
    return 1 + len(pares)


def _da_conta_oposta(banco: Path, evento_id: int) -> list[int]:
    """O mesmo desdobramento, grupamento ou bonificação nas outras contas do titular, se numa delas
    ele tem o sentido contrário."""
    with conectar(banco) as fabrica, fabrica() as s:
        e = s.get(EventoCorporativo, evento_id)
        if e is None or e.cv is None or e.natureza or e.tipo not in DEVE:
            return []
        outros = [x for x in s.scalars(select(EventoCorporativo).where(
            EventoCorporativo.ativo_id == e.ativo_id, EventoCorporativo.tipo == e.tipo,
            EventoCorporativo.data == e.data, EventoCorporativo.id != e.id))
            if x.conta.titular_id == e.conta.titular_id and x.conta_id != e.conta_id]  # fmt: skip
        return [x.id for x in outros] if any(x.cv != e.cv for x in outros) else []


def excluir_lote(
    banco: Path, titular: int, ids: Sequence[int], refs: Referencias, fiscais: ReferenciasFiscais,
    ignorar_ausentes: bool = False, pasta: Path | None = None,
) -> None:  # fmt: skip
    """Apaga os eventos numa transação, conferidos juntos pelo motor no fim (desfaz um lote; um
    evento do lote pode já ter sido excluído na tela: ``ignorar_ausentes``). Com ``pasta``, a
    proposta do evento apagado fica ignorada: o lançamento automático não o traz de volta."""
    apagados: list[_Apagado] = []
    with conectar(banco) as fabrica, fabrica.begin() as s:
        antes = pendencia_antes(s, titular, refs, fiscais)
        registros: list[EventoCorporativo] = []
        for evento_id in ids:
            registro = s.get(EventoCorporativo, evento_id)
            if registro is None and ignorar_ausentes:
                continue
            if registro is None or registro.conta.titular_id != titular:
                raise ImportacaoError(f"evento {evento_id} não encontrado")
            registros.append(registro)
        for registro in registros:
            s.delete(registro)
        s.flush()
        try:
            conferir_no_motor(s, titular, refs, fiscais, antes)
        except ImportacaoError as erro:
            raise ImportacaoError(f"sem este evento o livro não fecha: {erro.__cause__}") from erro
        for registro in registros:
            auditoria.evento("eventos.excluido", titular=titular, tipo=str(registro.tipo),
                             data=registro.data, origem=registro.origem)  # fmt: skip
            if registro.origem == "b3":
                apagados.append(_Apagado(registro.ativo_id, str(registro.tipo), registro.data,
                                         registro.conta_id, registro.quantidade))  # fmt: skip
    if pasta is not None and apagados:
        _ignorar_as_apagadas(banco, titular, apagados, refs, fiscais, pasta)


class _Apagado(NamedTuple):
    ativo: int
    tipo: str
    dia: date
    conta: int
    quantidade: Decimal | None


def _ignorar_as_apagadas(
    banco: Path, titular: int, apagados: list[_Apagado], refs: Referencias,
    fiscais: ReferenciasFiscais, pasta: Path,
) -> None:  # fmt: skip
    """Só a proposta da conta apagada: a de outra conta continua esperando. Se o apagado não era o
    de uma conta só (o usuário lançou a soma), as de todas."""
    pendentes = [p for p in propostas(banco, titular, refs, fiscais, pasta)
                 if p.situacao == "pendente"]  # fmt: skip
    chaves: set[str] = set()
    with conectar(banco) as fabrica, fabrica.begin() as s:
        for x in apagados:
            mesmas = [p for p in pendentes if p.data == x.dia and str(p.dados.tipo) == x.tipo
                      and x.ativo in _ativos_do_ticker(s, p.dados.ticker)]  # fmt: skip
            da_conta = [p for p in mesmas if p.dados.conta == x.conta]
            if x.quantidade is not None and len(mesmas) > len(da_conta) > 0:
                soma, dela = (sum((p.dados.quantidade or Decimal(0) for p in lista), Decimal(0))
                              for lista in (mesmas, da_conta))  # fmt: skip
                if abs(x.quantidade - soma) < min(Decimal(1), abs(x.quantidade - dela)):
                    da_conta = mesmas
            chaves |= {p.chave for p in da_conta or mesmas}
        s.add_all(PropostaIgnorada(titular_id=titular, chave=c, ignorada_em=datetime.now())
                  for c in sorted(chaves))  # fmt: skip


@dataclass(frozen=True)
class ResultadoLote:
    ids: tuple[int, ...]
    recusadas: tuple[tuple[str, str], ...]  # (ativo, motivo)


def lancar_seguras(
    banco: Path, titular: int, chaves: Sequence[str], refs: Referencias,
    fiscais: ReferenciasFiscais, pasta: Path, hoje: date,
) -> ResultadoLote:  # fmt: skip
    """Lança de uma vez as propostas escolhidas que continuam seguras e pendentes (a tela pode estar
    atrás do banco). A que o motor recusa volta com o motivo e não trava as outras."""
    faltam = set(chaves)
    lista = [p for p in propostas(banco, titular, refs, fiscais, pasta, hoje=hoje)
             if p.chave in faltam]  # fmt: skip
    lote = [p for p in lista if p.segura and p.situacao == "pendente"]
    recusadas = [(p.codigo, "agora precisa de conferência: lance na lista") for p in lista
                 if p not in lote]  # fmt: skip
    ids: list[int] = []
    try:
        pedidos: list[tuple[DadosEvento, int | None]] = [(p.dados, None) for p in lote]
        ids.extend(salvar_lote(banco, titular, pedidos, refs, fiscais))
    except CoirError:  # uma não fecha: as outras entram uma a uma, e ela sai com o motivo
        for p in lote:
            try:
                ids.append(salvar(banco, titular, p.dados, refs, fiscais))
            except EventoJaGravado:
                continue  # a outra gravação já lançou esta
            except CoirError as erro:
                recusadas.append((p.codigo, str(erro)))
    return ResultadoLote(tuple(ids), tuple(recusadas))


def lancar_automaticos(
    banco: Path, titular: int, refs: Referencias, fiscais: ReferenciasFiscais, pasta: Path,
    hoje: date,
) -> ResultadoLote:  # fmt: skip
    """Lança sozinho o que não pede nada ao usuário: as propostas seguras de ativos em carteira até
    a última nota dele. Em rodadas, porque só a mais antiga de cada ativo é segura (a seguinte
    depende da quantidade depois dela). O que o usuário apagou fica ignorado e não volta. O evento
    com data depois de ``hoje`` espera a data chegar."""
    ids: list[int] = []
    recusadas: list[tuple[str, str]] = []
    tentadas: set[str] = set()
    while True:
        lista = [p.chave for p in propostas(banco, titular, refs, fiscais, pasta, hoje=hoje)
                 if p.segura and p.situacao == "pendente" and p.chave not in tentadas]  # fmt: skip
        if not lista:
            return ResultadoLote(tuple(ids), tuple(recusadas))
        tentadas.update(lista)
        rodada = lancar_seguras(banco, titular, lista, refs, fiscais, pasta, hoje)
        ids.extend(rodada.ids)
        recusadas.extend(rodada.recusadas)
