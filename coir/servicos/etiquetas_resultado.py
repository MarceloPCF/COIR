"""A etiqueta de cada resultado que o motor apurou (``Apuracao.movimentos``).

O resultado sai no encerramento, e muitos não têm operação para marcar: o vencimento da opção ou do
futuro, a incorporação. Por isso a etiqueta posta na abertura acompanha a posição até ela zerar:

1. a etiqueta da própria operação que encerra vale sempre;
2. sem ela, vale a das operações que abriram a posição, se for a mesma em todas;
3. se elas têm etiquetas diferentes, ou só parte tem, o resultado fica em "A definir": o preço
   médio é um só, e não há como dizer de qual compra saiu a venda. Marcar o encerramento resolve;
4. sem etiqueta em nenhuma, "Sem etiqueta".

Cada resultado cai em um lugar só, então as etiquetas somam sempre o total. No exercício, o prêmio
da opção está no resultado da ação, como na apuração, e segue a etiqueta dela.
"""

import re
from collections import defaultdict
from collections.abc import Iterable, Mapping, Sequence
from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal

from coir.domain.fiscal import ZERO, Categoria, Evento, Movimento, TipoAtivo
from coir.servicos.etiquetas import A_DEFINIR, SEM_ETIQUETA, OperacaoMarcavel

RE_OPERACOES = re.compile(r"^(?:op|termo|direito):([\d,]+)$")
Etiquetas = set[str]  # "" é a operação sem etiqueta


def _decidir(proprias: Etiquetas, abertura: Etiquetas) -> str:
    escolhidas = proprias - {""} or abertura
    if len(escolhidas) > 1:
        return A_DEFINIR
    return next(iter(escolhidas), "") or SEM_ETIQUETA


@dataclass
class _Posicao:
    """O caminho de um ativo no livro: a quantidade e as etiquetas de quem abriu a posição."""

    quantidade: Decimal = ZERO
    abertura: Etiquetas = field(default_factory=Etiquetas)
    # o evento que troca a posição (grupamento, transferência) pode zerá-la e abri-la no mesmo dia
    zerada_por_evento: tuple[date, Etiquetas] | None = None


def atribuir(movimentos: Sequence[Movimento], titular: int,
             operacoes: Iterable[OperacaoMarcavel],
             eventos: Iterable[Evento] = ()) -> list[str]:  # fmt: skip
    """Uma etiqueta por movimento, na mesma ordem (os de outro titular, "Sem etiqueta"). Dos
    eventos, só interessa a custódia inicial de futuro, que não aparece nos movimentos."""
    ops = list(operacoes)
    if not any(o.etiqueta for o in ops):
        return [SEM_ETIQUETA] * len(movimentos)
    por_id = {o.id: o.etiqueta for o in ops}
    comuns = _so_na_comum(movimentos, titular, ops)
    custodias = [x for x in eventos if x.titular == titular and x.custodia_de_futuro]
    futuros = _Futuros(movimentos, titular, ops, custodias)
    posicoes: dict[int, _Posicao] = defaultdict(_Posicao)
    levadas: dict[str, Etiquetas] = {}  # evento -> etiquetas da posição que ele tirou de um ativo
    saida: list[str] = []
    for m in movimentos:
        if m.titular != titular or m.origem.startswith("custo:"):
            saida.append(SEM_ETIQUETA)
        elif m.tipo is TipoAtivo.FUTURO:
            saida.append(futuros.etiqueta(m))
        elif m.ativo is None:
            saida.append(SEM_ETIQUETA)
        else:
            saida.append(_passo(posicoes[m.ativo], m, por_id, comuns, levadas))
    return saida


def _operacoes(m: Movimento) -> list[int]:
    achado = RE_OPERACOES.match(m.origem)
    return [int(i) for i in achado[1].split(",")] if achado else []


def _so_na_comum(movimentos: Iterable[Movimento], titular: int,
                 operacoes: Iterable[OperacaoMarcavel]) -> set[int]:  # fmt: skip
    """As operações que foram inteiras para a parte comum. O movimento de day trade lista todos os
    negócios do ativo no dia, mas a etiqueta dele é a dos que o formaram: a compra comum do mesmo
    dia, de outra estratégia, não conta. O passo comum é de uma operação só; o de day trade tem
    pelo menos duas."""
    comum: dict[int, Decimal] = defaultdict(lambda: ZERO)
    for m in movimentos:
        if m.titular == titular and len(ids := _operacoes(m)) == 1:
            comum[ids[0]] += abs(m.quantidade)
    return {o.id for o in operacoes if comum.get(o.id, ZERO) >= abs(o.quantidade)}


def _passo(pos: _Posicao, m: Movimento, por_id: Mapping[int, str], comuns: set[int],
           levadas: dict[str, Etiquetas]) -> str:  # fmt: skip
    """A etiqueta do resultado deste passo; atualiza a abertura da posição."""
    ids = _operacoes(m)
    antes, depois = pos.quantidade, m.quantidade_apos
    if len(ids) > 1:  # day trade: não toca a posição
        return _decidir({por_id.get(i, "") for i in ids if i not in comuns}, set())
    proprias = {por_id.get(i, "") for i in ids}
    etiqueta = _decidir(proprias, pos.abertura)
    inverteu = antes * depois < 0
    evento = m.origem.startswith("evento:")
    if evento and abs(depois) <= abs(antes):  # na cisão, a quantidade de origem não muda
        levadas[m.origem] = levadas.get(m.origem, set()) | pos.abertura
    if depois == 0 or inverteu:
        if evento and pos.abertura:
            pos.zerada_por_evento = (m.data, pos.abertura)
        pos.abertura = set()
    if depois and (abs(depois) > abs(antes) or inverteu):
        if ids:
            pos.abertura |= proprias
        elif evento:
            _abrir_por_evento(pos, m, levadas)
    pos.quantidade = depois
    return etiqueta


def _abrir_por_evento(pos: _Posicao, m: Movimento, levadas: Mapping[str, Etiquetas]) -> None:
    """A ação recebida numa incorporação ou cisão, ou pelo direito exercido, continua a etiqueta da
    posição de onde veio; a bonificação e o desdobramento, a da própria posição. Sem nenhuma das
    duas (saldo inicial, oferta), a abertura fica sem etiqueta. O direito recebido de graça não
    conta: a ação subscrita com ele continua a etiqueta que já tinha."""
    if m.tipo is TipoAtivo.DIREITO:
        return
    if herdadas := levadas.get(m.origem):
        pos.abertura |= herdadas
    elif not pos.abertura:
        zerada = pos.zerada_por_evento
        pos.abertura = set(zerada[1]) if zerada and zerada[0] == m.data else {""}


class _Futuros:
    """O movimento de futuro só existe no encerramento e diz a nota, não a operação: a abertura sai
    das operações do contrato. O que a nota negociou e não encerrou, abriu; o que ela abriu e
    encerrou não fica na posição. A custódia inicial é a posição do fim do dia dela, sem etiqueta,
    e, como no motor, substitui a que as notas davam."""

    def __init__(self, movimentos: Iterable[Movimento], titular: int,
                 operacoes: Iterable[OperacaoMarcavel],
                 custodias: Iterable[Evento]) -> None:  # fmt: skip
        # (nota, contrato, day trade) -> etiquetas das operações
        self._proprias: dict[tuple[int, str, bool], Etiquetas] = defaultdict(set)
        # (nota, contrato) -> etiquetas da posição aberta antes dela
        self._abertas: dict[tuple[int, str], Etiquetas] = {}
        self._no_fim: dict[str, Etiquetas] = {}
        fechou: dict[tuple[int, str], Decimal] = defaultdict(lambda: ZERO)
        for m in movimentos:
            nota = _nota(m)
            if (m.titular == titular and m.tipo is TipoAtivo.FUTURO and nota is not None
                    and m.categoria is Categoria.COMUM):  # fmt: skip
                fechou[nota, m.ticker] += m.quantidade
        # contrato -> notas em ordem -> quantidade negociada na comum
        notas: dict[str, dict[tuple[date, str, int], Decimal]] = defaultdict(dict)
        for o in operacoes:
            self._proprias[o.nota, o.ativo, o.day_trade].add(o.etiqueta)
            if not o.day_trade:
                ordem = (o.data, o.numero.zfill(20), o.nota)  # a do motor
                notas[o.ativo][ordem] = notas[o.ativo].get(ordem, ZERO) + abs(o.quantidade)
        iniciais: dict[str, dict[date, Decimal]] = defaultdict(dict)
        for e in custodias:
            do_contrato = iniciais[e.ticker]
            do_contrato[e.data] = do_contrato.get(e.data, ZERO) + (e.quantidade or ZERO)
        for contrato, em_ordem in notas.items():
            self._percorrer(contrato, em_ordem, fechou, iniciais.get(contrato, {}))

    def _percorrer(self, contrato: str, notas: Mapping[tuple[date, str, int], Decimal],
                   fechou: Mapping[tuple[int, str], Decimal],
                   iniciais: Mapping[date, Decimal]) -> None:  # fmt: skip
        saldo, abertura = ZERO, set[str]()
        por_vir = sorted(iniciais, reverse=True)
        for ordem in sorted(notas):
            while por_vir and por_vir[-1] < ordem[0]:
                saldo, abertura = iniciais[por_vir.pop()], {""}
            nota = ordem[2]
            fecha = fechou.get((nota, contrato), ZERO)
            # o que fechou além da posição anterior foi aberto na própria nota
            abre = notas[ordem] - fecha - max(fecha - saldo, ZERO)
            self._abertas[nota, contrato] = set(abertura)
            # menor que zero só se a bolsa mudou o tamanho do contrato no meio
            saldo = max(saldo - fecha, ZERO)
            if abre > 0:
                if not saldo:  # posição nova
                    abertura = set[str]()
                abertura |= self._proprias[nota, contrato, False]
                saldo += abre
        self._no_fim[contrato] = {""} if por_vir else abertura

    def etiqueta(self, m: Movimento) -> str:
        nota = _nota(m)
        if nota is None:  # vencimento
            return _decidir(set(), self._no_fim.get(m.ticker, set()))
        day_trade = m.categoria is Categoria.DAY_TRADE
        proprias = self._proprias.get((nota, m.ticker, day_trade), set[str]())
        abertas = set[str]() if day_trade else self._abertas.get((nota, m.ticker), set[str]())
        return _decidir(proprias, abertas)


def _nota(m: Movimento) -> int | None:
    return int(m.origem[5:]) if m.origem.startswith("nota:") else None
