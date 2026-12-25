# pyright: reportPrivateUsage=false
"""O mesmo evento da bolsa nas várias contas do titular: a conta que ficou sem ele, o lançado com
outra quantidade e a que estava vendida a descoberto na data com."""

from collections import Counter, defaultdict
from collections.abc import Collection, Sequence
from dataclasses import replace
from datetime import date, timedelta
from decimal import ROUND_FLOOR, ROUND_HALF_UP, Decimal

from sqlalchemy.orm import Session

from coir.db.modelos import EventoCorporativo
from coir.domain.fiscal import TipoEvento
from coir.servicos.eventos.dados import (
    JANELA,
    MUDOU,
    QUANTIDADE_INFORMADA,
    DadosEvento,
    Proposta,
    _ativo_do_evento,
)

# o lançado guarda a quantidade que as notas davam no dia do lançamento
COM_QUANTIDADE = frozenset({TipoEvento.DESDOBRAMENTO, TipoEvento.GRUPAMENTO, TipoEvento.BONIFICACAO,
                            TipoEvento.CISAO})  # fmt: skip


CONFIRA_VENDIDA = (
    "{n} vendidas a descoberto nesta conta na data com. Confira primeiro se falta nota de compra, "
    "transferência de custódia ou evento: nesse caso, não lance. Se a venda foi mesmo a "
    "descoberto, "
)


CONTRATO = ("confira a quantidade no contrato de empréstimo: a fração devida foi "
            "descartada")  # fmt: skip


DEVE = {
    TipoEvento.DESDOBRAMENTO: "você passa a dever mais ações ao doador e a receita da venda não "
                              "muda",
    TipoEvento.GRUPAMENTO: "você passa a dever menos ações ao doador e a receita da venda não muda",
    TipoEvento.BONIFICACAO: "você deve também as ações bonificadas, sem valor, mesmo que a "
                            "companhia atribua custo a elas (esse custo é do acionista)",
}  # fmt: skip


def _num(q: Decimal) -> str:
    return f"{q.normalize():f}".replace(".", ",")


def evento_na_vendida(
    base: DadosEvento, q: Decimal, fator: Decimal, cisao: bool, outra: bool
) -> tuple[DadosEvento | None, str, bool]:
    """Evento com a conta vendida em ``q`` (negativo) na data com: (dados, nota, só aviso). O
    desdobramento, o grupamento e a bonificação na mesma ação mudam a quantidade devida ao doador,
    truncada, sem valor. Para os outros não há norma nem conta a propor: só o aviso (parecer do
    especialista de 25/12/2026)."""
    devia = abs(q)
    inicio = CONFIRA_VENDIDA.format(n=_num(devia))
    aviso = replace(base, cv=None, quantidade=None, valor=Decimal(0), ticker_destino=None,
                    quantidade_destino=None, natureza=None)  # fmt: skip
    if cisao:
        return replace(aviso, tipo=TipoEvento.CISAO), inicio + (
            "você passa a dever também as ações da companhia que nasceu da cisão: recomprar só "
            f"{base.ticker} não encerra a operação. Não há norma para repartir a receita da venda, "
            "e o COIR não calcula esse resultado: apure à parte com o seu "
            "contador"), True  # fmt: skip
    if base.tipo is TipoEvento.SUBSCRICAO:
        return aviso, inicio + (
            "a quantidade devida não muda: não lance a subscrição nesta conta. Não há norma para o "
            "custo dos direitos ou recibos comprados para devolver ao doador"), True  # fmt: skip
    if base.tipo is TipoEvento.REDUCAO_CAPITAL:
        return aviso, inicio + (
            "a quantidade e a receita da venda não mudam: não lance redução de capital nesta "
            "conta. O valor reembolsado ao doador não reduz o resultado no COIR, por falta de "
            "norma. Se o empréstimo foi liquidado em dinheiro, o resultado é a venda menos o valor "
            "pago, na data da liquidação (Lei 15.265/2025 art. 29 §3º II), e o COIR não o "
            "calcula"), True  # fmt: skip
    if outra:
        return aviso, inicio + (
            "você pode dever também as ações da classe entregue. Não há norma para repartir a "
            "receita da venda, e o COIR não calcula esse resultado: fale com o seu "
            "contador"), True  # fmt: skip
    grupamento = base.tipo is TipoEvento.GRUPAMENTO
    deve = (devia * (fator if grupamento else 1 + fator)).to_integral_value(ROUND_FLOOR)
    if not deve:
        return aviso, inicio + (
            "o grupamento deixa menos de uma ação devida, e o COIR não calcula: se a fração foi "
            "paga em dinheiro, o resultado é a venda menos o valor pago"), True  # fmt: skip
    if deve == devia:
        return None, "", False
    dados = replace(base, cv="C" if grupamento else "V", quantidade=abs(deve - devia),
                    valor=Decimal(0))  # fmt: skip
    return dados, f"{inicio}{DEVE[base.tipo]}; {CONTRATO}", False


def _medida(d: DadosEvento | EventoCorporativo) -> Decimal:
    return d.valor if d.quantidade is None else d.quantidade


def _e_o_da_conta(e: EventoCorporativo, p: Proposta) -> bool:
    """O evento lançado é só o desta conta, e não o das contas somadas num lançamento."""
    if e.tipo != p.dados.tipo or e.cv != p.dados.cv:
        return False
    if e.tipo == TipoEvento.SUBSCRICAO:  # só se lança o que foi exercido
        return _medida(e) <= _medida(p.dados)
    return abs(_medida(e) - _medida(p.dados)) < 1


Identidade = tuple[int | None, str, date, str]


def _identidade(d: DadosEvento | EventoCorporativo) -> Identidade:
    """Qual evento do pacote é este, numa conta: a observação traz o tipo, o fator e a data com."""
    conta = d.conta if isinstance(d, DadosEvento) else d.conta_id
    return conta, str(d.tipo), d.data, d.observacao.removesuffix(QUANTIDADE_INFORMADA)


def conferir_contas(
    s: Session, por_evento: Sequence[list[Proposta]], gravados: Sequence[EventoCorporativo],
    series: Collection[str],
) -> list[Proposta]:  # fmt: skip
    """As propostas de cada evento (uma por conta), olhadas juntas por ativo."""
    propostos = Counter(_identidade(p.dados) for grupo in por_evento for p in grupo)
    # ON e PN podem dar a mesma classe: dois eventos iguais no mesmo ativo não se distinguem
    iguais = Counter((_identidade(p.dados), p.dados.ticker) for g in por_evento for p in g)
    repetidos = {chave for chave, n in iguais.items() if n > 1}
    saida: list[Proposta] = []
    for propostas in por_evento:
        grupos: dict[str, list[Proposta]] = defaultdict(list)
        for p in propostas:
            grupos[p.dados.ticker].append(p)
        for ticker, grupo in grupos.items():
            grupo = _com_os_lancados(s, grupo, gravados, propostos, repetidos)
            saida += grupo if ticker in series else _com_as_vendidas(grupo)
    return saida


def _com_os_lancados(
    s: Session, grupo: list[Proposta], gravados: Sequence[EventoCorporativo],
    propostos: Collection[Identidade], repetidos: Collection[tuple[Identidade, str]],
) -> list[Proposta]:  # fmt: skip
    """O evento lançado numa conta não vale pela outra: as notas da segunda corretora podem ter
    chegado depois. Só continua valendo se a quantidade lançada não é a de uma conta sozinha (o
    usuário pode ter lançado a soma). E o lançado que é outro evento do pacote, a poucos dias deste,
    não vale por este."""
    if all(p.situacao != "lançado" for p in grupo):
        return grupo
    ticker = grupo[0].dados.ticker
    ativo = _ativo_do_evento(s, ticker, grupo[0].dados.data)
    perto = timedelta(days=JANELA)
    proximos = [e for e in gravados if ativo is not None
                and ativo in (e.ativo_id, e.ativo_destino_id)
                and abs(e.data - grupo[0].dados.data) <= perto]  # fmt: skip
    deste = {_identidade(p.dados) for p in grupo}
    meus = [e for e in proximos if _identidade(e) in deste or _identidade(e) not in propostos]
    if proximos and not meus:
        dias = ", ".join(sorted({f"{e.data:%d/%m/%Y}" for e in proximos}))
        aviso = (f"; há outro evento deste ativo já lançado ({dias}): confira se este também "
                 "aconteceu e a quantidade")  # fmt: skip
        return [replace(p, situacao="pendente", segura=False, nota=p.nota + aviso)
                if p.situacao == "lançado" else p for p in grupo]  # fmt: skip
    por_conta = {p.dados.conta: p for p in grupo}
    iguais = [e for e in meus if e.tipo == grupo[0].dados.tipo]
    cada_um_o_seu = bool(iguais) and all(
        e.conta_id in por_conta and _e_o_da_conta(e, por_conta[e.conta_id]) for e in iguais
    )
    soma = sum((_medida(p.dados) for p in grupo), Decimal(0))
    if cada_um_o_seu:  # a parte da outra conta pode ser menor que uma ação: vale a mais próxima
        lancado = sum((_medida(e) for e in iguais), Decimal(0))
        delas = sum((_medida(por_conta[c].dados) for c in {e.conta_id for e in iguais}), Decimal(0))
        cada_um_o_seu = abs(lancado - delas) <= abs(lancado - soma)
    saida: list[Proposta] = []
    for p in grupo:
        da_conta = [e for e in meus if e.conta_id == p.dados.conta]
        if p.situacao == "lançado" and cada_um_o_seu and not da_conta:
            nomes = ", ".join(sorted({por_conta[e.conta_id].corretora or "?" for e in iguais}))
            p = replace(p, situacao="pendente", nota=(
                f"{p.nota}; já lançado em outra conta sua ({nomes}) só com as ações dela: falta "
                "o desta"))  # fmt: skip
        elif p.situacao == "lançado" and len(da_conta) == 1:
            so_um = (_identidade(p.dados), ticker) not in repetidos
            p = _com_outra_quantidade(p, da_conta[0], soma if len(grupo) > 1 else None, so_um)
        saida.append(p)
    return saida


def _com_outra_quantidade(
    p: Proposta, e: EventoCorporativo, soma: Decimal | None, so_um: bool
) -> Proposta:
    """Notas importadas depois do lançamento mudam a posição na data com, e a quantidade do evento
    fica para trás. Só o evento que o COIR propôs e o usuário não mudou, reconhecido pelo tipo, pela
    data e pela observação. Menos de uma ação é a fração, que versões antigas descartavam."""
    d = p.dados
    if (e.origem != "b3" or not so_um or p.so_aviso or d.tipo not in COM_QUANTIDADE
            or (d.conta, str(d.tipo), d.data, d.observacao)
            != (e.conta_id, str(e.tipo), e.data, e.observacao)
            or not e.quantidade or not d.quantidade
            or (e.cv == d.cv and abs(e.quantidade - d.quantidade) < 1)
            or (soma is not None and abs(e.quantidade - soma) < 1)
            or (d.tipo is TipoEvento.CISAO and not d.ticker_destino)):  # fmt: skip
        return p
    valor = d.valor
    if e.valor and e.cv == d.cv:
        valor = (e.valor * d.quantidade / e.quantidade).quantize(Decimal("0.01"), ROUND_HALF_UP)
    dados = replace(d, valor=valor, percentual_custo=e.percentual_custo)
    return replace(p, situacao=MUDOU, segura=False, dados=dados, evento_id=e.id, nota=(
        f"lançado com {_num(e.quantidade)}, mas com as notas de hoje a quantidade é "
        f"{_num(d.quantidade)}: confira e grave para corrigir o evento; {p.nota}"))  # fmt: skip


def _com_as_vendidas(grupo: list[Proposta]) -> list[Proposta]:
    """Com uma conta vendida a descoberto, nada entra sozinho, nem na conta comprada: pode ser
    transferência de custódia que falta. E o desdobramento, o grupamento e a bonificação das outras
    contas entram juntos, porque sobre a posição líquida só a soma deles fecha (parecer do
    especialista de 25/12/2026)."""
    vendidas = [p for p in grupo if p.quantidade < 0]
    if not vendidas:
        return grupo
    nomes = ", ".join(sorted({p.corretora or "?" for p in vendidas}))
    juntas = [p for p in grupo if p.situacao in ("pendente", "ignorada") and not p.so_aviso
              and p.dados.tipo in DEVE and p.dados.natureza is None]  # fmt: skip
    saida: list[Proposta] = []
    for p in grupo:
        outras = [o for o in juntas if o is not p] if p in juntas else []
        nota, so_aviso = p.nota, p.so_aviso
        if p.dados.tipo is TipoEvento.CISAO and p.situacao == "pendente":
            so_aviso = True
            nota += ("; com ações numa conta e venda a descoberto em outra, o COIR não calcula a "
                     "cisão")  # fmt: skip
        if p.quantidade > 0:
            nota += (f"; você tem venda a descoberto deste ativo em outra conta ({nomes}): confira "
                     "se falta a transferência de custódia entre elas")  # fmt: skip
        if outras:
            lista = ", ".join(
                f"{o.corretora or '?'} ({'soma' if o.dados.cv == 'C' else 'tira'} "
                f"{_num(o.dados.quantidade or Decimal(0))})" for o in outras)  # fmt: skip
            nota += f"; ao gravar, entra também o evento de: {lista}"
        saida.append(replace(p, segura=False, so_aviso=so_aviso, nota=nota,
                             juntas=tuple(o.dados for o in outras)))  # fmt: skip
    return saida
