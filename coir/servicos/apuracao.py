"""Banco -> entradas do motor fiscal -> apuração (o motor não conhece o banco).

Liga cada operação ao ativo (ativo_id da F3), ao tipo de ativo (data/tipos_ativo.csv), ao
vencimento da série (prazo impresso "MM/AA" + regra de data/vencimentos_opcoes.csv) e à opção
exercida; o termo recebe a data de liquidação: a da movimentação da B3, quando ela mostra a
liquidação antecipada, ou o vencimento (pregão + prazo), com aviso se a B3 não a mostrar (ver
`coir/servicos/termo.py`). As linhas BM&F viram ajustes de futuros com o valor impresso.
"""

import re
from collections.abc import Sequence
from dataclasses import dataclass
from datetime import date
from decimal import Decimal
from pathlib import Path
from typing import Any

from sqlalchemy import Row, Text, func, select, type_coerce
from sqlalchemy.orm import Session

from coir import auditoria
from coir.db.modelos import (
    Conta,
    Corretora,
    EventoCorporativo,
    LiquidacaoInformada,
    MovimentacaoB3,
    NotaCorretagem,
    Operacao,
    TickerHistorico,
)
from coir.db.sessao import conectar
from coir.domain.fiscal import (
    ZERO,
    AjusteFuturo,
    Apuracao,
    Categoria,
    Evento,
    Grupo,
    Movimento,
    NaturezaEvento,
    NotaMotor,
    OperacaoMotor,
    PosicaoAtivo,
    ResultadoCategoria,
    SaldoInicial,
    TermoAberto,
    TipoAjuste,
    TipoAtivo,
    TipoEvento,
    Visao,
    parte_isenta,
    partes_da_recompra,
)
from coir.domain.nota import CategoriaCusto, NegocioBMF, NotaExtraida
from coir.domain.parametros import IsencaoPME, ParametrosFiscais, ReferenciasFiscais
from coir.domain.referencias import (
    RE_SERIE_OPCAO,
    ContratoFuturo,
    Referencias,
    codigo_atual,
)
from coir.engine.apuracao import apurar
from coir.engine.apuracao import conta_na_isencao as conta_na_isencao  # também para a tela
from coir.engine.calendario import dia_de_pregao, liquidacao_termo, vencimento_opcao
from coir.engine.futuros import movimentos_futuros
from coir.engine.movimentos import Passadas, carteira, carteiras, movimentar, termos_em_aberto
from coir.erros import ReferenciaError
from coir.parsing import futuros
from coir.servicos import outros_custos, saldos_iniciais, trilha
from coir.servicos.termo import ChaveContrato, Contrato, Liquidacao, ler_linhas, liquidacoes

RE_PRAZO = re.compile(r"^(?P<mes>\d{2})/(?P<ano>\d{2})$")
RE_SEMANAL = re.compile(r"\dW(?P<semana>[1-5])$")  # strike + Wn; "ABEVW5" é put de novembro
# linha da apuração de cada contrato: coluna grupo de data/contratos_futuros.csv; grupo sem linha
# falha alto em vez de cair em "outros" calado
GRUPOS_FUTUROS = {Grupo.INDICE, Grupo.DOLAR, Grupo.JUROS, Grupo.COMMODITY}


_Linha = Row[Any]  # linha de uma consulta por colunas


class Tickers:
    """(ticker, data) -> ativo, só leitura (a opção exercida já foi negociada antes)."""

    def __init__(self, sessao: Session) -> None:
        self._linhas = list(sessao.scalars(select(TickerHistorico)))
        self._por_ticker: dict[str, list[TickerHistorico]] = {}
        self._por_ativo: dict[int, list[TickerHistorico]] = {}
        self._por_papel = {
            p: a for p, a in sessao.execute(select(Operacao.papel, Operacao.ativo_id))
        }
        for t in self._linhas:
            self._por_ticker.setdefault(t.ticker, []).append(t)
            self._por_ativo.setdefault(t.ativo_id, []).append(t)

    @staticmethod
    def _cobre(t: TickerHistorico, dia: date) -> bool:
        return (t.inicio is None or t.inicio <= dia) and (t.fim is None or dia <= t.fim)

    def ativo(self, ticker: str, dia: date) -> int | None:
        return next((t.ativo_id for t in self._por_ticker.get(ticker, []) if self._cobre(t, dia)),
                    None)  # fmt: skip

    def papel(self, papel: str) -> int | None:
        """Série negociada com o código antigo (troca de ticker do ativo-objeto)."""
        return self._por_papel.get(papel)

    def ticker(self, ativo: int, dia: date) -> str:
        linhas = self._por_ativo.get(ativo, [])
        achado = next((t.ticker for t in linhas if self._cobre(t, dia)), None)
        if achado is None:
            raise ReferenciaError(f"ativo {ativo} sem ticker vigente em {dia}")
        return achado


def _vencimento(prazo: str, serie: str, refs: ReferenciasFiscais) -> date:
    m = RE_PRAZO.match(prazo)
    if m is None:
        raise ReferenciaError(f"opção {serie} sem prazo de vencimento impresso (lido {prazo!r})")
    semanal = RE_SEMANAL.search(serie)
    try:
        return vencimento_opcao(2000 + int(m["ano"]), int(m["mes"]), refs.calendario,
                                int(semanal["semana"]) if semanal else None)  # fmt: skip
    except ReferenciaError as erro:
        raise ReferenciaError(f"opção {serie} (prazo {prazo}): {erro}") from erro


def _objeto_tipo(serie: str, publicas: Referencias, refs: ReferenciasFiscais) -> TipoAtivo | None:
    """Tipo do ativo-objeto de uma série, pela raiz de 4 letras (opcoes_raiz*.csv); sem a raiz
    nessa tabela, pelos tickers da lista pública com a mesma raiz, se todos forem do mesmo tipo
    (ex.: LIGTA50 -> LIGT3, ação). None se nada identifica (linha "opções - ações")."""
    objeto = publicas.opcoes_raiz.get(serie[:4])
    candidatos = {objeto} if objeto else {t for t in publicas.ativos.values() if t[:4] == serie[:4]}
    tipos: set[TipoAtivo] = set()
    for ticker in candidatos:
        try:
            tipos.add(refs.tipos.tipo(ticker))
        except ReferenciaError:
            return None
    return tipos.pop() if len(tipos) == 1 else None


def _nota_bovespa(
    registro: _Linha, operacoes: Sequence[_Linha], nota: NotaExtraida, refs: ReferenciasFiscais,
    tickers: Tickers, publicas: Referencias, termos: dict[int, Liquidacao],
) -> tuple[OperacaoMotor, ...]:  # fmt: skip
    ops: list[OperacaoMotor] = []
    for o, negocio in zip(operacoes, nota.negocios_bovespa, strict=True):
        opcao = o.mercado in ("CALL", "PUT")
        tipo = TipoAtivo.OPCAO if opcao else refs.tipos.tipo_ou_sem(o.papel)
        exercida = None
        if o.mercado.startswith("EXERC") and o.ativo_objeto:
            exercida = tickers.ativo(o.ativo_objeto, registro.data_pregao) or tickers.papel(
                o.ativo_objeto
            )
        isencao = refs.pme.get(o.papel)
        pme_ate, pme_media = None, None
        if not opcao and o.cv == "C" and isencao and isencao.compra_elegivel(registro.data_pregao):
            pme_ate, pme_media = isencao.vendas_ate, isencao.media_fim
        op = OperacaoMotor(
            id=o.id, ordem=o.ordem, ativo=o.ativo_id, ticker=o.papel, tipo=tipo,
            mercado=o.mercado, cv=o.cv,  # type: ignore[arg-type]
            quantidade=Decimal(o.quantidade), preco=Decimal(o.preco), total=Decimal(o.total),
            vencimento=_vencimento(negocio.prazo, o.papel, refs) if opcao else None,
            opcao=exercida, pme_ate=pme_ate, pme_media_fim=pme_media,
            marcada_dt=negocio.day_trade,
            objeto_tipo=_objeto_tipo(o.papel, publicas, refs) if opcao else None,
        )  # fmt: skip
        liquidacao = termos.get(o.id) if o.mercado == "TERMO" else None
        partes = _partes_do_termo(op, liquidacao) if liquidacao else [op]
        ops += (
            [_pme_do_termo(x, isencao, registro.data_pregao) for x in partes] if isencao else partes
        )
    return tuple(ops)


def _pme_do_termo(op: OperacaoMotor, isencao: IsencaoPME, pregao: date) -> OperacaoMotor:
    """Compra a termo de ação de PME: só é isenta com o pregão e a liquidação na janela de
    aquisição. A Lei 13.043/2014 art. 16 fala em ações adquiridas e não diz qual das datas vale no
    termo; leitura conservadora (decisão do usuário de 26/12/2026). Na liquidação antecipada em
    partes, cada uma pela sua data."""
    dia = op.liquidacao_termo
    if op.pme_ate is None or dia is None or isencao.compra_elegivel(dia):
        return op
    aviso = (
        f"{op.ticker}: a compra a termo de {pregao:%d/%m/%Y} liquidou em {dia:%d/%m/%Y}, depois do "
        f"fim do prazo de aquisição da isenção de PME ({isencao.aquisicao_ate:%d/%m/%Y}), e essas "
        "ações entram como tributadas. A lei não diz se vale a data da compra ou a da liquidação, "
        "e esta é a leitura mais segura"
    )
    return op.model_copy(update={"pme_ate": None, "pme_media_fim": None, "aviso_pme": aviso})


def _partes_do_termo(op: OperacaoMotor, liq: Liquidacao) -> list[OperacaoMotor]:
    """Uma operação por data de liquidação (a antecipada pode ser parcial), com a quantidade e
    o valor da parte (preço a termo x quantidade; a última leva o resto e fecha o total). Os
    custos da nota o motor rateia pelas partes como por qualquer operação (pelo valor, centavos
    pelo maior resto): a soma fecha com a nota. O aviso vai na parte do vencimento; o da
    repartição, na primeira."""
    if not liq.partes:
        return [op]
    saida: list[OperacaoMotor] = []
    resto = op.total
    for i, (dia, quantidade) in enumerate(liq.partes):
        ultima = i == len(liq.partes) - 1
        total = resto if ultima else op.preco * quantidade
        resto -= total
        saida.append(op.model_copy(update={
            "quantidade": quantidade, "total": total, "liquidacao_termo": dia,
            "sem_b3": liq.sem_b3 and ultima,
            "aviso": liq.aviso if liq.aviso and ultima else "",
            "aviso_reparticao": liq.aviso_reparticao if i == 0 else "",
            "aviso_informada": liq.aviso_informada if i == 0 else "",
            "informada": dia in liq.informadas,
            "resto_declarado": liq.resto_declarado and ultima,
        }))  # fmt: skip
    return saida


def _termos(
    sessao: Session, registros: Sequence[_Linha], operacoes: dict[int, list[_Linha]],
    refs: Referencias, fiscais: ReferenciasFiscais, tickers: Tickers,
    digitadas: Sequence[_Linha],
) -> dict[int, Liquidacao]:  # fmt: skip
    """Liquidação de cada compra e venda a termo (id da operação), pela movimentação da B3 e, no
    que ela não mostra, pelas datas que o usuário informou (``digitadas``)."""
    contratos = [
        Contrato(chave=o.id, titular=r.titular_id, corretora=r.corretora,
                 ativo=o.ativo_id, ticker=o.papel, cv=o.cv, pregao=r.data_pregao,
                 vencimento=liquidacao_termo(r.data_pregao, o.prazo_termo_dias, fiscais.calendario),
                 quantidade=Decimal(o.quantidade), preco=Decimal(o.preco), conta=r.conta_id)
        for r in registros for o in operacoes.get(r.id, ())
        if o.mercado == "TERMO" and o.prazo_termo_dias is not None
    ]  # fmt: skip
    if not contratos:
        return {}
    linhas = ler_linhas(sessao.execute(_LINHAS_TERMO).all(), refs.corretora_b3, tickers.ativo)
    periodo = {t: (ini, fim) for t, ini, fim in sessao.execute(_PERIODO_B3).all()}
    vendas: dict[tuple[int, int], list[date]] = {}
    for r in registros:
        for o in operacoes.get(r.id, ()):
            if o.cv == "V" and o.mercado != "TERMO":
                vendas.setdefault((r.titular_id, o.ativo_id), []).append(r.data_pregao)
    return liquidacoes(contratos, linhas, periodo, vendas,
                       _informadas(digitadas, registros, operacoes, contratos),
                       lambda dia: dia_de_pregao(dia, fiscais.calendario))  # fmt: skip


def _informadas(
    digitadas: Sequence[_Linha], registros: Sequence[_Linha],
    operacoes: dict[int, list[_Linha]], contratos: Sequence[Contrato],
) -> dict[tuple[ChaveContrato, int], list[tuple[date, Decimal]]]:  # fmt: skip
    """As datas informadas, por contrato e conta. A linha digitada guarda a conta, o pregão, o
    ticker impresso, o lado e o prazo; sem operação com essa chave no livro, não vale nada."""
    if not digitadas:
        return {}
    grupo = {c.chave: c.da_conta for c in contratos}
    por_chave = {
        (r.conta_id, r.data_pregao, o.ticker_impresso, o.cv, o.prazo_termo_dias): grupo[o.id]
        for r in registros for o in operacoes.get(r.id, ()) if o.id in grupo
    }  # fmt: skip
    saida: dict[tuple[ChaveContrato, int], list[tuple[date, Decimal]]] = {}
    for d in digitadas:
        contrato = por_chave.get((d.conta_id, d.data_pregao, d.ticker, d.cv, d.prazo_dias))
        if contrato is not None:
            saida.setdefault(contrato, []).append((d.data, d.quantidade))
    return saida


def _grupo_do_futuro(mercadoria: str, contrato: ContratoFuturo) -> Grupo:
    grupo = next((g for g in GRUPOS_FUTUROS if g.value == contrato.grupo), None)
    if grupo is None:
        raise ReferenciaError(f"contrato futuro {mercadoria}: grupo {contrato.grupo} "
                              "sem linha na apuração")  # fmt: skip
    return grupo


def contrato_futuro(ticker: str, dia: date, refs: Referencias) -> ContratoFuturo | None:
    """O contrato de um código como WINJ26, vigente em `dia`; None se não é código de futuro."""
    if not futuros.RE_CONTRATO.match(ticker) or ticker.endswith("PPPP"):
        return None
    da_raiz = (c for c in refs.contratos if c.raiz == ticker[:3] and c.e_codigo(ticker))
    return next((c for c in da_raiz if c.vigente(dia)), None)


def _ajustes(nota: NotaExtraida, refs: Referencias) -> tuple[AjusteFuturo, ...]:
    conversao = futuros.conversao_do_volume(nota, refs)  # volume em R$ (câmbio implícito)
    saida: list[AjusteFuturo] = []
    for i, n in enumerate(nota.negocios_bmf):
        tipo = futuros.tipo(n)
        contrato = futuros.contrato(n, refs, nota.data_pregao)
        if contrato is None:
            if tipo is TipoAjuste.OUTRO and n.valor == 0:
                continue  # taxa de permanência zerada de mercadoria sem cadastro
            raise ReferenciaError(f"contrato futuro {n.mercadoria} sem cadastro")
        grupo = _grupo_do_futuro(n.mercadoria, contrato)
        sem_negocio = tipo in (TipoAjuste.AJUPOS, TipoAjuste.OUTRO)
        volume = abs(n.preco * n.quantidade * contrato.multiplicador)
        saida.append(
            AjusteFuturo(
                ordem=i, mercadoria=n.mercadoria, grupo=grupo, tipo=tipo,
                valor=_assinado(n), cv=n.cv, quantidade=abs(n.quantidade),
                vencimento=n.vencimento,
                volume=Decimal(0) if sem_negocio else volume * conversao.get(n.mercadoria, 1),
                entrega_fisica=contrato.liquidacao == "FISICA",
                conversoes=contrato.conversoes,
            )
        )  # fmt: skip
    return tuple(saida)


def custos_dedutiveis(nota: NotaExtraida, total: Decimal, params: ParametrosFiscais) -> Decimal:
    """Custos da nota que entram no custo e reduzem a alienação. A taxa de custódia não é custo
    da operação (SC Cosit 227/2018 §§17-18): sai do total enquanto o parâmetro
    ``custodia_no_custo`` for falso (critério do COIR de 10/11/2026, leitura conservadora)."""
    if params.booleano("custodia_no_custo", nota.data_pregao):
        return total
    resumo = nota.resumo_bovespa or nota.resumo_bmf
    custodia = sum(
        (
            c.valor
            for c in (resumo.custos if resumo else ())
            if c.categoria is CategoriaCusto.CUSTODIA
        ),
        Decimal(0),
    )
    return total - custodia


def tarifa_transferencia(nota: NotaExtraida) -> Decimal:
    """Tarifa de Transferência de Ativos da B3 impressa na nota Bovespa (parte dos custos
    dedutíveis; o motor a leva só às operações comuns, OC 025/2025-VPC)."""
    resumo = nota.resumo_bovespa
    return sum(
        (c.valor for c in (resumo.custos if resumo else ())
         if c.categoria is CategoriaCusto.TRANSFERENCIA),
        Decimal(0),
    )  # fmt: skip


def _assinado(n: NegocioBMF) -> Decimal:
    return n.valor if n.dc == "C" else -n.valor  # como na conciliação (sem indicador: débito)


class Entradas(tuple[Sequence[NotaMotor], Sequence[Evento]]):
    """O que o motor lê do banco (notas, eventos), com as passadas do livro já feitas sobre esta
    leitura e as linhas de onde ela saiu: a leitura seguinte reaproveita o que não mudou."""

    passadas: Passadas
    linhas: "_Linhas | None"

    def __new__(
        cls, notas: Sequence[NotaMotor], eventos: Sequence[Evento], linhas: "_Linhas | None" = None
    ) -> "Entradas":
        nova = super().__new__(cls, (notas, eventos))
        nova.passadas, nova.linhas = Passadas(), linhas
        return nova


@dataclass(frozen=True)
class _Linhas:
    """As linhas do banco que decidem as entradas, como lidas, e as tabelas usadas com elas."""

    # notas, operações, tickers, movimentação do termo, período dela e datas informadas do termo
    notas: tuple[Sequence[_Linha], ...]
    eventos: tuple[Sequence[_Linha], ...]
    refs: Referencias
    fiscais: ReferenciasFiscais


def ler_entradas(
    banco: Path, refs: Referencias, fiscais: ReferenciasFiscais, anterior: Entradas | None = None
) -> Entradas:
    """As entradas do motor numa sessão própria (o ``Estado`` guarda e reaproveita entre telas:
    ler e validar todas as notas do banco é a parte mais cara de cada consulta)."""
    with conectar(banco) as fabrica, fabrica() as sessao:
        return entradas(sessao, refs, fiscais, anterior)


# colunas soltas em vez dos objetos do ORM: o livro inteiro é lido de uma vez, e montar um objeto
# por operação custava mais que o resto da leitura. Valor em Decimal fica no texto gravado, e quem
# usa converte
_NOTAS = (
    select(
        NotaCorretagem.id, NotaCorretagem.numero, NotaCorretagem.data_pregao,
        NotaCorretagem.segmento, NotaCorretagem.custos_total, NotaCorretagem.irrf,
        NotaCorretagem.irrf_day_trade, NotaCorretagem.json_nota, NotaCorretagem.conta_id,
        Conta.titular_id, Corretora.nome.label("corretora"),
    )
    .join(Conta, NotaCorretagem.conta_id == Conta.id)
    .join(Corretora, Conta.corretora_id == Corretora.id)
    .order_by(NotaCorretagem.data_pregao, NotaCorretagem.id)
)  # fmt: skip
_OPERACOES = select(
    Operacao.nota_id, Operacao.id, Operacao.ordem, Operacao.ativo_id, Operacao.papel,
    Operacao.ticker_impresso, Operacao.mercado, Operacao.cv, Operacao.ativo_objeto,
    Operacao.prazo_termo_dias,
    type_coerce(Operacao.quantidade, Text).label("quantidade"),
    type_coerce(Operacao.preco, Text).label("preco"),
    type_coerce(Operacao.total, Text).label("total"),
).order_by(Operacao.nota_id, Operacao.ordem)  # fmt: skip
_LINHAS_TERMO = (
    select(
        MovimentacaoB3.titular_id, MovimentacaoB3.movimentacao, MovimentacaoB3.produto,
        MovimentacaoB3.codigo, MovimentacaoB3.instituicao, MovimentacaoB3.entrada,
        MovimentacaoB3.data, MovimentacaoB3.quantidade, MovimentacaoB3.preco,
    )
    .where(MovimentacaoB3.movimentacao.ilike("%termo%"))
    .order_by(MovimentacaoB3.id)
)  # fmt: skip
_PERIODO_B3 = select(
    MovimentacaoB3.titular_id, func.min(MovimentacaoB3.data), func.max(MovimentacaoB3.data)
).group_by(MovimentacaoB3.titular_id)


def _ler_linhas(sessao: Session, refs: Referencias, fiscais: ReferenciasFiscais) -> _Linhas:
    def tudo(consulta: Any) -> Sequence[_Linha]:
        return sessao.execute(consulta).all()

    historico = tudo(select(TickerHistorico.__table__).order_by(TickerHistorico.id))
    return _Linhas(
        notas=(tudo(_NOTAS), tudo(_OPERACOES), historico, tudo(_LINHAS_TERMO), tudo(_PERIODO_B3),
               tudo(select(LiquidacaoInformada.__table__).order_by(LiquidacaoInformada.id))),
        eventos=(
            tudo(select(EventoCorporativo.__table__).order_by(EventoCorporativo.id)),
            tudo(select(Conta.id, Conta.titular_id, Corretora.nome.label("corretora"))
                 .join(Corretora, Conta.corretora_id == Corretora.id).order_by(Conta.id)),
            historico,
        ),
        refs=refs, fiscais=fiscais,
    )  # fmt: skip


def entradas(
    sessao: Session, refs: Referencias, fiscais: ReferenciasFiscais,
    anterior: Entradas | None = None,
) -> Entradas:  # fmt: skip
    """``anterior``: a última leitura. Se as linhas de agora são iguais às dela, com as mesmas
    tabelas, ela vale inteira (com as passadas do motor); mudando só os eventos, valem as notas."""
    linhas = _ler_linhas(sessao, refs, fiscais)
    velhas = anterior.linhas if anterior is not None else None
    if velhas is not None and (velhas.refs is not refs or velhas.fiscais is not fiscais):
        velhas = None
    if anterior is not None and velhas is not None and velhas.notas == linhas.notas:
        if velhas.eventos == linhas.eventos:
            return anterior
        return Entradas(anterior[0], _eventos(sessao, linhas, refs, fiscais), linhas)
    return Entradas(_notas(sessao, linhas, refs, fiscais),
                    _eventos(sessao, linhas, refs, fiscais), linhas)  # fmt: skip


def _notas(
    sessao: Session, linhas: _Linhas, refs: Referencias, fiscais: ReferenciasFiscais
) -> list[NotaMotor]:
    tickers = Tickers(sessao)
    registros = linhas.notas[0]
    operacoes: dict[int, list[_Linha]] = {}
    for o in linhas.notas[1]:
        operacoes.setdefault(o.nota_id, []).append(o)
    termos = _termos(sessao, registros, operacoes, refs, fiscais, tickers, linhas.notas[5])
    notas: list[NotaMotor] = []
    for r in registros:
        nota = NotaExtraida.model_validate_json(r.json_nota)
        bovespa = r.segmento == "bovespa"
        notas.append(
            NotaMotor(
                id=r.id, titular=r.titular_id, conta=r.conta_id,
                corretora=r.corretora, numero=r.numero, data=r.data_pregao,
                custos=custos_dedutiveis(nota, r.custos_total, fiscais.parametros),
                irrf=r.irrf, irrf_day_trade=r.irrf_day_trade, tta=tarifa_transferencia(nota),
                operacoes=_nota_bovespa(r, operacoes.get(r.id, ()), nota, fiscais, tickers, refs,
                                        termos) if bovespa else (),
                ajustes=() if bovespa else _ajustes(nota, refs),
            )
        )  # fmt: skip
    return notas


def _eventos(
    sessao: Session, linhas: _Linhas, refs: Referencias, fiscais: ReferenciasFiscais
) -> list[Evento]:
    registros, donos, _ = linhas.eventos
    contas = {c.id: c for c in donos}
    tickers = Tickers(sessao)
    atual = codigo_atual(refs)
    eventos: list[Evento] = []
    for e in registros:
        ticker = tickers.ticker(e.ativo_id, e.data)
        destino = None if e.ativo_destino_id is None else tickers.ticker(e.ativo_destino_id,
                                                                         e.data)  # fmt: skip
        tipo = TipoEvento(e.tipo)
        tipo_ativo = _tipo_evento(fiscais, ticker)
        contrato = None
        if e.vencimento is not None and tipo_ativo is not TipoAtivo.OPCAO:
            contrato = contrato_futuro(ticker, e.data, refs)
            if contrato is None:
                raise ReferenciaError(f"contrato futuro {ticker} sem cadastro")
            tipo_ativo = TipoAtivo.FUTURO
        isencao = fiscais.pme.get(atual(ticker))
        no_lote = (isencao is not None and tipo in EVENTOS_DO_LOTE_PME
                   and isencao.compra_elegivel(e.data))  # fmt: skip
        eventos.append(
            Evento(
                id=e.id, data=e.data, titular=contas[e.conta_id].titular_id, conta=e.conta_id,
                corretora=contas[e.conta_id].corretora, ativo=e.ativo_id, ticker=ticker,
                tipo=tipo,
                tipo_ativo=tipo_ativo,
                cv=e.cv,
                quantidade=e.quantidade, valor=e.valor, conta_destino=e.conta_destino_id,
                corretora_destino=(None if e.conta_destino_id is None
                                   else contas[e.conta_destino_id].corretora),
                ativo_destino=e.ativo_destino_id, ticker_destino=destino,
                tipo_ativo_destino=None if destino is None else _tipo_evento(fiscais, destino),
                quantidade_destino=e.quantidade_destino,
                natureza=None if e.natureza is None else NaturezaEvento(e.natureza),
                percentual_custo=e.percentual_custo, observacao=e.observacao,
                valor_corrente=e.valor_corrente, vencimento=e.vencimento,
                objeto_tipo=(_objeto_tipo(ticker, refs, fiscais)
                             if tipo_ativo is TipoAtivo.OPCAO else None),
                vendas_no_limite=e.vendas_no_limite,
                grupo=None if contrato is None else _grupo_do_futuro(ticker, contrato),
                entrega_fisica=contrato is not None and contrato.liquidacao == "FISICA",
                conversoes=() if contrato is None else contrato.conversoes,
                pme_ate=isencao.vendas_ate if isencao and no_lote else None,
                pme_media_fim=isencao.media_fim if isencao and no_lote else None,
                aviso=_aviso_custodia_pme(ticker, e.data, isencao) if isencao
                and tipo is TipoEvento.CUSTODIA_INICIAL else "",
            )
        )  # fmt: skip
    return eventos


EVENTOS_DO_LOTE_PME = (TipoEvento.BONIFICACAO, TipoEvento.SUBSCRICAO, TipoEvento.CUSTODIA_INICIAL,
                       TipoEvento.OFERTA_PUBLICA)  # fmt: skip


def _aviso_custodia_pme(ticker: str, dia: date, isencao: IsencaoPME) -> str:
    """A custódia não traz a data de compra: dentro da janela presume isenção (critério do COIR
    de 08/11/2026, parecer do especialista); fora dela, não."""
    if dia > isencao.vendas_ate:
        return ""
    if isencao.compra_elegivel(dia):
        return (f"{dia}: custódia inicial de {ticker}: sem a data de compra, o COIR considerou que "
                f"as ações foram compradas a partir de {isencao.aquisicao_desde:%d/%m/%Y} e as "
                "tratou como isentas de PME (Lei 13.043/2014 art. 17). Ações compradas antes "
                f"dessa data não são isentas: lance essa parte como custódia em 31/12/"
                f"{isencao.aquisicao_desde.year - 1}")  # fmt: skip
    return (f"{dia}: custódia inicial de {ticker} tratada como tributada. Ações compradas entre "
            f"{isencao.aquisicao_desde:%d/%m/%Y} e {isencao.aquisicao_ate:%d/%m/%Y} são isentas de "
            f"PME até {isencao.vendas_ate:%d/%m/%Y}: lance essa parte como custódia numa data "
            "dentro desse período")  # fmt: skip


def _tipo_evento(fiscais: ReferenciasFiscais, ticker: str) -> TipoAtivo:
    if RE_SERIE_OPCAO.match(ticker):  # evento na série (ajuste da B3 após provento)
        return TipoAtivo.OPCAO
    return fiscais.tipos.tipo_ou_sem(ticker)


def carteira_banco(
    banco: Path, refs: Referencias, fiscais: ReferenciasFiscais, ate: date, visao: Visao,
    base: Entradas | None = None,
) -> tuple[list[PosicaoAtivo], dict[int, str]]:  # fmt: skip
    """Posições abertas no fim de `ate` na visão pedida, com o número de cada conta. Ativo
    isolado (pendência, ver ``apurar``) fica fora: a apuração é que lista e avisa. ``base``: as
    entradas já lidas (``ler_entradas``); sem ela, lidas aqui."""
    with conectar(banco) as fabrica, fabrica() as sessao:
        base = base if base is not None else entradas(sessao, refs, fiscais)
        contas = {c.id: c.numero for c in sessao.scalars(select(Conta))}
    return carteira(*base, fiscais.parametros, ate, visao, isolados=[],
                    passadas=base.passadas), contas  # fmt: skip


def termos_banco(
    banco: Path, refs: Referencias, fiscais: ReferenciasFiscais, ate: date,
    base: Entradas | None = None,
) -> list[TermoAberto]:  # fmt: skip
    """Compras a termo ainda não liquidadas no fim de `ate` (só para mostrar na Carteira)."""
    notas, _ = base if base is not None else ler_entradas(banco, refs, fiscais)
    return termos_em_aberto(notas, ate)


def carteiras_banco(
    banco: Path, refs: Referencias, fiscais: ReferenciasFiscais, datas: list[date], visao: Visao,
    base: Entradas | None = None,
) -> dict[date, list[PosicaoAtivo]]:  # fmt: skip
    """Posições em várias datas lendo o banco uma vez só e numa passada só do motor
    (conciliação com a B3)."""
    base = base if base is not None else ler_entradas(banco, refs, fiscais)
    return carteiras(*base, fiscais.parametros, datas, visao, isolados=[], passadas=base.passadas)


def movimentos_banco(
    banco: Path, refs: Referencias, fiscais: ReferenciasFiscais, ate: date, visao: Visao,
    base: Entradas | None = None,
) -> list[Movimento]:  # fmt: skip
    """Movimentos (com futuros) na visão pedida; a apuração usa só a por titular."""
    base = base if base is not None else ler_entradas(banco, refs, fiscais)
    return movimentar(
        *base, fiscais.parametros, ate, visao, isolados=[], passadas=base.passadas
    ) + movimentos_futuros(base[0], ate, eventos=base[1])


@auditoria.operacao("apuracao")
def apurar_banco(
    banco: Path, refs: Referencias, fiscais: ReferenciasFiscais, ate: date,
    saldos: Sequence[SaldoInicial] | None = None, base: Entradas | None = None,
) -> Apuracao:  # fmt: skip
    """`saldos`: prejuízos iniciais no lugar dos gravados no banco (comparação com um gabarito
    que começa num marco); None usa os do banco. ``base``: as entradas já lidas."""
    with conectar(banco) as fabrica, fabrica() as sessao:
        base = base if base is not None else entradas(sessao, refs, fiscais)
        custos = outros_custos.do_banco(sessao)
        if saldos is None:
            saldos = saldos_iniciais.do_banco(sessao)
    res = apurar(*base, fiscais.parametros, fiscais.calendario, ate, custos, saldos,
                 passadas=base.passadas)  # fmt: skip
    trilha.apuracao(res)
    return res


@dataclass(frozen=True)
class ParteDaRecompra:
    """Uma parte da recompra de venda a descoberto na memória de cálculo do mês: o mês da venda,
    a quantidade e o resultado da parte, a soma das vendas de ações desse mês (a que decide o
    limite) e se a parte saiu isenta na apuração."""

    data: date  # da recompra
    ticker: str
    mes_venda: date  # 1º dia do mês da venda a descoberto
    quantidade: Decimal
    resultado: Decimal
    # vendas de ações do mês da venda, todas as corretoras; None na posição vendida da custódia
    # inicial, em que vale o que o usuário informou
    vendas_do_mes: Decimal | None
    isento: bool


def partes_das_recompras(
    apuracao: Apuracao, titular: int, ano: int, mes: int, params: ParametrosFiscais
) -> list[ParteDaRecompra]:
    """As recompras de venda a descoberto do mês cujo limite de isenção vem de outro mês, parte a
    parte (o motor reparte; aqui só se junta o que a apuração já decidiu). Só as que contam na
    isenção (ações à vista): opção, FII e termo nunca são isentos. A recompra com venda no próprio
    mês fica de fora: o limite é o do mês, como no resto da memória."""

    comuns: dict[tuple[int, int], ResultadoCategoria] = {
        (x.ano, x.mes): r for x in apuracao.meses if x.titular == titular
        for r in x.categorias if r.categoria is Categoria.COMUM
    }  # fmt: skip

    def comum(a: int, m: int) -> ResultadoCategoria | None:
        return comuns.get((a, m))

    deste = comum(ano, mes)
    primeiro = date(ano, mes, 1)
    saida: list[ParteDaRecompra] = []
    for x in apuracao.movimentos:
        if (x.titular != titular or (x.data.year, x.data.month) != (ano, mes)
                or not conta_na_isencao(x, params)):  # fmt: skip
            continue
        partes = partes_da_recompra(x)
        if not partes or (len(partes) == 1 and partes[0].mes == primeiro):
            continue
        for p in partes:
            venda = comum(p.mes.year, p.mes.month)
            saida.append(ParteDaRecompra(
                data=x.data, ticker=x.ticker, mes_venda=p.mes, quantidade=p.quantidade,
                resultado=p.resultado,
                vendas_do_mes=(None if p.declarado is not None else
                               venda.vendas_limite if venda else ZERO),
                isento=deste is not None and parte_isenta(p, deste)))  # fmt: skip
    return saida
