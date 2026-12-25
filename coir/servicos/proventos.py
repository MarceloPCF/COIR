"""Proventos do titular a partir da movimentação da B3 gravada no banco (engine/proventos).

A data do crédito de cada JCP (o ano em que ele é declarado) vem da correção do usuário
(``credito_jcp``) ou, sem ela, do pacote público da B3: a mais tarde entre a aprovação e a data com
(``proventos_b3.csv``, casando empresa, data de pagamento e valor por ação; nos anos que ele não
alcança, ``proventos_historico_b3.csv``, casando empresa, classe, valor e data com). Sem nenhuma
das duas, o motor usa a alíquota retida para perceber o crédito no ano anterior (decisões do
usuário de 20 e 21/10/2026)."""

import logging
from collections.abc import Iterable, Mapping
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

from sqlalchemy import select

from coir import auditoria, fontes, referencias
from coir.db.modelos import (
    Conta,
    CreditoJcp,
    EventoCorporativo,
    MovimentacaoB3,
    OrigemReembolso,
    Titular,
)
from coir.db.modelos import FundoNaoIsento as FundoNaoIsentoBanco
from coir.db.sessao import conectar
from coir.domain.b3 import LinhaMovimentacao
from coir.domain.fiscal import TipoAtivo, TipoEvento
from coir.domain.parametros import ReferenciasFiscais, TiposAtivo
from coir.domain.proventos import (
    FundoNaoIsento,
    LinhaB3,
    MotivoNaoIsento,
    Provento,
    TipoProvento,
)
from coir.engine.proventos import JCP, REEMBOLSO, proventos
from coir.erros import ImportacaoError
from coir.servicos.apuracao import Tickers

log = logging.getLogger(__name__)
JCP_B3 = "JRS CAP PROPRIO"
TOLERANCIA_VALOR = Decimal("0.01")  # diferença relativa do valor por ação (arredondamento)


def linhas_banco(banco: Path, titular: int | None = None) -> list[LinhaB3]:
    # a tabela, e não o objeto do ORM: são milhares de linhas só para ler
    consulta = select(MovimentacaoB3.__table__).order_by(MovimentacaoB3.data, MovimentacaoB3.id)
    if titular is not None:
        consulta = consulta.where(MovimentacaoB3.titular_id == titular)
    with conectar(banco) as fabrica, fabrica() as s:
        creditos = select(CreditoJcp)
        if titular is not None:
            creditos = creditos.where(CreditoJcp.titular_id == titular)
        informados = {c.chave: c.data_credito for c in s.scalars(creditos)}
        origens = select(OrigemReembolso)
        if titular is not None:
            origens = origens.where(OrigemReembolso.titular_id == titular)
        reembolsos = {o.chave: o.origem for o in s.scalars(origens)}
        return [
            LinhaB3(
                id=m.id,
                titular=m.titular_id,
                chave=m.chave,
                linha=LinhaMovimentacao(
                    data=m.data,
                    entrada=m.entrada,
                    movimentacao=m.movimentacao,
                    produto=m.produto,
                    codigo=m.codigo,
                    instituicao=m.instituicao,
                    quantidade=m.quantidade,
                    preco=m.preco,
                    valor=m.valor,
                ),
                credito=informados.get(m.chave),
                credito_origem="informada" if m.chave in informados else "",
                reembolso_informado=reembolsos.get(m.chave, ""),
            )
            for m in s.execute(consulta)
        ]


def creditos_b3(
    linhas: Iterable[LinhaB3], publicos: Iterable[fontes.Provento],
    emissor_de: Mapping[str, str], avisos: list[str] | None = None,
    historico: Iterable[fontes.ProventoHistorico] = (), classe_de: Mapping[str, str] | None = None,
) -> list[LinhaB3]:  # fmt: skip
    """Completa a data do crédito dos JCP sem correção do usuário pela B3. O crédito é a mais tarde
    entre a aprovação e a data com: antes da data com o acionista não está definido e não há
    crédito individualizado (IN SRF 41/1998 art. 3º; IN RFB 1.700/2017 art. 75 §10; Lei
    6.404/1976 art. 205; critério do COIR de 21/10/2026). Casamento: mesma empresa e data de
    pagamento no pacote; havendo mais de um (ON e PN), o de valor por ação mais próximo do preço
    da movimentação, dentro de 1%. Sem pagamento no pacote (anos que ele não alcança), vale o
    ``historico`` (sem data de pagamento): mesma empresa e classe, valor por ação dentro de 1% e a
    data com mais recente antes do pagamento; empate com créditos diferentes fica sem crédito.
    Crédito depois do pagamento (dado público retificado) é ignorado, com aviso; a data informada
    pelo usuário antes da data com da B3 vale, com aviso (o informe da companhia prevalece)."""
    por_pagamento: dict[tuple[str, date], list[tuple[Decimal, date, date | None]]] = {}
    for r in publicos:
        if r.tipo == JCP_B3 and r.pagamento:
            pagamento, aprovado = date.fromisoformat(r.pagamento), date.fromisoformat(
                r.aprovado_em)  # fmt: skip
            data_com = date.fromisoformat(r.data_com) if r.data_com else None
            credito = max(aprovado, data_com or aprovado)
            if credito > pagamento:
                if avisos is not None:
                    avisos.append(f"pacote da B3: JCP de {r.emissor} pago em {pagamento} com "
                                  f"crédito em {credito}, ignorado")  # fmt: skip
                continue
            por_pagamento.setdefault((r.emissor, pagamento), []).append(
                (Decimal(r.valor), credito, data_com)
            )
    por_classe: dict[tuple[str, str], list[tuple[date, Decimal, date]]] = {}
    for r in historico:
        if r.tipo == JCP_B3:
            com = date.fromisoformat(r.data_com)
            por_classe.setdefault((r.emissor, r.classe), []).append(
                (com, Decimal(r.valor), max(com, date.fromisoformat(r.aprovado_em)))
            )
    saida: list[LinhaB3] = []
    for item in linhas:
        x = item.linha
        if x.movimentacao == JCP and x.entrada:
            emissor = emissor_de.get(x.codigo, x.codigo[:4])
            classe = (classe_de or {}).get(x.codigo, "")
            achado = _casar(x.data, x.preco, por_pagamento.get((emissor, x.data), []),
                            por_classe.get((emissor, classe), []))  # fmt: skip
            if achado is not None and item.credito is None:
                credito, _, origem = achado
                item = item.model_copy(update={"credito": credito, "credito_origem": origem})
            elif (avisos is not None and achado is not None and achado[1] and item.credito
                  and item.credito < achado[1]):  # fmt: skip
                avisos.append(f"JCP de {x.codigo} pago em {x.data:%d/%m/%Y}: crédito informado "
                              f"em {item.credito:%d/%m/%Y}, antes da data com "
                              f"{achado[1]:%d/%m/%Y} da B3 (confira o informe)")  # fmt: skip
        saida.append(item)
    return saida


def _casar(
    pagamento: date, preco: Decimal | None, do_pacote: list[tuple[Decimal, date, date | None]],
    do_historico: list[tuple[date, Decimal, date]],
) -> tuple[date, date | None, str] | None:  # fmt: skip
    """(crédito, data com, origem) do JCP pago em ``pagamento``: o pacote (pela data de
    pagamento) e, sem ele, o histórico; None sem casamento único."""
    candidatos = do_pacote
    if preco:
        candidatos = sorted((c for c in do_pacote if abs(c[0] - preco) <= TOLERANCIA_VALOR * preco),
                            key=lambda c: abs(c[0] - preco))[:1]  # fmt: skip
    if len({(c[1], c[2]) for c in candidatos}) == 1:
        return candidatos[0][1], candidatos[0][2], "B3"
    if candidatos or not preco:
        return None
    tolerancia = TOLERANCIA_VALOR * preco
    linhas = [(com, credito) for com, valor, credito in do_historico
              if com < pagamento and abs(valor - preco) <= tolerancia]  # fmt: skip
    if not linhas:
        return None
    # o JCP mensal repete o valor: o deste pagamento é o de data com mais recente antes dele
    ultima = max(com for com, _ in linhas)
    creditos = {credito for com, credito in linhas if com == ultima}
    if len(creditos) != 1:
        return None
    credito = creditos.pop()
    return (credito, ultima, "B3, histórico") if credito <= pagamento else None


def proventos_banco(
    banco: Path, fiscais: ReferenciasFiscais, titular: int | None = None,
    pasta_refs: Path | None = None,
) -> tuple[list[Provento], list[str]]:  # fmt: skip
    avisos: list[str] = []
    pasta = pasta_refs or referencias.pasta_efetiva(None)
    cadastro = fontes.instrumentos(pasta)
    emissor_de = {t: e for t, (e, _, _) in cadastro.items()}
    classe_de = {t: (s.split() or [""])[0] for t, (_, s, _) in cadastro.items()}
    publicos = fontes.proventos(pasta)
    linhas = creditos_b3(linhas_banco(banco, titular), publicos, emissor_de, avisos,
                         fontes.proventos_historicos(pasta), classe_de)  # fmt: skip
    fiagro = codigos_fiagro({i.linha.codigo for i in linhas}, pasta)
    lista = proventos(linhas, fiscais.tipos, fiscais.parametros, avisos, por_pagamento(publicos),
                      fundos_nao_isentos(banco, titular), fiagro)  # fmt: skip
    lista += dividendos_em_bens(banco, titular)
    return sorted(lista, key=lambda p: p.data), avisos


def codigos_fiagro(codigos: Iterable[str], pasta: Path) -> frozenset[str]:
    """Os códigos que o cadastro público dá como Fiagro (tipo FIAGRO do emissor), pelo mesmo
    caminho do cadastro da declaração (correção por ticker, senão o emissor do instrumento)."""
    instrumentos = fontes.instrumentos(pasta)
    emissores = fontes.emissores(pasta)
    por_ticker = fontes.correcoes_por_ticker(pasta)
    saida: set[str] = set()
    for codigo in codigos:
        emissor = instrumentos.get(codigo, (codigo[:4], "", ""))[0]
        tipo = (por_ticker.get(codigo) or emissores.get(emissor, ("", "", "")))[2]
        if tipo == "FIAGRO":
            saida.add(codigo)
    return frozenset(saida)


def dividendos_em_bens(banco: Path, titular: int | None = None) -> list[Provento]:
    """O dividendo pago em bens, lançado na tela Eventos, como rendimento isento da companhia que
    pagou (Lei 9.249/1995 art. 10; linha 09), pelo valor atribuído no aviso aos acionistas. Não
    vem na movimentação da B3 como dinheiro: sai do evento."""
    consulta = (
        select(EventoCorporativo)
        .join(Conta, EventoCorporativo.conta_id == Conta.id)
        .where(EventoCorporativo.tipo == TipoEvento.DIVIDENDO_EM_BENS.value)
        .order_by(EventoCorporativo.data, EventoCorporativo.id)
    )
    if titular is not None:
        consulta = consulta.where(Conta.titular_id == titular)
    with conectar(banco) as fabrica, fabrica() as s:
        tickers = Tickers(s)  # sem ticker vigente: ReferenciaError (falha alto, nunca "?")

        def ticker(ativo: int | None, dia: date) -> str:
            if ativo is None:
                raise ImportacaoError(f"dividendo em bens de {dia:%d/%m/%Y} sem o bem recebido")
            return tickers.ticker(ativo, dia)

        return [
            Provento(
                data=e.data, titular=e.conta.titular_id, codigo=ticker(e.ativo_id, e.data),
                empresa=ticker(e.ativo_id, e.data), instituicao=e.conta.corretora.nome,
                tipo=TipoProvento.DIVIDENDO, quantidade=e.quantidade_destino or Decimal(0),
                liquido=e.valor, bruto=e.valor, irrf=Decimal(0), aliquota=Decimal(0),
                ano_declaracao=e.data.year, origem=f"evento:{e.id}",
                observacao=f"dividendo pago em bens ({e.quantidade_destino} "
                           f"{ticker(e.ativo_destino_id, e.data)}): valor atribuído no aviso aos "
                           "acionistas; confira o informe da empresa",
            )
            for e in s.scalars(consulta)
        ]  # fmt: skip


TIPO_B3 = {JCP_B3: "JCP", "DIVIDENDO": "DIVIDENDO"}


def por_pagamento(
    publicos: Iterable[fontes.Provento],
) -> dict[tuple[str, date], list[tuple[str, Decimal]]]:
    """Proventos do pacote da B3 por (emissor, pagamento): a origem dos reembolsos de BTC."""
    saida: dict[tuple[str, date], list[tuple[str, Decimal]]] = {}
    for r in publicos:
        tipo = TIPO_B3.get(r.tipo)
        if tipo and r.pagamento:
            chave = (r.emissor, date.fromisoformat(r.pagamento))
            item = (tipo, Decimal(r.valor))
            if item not in saida.setdefault(chave, []):
                saida[chave].append(item)
    return saida


ORIGENS_REEMBOLSO = ("DIVIDENDO", "JCP")


def informar_origem_reembolso(banco: Path, chave: str, origem: str | None,
                              agora: datetime) -> None:  # fmt: skip
    """Grava (ou apaga, com None) a origem de um reembolso de BTC informada pelo usuário pelo
    informe da empresa ou extrato da corretora; prevalece sobre a identificada pelo valor."""
    if origem is not None and origem not in ORIGENS_REEMBOLSO:
        raise ImportacaoError(f"origem de reembolso inválida: {origem}")
    with conectar(banco) as fabrica, fabrica() as s, s.begin():
        linha = s.scalar(select(MovimentacaoB3).where(MovimentacaoB3.chave == chave))
        if linha is None:
            raise ImportacaoError("linha da movimentação não encontrada")
        if linha.movimentacao != REEMBOLSO:
            raise ImportacaoError("só o reembolso de BTC tem origem a informar")
        atual = s.scalar(select(OrigemReembolso).where(OrigemReembolso.chave == chave))
        if origem is None:
            if atual is not None:
                s.delete(atual)
        elif atual is None:
            s.add(OrigemReembolso(titular_id=linha.titular_id, chave=chave, origem=origem,
                                  registrado_em=agora))  # fmt: skip
        else:
            atual.origem, atual.registrado_em = origem, agora
    log.info("origem do reembolso de BTC de %s em %s %s pelo usuário: %s", linha.codigo,
             linha.data, "apagada" if origem is None else "informada", origem or "-")  # fmt: skip


def fundos_nao_isentos(banco: Path, titular: int | None = None) -> list[FundoNaoIsento]:
    """Os FII e Fiagro marcados pelo usuário como sem a isenção dos rendimentos, por período."""
    consulta = select(FundoNaoIsentoBanco).order_by(FundoNaoIsentoBanco.codigo,
                                                    FundoNaoIsentoBanco.desde)  # fmt: skip
    if titular is not None:
        consulta = consulta.where(FundoNaoIsentoBanco.titular_id == titular)
    with conectar(banco) as fabrica, fabrica() as s:
        return [FundoNaoIsento(titular=f.titular_id, codigo=f.codigo, desde=f.desde, ate=f.ate,
                               motivo=MotivoNaoIsento(f.motivo))
                for f in s.scalars(consulta)]  # fmt: skip


def marcar_fundo_nao_isento(
    banco: Path, tipos: TiposAtivo, titular: int, codigo: str, desde: date, ate: date | None,
    motivo: MotivoNaoIsento, agora: datetime,
) -> None:  # fmt: skip
    """Grava a marcação de um FII ou Fiagro sem a isenção dos rendimentos de ``desde`` a ``ate``
    (o usuário confere os requisitos da Lei 11.033/2004 art. 3º §1º no informe do fundo).
    Período que cruza outro do mesmo fundo: erro (apague ou ajuste o outro)."""
    codigo, motivo = codigo.strip().upper(), MotivoNaoIsento(motivo)
    if tipos.tipo_ou_sem(codigo) is not TipoAtivo.FII:
        raise ImportacaoError(f"{codigo} não é FII nem Fiagro nas tabelas do COIR")
    if ate is not None and ate < desde:
        raise ImportacaoError("o fim do período é antes do início")
    with conectar(banco) as fabrica, fabrica() as s, s.begin():
        if s.get(Titular, titular) is None:
            raise ImportacaoError("titular não encontrado")
        mesmo_fundo = (FundoNaoIsentoBanco.titular_id == titular,
                       FundoNaoIsentoBanco.codigo == codigo)  # fmt: skip
        for f in s.scalars(select(FundoNaoIsentoBanco).where(*mesmo_fundo)):
            if f.desde <= (ate or date.max) and desde <= (f.ate or date.max):
                fim = f"{f.ate:%d/%m/%Y}" if f.ate else "em aberto"
                raise ImportacaoError(f"{codigo} já está marcado de {f.desde:%d/%m/%Y} a {fim}: "
                                      "apague essa marcação antes")  # fmt: skip
        s.add(FundoNaoIsentoBanco(titular_id=titular, codigo=codigo, desde=desde, ate=ate,
                                  motivo=motivo.value, registrado_em=agora))  # fmt: skip
    auditoria.evento("proventos.fundo_nao_isento", titular=titular, ativo=codigo, desde=desde,
                     ate=ate, situacao="marcado", tipo=motivo.value)  # fmt: skip
    log.info("%s marcado sem isenção dos rendimentos de %s a %s", codigo, desde, ate or "-")


def apagar_fundo_nao_isento(banco: Path, titular: int, codigo: str, desde: date) -> None:
    with conectar(banco) as fabrica, fabrica() as s, s.begin():
        atual = s.scalar(select(FundoNaoIsentoBanco).where(
            FundoNaoIsentoBanco.titular_id == titular, FundoNaoIsentoBanco.codigo == codigo,
            FundoNaoIsentoBanco.desde == desde))  # fmt: skip
        if atual is None:
            raise ImportacaoError("marcação não encontrada")
        s.delete(atual)
    auditoria.evento("proventos.fundo_nao_isento", titular=titular, ativo=codigo, desde=desde,
                     situacao="apagado")  # fmt: skip
    log.info("marcação de %s sem isenção desde %s apagada", codigo, desde)


def informar_credito(banco: Path, chave: str, data_credito: date | None, agora: datetime) -> None:
    """Grava (ou apaga, com None) a data do crédito de um JCP informada pelo usuário."""
    informar_creditos(banco, [(chave, data_credito)], agora)


def informar_creditos(
    banco: Path, datas: Iterable[tuple[str, date | None]], agora: datetime
) -> None:
    """Várias datas de crédito numa transação só (as propostas pela DIRPF): erro em uma, nada é
    gravado."""
    with conectar(banco) as fabrica, fabrica() as s, s.begin():
        for chave, data_credito in datas:
            linha = s.scalar(select(MovimentacaoB3).where(MovimentacaoB3.chave == chave))
            if linha is None:
                raise ImportacaoError("linha da movimentação não encontrada")
            if linha.movimentacao != JCP:
                raise ImportacaoError("só o JCP tem data de crédito")
            if data_credito is not None and data_credito > linha.data:
                raise ImportacaoError("o crédito não pode ser depois do pagamento")
            atual = s.scalar(select(CreditoJcp).where(CreditoJcp.chave == chave))
            if data_credito is None:
                if atual is not None:
                    s.delete(atual)
            elif atual is None:
                s.add(CreditoJcp(titular_id=linha.titular_id, chave=chave,
                                 data_credito=data_credito, registrado_em=agora))  # fmt: skip
            else:
                atual.data_credito, atual.registrado_em = data_credito, agora
