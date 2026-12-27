# pyright: reportPrivateUsage=false, reportUnusedFunction=false
# (os nomes com _ são internos do pacote, usados entre os arquivos dele)
"""Termo: compras a termo em aberto, venda a termo na liquidação e os avisos da compra a termo sem
a liquidação na B3."""

from collections import defaultdict
from collections.abc import Iterable
from datetime import date, timedelta
from decimal import Decimal
from itertools import takewhile

from coir.domain.fiscal import (
    ZERO,
    Categoria,
    Grupo,
    Movimento,
    NotaMotor,
    OperacaoMotor,
    TermoAberto,
    TipoAtivo,
)
from coir.domain.formato import reais
from coir.engine.movimentos.livro import DATA_INFORMADA, Chave, Livro, _categoria, _de, _Op
from coir.engine.rateio import ratear
from coir.erros import MotorError


def termos_em_aberto(notas: Iterable[NotaMotor], ate: date) -> list[TermoAberto]:
    """Compras e vendas a termo feitas até `ate` e ainda não liquidadas no fim desse dia. Não
    mudam a carteira nem o PM (entram na liquidação, ver `carteira`): são só para mostrar. Na
    compra, o custo é o que entrará no PM: valor a termo + custos da nota rateados como em
    `_percorrer`; na venda, o valor da alienação: valor a termo - custos."""
    saida: list[TermoAberto] = []
    for nota in notas:
        if nota.data > ate or not nota.operacoes:
            continue
        custos = ratear(nota.custos, [o.total for o in nota.operacoes])
        for op, custo in zip(nota.operacoes, custos, strict=True):
            if (op.mercado != "TERMO" or op.liquidacao_termo is None
                    or op.liquidacao_termo <= ate):  # fmt: skip
                continue
            saida.append(
                TermoAberto(
                    titular=nota.titular, corretora=nota.corretora, conta=nota.conta,
                    nota=nota.id, ativo=op.ativo, ticker=op.ticker, tipo=op.tipo,
                    pregao=nota.data, liquidacao=op.liquidacao_termo, quantidade=op.quantidade,
                    custo=op.total + custo if op.cv == "C" else op.total - custo, cv=op.cv,
                )
            )  # fmt: skip
    return saida


_Contrato = list[tuple[NotaMotor, OperacaoMotor]]  # as linhas do mesmo contrato a termo


def _avisar_compras_a_termo(livro: Livro, compras: _Contrato, ate: date) -> None:
    """Compras a termo sem a liquidação na movimentação da B3 (o COIR usou o vencimento) em que a
    data muda o imposto: a venda que deixou a posição vendida no prazo do contrato e a posição que
    já estava vendida antes dele. Um aviso por contrato: as linhas da mesma corretora, ativo,
    pregão e vencimento entram juntas. O aviso do motor toma o lugar do que o serviço mandou."""
    contratos: dict[tuple[object, ...], _Contrato] = defaultdict(list)
    for nota, op in compras:
        contratos[(nota.titular, nota.corretora, op.ativo, nota.data, op.liquidacao_termo)].append(
            (nota, op)
        )
    for linhas in contratos.values():
        aviso = _termo_descoberto(livro, linhas) or _ja_vendida(livro, linhas, ate)
        if not aviso:
            continue
        for antigo in {o.aviso for _, o in linhas}.intersection(livro.avisos):
            livro.avisos.remove(antigo)
        if aviso not in livro.avisos:
            livro.avisos.append(aviso)


def _resultado_na_liquidacao(livro: Livro, linhas: _Contrato) -> Decimal:
    """O resultado que a liquidação do contrato realizou na data usada (a parte antecipada que a B3
    mostra tem a mesma origem e outra data)."""
    origens = {f"termo:{o.id}" for _, o in linhas}
    dia = linhas[0][1].liquidacao_termo
    na_data = [m for m in livro.movimentos if m.origem in origens and m.data == dia]
    return sum((m.resultado for m in na_data), ZERO)


def _termo_descoberto(livro: Livro, linhas: _Contrato) -> str:
    """Venda à vista do mesmo ativo, entre o pregão e a data usada, que deixou a posição vendida:
    sem ações em custódia, a entrega da venda exigiu a liquidação antecipada do termo ("por
    diferença", de 1 a 3 dias úteis depois do pedido), e o ganho e o custo são da data dela (IN
    RFB 1.585/2015 art. 59 §2º IV e art. 62 I). O COIR mantém a data usada (o vencimento) e dá um
    aviso mais forte que o do serviço (parecer do especialista de 17/11/2026, opção (a), escolhida
    pelo usuário em 18/11/2026: sem palpite da data). Só com o aviso do serviço, que olha as vendas
    das notas: a ordem da tela Simulação não pede para importar a movimentação da B3."""
    nota, op = linhas[0]
    assert op.liquidacao_termo is not None
    if not op.aviso:
        return ""
    venda = next((m for m in livro.movimentos
                  if (m.titular, m.ativo) == (nota.titular, op.ativo) and m.cv == "V"
                  and m.grupo is not Grupo.TERMO and m.quantidade_apos < 0
                  and nota.data <= m.data < op.liquidacao_termo), None)  # fmt: skip
    if venda is None:
        return ""
    dia = venda.data
    uteis = [dia + timedelta(days=n) for n in range(1, 8)
             if (dia + timedelta(days=n)).weekday() < 5][:3]  # fmt: skip
    meses = sorted({(d.year, d.month) for d in uteis})
    provavel = " ou ".join(f"{m:02d}/{a}" for a, m in meses)
    resultado = _resultado_na_liquidacao(livro, linhas)
    em_jogo = (
        f"o resultado de {reais(resultado)} que o COIR pôs em "
        f"{op.liquidacao_termo:%m/%Y} (e o imposto dele) provavelmente é de {provavel}"
        if resultado
        else f"o custo, o ganho e o imposto provavelmente são de {provavel}"
    )
    return (
        f"Termo: a venda de {op.ticker} em {dia:%d/%m/%Y} deixou a posição vendida "
        f"({venda.quantidade_apos.normalize():f}) antes da data usada para a compra a termo "
        f"de {nota.data:%d/%m/%Y} ({op.liquidacao_termo:%d/%m/%Y}, sem a liquidação na "
        "movimentação da B3). Sem ações em custódia, a entrega da venda exigiu a liquidação "
        f"antecipada do termo, de 1 a 3 dias úteis depois da venda: {em_jogo}, com DARF "
        "que vence antes (IN RFB 1.585/2015 art. 59 §2º IV e art. 62 I). Importe a "
        "movimentação da B3 que cobre o período do contrato ou informe a data da liquidação em "
        "Cadastros, aba Termo"
    )


def _fechou_vendida(m: Movimento) -> bool:
    """Compra (à vista, por exercício ou a termo) que fechou posição vendida, toda ou em parte. O
    day trade não mexe na posição, e o evento não é compra."""
    return (m.cv == "C" and m.categoria is not Categoria.DAY_TRADE
            and m.origem.startswith(("op:", "termo:"))
            and m.quantidade_apos - m.quantidade < 0)  # fmt: skip


def _efeito_da_data(livro: Livro, linhas: _Contrato, depois: Iterable[Movimento]) -> str:
    """O que a liquidação antecipada mudaria quando o contrato encontra a posição vendida, ou vazio
    se nada. ``depois``: os movimentos do ativo depois do pregão, na ordem do processamento."""
    nota, op = linhas[0]
    vencimento = op.liquidacao_termo
    assert vencimento is not None
    origens = {f"termo:{o.id}" for _, o in linhas}
    no_prazo = [m for m in depois if m.data <= vencimento]
    # só o que veio antes da liquidação na data usada (no mesmo dia, pode ser outro termo)
    antes = list(takewhile(lambda m: m.origem not in origens or m.data < vencimento, no_prazo))
    if any(_fechou_vendida(m) for m in antes if m.origem not in origens):
        return (
            "Houve outra compra antes da liquidação: se o contrato foi liquidado antes dela, foi "
            "ele que fechou a posição vendida, e podem mudar o resultado, a isenção e o mês do "
            "imposto (IN RFB 1.585/2015 arts. 56 §§3º e 5º, 59 §2º IV e 62)"
        )
    primeira = nota.data + timedelta(days=1)
    while primeira.weekday() >= 5:  # feriado não conta aqui: no máximo, um aviso a mais
        primeira += timedelta(days=1)
    fechou = any(_fechou_vendida(m) for m in no_prazo[len(antes) :] if m.origem in origens)
    if not fechou or (primeira.year, primeira.month) == (vencimento.year, vencimento.month):
        return ""
    return (
        "A liquidação fechou a posição vendida, e o resultado de "
        f"{reais(_resultado_na_liquidacao(livro, linhas))} ficou em {vencimento:%m/%Y}. Se o "
        "contrato foi liquidado antes, esse resultado e a DARF, se houver, podem ser de um mês "
        "anterior (IN RFB 1.585/2015 arts. 56 §§3º e 5º e 62)"
    )


def _ja_vendida(livro: Livro, linhas: _Contrato, ate: date) -> str:
    """Posição que já estava vendida no fim do pregão da compra a termo (a liquidação é, no mínimo,
    do dia útil seguinte). A data da liquidação decide o mês do resultado, se foi o contrato que
    fechou a posição, ou qual compra a fechou, se houve outra no prazo dele (IN RFB 1.585/2015
    arts. 56 §§3º e 5º e 62). Diferente de ``_termo_descoberto``, nada indica que o contrato foi
    antecipado (a posição pode estar coberta por aluguel): o texto só pede para conferir, sem mês
    provável. Sem outra compra, não avisa se todas as datas possíveis são do mesmo mês: nada
    mudaria (parecer do especialista e decisão do usuário de 16/12/2026)."""
    nota, op = linhas[0]
    vencimento = op.liquidacao_termo
    assert vencimento is not None
    if vencimento > ate or livro.fora(nota.titular, op.ativo, vencimento):
        return ""
    do_ativo = [m for m in livro.movimentos if (m.titular, m.ativo) == (nota.titular, op.ativo)]
    posicao = next((m.quantidade_apos for m in reversed(do_ativo) if m.data <= nota.data), ZERO)
    if posicao >= 0:
        return ""
    efeito = _efeito_da_data(livro, linhas, [m for m in do_ativo if nota.data < m.data])
    if not efeito:
        return ""
    if op.aviso:  # o serviço já disse a data usada e o que conferir
        return (
            f"{op.aviso.rstrip('.')}. A posição já estava vendida ({posicao.normalize():f}) no fim "
            f"do pregão da compra a termo. {efeito}"
        )
    return (
        f"Termo: a posição de {op.ticker} já estava vendida ({posicao.normalize():f}) no fim do "
        f"pregão da compra a termo de {nota.data:%d/%m/%Y} ({nota.corretora}), e o COIR usou o "
        f"vencimento, {vencimento:%d/%m/%Y}, como data de liquidação. {efeito}. Confira no extrato "
        "da corretora: importe a movimentação da B3 que cobre o período do contrato ou informe a "
        "data da liquidação em Cadastros, aba Termo"
    )


def _venda_a_termo(livro: Livro, dia: date, chave: Chave, t: _Op) -> None:
    """Liquidação da venda a termo, no vencimento do contrato: é quando a alienação se dá (IN RFB
    1.585/2015 art. 59 §2º IV). Ganho = preço a termo x quantidade, menos os custos da nota da
    venda, menos o custo médio da posição, já com as compras a termo que liquidam neste dia (art.
    62 II, vendedor descoberto, e III, vendedor coberto; art. 58): as compras feitas entre o
    contrato e a liquidação entram no custo médio. Linha "Mercado a termo" da ficha, 15%, nunca
    isento (art. 59 §2º IV); o valor bruto entra na soma do limite de R$ 20 mil do mês da
    liquidação, como no exercício e no day trade (leitura literal do art. 59 I). Sem ações para
    entregar, ou com lote isento de PME, o motor para: nada de palpite (parecer do especialista de
    13/11/2026)."""
    op, pos = t.op, livro.posicoes[chave]
    onde = f"venda a termo de {op.ticker} (nota {t.nota.numero} de {t.nota.data:%d/%m/%Y})"
    if pos.quantidade < op.quantidade:
        raise MotorError(
            f"{onde}: faltam ações para entregar na liquidação do termo em {dia:%d/%m/%Y} "
            f"(contrato de {op.quantidade}, posição de {pos.quantidade}). Confira se falta uma "
            "nota de compra ou um evento, ou se o contrato foi liquidado antes do vencimento"
        )
    if pos.isento_em(dia):  # sem norma para a isenção de PME na entrega do termo e sem caso real
        raise MotorError(f"{onde}: lote isento de PME dentro do prazo da isenção")
    baixa = pos.vender(op.quantidade, t.valor)
    lote = livro.termo_hoje.get(chave)
    if lote is not None and lote.quantidade > pos.quantidade:
        # ações de uma compra a termo liquidada hoje foram entregues: saem do lote do dia
        lote.baixar_sem_resultado(lote.quantidade - pos.quantidade)
    acao = op.tipo in (TipoAtivo.ACAO, TipoAtivo.UNIT)
    livro.registrar(
        chave, dia, f"termo:{op.id}",
        "venda a termo liquidada: preço a termo - custos da venda - custo médio do dia da "
        "liquidação (IN 1.585 art. 62 II e III); nunca isento (art. 59 §2º IV)"
        + (DATA_INFORMADA if op.informada else ""),
        de=_de(t), categoria=_categoria(op.tipo, day_trade=False), cv="V",
        quantidade=op.quantidade, valor=t.valor, custos=t.custos, baixa=baixa,
        venda_acao=op.total if acao else ZERO, isentavel=False,
        grupo=Grupo.TERMO,
    )  # fmt: skip
