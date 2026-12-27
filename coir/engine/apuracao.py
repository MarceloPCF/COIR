"""Apuração mensal por titular: categorias, isenção, compensação, IRRF e DARF.

Fontes (alíquotas e limites vêm de data/parametros_fiscais.csv, com a fonte de cada um):
- Alíquotas: 15% comum (Lei 11.033/2004 art. 2º II), 20% day trade e 20% FII (IN RFB
  1.585/2015, arts. 56 a 65).
- Isenção: ganho líquido em ações no mercado à vista quando as alienações do mês somam até
  R$ 20 mil (Lei 11.033/2004 art. 3º I). A soma conta toda venda de ação, inclusive em day trade,
  exercício e termo (IN RFB 1.585/2015 art. 59 I), mas o ganho destes nunca é isento (§2º I e IV);
  units, ETF, BDR, FII, opções e futuros ficam fora da soma e da isenção.
- Prejuízo: compensa só na mesma categoria, sem prazo (IN RFB 1.585/2015); prejuízo de mês isento
  compensa se `prejuizo_mes_isento_compensavel` (Lei 8.981/1995 art. 72 §4º).
- IRRF (0,005% e 1%): deduz do imposto do mês; o saldo passa aos meses seguintes do ano; o de
  dezembro vai para a declaração anual (IN RFB 1.585/2015; critério do COIR). A DARF usa um
  saldo único; as fichas do programa IRPF recebem o IRRF que cada uma consumiu (`fichas.py`).
- DARF 6015: abaixo de R$ 10 acumula, inclusive para o ano seguinte (Lei 9.430/1996 art. 68
  §1º); vence no último dia útil do mês seguinte (RIR/2018 art. 915).
"""

from collections import defaultdict
from collections.abc import Iterable, Sequence
from datetime import date
from decimal import ROUND_DOWN, ROUND_HALF_UP, Decimal

from coir.domain.fiscal import (
    CENTAVO,
    ZERO,
    Apuracao,
    AtivoIsolado,
    Categoria,
    Evento,
    FichaMes,
    Grupo,
    IrrfAnual,
    MesApurado,
    Movimento,
    NotaMotor,
    OutroCusto,
    ResultadoCategoria,
    SaldoInicial,
    TipoAtivo,
    TipoEvento,
    TributacaoExclusiva,
)
from coir.domain.formato import reais
from coir.domain.parametros import Calendario, ParametrosFiscais
from coir.engine.calendario import fim_do_mes, vencimento_darf
from coir.engine.fichas import Retido, SaldoPorFicha, irrf_retido
from coir.engine.futuros import movimentos_futuros
from coir.engine.movimentos import Passadas, movimentar
from coir.erros import MotorError

# fora da apuração mensal, do limite e da compensação: ETF de renda fixa (tributação exclusiva na
# fonte, Lei 13.043/2014 art. 2º) e FI-Infra e FIP-IE (alíquota zero para pessoa física, Lei
# 12.431/2011 art. 3º e Lei 11.478/2007 art. 2º; IN RFB 1.585/2015 art. 64 só compensa as perdas
# dos arts. 27, 58 e 60 a 62)
FORA_DA_APURACAO = frozenset({TipoAtivo.ETF_RF, TipoAtivo.FUNDO_INFRA})

DOZE_CASAS = Decimal("1E-12")

ALIQUOTAS = {
    Categoria.COMUM: "aliquota_comum",
    Categoria.DAY_TRADE: "aliquota_day_trade",
    Categoria.FII: "aliquota_fii",
}


def centavos(valor: Decimal) -> Decimal:
    """Meio centavo para cima. Antes, 12 casas: o PM em dízima deixa -403,355 como
    -403,35499999..., e o arredondamento direto perderia o centavo."""
    return valor.quantize(DOZE_CASAS, rounding=ROUND_HALF_UP).quantize(
        CENTAVO, rounding=ROUND_HALF_UP
    )


def truncar(valor: Decimal) -> Decimal:
    return valor.quantize(CENTAVO, rounding=ROUND_DOWN)


def _meses(inicio: date, fim: date) -> list[tuple[int, int]]:
    meses: list[tuple[int, int]] = []
    ano, mes = inicio.year, inicio.month
    while (ano, mes) <= (fim.year, fim.month):
        meses.append((ano, mes))
        ano, mes = (ano + 1, 1) if mes == 12 else (ano, mes + 1)
    return meses


def apurar(
    notas: Sequence[NotaMotor],
    eventos: Sequence[Evento],
    parametros: ParametrosFiscais,
    calendario: Calendario,
    ate: date,
    outros_custos: Sequence[OutroCusto] = (),
    saldos_iniciais: Sequence[SaldoInicial] = (),
    passadas: Passadas | None = None,
) -> Apuracao:
    """Apuração de todos os titulares, mês a mês, até o mês de `ate` (visão por titular). Um
    ativo que o motor não consegue apurar (ex.: falta um evento) fica isolado e os meses que ele
    afeta saem marcados como provisórios; o resto segue."""
    avisos: dict[int, list[str]] = defaultdict(list)
    isolados: list[AtivoIsolado] = []
    movimentos: list[Movimento] = []
    for titular in sorted({n.titular for n in notas} | {e.titular for e in eventos}):
        # um titular por vez: cada aviso fica com o dono, e nada de um interfere no outro
        do_titular = [n for n in notas if n.titular == titular]
        aviso = avisos[titular]
        movimentos += movimentar(do_titular, [e for e in eventos if e.titular == titular],
                                 parametros, ate, avisos=aviso, isolados=isolados,
                                 passadas=passadas)  # fmt: skip
        do_cpf = [e for e in eventos if e.titular == titular]
        movimentos += movimentos_futuros(do_titular, ate, aviso, eventos=do_cpf)
    isolados.sort(key=lambda i: i.desde)
    movimentos += [m for c in outros_custos if (m := _outro_custo(c)).data <= ate]
    movimentos.sort(key=lambda m: m.data)
    por_mes: dict[tuple[int, int, int], list[Movimento]] = defaultdict(list)
    exclusiva: list[TributacaoExclusiva] = []
    pme: dict[tuple[int, int, int], Decimal] = defaultdict(lambda: ZERO)
    for m in movimentos:
        if m.tipo in FORA_DA_APURACAO:
            if m.origem.startswith("op:") and (m.cv == "V" or m.resultado):
                exclusiva.append(_exclusiva(m))
            continue
        if m.isento_pme:
            pme[(m.titular, m.data.year, m.data.month)] += m.resultado
            continue
        por_mes[(m.titular, m.data.year, m.data.month)].append(m)
    irrf = irrf_retido([n for n in notas if n.data <= ate], movimentos)
    inicio: dict[int, date] = {}
    for n in notas:
        if n.data <= ate:
            inicio[n.titular] = min(inicio.get(n.titular, n.data), n.data)
    for e in eventos:
        if e.data <= ate:
            inicio[e.titular] = min(inicio.get(e.titular, e.data), e.data)
    meses: list[MesApurado] = []
    anuais: list[IrrfAnual] = []
    for titular in sorted(inicio):
        m, a = _apurar_titular(titular, _meses(inicio[titular], ate), por_mes, irrf, pme,
                               parametros, calendario, avisos[titular],
                               saldos_iniciais)  # fmt: skip
        meses += m
        anuais += a
    meses = [_marcar(m, isolados) for m in meses]
    for titular, texto in _limite_pelo_sem_tipo(movimentos, meses, parametros):
        avisos[titular].append(texto)
    for titular, texto in _limite_pelo_day_trade(meses, parametros):
        avisos[titular].append(texto)
    for titular, texto in _bonificacao_lei_15270(movimentos, parametros):
        avisos[titular].append(texto)
    for i in isolados:
        quando = ", ".join(f"{mes:02d}/{ano}" for ano, mes in i.meses) or "nenhum mês"
        avisos[i.titular].append(
            f"{i.desde}: {i.ticker} ficou fora do cálculo a partir desta data ({i.motivo}). "
            f"Meses incompletos: {quando}. Em geral falta um evento: resolva na tela Eventos."
        )
    return Apuracao(movimentos=tuple(movimentos), meses=tuple(meses), exclusiva=tuple(exclusiva),
                    irrf_anual=tuple(anuais),
                    avisos_titular=tuple((t, a) for t in sorted(avisos) for a in avisos[t]),
                    isolados=tuple(isolados))  # fmt: skip


def _marcar(m: MesApurado, isolados: Sequence[AtivoIsolado]) -> MesApurado:
    """Incompleto: o mês tem operação do ativo isolado fora do cálculo. Dependente: o ativo foi
    isolado num mês anterior e esta categoria tem resultado, imposto ou prejuízo a compensar
    neste mês, que podem mudar com o resultado que faltou (critério do COIR de 03/11/2026,
    parecer do especialista: prejuízo e IRRF passam aos meses seguintes)."""
    incompletos: list[str] = []
    dependentes: list[str] = []
    for i in isolados:
        if i.titular != m.titular or not i.meses:
            continue
        if (m.ano, m.mes) in i.meses:
            incompletos.append(i.ticker)
            continue
        cats = ({Categoria.FII} if i.categoria is Categoria.FII
                else {Categoria.COMUM, Categoria.DAY_TRADE})  # fmt: skip
        if (m.ano, m.mes) > min(i.meses) and any(
            r.resultado or r.imposto or r.prejuizo_anterior
            for r in m.categorias if r.categoria in cats
        ):  # fmt: skip
            dependentes.append(i.ticker)
    if not incompletos and not dependentes:
        return m
    return m.model_copy(update={"incompletos": tuple(sorted(set(incompletos))),
                                "dependentes": tuple(sorted(set(dependentes)))})  # fmt: skip


def _limite_pelo_sem_tipo(
    movimentos: Sequence[Movimento], meses: Sequence[MesApurado], params: ParametrosFiscais
) -> list[tuple[int, str]]:
    """Meses em que a venda de ativo sem tipo, somada como venda de ação, fez as vendas do mês
    passarem do limite de isenção: se o ativo não for ação, o ganho de ações seria isento."""
    sem: dict[tuple[int, int, int], Decimal] = defaultdict(lambda: ZERO)
    tickers: dict[tuple[int, int, int], set[str]] = defaultdict(set)
    for m in movimentos:
        if m.tipo is TipoAtivo.SEM_TIPO and m.venda_acao_a_vista:
            chave = (m.titular, m.data.year, m.data.month)
            sem[chave] += m.venda_acao_a_vista
            tickers[chave].add(m.ticker)
    saida: list[tuple[int, str]] = []
    for mes in meses:
        chave = (mes.titular, mes.ano, mes.mes)
        if chave not in sem:
            continue
        comum = next(r for r in mes.categorias if r.categoria is Categoria.COMUM)
        limite = params.decimal("limite_isencao_acoes", fim_do_mes(mes.ano, mes.mes))
        if comum.vendas_limite - sem[chave] <= limite < comum.vendas_limite:
            nomes = ", ".join(sorted(tickers[chave]))
            saida.append((mes.titular, (
                f"{mes.mes:02d}/{mes.ano}: a venda de {nomes}, sem tipo de ativo nas tabelas, foi "
                f"somada às vendas de ações e fez o mês passar do limite de isenção de "
                f"{reais(limite)}. Se não for ação, o ganho com ações deste mês seria isento: "
                "atualize as tabelas na tela Atualizações ou mande a nota pela tela Suporte"
            )))  # fmt: skip
    return saida


def _bonificacao_lei_15270(
    movimentos: Sequence[Movimento], params: ParametrosFiscais
) -> list[tuple[int, str]]:
    """Bonificação em ações com valor atribuído, no período da Lei 15.270/2025: a bonificação feita
    com lucros é emprego de lucros e conta no limite mensal de dividendos da mesma empresa (P&R
    Altas Rendas, perguntas 12 a 14). O COIR não sabe se a bonificação veio de lucros ou de
    reservas de capital, então só avisa (critério do COIR de 10/11/2026, leitura conservadora)."""
    saida: list[tuple[int, str]] = []
    for m in movimentos:
        if m.evento is not TipoEvento.BONIFICACAO or m.valor <= 0:
            continue
        nome = "dividendos_limite_mensal_mesma_pj"
        vigentes = [p for p in params.parametros if p.nome == nome and p.vigente(m.data)]
        if len(vigentes) != 1:
            continue
        limite = Decimal(vigentes[0].valor)
        saida.append((m.titular, (
            f"{m.data:%m/%Y}: bonificação de {m.ticker} com valor atribuído de {reais(m.valor)}. "
            "Se foi feita com lucros, conta com os dividendos da mesma empresa no mês para o "
            f"limite de {reais(limite)} da Lei 15.270/2025 (P&R Altas Rendas, perguntas 12 a "
            "14); confira no aviso da companhia"
        )))  # fmt: skip
    return saida


def _limite_pelo_day_trade(
    meses: Sequence[MesApurado], params: ParametrosFiscais
) -> list[tuple[int, str]]:
    """Meses em que a venda de ações em day trade, somada às vendas comuns (parâmetro
    day_trade_na_soma_limite, ligado por padrão), fez o mês passar do limite de isenção: o aviso
    explica por que o ganho comum foi tributado. Sem ganho comum à vista no mês, nada a avisar."""
    saida: list[tuple[int, str]] = []
    for mes in meses:
        comum = next(r for r in mes.categorias if r.categoria is Categoria.COMUM)
        limite = params.decimal("limite_isencao_acoes", fim_do_mes(mes.ano, mes.mes))
        ganho_a_vista = comum.por_grupo.get(Grupo.A_VISTA, ZERO)
        # sem ganho comum à vista (mês só de day trade, ou com perda) não há isenção perdida
        if comum.vendas_acoes <= limite < comum.vendas_limite and ganho_a_vista > 0:
            dt = comum.vendas_limite - comum.vendas_acoes
            saida.append((mes.titular, (
                f"{mes.mes:02d}/{mes.ano}: as vendas de ações em day trade ({reais(dt)}) entram "
                f"na soma do limite de isenção de {reais(limite)} e fizeram o mês passar dele "
                "(Lei 11.033/2004 art. 3º I; IN RFB 1.585/2015 art. 59 I): o ganho de ações "
                "em operações comuns do mês, se houver, não é isento"
            )))  # fmt: skip
    return saida


def _exclusiva(m: Movimento) -> TributacaoExclusiva:
    return TributacaoExclusiva(data=m.data, titular=m.titular, ativo=m.ativo or 0, ticker=m.ticker,
                               quantidade=m.quantidade, alienacao=m.valor, custo=m.custo_baixa,
                               resultado=m.resultado, tipo=m.tipo)  # fmt: skip


def _outro_custo(c: OutroCusto) -> Movimento:
    """Outro custo dedutível do mês como movimento (regra 12: aparece na memória do mês)."""
    if c.categoria is Categoria.FII or c.valor < 0:
        raise MotorError(f"outro custo {c.id}: categoria {c.categoria} ou valor {c.valor} inválido")
    return Movimento(
        data=fim_do_mes(c.ano, c.mes), titular=c.titular, conta=None, corretora=None, ativo=None,
        ticker="", origem=f"custo:{c.id}",
        regra="outros custos dedutíveis lançados pelo usuário: reduzem primeiro o ganho isento do "
        "mês e depois o resultado"
        + (f" ({c.descricao})" if c.descricao else ""),
        categoria=c.categoria, grupo=Grupo.A_VISTA, tipo=TipoAtivo.ACAO, cv=None,
        quantidade=ZERO, valor=ZERO, custos=c.valor, resultado=-c.valor,
        quantidade_apos=ZERO, custo_apos=ZERO,
    )  # fmt: skip


def _apurar_titular(
    titular: int,
    meses: Iterable[tuple[int, int]],
    por_mes: dict[tuple[int, int, int], list[Movimento]],
    irrf: dict[tuple[int, int, int], Retido],
    pme: dict[tuple[int, int, int], Decimal],
    params: ParametrosFiscais,
    cal: Calendario,
    avisos: list[str],
    saldos_iniciais: Sequence[SaldoInicial] = (),
) -> tuple[list[MesApurado], list[IrrfAnual]]:
    prejuizo = {c: ZERO for c in Categoria}
    # saldo inicial: substitui o prejuízo acumulado no primeiro mês apurado depois do 31/12 dele
    iniciais = sorted((s for s in saldos_iniciais if s.titular == titular), key=lambda s: s.ano)
    vendas_mes: dict[tuple[int, int], Decimal] = defaultdict(lambda: ZERO)  # decide o limite
    comuns_mes: dict[tuple[int, int], Decimal] = defaultdict(lambda: ZERO)  # só operações comuns
    for (t, ano, mes), movs in por_mes.items():
        if t == titular:
            vendas_mes[(ano, mes)] = sum((_vendas_no_limite(m, params) for m in movs), ZERO)
            comuns_mes[(ano, mes)] = sum((_vendas_no_limite(m, params) for m in movs
                                          if m.categoria is Categoria.COMUM), ZERO)  # fmt: skip
    saldo = SaldoPorFicha()
    acumulado_darf = ZERO
    irrf_ano = Retido()
    saida: list[MesApurado] = []
    anuais: list[IrrfAnual] = []
    pagos: set[tuple[int, int]] = set()  # meses cuja DARF foi paga (no mês ou acumulada depois)
    pendentes: list[tuple[int, int]] = []
    anos: dict[int, tuple[SaldoPorFicha, list[MesApurado]]] = {}
    for ano, mes in meses:
        while iniciais and (ano, mes) > (iniciais[0].ano, 12):
            inicial = iniciais.pop(0)
            prejuizo = {c: -inicial.de(c) for c in Categoria}
            # o imposto abaixo do mínimo da DARF acumula também para o ano seguinte (Lei 9.430/1996
            # art. 68 §1º): vem do saldo inicial, informado pelo usuário
            acumulado_darf = inicial.darf_acumulado
        dia = fim_do_mes(ano, mes)
        movs = por_mes.get((titular, ano, mes), [])
        categorias: list[ResultadoCategoria] = []
        for cat in Categoria:
            r = _categoria(cat, [m for m in movs if m.categoria is cat], prejuizo[cat], params, dia,
                           vendas_mes, comuns_mes)  # fmt: skip
            prejuizo[cat] = r.prejuizo_a_compensar
            categorias.append(r)
        imposto = sum((r.imposto for r in categorias), ZERO)
        fii = next(r.imposto for r in categorias if r.categoria is Categoria.FII)
        if mes == 1 or ano not in anos:
            saldo, irrf_ano = SaldoPorFicha(), Retido()
            anos[ano] = (saldo, [])
        saldo_anterior, saldo_dt_anterior = saldo.saldo, saldo.saldo_day_trade
        retido = irrf.get((titular, ano, mes), Retido())
        irrf_ano += retido
        saldo.reter(mes, retido)
        # o IRRF de day trade é consumido primeiro pela ficha de comuns: o saldo dele não vai para
        # a declaração anual (só restituição), o de 0,005% vai (critério do COIR, 15/10/2026)
        deduzido = saldo.deduzir(mes, imposto - fii, fii,
                                 params.booleano("irrf_day_trade_abate_fii", dia))  # fmt: skip
        devido = imposto - deduzido
        total = devido + acumulado_darf
        pendentes.append((ano, mes))
        if total >= params.decimal("darf_minimo", dia):
            darf, novo_acumulado, venc = total, ZERO, vencimento_darf(ano, mes, cal)
            pagos.update(pendentes)
            pendentes = []
        else:
            darf, novo_acumulado, venc = ZERO, total, None
        liquido_pme = centavos(pme.get((titular, ano, mes), ZERO))
        apurado = MesApurado(
            titular=titular, ano=ano, mes=mes, categorias=tuple(categorias), imposto=imposto,
            irrf_mes=retido.day_trade + retido.lei, irrf_saldo_anterior=saldo_anterior,
            irrf_deduzido=deduzido, irrf_saldo=saldo.saldo, imposto_devido=devido,
            darf_acumulado_anterior=acumulado_darf, darf=darf,
            darf_acumulado=novo_acumulado, vencimento=venc,
            isento_pme=max(liquido_pme, ZERO), perda_pme=min(liquido_pme, ZERO),
            irrf_mes_day_trade=retido.day_trade, irrf_saldo_day_trade_anterior=saldo_dt_anterior,
            irrf_saldo_day_trade=saldo.saldo_day_trade,
        )  # fmt: skip
        saida.append(apurado)
        anos[ano][1].append(apurado)
        acumulado_darf = novo_acumulado
        if mes == 12:
            anuais.append(IrrfAnual(titular=titular, ano=ano, saldo=saldo.saldo,
                                    saldo_comum=saldo.saldo - saldo.saldo_day_trade,
                                    saldo_day_trade=saldo.saldo_day_trade,
                                    comum=irrf_ano.lei, day_trade=irrf_ano.day_trade))  # fmt: skip
    fichas: dict[tuple[int, int], tuple[FichaMes, ...]] = {}
    for ano, (s, ms) in anos.items():
        do_ano = s.fichas(ms, {m for a, m in pagos if a == ano}, avisos)
        fichas.update({(ano, mes): f for mes, f in do_ano.items()})
    saida = [m.model_copy(update={"fichas": fichas[(m.ano, m.mes)]}) for m in saida]
    anuais = [
        a.model_copy(update={"saldo_comum_fichas": {
            f.ficha: f.irrf_a_compensar for f in fichas[(a.ano, 12)]}})
        for a in anuais
    ]  # fmt: skip
    return saida, anuais


def conta_na_isencao(m: Movimento, params: ParametrosFiscais) -> bool:
    """O resultado do movimento pode ser isento (se o mês ficar no limite)? Ação no mercado à
    vista, fora do exercício; units só com o parâmetro ``units_na_isencao``."""
    return m.isentavel and (m.tipo is not TipoAtivo.UNIT
                            or params.booleano("units_na_isencao", m.data))  # fmt: skip


def _vendas_no_limite(m: Movimento, params: ParametrosFiscais) -> Decimal:
    """Valor bruto que entra na soma do limite de R$ 20 mil (units só com o parâmetro; a venda
    em day trade traz valor com o parâmetro ``day_trade_na_soma_limite``, ligado por padrão)."""
    if m.categoria not in (Categoria.COMUM, Categoria.DAY_TRADE):
        return ZERO
    if m.tipo is TipoAtivo.UNIT and not params.booleano("units_na_isencao", m.data):
        return ZERO
    return m.venda_acao_a_vista


def _categoria(
    cat: Categoria,
    movs: Sequence[Movimento],
    prejuizo_anterior: Decimal,
    params: ParametrosFiscais,
    dia: date,
    vendas_mes: dict[tuple[int, int], Decimal],
    comuns_mes: dict[tuple[int, int], Decimal],
) -> ResultadoCategoria:
    por_grupo = {g: ZERO for g in Grupo}
    for m in movs:
        por_grupo[m.grupo] += m.resultado
    total = sum(por_grupo.values(), ZERO)
    vendas = no_limite = ZERO
    isento = ZERO
    isentos: list[date] = []
    custodia_isenta = False
    if cat is Categoria.COMUM:
        vendas = comuns_mes.get((dia.year, dia.month), ZERO)
        no_limite = vendas_mes.get((dia.year, dia.month), ZERO)
        # resultado isentável por mês de referência do limite (o da venda, na venda a descoberto)
        por_ref: dict[tuple[int, int], Decimal] = defaultdict(lambda: ZERO)
        da_custodia = ZERO  # posição vendida da custódia inicial que o usuário pôs no limite
        for m in movs:
            if conta_na_isencao(m, params):
                if m.limites:  # vendas a descoberto de meses diferentes: cada mês a sua parte
                    for parte in m.limites:
                        if parte.declarado is None:
                            por_ref[(parte.mes.year, parte.mes.month)] += parte.resultado
                        elif parte.declarado:
                            da_custodia += parte.resultado
                    continue
                ref = m.mes_limite or m.data
                por_ref[(ref.year, ref.month)] += m.resultado
        compensa = params.booleano("prejuizo_mes_isento_compensavel", dia)
        for (ano, mes), isentavel in por_ref.items():
            limite = params.decimal("limite_isencao_acoes", fim_do_mes(ano, mes))
            if vendas_mes.get((ano, mes), ZERO) <= limite and (isentavel > 0 or not compensa):
                isento += isentavel
                isentos.append(date(ano, mes, 1))
                por_grupo[Grupo.A_VISTA] -= isentavel
                total -= isentavel
        if da_custodia > 0 or (da_custodia and not compensa):
            custodia_isenta = True
            isento += da_custodia
            por_grupo[Grupo.A_VISTA] -= da_custodia
            total -= da_custodia
        # custo lançado à mão em mês de ganho isento: reduz o isento antes de reduzir o tributável,
        # senão o ganho ficaria isento e o custo ainda viraria prejuízo (decisão de 08/11/2026)
        custos = sum((-m.resultado for m in movs if m.origem.startswith("custo:")), ZERO)
        abatido = min(custos, max(isento, ZERO))
        isento -= abatido
        por_grupo[Grupo.A_VISTA] += abatido
        total += abatido
    resultado = centavos(total)
    saldo = resultado + prejuizo_anterior
    aliquota = params.decimal(ALIQUOTAS[cat], dia)
    base = saldo if saldo > 0 else ZERO
    return ResultadoCategoria(
        categoria=cat, por_grupo={g: centavos(v) for g, v in por_grupo.items()},
        resultado=resultado, vendas_acoes=centavos(vendas), vendas_limite=centavos(no_limite),
        isento=centavos(isento), meses_isentos=tuple(sorted(isentos)),
        custodia_isenta=custodia_isenta,
        prejuizo_anterior=prejuizo_anterior, base=base,
        prejuizo_a_compensar=saldo if saldo < 0 else ZERO, aliquota=aliquota,
        imposto=truncar(base * aliquota),
    )  # fmt: skip
