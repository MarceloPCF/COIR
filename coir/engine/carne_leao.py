"""Carnê-leão do dividendo de BDR (parecer do especialista fiscal de 06/12/2026).

- Regime (parâmetro ``bdr_dividendo_regime``): carnê-leão no mês do recebimento e declaração anual
  em todos os anos (AD SRF 25/2000 item 2 I; Lei 7.713/1988 art. 8º; IN RFB 1.500/2014 art. 53 II).
  Desde 2024 continua: a Lei 14.754/2023 só alcança operações fora do País (art. 3º §1º I) e põe o
  BDR no País (art. 21 I d).
- Base: o dividendo bruto do informe do depositário (Lei 7.713 art. 3º, "sem qualquer dedução"),
  em US$, convertido pelo dólar de compra do último dia útil da primeira quinzena do mês anterior
  ao recebimento (RIR/2018 art. 119; IN 1.500 art. 53 §1º). Centavos (critério do COIR): soma-se o
  mês em US$ e converte-se uma vez, arredondando ao centavo.
- Imposto: tabela mensal do mês do recebimento (Lei 11.482/2007 art. 1º), desde 05/2023 com o
  desconto simplificado mensal (Lei 9.250/1995 art. 4º §2º; IN 1.500 art. 56 §3º) e desde 2026
  com a redução da Lei 15.270/2025 (Lei 9.250 art. 3º-A). Sem as demais deduções (o COIR não as
  conhece). Centavos do imposto truncados, como no Sicalc.
- Imposto pago no exterior (país com acordo ou reciprocidade; EUA: AD SRF 28/2000): compensado no
  mês até a diferença entre o carnê-leão com e sem os rendimentos do exterior; a sobra passa aos
  meses seguintes do ano e à declaração, nunca a outro ano (IN SRF 208/2002 art. 16 §§6º e 8º).
- DARF 0190 até o último dia útil do mês seguinte (RIR/2018 art. 123); abaixo de R$ 10 acumula
  (Lei 9.430/1996 art. 68).
"""

from collections import defaultdict
from collections.abc import Mapping, Sequence
from datetime import date
from decimal import ROUND_DOWN, ROUND_HALF_UP, Decimal

from coir.domain.carne_leao import MesCarneLeao, RecebimentoExterior
from coir.domain.fiscal import CENTAVO, ZERO
from coir.domain.formato import reais
from coir.domain.parametros import FaixaMensal, ParametrosFiscais, ReferenciasFiscais
from coir.engine.calendario import vencimento_darf

REGIME = "carne_leao"


def _dolar(valor: Decimal) -> str:
    return "US$ " + reais(valor)[3:]


def _cotacao(valor: Decimal) -> str:
    return f"{valor:.4f}".replace(".", ",")


def _pct(valor: Decimal) -> str:
    return f"{(valor * 100).normalize():f}".replace(".", ",") + "%"


def imposto_tabela(base: Decimal, faixas: Sequence[FaixaMensal]) -> tuple[Decimal, FaixaMensal]:
    """Imposto da tabela mensal sobre ``base`` (centavos truncados) e a faixa usada."""
    for faixa in faixas:
        if faixa.ate is None or base <= faixa.ate:
            valor = max(ZERO, base * faixa.aliquota - faixa.parcela)
            return valor.quantize(CENTAVO, ROUND_DOWN), faixa
    raise ValueError("tabela mensal sem a última faixa")  # carregamento já garante


def reducao_mensal(rendimento: Decimal, imposto: Decimal, params: ParametrosFiscais,
                   dia: date) -> Decimal:  # fmt: skip
    """Redução da Lei 9.250/1995 art. 3º-A (Lei 15.270/2025) sobre o rendimento tributável do
    mês, limitada ao imposto da tabela (§1º); zero fora da vigência."""
    if params.regra("reducao_mensal_maxima", dia) is None:
        return ZERO
    if rendimento <= params.decimal("reducao_mensal_integral", dia):
        valor = params.decimal("reducao_mensal_maxima", dia)
    elif rendimento <= params.decimal("reducao_mensal_ate", dia):
        valor = (params.decimal("reducao_mensal_constante", dia)
                 - params.decimal("reducao_mensal_fator", dia) * rendimento)  # fmt: skip
    else:
        valor = ZERO
    return min(max(valor, ZERO).quantize(CENTAVO, ROUND_HALF_UP), imposto)


Calculo = tuple[Decimal, Decimal, Decimal, Decimal, FaixaMensal]


def _imposto(rendimento: Decimal, dia: date, faixas: Sequence[FaixaMensal],
             params: ParametrosFiscais) -> Calculo:  # fmt: skip
    """(desconto, base, imposto da tabela, redução, faixa) do carnê-leão sobre ``rendimento``."""
    desconto = ZERO
    if params.regra("carne_leao_desconto_simplificado", dia) is not None:
        isenta = faixas[0].ate or ZERO
        desconto = (params.decimal("carne_leao_desconto_simplificado", dia) * isenta).quantize(
            CENTAVO, ROUND_HALF_UP)  # fmt: skip
    base = max(rendimento - desconto, ZERO)
    tabela, faixa = imposto_tabela(base, faixas)
    return desconto, base, tabela, reducao_mensal(rendimento, tabela, params, dia), faixa


def _pendente(titular: int, ano: int, mes: int, recebimentos: list[RecebimentoExterior],
              motivo: str) -> MesCarneLeao:  # fmt: skip
    return MesCarneLeao(titular=titular, ano=ano, mes=mes, recebimentos=tuple(recebimentos),
                        pendencia=motivo, calculado=False)  # fmt: skip


def carne_leao(recebimentos: Sequence[RecebimentoExterior],
               outros: Mapping[tuple[int, int, int], Decimal],
               fiscais: ReferenciasFiscais) -> list[MesCarneLeao]:  # fmt: skip
    """Um ``MesCarneLeao`` por titular e mês com dividendo de BDR, em ordem. ``outros``:
    (titular, ano, mês) -> outros rendimentos do carnê-leão no mês, informados pelo usuário."""
    por_mes: dict[tuple[int, int, int], list[RecebimentoExterior]] = defaultdict(list)
    for r in recebimentos:
        por_mes[(r.titular, r.data.year, r.data.month)].append(r)
    params, cal = fiscais.parametros, fiscais.calendario
    saida: list[MesCarneLeao] = []
    saldo: dict[tuple[int, int], Decimal] = defaultdict(lambda: ZERO)  # (titular, ano)
    acumulado: dict[int, Decimal] = defaultdict(lambda: ZERO)  # titular
    # titular -> primeiro mês sem cálculo: os meses seguintes saem provisórios, também nos anos
    # seguintes (o saldo do exterior vale no ano; a DARF abaixo do mínimo acumula sem limite de ano)
    provisorio: dict[int, str] = {}
    for (titular, ano, mes), lista in sorted(por_mes.items()):
        lista.sort(key=lambda r: (r.data, r.codigo, r.origem))
        dia = date(ano, mes, 1)
        competencia = f"{mes:02d}/{ano}"
        if params.regra("bdr_dividendo_regime", dia) != REGIME:
            provisorio.setdefault(titular, competencia)
            saida.append(_pendente(titular, ano, mes, lista, "regime do dividendo de BDR sem "
                                   "carnê-leão nesta data: o COIR não calcula"))  # fmt: skip
            continue
        faltam = [r.codigo for r in lista if r.informe is None]
        cotacao = fiscais.dolar.get((ano, mes))
        faixas = fiscais.faixas(dia)
        motivo = ""
        if faltam:
            motivo = (f"falta o informe do banco depositário de {', '.join(sorted(set(faltam)))}"
                      " (bruto em US$ e imposto retido no exterior)")  # fmt: skip
        elif cotacao is None:
            motivo = (f"falta o dólar da quinzena para {competencia} (atualize as referências "
                      "em Configurações)")  # fmt: skip
        elif not faixas:
            motivo = f"falta a tabela progressiva mensal de {competencia}"
        if motivo or cotacao is None:
            provisorio.setdefault(titular, competencia)
            saida.append(_pendente(titular, ano, mes, lista, motivo))
            continue
        informes = [(r, r.informe) for r in lista if r.informe is not None]
        bruto_usd = sum((i.bruto_usd for _, i in informes), ZERO)
        imposto_usd = sum((i.imposto_usd for _, i in informes if i.compensa), ZERO)
        sem_acordo_usd = sum((i.imposto_usd for _, i in informes if not i.compensa), ZERO)
        rendimento = (bruto_usd * cotacao.compra).quantize(CENTAVO, ROUND_HALF_UP)
        imposto_ext = (imposto_usd * cotacao.compra).quantize(CENTAVO, ROUND_HALF_UP)
        sem_acordo = (sem_acordo_usd * cotacao.compra).quantize(CENTAVO, ROUND_HALF_UP)
        extra = outros.get((titular, ano, mes), ZERO)
        desconto, base, tabela, reducao, faixa = _imposto(rendimento + extra, dia, faixas, params)
        com = tabela - reducao
        sem = ZERO
        if extra > 0:
            _, _, t_sem, r_sem, _ = _imposto(extra, dia, faixas, params)
            sem = t_sem - r_sem
        limite = max(com - sem, ZERO)
        anterior = saldo[(titular, ano)]
        disponivel = anterior + imposto_ext
        compensado = min(disponivel, limite)
        saldo[(titular, ano)] = disponivel - compensado
        devido = com - compensado
        acumulado_antes = acumulado[titular]
        total = devido + acumulado_antes
        if total >= params.decimal("darf_minimo", dia):
            darf, novo, venc = total, ZERO, vencimento_darf(ano, mes, cal)
        else:
            darf, novo, venc = ZERO, total, None
        acumulado[titular] = novo
        passos = [
            *(
                f"{r.data:%d/%m/%Y} {r.codigo}: bruto {_dolar(i.bruto_usd)}, imposto retido no "
                f"exterior {_dolar(i.imposto_usd)}"
                + (
                    ""
                    if i.compensa or not i.imposto_usd
                    else " (país sem acordo nem reciprocidade: não compensa)"
                )
                for r, i in informes
            ),
            f"dólar de compra de {cotacao.data:%d/%m/%Y} (último dia útil da 1ª quinzena do mês "
            f"anterior; RIR/2018 art. 119): {_cotacao(cotacao.compra)}",
            f"rendimento: {_dolar(bruto_usd)} x {_cotacao(cotacao.compra)} = {reais(rendimento)}",
        ]
        if imposto_ext:
            passos.append(f"imposto pago no exterior: {_dolar(imposto_usd)} x "
                          f"{_cotacao(cotacao.compra)} = {reais(imposto_ext)}")  # fmt: skip
        if extra:
            passos.append(f"outros rendimentos do carnê-leão no mês (informados): {reais(extra)}")
        if desconto:
            passos.append(f"desconto simplificado mensal (Lei 9.250/1995 art. 4º §2º): "
                          f"{reais(desconto)}; base {reais(base)}")  # fmt: skip
        passos.append(
            f"tabela mensal ({faixa.fonte}): {reais(base)} x "
            f"{_pct(faixa.aliquota)} - {reais(faixa.parcela)} = {reais(tabela)}"
        )
        if reducao:
            passos.append(f"redução da Lei 15.270/2025 (Lei 9.250/1995 art. 3º-A): "
                          f"{reais(reducao)}; carnê-leão {reais(com)}")  # fmt: skip
        if extra:
            passos.append(f"carnê-leão só com os outros rendimentos: {reais(sem)}; limite da "
                          f"compensação: {reais(limite)}")  # fmt: skip
        if disponivel:
            passos.append(f"imposto do exterior a compensar: {reais(anterior)} de meses "
                          f"anteriores + {reais(imposto_ext)} do mês; compensado "
                          f"{reais(compensado)} (até {reais(limite)}); sobra "
                          f"{reais(saldo[(titular, ano)])} para os meses seguintes e a "
                          "declaração (IN SRF 208/2002 art. 16)")  # fmt: skip
        if acumulado_antes:
            passos.append(f"DARF abaixo do mínimo de meses anteriores: {reais(acumulado_antes)}")
        if darf:
            passos.append(f"DARF 0190: {reais(darf)}, vencimento {venc:%d/%m/%Y}")
        elif novo:
            passos.append(f"{reais(novo)} abaixo do mínimo da DARF: soma à do próximo mês com "
                          "carnê-leão (Lei 9.430/1996 art. 68)")  # fmt: skip
        else:
            passos.append("sem DARF no mês")
        pendencia = ""
        if titular in provisorio:
            pendencia = (f"Valor provisório: {provisorio[titular]} ficou sem cálculo, e o imposto "
                         "do exterior a compensar ou a DARF acumulada abaixo do mínimo podem "
                         "mudar.")  # fmt: skip
        saida.append(MesCarneLeao(
            titular=titular, ano=ano, mes=mes, recebimentos=tuple(lista), cotacao=cotacao,
            rendimento=rendimento, imposto_exterior=imposto_ext,
            imposto_nao_compensavel=sem_acordo, outros=extra, desconto=desconto, base=base,
            imposto_tabela=tabela, reducao=reducao, carne_leao=com, carne_leao_sem=sem,
            saldo_anterior=anterior, compensado=compensado, saldo=saldo[(titular, ano)],
            devido=devido, darf_acumulado_anterior=acumulado_antes, darf=darf,
            darf_acumulado=novo, vencimento=venc, pendencia=pendencia, passos=tuple(passos),
        ))  # fmt: skip
    return saida
