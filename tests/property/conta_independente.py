"""A mesma apuração feita outra vez, direto da norma, sem usar nada de ``coir/engine``.

Serve de oráculo: ``test_motor_conta_independente.py`` compara os dois em livros sorteados. As
contas são em fração exata, e o centavo só aparece no fim, como manda a DARF. Cobre à vista,
fracionário, opções (prêmio, exercício, pó), termo, venda a descoberto, day trade, FII, custódia
inicial, isenção de R$ 20 mil, prejuízo, IRRF e DARF mínima. Regras: IN RFB 1.585/2015 arts. 56 a 65
(ver docs/regras-fiscais.md)."""

import math
from collections import defaultdict
from collections.abc import Sequence
from datetime import date
from fractions import Fraction as F
from typing import Any

from coir.domain.fiscal import Evento, NotaMotor, OperacaoMotor

ALIQUOTAS = {"COMUM": F(15, 100), "DAY_TRADE": F(20, 100), "FII": F(20, 100)}
Mes = tuple[int, int]
Chave = tuple[int, date | None]  # ativo e vencimento (None fora de opção)


def centavo(x: F) -> F:
    """Meio centavo para longe do zero."""
    return F((1 if x >= 0 else -1) * math.floor(abs(x) * 100 + F(1, 2)), 100)


def truncado(x: F) -> F:
    return F(math.floor(x * 100), 100)


def rateio(total: F, pesos: list[F]) -> list[F]:
    """Centavos pelo maior resto; na sobra igual, o primeiro da nota."""
    soma = sum(pesos)
    partes = [total * 100 * p / soma for p in pesos]
    base = [math.floor(x) for x in partes]
    sobra = int(total * 100) - sum(base)
    for i in sorted(range(len(partes)), key=lambda i: (base[i] - partes[i], i))[:sobra]:
        base[i] += 1
    return [F(b, 100) for b in base]


class Posicao:
    def __init__(self) -> None:
        self.q = F(0)
        self.custo = F(0)  # negativo na vendida: o que se recebeu
        self.vendida_em: dict[Mes, F] = {}  # quanto da posição vendida nasceu em cada mês


class Conta:
    def __init__(self) -> None:
        self.posicoes: dict[Chave, Posicao] = defaultdict(Posicao)
        self.resultado: dict[Mes, dict[str, F]] = defaultdict(lambda: defaultdict(F))
        # ganho em ações que pode ser isento, pelo mês da venda (o do limite)
        self.isentavel: dict[Mes, dict[Mes, F]] = defaultdict(lambda: defaultdict(F))
        self.vendas: dict[Mes, F] = defaultdict(F)
        self.mes: Mes = (0, 0)

    def comprar(self, k: Chave, q: F, valor: F, categoria: str, acao: bool) -> None:
        p = self.posicoes[k]
        if p.q < 0:  # cobre a vendida
            f = min(q, -p.q)
            recebido = p.custo * f / p.q
            ganho = recebido - valor * f / q
            self.resultado[self.mes][categoria] += ganho
            if acao:
                self._isentavel_da_recompra(ganho, p.vendida_em)
            resto = -p.q - f
            p.vendida_em = {m: x * resto / -p.q for m, x in p.vendida_em.items()} if resto else {}
            p.custo += recebido
            p.q += f
            valor -= valor * f / q
            q -= f
        p.q += q
        p.custo += valor
        if not p.q:
            p.custo = F(0)

    def _isentavel_da_recompra(self, ganho: F, vendida_em: dict[Mes, F]) -> None:
        """Critério do COIR (docs/regras-fiscais.md): o ganho se reparte entre os meses das vendas
        em centavos, e o último mês leva o resto."""
        *antes, ultimo = sorted(vendida_em)
        resto = ganho
        for m in antes:
            parte = centavo(ganho * vendida_em[m] / sum(vendida_em.values()))
            self.isentavel[self.mes][m] += parte
            resto -= parte
        self.isentavel[self.mes][ultimo] += resto

    def vender(self, k: Chave, q: F, valor: F, categoria: str, acao: bool) -> None:
        p = self.posicoes[k]
        if p.q > 0:
            f = min(q, p.q)
            custo = p.custo * f / p.q
            ganho = valor * f / q - custo
            self.resultado[self.mes][categoria] += ganho
            if acao:
                self.isentavel[self.mes][self.mes] += ganho
            p.q -= f
            p.custo -= custo
            valor -= valor * f / q
            q -= f
        if q:
            p.q -= q
            p.custo -= valor
            p.vendida_em[self.mes] = p.vendida_em.get(self.mes, F(0)) + q

    def evento(self, e: Evento) -> None:
        p = self.posicoes[e.ativo, None]
        sinal = 1 if e.cv == "C" else -1
        p.q += sinal * F(e.quantidade or 0)
        p.custo += sinal * F(e.valor or 0)
        soma = sum(p.vendida_em.values())
        p.vendida_em = (
            {m: x * -p.q / soma for m, x in p.vendida_em.items()} if p.q < 0 and soma else {}
        )

    def exercer(self, o: OperacaoMotor, custo: F, dia: date) -> None:
        """O prêmio entra no preço do exercício, de quem exerce e de quem é exercido."""
        serie = min((k for k, p in self.posicoes.items()
                     if k[0] == o.opcao and p.q and k[1] is not None and k[1] >= dia),
                    key=lambda k: k[1] or dia)  # fmt: skip
        p, q = self.posicoes[serie], F(o.quantidade)
        premio = p.custo / p.q * q
        sinal = 1 if p.q > 0 else -1
        p.q -= sinal * q
        p.custo -= sinal * premio
        ajuste = premio if o.mercado == "EXERC CALL" else -premio
        if o.cv == "C":
            self.comprar((o.ativo, None), q, F(o.total) + custo + ajuste, _categoria(o), False)
            return
        if _acao(o):
            self.vendas[self.mes] += F(o.total)
        self.vender((o.ativo, None), q, F(o.total) - custo + ajuste, _categoria(o), False)


def _categoria(o: OperacaoMotor) -> str:
    return "FII" if o.tipo.value == "FII" else "COMUM"


def _acao(o: OperacaoMotor) -> bool:
    return o.tipo.value == "ACAO"


Item = tuple[NotaMotor, OperacaoMotor, F]  # nota, operação e a parte dela nos custos
Sobra = tuple[NotaMotor, OperacaoMotor, F, F, F]  # ... quantidade, valor líquido e bruto


def _na_ordem(t: Item | Sobra) -> tuple[str, int]:
    return t[0].numero.zfill(20), t[1].ordem


def _day_trade(c: Conta, itens: list[Item]) -> list[Sobra]:
    """Casa, no dia, as primeiras compras com as primeiras vendas; devolve o que sobrou."""
    sobras: list[Sobra] = []
    casado = min(sum(F(o.quantidade) for _, o, _ in itens if o.cv == lado) for lado in "CV")
    for lado, sinal in (("C", -1), ("V", 1)):
        falta = F(casado)
        for n, o, custo in sorted((t for t in itens if t[1].cv == lado), key=_na_ordem):
            q, bruto = F(o.quantidade), F(o.total)
            liquido = bruto - sinal * custo
            usa = min(q, falta)
            falta -= usa
            categoria = "FII" if o.tipo.value == "FII" else "DAY_TRADE"
            c.resultado[c.mes][categoria] += sinal * liquido * usa / q
            if lado == "V" and _acao(o):
                c.vendas[c.mes] += bruto * usa / q
            if usa < q:
                fica = (q - usa) / q
                sobras.append((n, o, q - usa, liquido * fica, bruto * fica))
    return sobras


def _um_dia(c: Conta, dia: date, eventos: list[Evento], ops: list[Item],
            termos: list[Item]) -> None:  # fmt: skip
    c.mes = (dia.year, dia.month)
    for e in sorted(eventos, key=lambda e: e.id):
        c.evento(e)
    do_termo: dict[int, tuple[F, F]] = {}  # lote liquidado hoje: sai primeiro, pelo preço dele
    for _, o, custo in sorted(termos, key=lambda t: (t[0].id, t[1].ordem)):
        q, valor = F(o.quantidade), F(o.total) + custo
        c.comprar((o.ativo, None), q, valor, _categoria(o), False)
        fica = min(q, max(c.posicoes[o.ativo, None].q, F(0)))
        lote = do_termo.get(o.ativo, (F(0), F(0)))
        do_termo[o.ativo] = (lote[0] + fica, lote[1] + valor * fica / q)
    grupos: dict[object, list[Item]] = defaultdict(list)
    for t in ops:
        if not t[1].mercado.startswith("EXERC"):
            grupos[t[0].corretora, t[1].ativo, t[1].vencimento].append(t)
    sobras = sorted((s for g in grupos.values() for s in _day_trade(c, g)), key=_na_ordem)
    for _, o, q, valor, _ in sobras:
        if o.cv == "C":
            c.comprar((o.ativo, o.vencimento), q, valor, _categoria(o), _acao(o))
    for _, o, custo in sorted((t for t in ops if t[1].mercado.startswith("EXERC")), key=_na_ordem):
        c.exercer(o, custo, dia)
    for _, o, q, valor, bruto in sobras:
        if o.cv == "C":
            continue
        if _acao(o):
            c.vendas[c.mes] += bruto
        lote_q, lote_custo = do_termo.get(o.ativo, (F(0), F(0)))
        if lote_q and o.vencimento is None:
            p, f = c.posicoes[o.ativo, None], min(q, lote_q)
            custo = lote_custo * f / lote_q
            c.resultado[c.mes][_categoria(o)] += valor * f / q - custo
            p.q -= f
            p.custo = p.custo - custo if p.q else F(0)
            do_termo[o.ativo] = (lote_q - f, lote_custo - custo)
            valor -= valor * f / q
            q -= f
        if q:
            c.vender((o.ativo, o.vencimento), q, valor, _categoria(o), _acao(o))
    for (_, vencimento), p in c.posicoes.items():
        if vencimento == dia and p.q:  # virou pó: o prêmio é ganho de quem vendeu
            c.resultado[c.mes]["COMUM"] -= p.custo
            p.q, p.custo, p.vendida_em = F(0), F(0), {}


def conta(
    notas: Sequence[NotaMotor], eventos: Sequence[Evento], ate: date
) -> tuple[dict[Mes, dict[str, Any]], dict[Chave, tuple[F, F]]]:
    """Os meses apurados e a carteira no fim."""
    do_dia: dict[date, list[Evento]] = defaultdict(list)
    ops: dict[date, list[Item]] = defaultdict(list)
    termos: dict[date, list[Item]] = defaultdict(list)
    vencimentos: set[date] = set()  # o dia conta mesmo sem negócio: a opção pode virar pó
    for e in eventos:
        do_dia[e.data].append(e)
    for n in notas:
        pesos = [F(o.total) for o in n.operacoes]
        for o, custo in zip(n.operacoes, rateio(F(n.custos), pesos), strict=True):
            if o.liquidacao_termo is not None:
                termos[o.liquidacao_termo].append((n, o, custo))
            else:
                ops[n.data].append((n, o, custo))
            if o.vencimento is not None:
                vencimentos.add(o.vencimento)
    c = Conta()
    for dia in sorted({*do_dia, *ops, *termos, *vencimentos}):
        if dia <= ate:
            _um_dia(c, dia, do_dia[dia], ops[dia], termos[dia])
    inicio = min([n.data for n in notas] + [e.data for e in eventos])
    carteira = {k: (p.q, p.custo) for k, p in c.posicoes.items() if p.q}
    return _meses(c, notas, inicio, ate), carteira


def _meses(c: Conta, notas: Sequence[NotaMotor], inicio: date,
           ate: date) -> dict[Mes, dict[str, Any]]:  # fmt: skip
    prejuizo: dict[str, F] = defaultdict(F)
    saldo_dt = saldo_comum = acumulado = F(0)
    saida: dict[Mes, dict[str, Any]] = {}
    ano, mes = inicio.year, inicio.month
    while (ano, mes) <= (ate.year, ate.month):
        if mes == 1:  # o saldo do IRRF de dezembro vai para a declaração anual
            saldo_dt = saldo_comum = F(0)
        isento = sum((v for ref, v in c.isentavel[ano, mes].items()
                      if v > 0 and c.vendas[ref] <= 20_000), F(0))  # fmt: skip
        resultado: dict[str, F] = {}
        imposto: dict[str, F] = {}
        for categoria, aliquota in ALIQUOTAS.items():
            bruto = c.resultado[ano, mes][categoria]
            resultado[categoria] = centavo(bruto - (isento if categoria == "COMUM" else 0))
            soma = resultado[categoria] + prejuizo[categoria]
            prejuizo[categoria] = min(soma, F(0))
            imposto[categoria] = truncado(max(soma, F(0)) * aliquota)
        for n in notas:
            if (n.data.year, n.data.month) == (ano, mes):
                saldo_dt += F(n.irrf_day_trade)
                saldo_comum += F(n.irrf)
        total = sum(imposto.values(), F(0))
        usa_dt = min(saldo_dt, imposto["COMUM"] + imposto["DAY_TRADE"])
        usa_comum = min(saldo_comum, total - usa_dt)
        saldo_dt -= usa_dt
        saldo_comum -= usa_comum
        devido = total - usa_dt - usa_comum + acumulado
        darf = devido if devido >= 10 else F(0)
        acumulado = F(0) if darf else devido
        saida[ano, mes] = {
            "resultado": resultado, "prejuizo": dict(prejuizo), "imposto": imposto,
            "isento": centavo(isento), "vendas": centavo(c.vendas[ano, mes]),
            "deduzido": usa_dt + usa_comum, "darf": darf, "acumulado": acumulado,
            "saldo_irrf": saldo_dt + saldo_comum,
        }  # fmt: skip
        ano, mes = (ano + 1, 1) if mes == 12 else (ano, mes + 1)
    return saida
