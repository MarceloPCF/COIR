"""Simulação de ordens hipotéticas (tela Simulação): as regras do motor, sem regra própria.

Cada ordem digitada vira uma nota sintética, acrescentada às notas reais, e ``apurar`` roda até o
mesmo ``ate`` com e sem elas: a diferença é o efeito das ordens no imposto, no limite de isenção,
no prejuízo a compensar e na carteira. Nada é gravado.

- Uma nota por ordem, número ``~SIM-0001``...: na ordem dos negócios do dia, esses números
  ficam depois das notas reais (a simulação supõe a ordem executada depois dos negócios
  já feitos no dia; o day trade casa pela ordem dos negócios, IN RFB 1.585/2015 art. 65 §3º).
- IRRF zero nas notas sintéticas: a DARF simulada nunca fica menor que a real. A estimativa do
  IRRF que a corretora reteria (0,005% e 1% do day trade) só é exibida (``irrf_estimado``).
- Venda acima da posição do titular é venda a descoberto, apurada como nas notas reais: resultado
  na recompra (IN RFB 1.585/2015 art. 76; Lei 15.265/2025 art. 29), limite de isenção do mês da
  venda (critério do COIR, leitura A1). A tela recebe avisos próprios (parecer do especialista de
  19/11/2026) no lugar do aviso de dado incompleto do motor.
- Base e cenário até o mesmo ``ate``: vender em meses diferentes muda o prejuízo e o IRRF dos meses
  seguintes, e a comparação é do horizonte inteiro.
"""

from collections import defaultdict
from collections.abc import Iterable, Sequence
from dataclasses import dataclass, field
from datetime import date
from decimal import ROUND_DOWN, Decimal

from coir.domain.fiscal import (
    CENTAVO,
    CV,
    ZERO,
    Apuracao,
    Categoria,
    Evento,
    MesApurado,
    Modelo,
    Movimento,
    NotaMotor,
    OperacaoMotor,
    OutroCusto,
    SaldoInicial,
    TipoAtivo,
    TipoEvento,
    Visao,
)
from coir.domain.parametros import Calendario, ParametrosFiscais
from coir.engine.apuracao import apurar
from coir.engine.calendario import dia_de_pregao, fim_do_mes
from coir.engine.movimentos import movimentar
from coir.erros import ReferenciaError, SimulacaoError

# tipos que a tela simula: os da carteira à vista com regra no motor (opções, futuros, ETF de renda
# fixa, fundos de alíquota zero e FIDC ficam fora: vencimento, ajuste e tributação próprios)
TIPOS_SIMULAVEIS = frozenset({TipoAtivo.ACAO, TipoAtivo.UNIT, TipoAtivo.ETF, TipoAtivo.BDR,
                              TipoAtivo.FII, TipoAtivo.DIREITO, TipoAtivo.FIP})  # fmt: skip
PREFIXO = "~SIM-"  # "~" ordena depois de dígitos e letras: a ordem fica depois das notas reais


class OrdemSimulada(Modelo):
    """Uma ordem digitada na tela (compra ou venda à vista)."""

    numero: int  # posição na lista da tela (1, 2, ...)
    data: date
    titular: int
    conta: int
    corretora: str
    ativo: int
    ticker: str
    tipo: TipoAtivo
    cv: CV
    quantidade: Decimal
    preco: Decimal
    custos: Decimal = ZERO  # corretagem e taxas estimadas pelo usuário (reduzem o ganho)

    @property
    def total(self) -> Decimal:
        return self.quantidade * self.preco


@dataclass(frozen=True)
class Entradas:
    """As entradas reais do motor, lidas do banco uma vez."""

    notas: Sequence[NotaMotor]
    eventos: Sequence[Evento]
    outros_custos: Sequence[OutroCusto] = ()
    saldos_iniciais: Sequence[SaldoInicial] = ()

    def ultima_nota(self, titular: int) -> date | None:
        datas = [n.data for n in self.notas if n.titular == titular]
        return max(datas) if datas else None


class ResultadoOrdem(Modelo):
    """O que o motor fez com uma ordem no cenário."""

    numero: int
    ticker: str
    cv: CV
    quantidade: Decimal
    valor: Decimal  # bruto (quantidade x preço)
    resultado: Decimal  # operação comum ou FII (venda), sem o day trade
    quantidade_comum: Decimal  # parte que ficou como operação comum (ou FII)
    quantidade_day_trade: Decimal  # parte que casou com compra ou venda do mesmo dia
    resultado_day_trade: Decimal  # do grupo de day trade em que a ordem entrou
    quantidade_apos: Decimal  # posição do titular depois da ordem
    pm_apos: Decimal


class PosicaoFinal(Modelo):
    ticker: str
    quantidade_base: Decimal
    custo_base: Decimal
    quantidade: Decimal
    custo: Decimal


class MesSimulado(Modelo):
    ano: int
    mes: int
    base: MesApurado | None
    cenario: MesApurado


class ResultadoSimulacao(Modelo):
    titular: int
    ate: date
    meses: tuple[MesSimulado, ...]  # do mês da primeira ordem até `ate`
    ordens: tuple[ResultadoOrdem, ...]
    day_trades: tuple[Movimento, ...]  # movimentos de day trade que só existem no cenário
    posicoes: tuple[PosicaoFinal, ...]
    irrf_alienacao: Decimal  # estimativa do 0,005% a mais (exibida, não deduzida)
    irrf_day_trade: Decimal  # estimativa do 1% a mais (exibida, não deduzida)
    avisos: tuple[str, ...]  # avisos do motor que só aparecem no cenário

    @property
    def irrf_estimado(self) -> Decimal:
        return self.irrf_alienacao + self.irrf_day_trade

    def total(self, campo: str, cenario: bool = True) -> Decimal:
        """Soma de um campo do mês (imposto, imposto_devido, darf) no horizonte."""
        meses = [m.cenario if cenario else m.base for m in self.meses]
        return sum((getattr(m, campo) for m in meses if m is not None), ZERO)

    def isento(self, cenario: bool = True) -> Decimal:
        meses = [m.cenario if cenario else m.base for m in self.meses]
        return sum((r.isento for m in meses if m is not None for r in m.categorias), ZERO)

    def prejuizo_final(self, cenario: bool = True) -> dict[Categoria, Decimal]:
        """Prejuízo a compensar no fim do horizonte, por categoria (positivo)."""
        ultimo = self.meses[-1].cenario if cenario else self.meses[-1].base
        if ultimo is None:
            return {c: ZERO for c in Categoria}
        return {r.categoria: -r.prejuizo_a_compensar for r in ultimo.categorias}


def ultimo_mes(cal: Calendario) -> tuple[int, int]:
    """Último mês simulável: a DARF dele vence no mês seguinte (RIR/2018 art. 915), que o
    calendário tem de cobrir; a de dezembro venceria em janeiro do ano que ele não tem."""
    return (cal.ultimo_ano, 11)


def validar(
    ordens: Sequence[OrdemSimulada], entradas: Entradas, cal: Calendario,
    isolados: Iterable[str] = (),
) -> None:  # fmt: skip
    """Ordens que o motor apuraria de outro jeito do que o usuário quis (SimulacaoError)."""
    if not ordens:
        raise SimulacaoError("nenhuma ordem para simular")
    fora = set(isolados)
    limite = ultimo_mes(cal)
    for o in ordens:
        onde = f"ordem {o.numero} ({o.ticker})"
        if o.quantidade <= 0 or o.preco <= 0 or o.custos < 0:
            raise SimulacaoError(f"{onde}: quantidade e preço têm de ser maiores que zero, e os "
                                 "custos não podem ser negativos")  # fmt: skip
        if o.tipo not in TIPOS_SIMULAVEIS:
            raise SimulacaoError(f"{onde}: {_nome_tipo(o.tipo)} fica fora da simulação")
        if o.ticker in fora:
            raise SimulacaoError(f"{onde}: o ativo está fora do cálculo por uma pendência (em "
                                 "geral falta um evento): resolva na tela Eventos")  # fmt: skip
        if (o.data.year, o.data.month) > limite:
            ano, mes = limite
            raise SimulacaoError(f"{onde}: o calendário de feriados vai até 12/{ano}, e a DARF "
                                 f"vence no mês seguinte; simule até {mes:02d}/{ano}")  # fmt: skip
        try:
            pregao = dia_de_pregao(o.data, cal)
        except ReferenciaError as erro:
            raise SimulacaoError(f"{onde}: {erro}") from erro
        if not pregao:
            raise SimulacaoError(f"{onde}: {o.data:%d/%m/%Y} não é dia de pregão")
        ultima = entradas.ultima_nota(o.titular)
        if ultima is not None and o.data < ultima:
            raise SimulacaoError(f"{onde}: a data é anterior à última nota importada "
                                 f"({ultima:%d/%m/%Y}); simule a partir dela")  # fmt: skip


def _nome_tipo(tipo: TipoAtivo) -> str:
    return {
        TipoAtivo.OPCAO: "opção", TipoAtivo.FUTURO: "contrato futuro",
        TipoAtivo.ETF_RF: "ETF de renda fixa (tributação na fonte)",
        TipoAtivo.FUNDO_INFRA: "fundo de infraestrutura (alíquota zero)",
        TipoAtivo.FIDC: "cota de FIDC", TipoAtivo.SEM_TIPO: "ativo sem tipo nas tabelas",
    }.get(tipo, tipo.value)  # fmt: skip


def notas_sinteticas(
    ordens: Sequence[OrdemSimulada], nota_id: int, operacao_id: int
) -> tuple[list[NotaMotor], dict[int, int]]:
    """Uma nota por ordem, com ids a partir dos dados (acima dos do banco). Devolve as notas e o
    mapa id da operação -> número da ordem."""
    notas: list[NotaMotor] = []
    mapa: dict[int, int] = {}
    for k, o in enumerate(sorted(ordens, key=lambda o: (o.data, o.numero))):
        op = OperacaoMotor(
            id=operacao_id + k, ordem=0, ativo=o.ativo, ticker=o.ticker, tipo=o.tipo,
            mercado="VISTA", cv=o.cv, quantidade=o.quantidade, preco=o.preco, total=o.total,
        )  # fmt: skip
        mapa[op.id] = o.numero
        notas.append(NotaMotor(
            id=nota_id + k, titular=o.titular, conta=o.conta, corretora=o.corretora,
            numero=f"{PREFIXO}{k + 1:04d}", data=o.data, custos=o.custos, irrf=ZERO,
            irrf_day_trade=ZERO, operacoes=(op,),
        ))  # fmt: skip
    return notas, mapa


def _ids(origem: str) -> list[int]:
    if not origem.startswith("op:"):
        return []
    return [int(x) for x in origem.removeprefix("op:").split(",") if x.lstrip("-").isdigit()]


def simular(
    entradas: Entradas, ordens: Sequence[OrdemSimulada], params: ParametrosFiscais,
    cal: Calendario, ate: date, base: Apuracao | None = None, desde: date | None = None,
) -> ResultadoSimulacao:  # fmt: skip
    """Apura o cenário com as ordens e compara com a base, do mês de `desde` (padrão: o da
    primeira ordem) até `ate`. Cenários comparados entre si usam o mesmo `desde` e o mesmo `ate`.
    `base`: a apuração sem as ordens até o mesmo `ate` (a tela já a tem em cache)."""
    titulares = {o.titular for o in ordens}
    if len(titulares) != 1:
        raise SimulacaoError("as ordens de uma simulação têm de ser de um titular só")
    titular = titulares.pop()
    if base is None:
        base = apurar(entradas.notas, entradas.eventos, params, cal, ate, entradas.outros_custos,
                      entradas.saldos_iniciais)  # fmt: skip
    validar(ordens, entradas, cal,
            {i.ticker for i in base.isolados if i.titular == titular})  # fmt: skip
    if ate < max(o.data for o in ordens):
        raise SimulacaoError("a data final da simulação é anterior a uma ordem")
    nota_id = max((n.id for n in entradas.notas), default=0) + 1
    operacao_id = max((o.id for n in entradas.notas for o in n.operacoes), default=0) + 1
    sinteticas, mapa = notas_sinteticas(ordens, nota_id, operacao_id)
    cenario = apurar([*entradas.notas, *sinteticas], entradas.eventos, params, cal, ate,
                     entradas.outros_custos, entradas.saldos_iniciais)  # fmt: skip
    # ativo que só sai do cálculo com as ordens (ex.: evento sobre a posição vendida): os números
    # dele ficariam incompletos sem aviso claro
    ja = {(i.titular, i.ativo) for i in base.isolados}
    for i in cenario.isolados:
        if i.titular == titular and (i.titular, i.ativo) not in ja:
            raise SimulacaoError(
                f"{i.ticker}: com as ordens, o ativo sai do cálculo em {i.desde:%d/%m/%Y} "
                f"({i.motivo}); simule sem esse caso"
            )
    inicio = min(o.data for o in ordens)
    if desde is not None:
        if desde > inicio:
            raise SimulacaoError("o início da comparação é posterior a uma ordem")
        inicio = desde
    meses_base = {(m.ano, m.mes): m for m in base.meses if m.titular == titular}
    meses = tuple(
        MesSimulado(ano=m.ano, mes=m.mes, base=meses_base.get((m.ano, m.mes)), cenario=m)
        for m in cenario.meses
        if m.titular == titular and (m.ano, m.mes) >= (inicio.year, inicio.month)
    )  # fmt: skip
    dos_sinteticos = [m for m in cenario.movimentos if any(i in mapa for i in _ids(m.origem))]
    avisos_base = set(base.avisos_de(titular))
    proprios, abertas = _descobertos(cenario, titular, ordens, mapa, inicio, ate, params)
    proprios += _conta_x_titular(entradas, sinteticas, mapa, ordens, params, ate, abertas)
    novos = [a for a in cenario.avisos_de(titular)
             if a not in avisos_base and not _do_descoberto_simulado(a, ordens)]  # fmt: skip
    return ResultadoSimulacao(
        titular=titular, ate=ate, meses=meses,
        ordens=_por_ordem(ordens, dos_sinteticos, mapa),
        day_trades=tuple(m for m in dos_sinteticos if m.categoria is Categoria.DAY_TRADE),
        posicoes=_posicoes(base, cenario, titular, ordens),
        irrf_alienacao=_irrf_alienacao(base, cenario, titular, inicio, params),
        irrf_day_trade=_irrf_day_trade(base, cenario, titular, inicio, params),
        avisos=tuple(proprios + novos),
    )  # fmt: skip


_NOME_SEM_ISENCAO = {TipoAtivo.UNIT: "unit", TipoAtivo.ETF: "ETF", TipoAtivo.BDR: "BDR",
                     TipoAtivo.FII: "FII", TipoAtivo.FIP: "FIP"}  # fmt: skip


@dataclass
class _Vendida:
    """Uma posição vendida do titular (aberta por nota real ou por ordem simulada)."""

    ativo: int
    ticker: str
    tipo: TipoAtivo
    aberta_em: date
    ordem: int | None  # ordem simulada que abriu a posição vendida (None: nota real)
    quantidade: Decimal = ZERO  # vendida no fim do horizonte (positiva)
    fechada_em: date | None = None
    ordem_recompra: int | None = None
    em_31_12: bool = False
    meses: list[date] = field(default_factory=list[date])  # meses das vendas (1º dia)
    da_custodia: date | None = None  # vendida já na custódia inicial: o mês da venda não se sabe

    def anotar(self, dia: date) -> None:
        mes = date(dia.year, dia.month, 1)
        if mes not in self.meses:
            self.meses.append(mes)

    @property
    def nomes_meses(self) -> str:
        nomes = [f"{m:%m/%Y}" for m in self.meses]
        return nomes[0] if len(nomes) == 1 else ", ".join(nomes[:-1]) + " e " + nomes[-1]


def _numeros(m: Movimento, mapa: dict[int, int], prefixo: str = "op:") -> list[int]:
    """As ordens simuladas de um movimento (um movimento pode juntar operações do dia)."""
    origem = m.origem
    if not origem.startswith(prefixo):
        return []
    ids = (int(x) for x in origem.removeprefix(prefixo).split(",") if x.lstrip("-").isdigit())
    return sorted({mapa[i] for i in ids if i in mapa})


def _ordem_de(m: Movimento, mapa: dict[int, int]) -> int | None:
    numeros = _numeros(m, mapa)
    return numeros[0] if numeros else None


def _descobertos(
    cenario: Apuracao, titular: int, ordens: Sequence[OrdemSimulada], mapa: dict[int, int],
    inicio: date, ate: date, params: ParametrosFiscais,
) -> tuple[list[str], set[int]]:  # fmt: skip
    """Avisos das vendas a descoberto das ordens, na posição do titular (o motor apura por
    titular), e as ordens que deixaram o titular vendido. Recusa (SimulacaoError) o que o motor
    ainda não apura bem: direito de subscrição vendido (sem regra para a posição vendida no fim do
    prazo). Evento corporativo sobre a posição vendida também fica fora: muda a quantidade ou o
    ativo, e a recompra deixaria de ser a da venda."""
    ativos = {o.ativo for o in ordens}
    tipos = {o.numero: o.tipo for o in ordens}
    primeira = min(o.data for o in ordens)
    passos = [m for m in cenario.movimentos
              if m.titular == titular and m.ativo in ativos
              and m.categoria is not Categoria.DAY_TRADE]  # fmt: skip
    abertas: dict[int, _Vendida] = {}
    todas: list[_Vendida] = []
    deixaram: set[int] = set()
    for m in passos:
        assert m.ativo is not None
        numeros = _numeros(m, mapa)
        numero = numeros[0] if numeros else None
        # o motor supõe direito recebido sem custo
        if recebido := _numeros(m, mapa, "direito:"):
            raise SimulacaoError(
                f"ordem {recebido[0]} ({m.ticker}): a venda passa da posição de direito de "
                "subscrição; venda a descoberto de direito fica fora da simulação"
            )
        v = abertas.get(m.ativo)
        if v is not None and m.data >= primeira and not m.origem.startswith("op:"):
            raise SimulacaoError(
                f"{m.ticker}: evento corporativo em {m.data:%d/%m/%Y} sobre a posição vendida; "
                "venda a descoberto com evento antes da recompra fica fora da simulação"
            )
        if m.cv == "V" and m.quantidade_apos < 0:
            antes = m.quantidade_apos + m.quantidade
            deixaram.update(numeros)
            if numero is not None:
                numero = next((n for n in numeros if tipos[n] is TipoAtivo.DIREITO), numero)
                if tipos[numero] is TipoAtivo.DIREITO:
                    raise SimulacaoError(
                        f"ordem {numero} ({m.ticker}): venda a descoberto de direito de "
                        "subscrição fica fora da simulação"
                    )
            if v is None or antes >= 0:
                v = _Vendida(m.ativo, m.ticker, m.tipo, m.data, numero)
                abertas[m.ativo] = v
                todas.append(v)
            if m.evento is TipoEvento.CUSTODIA_INICIAL:
                v.da_custodia = m.data
                continue
            v.anotar(m.data)  # venda a descoberto em outro mês: o limite se reparte entre eles
        elif v is not None and m.cv == "C" and m.quantidade_apos >= 0:
            v.fechada_em, v.ordem_recompra = m.data, numero
            del abertas[m.ativo]
    for v in todas:
        if v.fechada_em is None:
            v.quantidade = -[m for m in passos if m.ativo == v.ativo][-1].quantidade_apos
        v.em_31_12 = any(
            v.aberta_em <= date(ano, 12, 31) <= ate
            and (v.fechada_em is None or v.fechada_em > date(ano, 12, 31))
            for ano in range(inicio.year, ate.year + 1)
        )  # fmt: skip
    return [t for v in todas if (t := _aviso_vendida(v, params))], deixaram


def _aviso_vendida(v: _Vendida, params: ParametrosFiscais) -> str:
    """Textos do parecer do especialista de 19/11/2026 (posição vendida no fim do horizonte,
    recompra em outro mês, posição vendida em 31/12)."""
    if v.ordem is None and v.ordem_recompra is None:
        return ""  # posição vendida só das notas reais: o motor já diz o que precisa
    isentavel = v.tipo is TipoAtivo.ACAO or (
        v.tipo is TipoAtivo.UNIT and params.booleano("units_na_isencao", v.aberta_em)
    )
    mes = v.nomes_meses if v.meses else ""
    varios = len(v.meses) > 1
    numero = v.ordem if v.ordem is not None else v.ordem_recompra
    texto = ""
    if v.fechada_em is None:
        nome = _NOME_SEM_ISENCAO.get(v.tipo, v.tipo.value)
        if not isentavel:
            limite = f"{nome} não tem isenção."
        elif varios:
            limite = (f"O valor de cada venda já conta no limite de isenção do mês dela ({mes}), "
                      "e cada mês decide a isenção da sua parte do ganho na recompra, na proporção "
                      "da quantidade vendida a descoberto nele (critério do COIR, sem norma "
                      "específica sobre o mês).")  # fmt: skip
        else:
            limite = (f"O valor da venda já conta no limite de isenção de {mes}, e é esse mês que "
                      "decide a isenção do ganho na recompra (critério do COIR, sem norma "
                      "específica sobre o mês).")  # fmt: skip
        texto = (
            f"Ordem {numero} ({v.ticker}): a venda passa a posição do titular e deixa "
            f"{v.quantidade:f} vendidas (venda a descoberto, com ações alugadas). O resultado só é "
            "apurado na recompra (Lei 15.265/2025 art. 29; IN RFB 1.585/2015 art. 76) e não "
            f"aparece nesta simulação. {limite} A taxa do aluguel não reduz o ganho de pessoa "
            "física (SC Cosit 42/2020)."
        )
    elif isentavel and v.da_custodia is not None:
        recompra = v.ordem_recompra if v.ordem_recompra is not None else numero
        texto = (
            f"Ordem {recompra} ({v.ticker}): a posição vendida vem da custódia inicial de "
            f"{v.da_custodia:%d/%m/%Y}. O ganho da recompra é isento ou tributado conforme a "
            "sua resposta em Cadastros, aba Saldos iniciais; sem ela, é tributado."
        )
        if mes:
            texto += (f" A parte vendida a descoberto em {mes} segue o limite de cada mês "
                      "(critério do COIR).")  # fmt: skip
    elif isentavel and (varios or date(v.fechada_em.year, v.fechada_em.month, 1) != v.meses[0]):
        recompra = v.ordem_recompra if v.ordem_recompra is not None else numero
        em = f"Ordem {recompra} ({v.ticker}): o ganho da recompra em {v.fechada_em:%m/%Y}"
        texto = (f"{em} se reparte entre {mes} na proporção da quantidade vendida a descoberto "
                 "em cada mês, e cada parte é isenta ou tributada pelo limite do seu mês "
                 "(critério do COIR)." if varios else
                 f"{em} é isento ou tributado pelo limite de {mes}, mês da venda a descoberto "
                 "(critério do COIR).")  # fmt: skip
    if v.em_31_12:
        texto = (texto + " " if texto else f"Ordem {numero} ({v.ticker}): ") + (
            "Vendida em 31/12, vai para Dívidas e ônus reais, código 16, pelo valor recebido "
            "(critério do COIR).")  # fmt: skip
    return texto


def _do_descoberto_simulado(aviso: str, ordens: Sequence[OrdemSimulada]) -> bool:
    """O aviso de dado incompleto do motor ("pode faltar uma nota") para a venda de uma ordem:
    a venda acima da posição é deliberada e tem aviso próprio (parecer de 19/11/2026)."""
    return any(o.cv == "V" and aviso.startswith(f"{o.data}: venda de ")
               and f" {o.ticker} maior que a posição" in aviso for o in ordens)  # fmt: skip


def _conta_x_titular(
    entradas: Entradas, sinteticas: Sequence[NotaMotor], mapa: dict[int, int],
    ordens: Sequence[OrdemSimulada], params: ParametrosFiscais, ate: date, vendidas: set[int],
) -> list[str]:  # fmt: skip
    """Venda acima da posição da conta coberta pela posição do titular em outras contas: venda
    comum pelo preço médio do titular (IN RFB 1.585/2015 art. 58), mas a entrega exige as ações na
    corretora da venda (parecer do especialista de 19/11/2026)."""
    if not any(o.cv == "V" for o in ordens):
        return []
    por_numero = {o.numero: o for o in ordens}
    # sem isolar ativos, como a recusa antiga: só a quantidade por conta interessa aqui
    movs = movimentar([*entradas.notas, *sinteticas], entradas.eventos, params, ate, Visao.CONTA,
                      isolados=[])  # fmt: skip
    avisos: list[str] = []
    for m in movs:
        numero = _ordem_de(m, mapa)
        if (numero is None or m.cv != "V" or m.categoria is Categoria.DAY_TRADE
                or m.quantidade_apos >= 0 or numero in vendidas):  # fmt: skip
            continue
        o = por_numero[numero]
        tem = max(m.quantidade_apos + m.quantidade, ZERO)
        avisos.append(
            f"Ordem {numero}: a conta da {o.corretora} tem {tem:f} {o.ticker}; o COIR apura pelo "
            "preço médio do titular, somando as outras contas (P&R IRPF 2026, pergunta 720). Para "
            "liquidar, as ações precisam estar na custódia da corretora da venda; se forem "
            "alugadas para a entrega, o ganho vai para a data da devolução do empréstimo "
            "(Lei 15.265/2025 art. 29 §3º)."
        )
    return avisos


def _por_ordem(
    ordens: Sequence[OrdemSimulada], movs: Sequence[Movimento], mapa: dict[int, int]
) -> tuple[ResultadoOrdem, ...]:
    saida: list[ResultadoOrdem] = []
    for o in sorted(ordens, key=lambda o: o.numero):
        meus = [m for m in movs if o.numero in {mapa.get(i) for i in _ids(m.origem)}]
        dt = [m for m in meus if m.categoria is Categoria.DAY_TRADE]
        comuns = [m for m in meus if m.categoria is not Categoria.DAY_TRADE]
        # o day trade junta as operações do dia (a origem lista todas, inclusive as que sobraram
        # como comuns): a parte da ordem é o que não ficou como comum
        q_comum = sum((m.quantidade for m in comuns), ZERO)
        q_dt = o.quantidade - q_comum if dt else ZERO
        # posição depois da ordem: a do passo comum (o day trade não muda a posição)
        ultimo = comuns[-1] if comuns else (meus[-1] if meus else None)
        saida.append(ResultadoOrdem(
            numero=o.numero, ticker=o.ticker, cv=o.cv, quantidade=o.quantidade, valor=o.total,
            resultado=sum((m.resultado for m in comuns), ZERO),
            quantidade_comum=o.quantidade - q_dt, quantidade_day_trade=q_dt,
            resultado_day_trade=sum((m.resultado for m in dt), ZERO) if q_dt else ZERO,
            quantidade_apos=ultimo.quantidade_apos if ultimo else ZERO,
            pm_apos=ultimo.pm_apos if ultimo else ZERO,
        ))  # fmt: skip
    return tuple(saida)


def _posicoes(
    base: Apuracao, cenario: Apuracao, titular: int, ordens: Sequence[OrdemSimulada]
) -> tuple[PosicaoFinal, ...]:
    def ultimas(apuracao: Apuracao) -> dict[int, Movimento]:
        saida: dict[int, Movimento] = {}
        for m in apuracao.movimentos:  # em ordem de data
            if m.titular == titular and m.ativo is not None:
                saida[m.ativo] = m
        return saida

    b, c = ultimas(base), ultimas(cenario)
    saida: list[PosicaoFinal] = []
    for ativo, ticker in sorted({(o.ativo, o.ticker) for o in ordens}, key=lambda x: x[1]):
        mb, mc = b.get(ativo), c.get(ativo)
        saida.append(PosicaoFinal(
            ticker=ticker,
            quantidade_base=mb.quantidade_apos if mb else ZERO,
            custo_base=mb.custo_apos if mb else ZERO,
            quantidade=mc.quantidade_apos if mc else ZERO, custo=mc.custo_apos if mc else ZERO,
        ))  # fmt: skip
    return tuple(saida)


def _truncar(valor: Decimal) -> Decimal:
    return valor.quantize(CENTAVO, rounding=ROUND_DOWN)


def _irrf_alienacao(
    base: Apuracao, cenario: Apuracao, titular: int, desde: date, params: ParametrosFiscais
) -> Decimal:
    """0,005% a mais por corretora e mês: a retenção sobre a soma das alienações do mês na
    corretora, dispensada quando igual ou inferior a R$ 1,00 (Lei 11.033/2004 art. 2º §§1º, 4º e
    5º; IN RFB 1.585/2015 art. 63). Estimativa: o cálculo usa o IRRF impresso nas notas."""

    def retido(apuracao: Apuracao) -> dict[tuple[str, int, int], Decimal]:
        vendas: dict[tuple[str, int, int], Decimal] = defaultdict(lambda: ZERO)
        premios: dict[tuple[str, date], Decimal] = defaultdict(lambda: ZERO)
        for m in apuracao.movimentos:
            # a retenção e a dispensa são do mês inteiro na corretora, com as vendas reais dele
            if (m.titular != titular or m.corretora is None or not m.base_irrf
                    or (m.data.year, m.data.month) < (desde.year, desde.month)):  # fmt: skip
                continue
            if m.tipo is TipoAtivo.OPCAO:  # a soma dos prêmios do dia, se positiva (art. 63 II)
                premios[(m.corretora, m.data)] += m.base_irrf
            else:
                vendas[(m.corretora, m.data.year, m.data.month)] += m.base_irrf
        for (corretora, dia), soma in premios.items():
            vendas[(corretora, dia.year, dia.month)] += max(soma, ZERO)
        saida: dict[tuple[str, int, int], Decimal] = {}
        for (corretora, ano, mes), soma in vendas.items():
            dia = fim_do_mes(ano, mes)
            imposto = soma * params.decimal("aliquota_irrf_alienacao", dia)
            dispensa = params.decimal("irrf_alienacao_dispensa", dia)
            saida[(corretora, ano, mes)] = _truncar(imposto) if imposto > dispensa else ZERO
        return saida

    b, c = retido(base), retido(cenario)
    return sum((max(v - b.get(k, ZERO), ZERO) for k, v in c.items()), ZERO)


def _irrf_day_trade(
    base: Apuracao, cenario: Apuracao, titular: int, desde: date, params: ParametrosFiscais
) -> Decimal:
    """1% a mais sobre o resultado positivo de day trade do dia por corretora, compensadas as
    perdas do dia (Lei 9.959/2000 art. 8º; IN RFB 1.585/2015 art. 65 caput e §4º). Estimativa."""

    def retido(apuracao: Apuracao) -> dict[tuple[str | None, date], Decimal]:
        dia_a_dia: dict[tuple[str | None, date], Decimal] = defaultdict(lambda: ZERO)
        for m in apuracao.movimentos:
            if m.titular == titular and m.categoria is Categoria.DAY_TRADE and m.data >= desde:
                dia_a_dia[(m.corretora, m.data)] += m.resultado
        return {
            k: _truncar(max(v, ZERO) * params.decimal("aliquota_irrf_day_trade", k[1]))
            for k, v in dia_a_dia.items()
        }  # fmt: skip

    b, c = retido(base), retido(cenario)
    return sum((max(v - b.get(k, ZERO), ZERO) for k, v in c.items()), ZERO)
