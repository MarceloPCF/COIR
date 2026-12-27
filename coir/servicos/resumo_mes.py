"""Resumo do mês: compras, vendas, custos por taxa, IRRF, proventos e o que sobra, com o resultado
apurado ao lado.

Só soma o que está nas notas gravadas, nos proventos e na apuração, sem regra fiscal nova. Vale a
data do pregão (no provento, a do pagamento): o dinheiro da nota entra ou sai da conta dias depois.
As operações a termo aparecem à parte, porque não entram no líquido da nota (liquidam no
vencimento). A conta de cada mês fecha com o líquido impresso nas notas:

    vendas - compras + futuros - custos - IRRF + IRRF que a corretora não descontou = líquido
"""

from collections import defaultdict
from collections.abc import Iterable, Mapping, Sequence
from dataclasses import dataclass, replace
from datetime import date
from decimal import Decimal
from pathlib import Path

from sqlalchemy import Executable, select

from coir.db.modelos import Conta, NotaCorretagem, NotaCusto, Operacao
from coir.db.sessao import conectar
from coir.domain.fiscal import ZERO, MesApurado, OutroCusto
from coir.domain.nota import ROTULO_AJUSTE, CategoriaCusto, Segmento
from coir.domain.proventos import Provento, TipoProvento
from coir.servicos.nota_manual import ROTULOS
from coir.servicos.painel import evolucao

Mes = tuple[int, int]  # (ano, mês)
NOMES_CUSTO = (*ROTULOS.values(), ROTULO_AJUSTE)  # na ordem da nota
EM_BENS = "evento:"  # origem do dividendo pago em ações de outra empresa: não é dinheiro


@dataclass(frozen=True)
class NotasDoMes:
    """As notas de um mês somadas."""

    notas: int
    compras: Decimal  # Bovespa, sem o termo, como no "Resumo dos Negócios" da nota
    vendas: Decimal
    termo_compras: Decimal  # fora do líquido da nota
    termo_vendas: Decimal
    futuros: Decimal  # BM&F: ajustes e day trade do mês, crédito positivo
    custos: Mapping[str, Decimal]  # nome da taxa -> valor; só as cobradas, na ordem da nota
    irrf: Decimal  # 0,005% impresso
    irrf_day_trade: Decimal  # 1% impresso
    liquido: Decimal  # soma do líquido impresso, crédito positivo

    @property
    def total_custos(self) -> Decimal:
        return sum(self.custos.values(), ZERO)

    @property
    def irrf_fora(self) -> Decimal:
        """IRRF impresso que a corretora não descontou no líquido da nota."""
        antes = self.vendas - self.compras + self.futuros - self.total_custos
        return self.liquido - (antes - self.irrf - self.irrf_day_trade)


@dataclass(frozen=True)
class ResumoMes:
    ano: int  # 0 na soma de anos diferentes
    mes: int  # 0 na soma de meses
    notas: NotasDoMes
    outros_custos: Decimal  # lançados à mão, fora das notas
    proventos: Mapping[TipoProvento, Decimal]  # líquido creditado, sem a devolução de capital
    capital: Decimal  # restituição de capital e amortização: dinheiro, mas não é rendimento
    resultado: Decimal | None  # o da Apuração mensal, com o ganho isento; None: mês sem apuração
    provisorio: bool  # ativo fora do cálculo: as notas dele estão na soma, mas não no resultado

    @property
    def total_custos(self) -> Decimal:
        """Os das notas e os lançados à mão."""
        return self.notas.total_custos + self.outros_custos

    @property
    def total_irrf(self) -> Decimal:
        return self.notas.irrf + self.notas.irrf_day_trade

    @property
    def total_proventos(self) -> Decimal:
        return sum(self.proventos.values(), ZERO)

    @property
    def volume(self) -> Decimal:
        """Compras e vendas, com as a termo. Futuro não tem valor de compra: fica de fora."""
        n = self.notas
        return n.compras + n.vendas + n.termo_compras + n.termo_vendas

    @property
    def liquido(self) -> Decimal:
        """O que entrou (ou saiu, negativo) pelas notas, custos lançados e proventos do mês. Não é o
        extrato da conta: a liquidação do termo não tem nota, e a amortização de fundo que não
        reduz o custo não vira provento."""
        return self.notas.liquido - self.outros_custos + self.total_proventos + self.capital

    @property
    def parcelas(self) -> list[tuple[str, Decimal]]:
        """A conta que dá o ``liquido``, com o sinal de cada parcela.

        As zeradas ficam de fora, menos vendas e compras."""
        n = self.notas
        outras = (
            ("Futuros (ajustes e day trade)", n.futuros), ("Custos das notas", -n.total_custos),
            ("IRRF das notas", -self.total_irrf),
            ("IRRF que a corretora não descontou", n.irrf_fora),
            ("Outros custos lançados", -self.outros_custos), ("Proventos", self.total_proventos),
            ("Capital devolvido", self.capital),
        )  # fmt: skip
        return [("Vendas", n.vendas), ("Compras", -n.compras), *(p for p in outras if p[1])]


SEM_NOTAS = NotasDoMes(0, ZERO, ZERO, ZERO, ZERO, ZERO, {}, ZERO, ZERO, ZERO)


def _consultas(titular: int) -> tuple[Executable, Executable, Executable]:
    """As notas do titular, os negócios da Bovespa e as linhas de custo."""
    dele = Conta.titular_id == titular
    notas = (
        select(NotaCorretagem.id, NotaCorretagem.data_pregao, NotaCorretagem.segmento,
               NotaCorretagem.valor_operacoes, NotaCorretagem.custos_total, NotaCorretagem.irrf,
               NotaCorretagem.irrf_day_trade, NotaCorretagem.liquido)
        .join(Conta, NotaCorretagem.conta_id == Conta.id).where(dele)
    )  # fmt: skip
    operacoes = (
        select(Operacao.nota_id, Operacao.cv, Operacao.mercado, Operacao.total)
        .join(NotaCorretagem, Operacao.nota_id == NotaCorretagem.id)
        .join(Conta, NotaCorretagem.conta_id == Conta.id)
        .where(dele, NotaCorretagem.segmento == Segmento.BOVESPA.value)
    )  # fmt: skip
    custos = (
        select(NotaCusto.nota_id, NotaCusto.categoria, NotaCusto.rotulo, NotaCusto.valor)
        .join(NotaCorretagem, NotaCusto.nota_id == NotaCorretagem.id)
        .join(Conta, NotaCorretagem.conta_id == Conta.id).where(dele)
    )  # fmt: skip
    return notas, operacoes, custos


def das_notas(banco: Path, titular: int) -> dict[Mes, NotasDoMes]:
    """As notas do titular somadas por mês do pregão (todos os anos)."""
    notas, operacoes, custos = _consultas(titular)
    mes_da_nota: dict[int, Mes] = {}
    somas: dict[Mes, dict[str, Decimal]] = defaultdict(lambda: defaultdict(lambda: ZERO))
    taxas: dict[Mes, dict[str, Decimal]] = defaultdict(lambda: defaultdict(lambda: ZERO))
    quantas: dict[Mes, int] = defaultdict(int)
    with conectar(banco) as fabrica, fabrica() as s:
        sem_linha: dict[int, Decimal] = {}  # custo da nota que não está nas linhas de custo
        for n in s.execute(notas):
            mes = mes_da_nota[n.id] = (n.data_pregao.year, n.data_pregao.month)
            quantas[mes] += 1
            sem_linha[n.id] = n.custos_total
            soma = somas[mes]
            soma["irrf"] += n.irrf
            soma["irrf_day_trade"] += n.irrf_day_trade
            soma["liquido"] += n.liquido
            if n.segmento != Segmento.BOVESPA.value:
                soma["futuros"] += n.valor_operacoes
        for o in s.execute(operacoes):
            campo = "compras" if o.cv == "C" else "vendas"
            somas[mes_da_nota[o.nota_id]][f"termo_{campo}" if o.mercado == "TERMO" else campo] += (
                o.total
            )
        for c in s.execute(custos):
            taxas[mes_da_nota[c.nota_id]][_nome(c.categoria, c.rotulo)] += c.valor
            sem_linha[c.nota_id] -= c.valor
        for id_nota, resto in sem_linha.items():  # BM&F: os impostos têm campo próprio no resumo
            taxas[mes_da_nota[id_nota]][ROTULOS[CategoriaCusto.IMPOSTOS]] += resto
    return {
        mes: NotasDoMes(
            notas=quantas[mes], compras=x["compras"], vendas=x["vendas"],
            termo_compras=x["termo_compras"], termo_vendas=x["termo_vendas"], futuros=x["futuros"],
            custos={nome: taxas[mes][nome] for nome in NOMES_CUSTO if taxas[mes][nome]},
            irrf=x["irrf"], irrf_day_trade=x["irrf_day_trade"], liquido=x["liquido"],
        )
        for mes, x in sorted(somas.items())
    }  # fmt: skip


def _nome(categoria: str, rotulo: str) -> str:
    """O rótulo impresso muda de corretora para corretora: vale o da categoria."""
    return ROTULO_AJUSTE if rotulo == ROTULO_AJUSTE else ROTULOS[CategoriaCusto(categoria)]


def meses(
    notas: Mapping[Mes, NotasDoMes], proventos: Iterable[Provento], lancados: Iterable[OutroCusto],
    apurados: Sequence[MesApurado], ate: date, ano: int | None = None,
) -> list[ResumoMes]:  # fmt: skip
    """Os meses com algum lançamento até ``ate``, em ordem; ``ano`` None: desde o início. Tudo de um
    titular só."""
    recebidos: dict[Mes, dict[TipoProvento, Decimal]] = defaultdict(
        lambda: defaultdict(lambda: ZERO)
    )
    for p in proventos:
        if p.data <= ate and not p.origem.startswith(EM_BENS):
            recebidos[p.data.year, p.data.month][p.tipo] += p.liquido
    custos: dict[Mes, Decimal] = defaultdict(lambda: ZERO)
    for c in lancados:
        custos[c.ano, c.mes] += c.valor
    resultado = {(m.ano, m.mes): m.total for m in evolucao(apurados)}
    provisorios = {(m.ano, m.mes) for m in apurados if m.provisorio}
    saida: list[ResumoMes] = []
    # o motor apura todos os meses do período: o que não tem nada lançado nem resultado fica de fora
    com_algo = {*notas, *recebidos, *custos, *(m for m, valor in resultado.items() if valor)}
    for mes in sorted(com_algo):
        if mes > (ate.year, ate.month) or ano not in (None, mes[0]):
            continue
        tipos = dict(recebidos.get(mes, {}))
        capital = tipos.pop(TipoProvento.RESTITUICAO_CAPITAL, ZERO)
        saida.append(ResumoMes(
            ano=mes[0], mes=mes[1], notas=notas.get(mes, SEM_NOTAS),
            outros_custos=custos.get(mes, ZERO),
            proventos={t: tipos[t] for t in TipoProvento if t in tipos}, capital=capital,
            resultado=resultado.get(mes), provisorio=mes in provisorios,
        ))  # fmt: skip
    return saida


def por_ano(lista: Iterable[ResumoMes]) -> list[ResumoMes]:
    grupos: dict[int, list[ResumoMes]] = defaultdict(list)
    for m in lista:
        grupos[m.ano].append(m)
    return [replace(somar(do_ano), ano=ano) for ano, do_ano in sorted(grupos.items())]


def somar(lista: Sequence[ResumoMes]) -> ResumoMes:
    """Os meses somados, cada taxa e cada tipo de provento por si."""
    notas = [m.notas for m in lista]
    taxas = [n.custos for n in notas]
    tipos = [m.proventos for m in lista]
    resultados = [m.resultado for m in lista if m.resultado is not None]

    def soma(valores: Iterable[Decimal]) -> Decimal:
        return sum(valores, ZERO)

    return ResumoMes(
        ano=0, mes=0,
        notas=NotasDoMes(
            notas=sum(n.notas for n in notas), compras=soma(n.compras for n in notas),
            vendas=soma(n.vendas for n in notas),
            termo_compras=soma(n.termo_compras for n in notas),
            termo_vendas=soma(n.termo_vendas for n in notas),
            futuros=soma(n.futuros for n in notas),
            custos={nome: soma(t.get(nome, ZERO) for t in taxas) for nome in NOMES_CUSTO
                    if any(nome in t for t in taxas)},
            irrf=soma(n.irrf for n in notas), irrf_day_trade=soma(n.irrf_day_trade for n in notas),
            liquido=soma(n.liquido for n in notas),
        ),
        outros_custos=soma(m.outros_custos for m in lista),
        proventos={t: soma(p.get(t, ZERO) for p in tipos) for t in TipoProvento
                   if any(t in p for p in tipos)},
        capital=soma(m.capital for m in lista),
        resultado=soma(resultados) if resultados else None,
        provisorio=any(m.provisorio for m in lista),
    )  # fmt: skip
