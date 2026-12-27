"""Painel de FIIs e Fiagros: quanto cada fundo pesa, quanto pagou em 12 meses e quanto isso
representa do que foi investido.

O rendimento sobre o custo é o recebido (líquido) dividido pelo custo médio das cotas no período. O
custo médio é a média do custo no fim de cada mês em que o fundo estava na carteira. O mês do
pagamento olha para o fim do mês anterior, porque o fundo costuma pagar a quem tinha a cota ali.
Assim o desdobramento não distorce a conta (o custo não muda), e comprar mais cotas em
dezembro não dilui o que os outros meses renderam. O resultado não é projetado para um ano: quem
tem o fundo há três meses vê o rendimento de três meses.

A amortização fica de fora: devolve parte do custo e não é rendimento.
"""

from calendar import monthrange
from collections import defaultdict
from collections.abc import Callable, Collection, Iterable, Mapping
from dataclasses import dataclass
from datetime import date
from decimal import Decimal

from coir.domain.fiscal import ZERO, PosicaoAtivo, TipoAtivo
from coir.domain.parametros import TiposAtivo
from coir.domain.proventos import Provento, TipoProvento
from coir.servicos.valor_mercado import CarteiraMercado, Situacao

MESES = 12


@dataclass(frozen=True)
class LinhaFii:
    ticker: str
    quantidade: Decimal  # zero: fora da carteira, mas pagou no período
    custo: Decimal
    valor: Decimal | None  # de mercado, se há relatório da B3 na data com a mesma quantidade
    peso: Decimal | None  # parte do fundo entre os FIIs (0 a 1); None se não está na carteira
    recebido: Decimal  # líquido, no período
    meses_pagos: int
    custo_medio: Decimal | None  # None: em nenhum fim de mês do período estava na carteira
    isolado: bool = False  # fora do cálculo (falta um evento): quantidade zero não é venda

    @property
    def pm(self) -> Decimal:
        return self.custo / self.quantidade if self.quantidade else ZERO

    @property
    def rendimento(self) -> Decimal | None:
        """Recebido no período sobre o custo médio (0,09 = 9%)."""
        return self.recebido / self.custo_medio if self.custo_medio else None


@dataclass(frozen=True)
class MesFii:
    ano: int
    mes: int
    recebido: Decimal
    custo: Decimal  # de todos os FIIs, no fim do mês anterior
    recebido_com_custo: Decimal  # só dos fundos que estão em `custo`

    @property
    def rendimento(self) -> Decimal | None:
        return self.recebido_com_custo / self.custo if self.custo else None


@dataclass(frozen=True)
class PainelFii:
    ate: date
    linhas: tuple[LinhaFii, ...]  # do maior peso para o menor; os fora da carteira por último
    meses: tuple[MesFii, ...]  # os do período, do mais antigo ao de `ate`
    custo: Decimal
    valor: Decimal | None  # None se algum fundo está sem valor de mercado
    parte_da_carteira: Decimal | None  # dos FIIs no total comprado, na mesma base do peso
    custo_medio: Decimal | None
    com_relatorio: bool = False  # há relatório da B3 na data, com ou sem os preços

    @property
    def pelo_mercado(self) -> bool:
        """O peso é pelo valor de mercado; senão, pelo custo."""
        return self.valor is not None

    @property
    def tem_custo(self) -> bool:
        """Há fundo na carteira; só com isolados, o custo é desconhecido, e não zero."""
        return any(x.quantidade for x in self.linhas) or not any(x.isolado for x in self.linhas)

    @property
    def recebido(self) -> Decimal:
        return sum((x.recebido for x in self.linhas), ZERO)

    @property
    def sem_custo(self) -> tuple[LinhaFii, ...]:
        """Pagaram, mas o COIR não tem o custo em nenhum mês do período (isolado, ou nota que
        falta): entram no recebido e ficam fora do rendimento. A tela avisa."""
        return tuple(x for x in self.linhas if x.recebido and not x.custo_medio)

    @property
    def rendimento(self) -> Decimal | None:
        """Só dos fundos com custo conhecido: o que os outros pagaram inflaria a conta."""
        if not self.custo_medio:
            return None
        return sum((x.recebido for x in self.linhas if x.custo_medio), ZERO) / self.custo_medio


def periodo(ate: date, meses: int = MESES) -> list[tuple[int, int]]:
    """Os últimos `meses` meses até o de `ate`, inclusive, como (ano, mês)."""
    fim = ate.year * 12 + ate.month - 1
    return [((m := fim - i) // 12, m % 12 + 1) for i in reversed(range(meses))]


def fim_do_mes_anterior(ano: int, mes: int) -> date:
    ano, mes = (ano, mes - 1) if mes > 1 else (ano - 1, 12)
    return date(ano, mes, monthrange(ano, mes)[1])


def datas(ate: date, meses: int = MESES) -> list[date]:
    """As datas em que ``painel`` precisa da carteira."""
    return [*(fim_do_mes_anterior(*m) for m in periodo(ate, meses)), ate]


def painel(
    ate: date,
    carteiras: Mapping[date, Iterable[PosicaoAtivo]],
    proventos: Iterable[Provento],
    tipos: TiposAtivo,
    codigo_atual: Callable[[str], str],
    mercado: CarteiraMercado | None = None,
    isolados: Iterable[str] = (),
    meses: int = MESES,
) -> PainelFii:
    """``carteiras``: as do titular, por titular, em cada uma das ``datas``. ``mercado``: a
    carteira a valor de mercado em `ate`, se há relatório da B3 dessa data. ``isolados``: os
    ativos que o motor deixou fora do cálculo até `ate` (falta um evento)."""
    janela = periodo(ate, meses)
    recebido = _recebidos(proventos, ate, janela, tipos, codigo_atual)
    custos = [_custos(carteiras[fim_do_mes_anterior(*m)], codigo_atual) for m in janela]
    todas = [p for p in carteiras[ate] if p.quantidade > 0]
    cotas: dict[str, Decimal] = defaultdict(Decimal)
    for p in todas:
        if p.tipo is TipoAtivo.FII:
            cotas[codigo_atual(p.ticker)] += p.quantidade
    hoje = _custos(todas, codigo_atual)
    valores = {t: v for t, v in _valores(mercado, codigo_atual).items() if t in hoje}
    pelo_mercado = bool(hoje) and len(valores) == len(hoje)
    pesos = valores if pelo_mercado else hoje
    total = sum(pesos.values(), ZERO)
    fora = {t for x in isolados if tipos.tipo_ou_sem(t := codigo_atual(x)) is TipoAtivo.FII}
    linhas = [
        LinhaFii(
            ticker=t, quantidade=cotas.get(t, ZERO), custo=hoje.get(t, ZERO), valor=valores.get(t),
            peso=pesos[t] / total if t in hoje and total else None,
            recebido=sum(recebido.get(t, {}).values(), ZERO), meses_pagos=len(recebido.get(t, {})),
            custo_medio=_media([c.get(t, ZERO) for c in custos]), isolado=t in fora,
        )
        for t in set(hoje) | set(recebido) | fora  # o isolado aparece mesmo sem ter pago
    ]  # fmt: skip
    linhas.sort(key=lambda x: (x.peso is None, -(x.peso or ZERO), x.ticker))
    total_custo = sum(hoje.values(), ZERO)
    total_valor = total if pelo_mercado else None
    return PainelFii(
        ate=ate, linhas=tuple(linhas),
        meses=tuple(_mes(m, recebido, c) for m, c in zip(janela, custos, strict=True)),
        custo=total_custo, valor=total_valor,
        parte_da_carteira=_parte(total_custo, total_valor, todas, mercado),
        custo_medio=_media([sum(c.values(), ZERO) for c in custos]),
        com_relatorio=mercado is not None,
    )  # fmt: skip


def _recebidos(
    proventos: Iterable[Provento], ate: date, janela: Collection[tuple[int, int]],
    tipos: TiposAtivo, codigo_atual: Callable[[str], str],
) -> dict[str, dict[tuple[int, int], Decimal]]:  # fmt: skip
    """Líquido recebido por fundo e mês do pagamento."""
    saida: dict[str, dict[tuple[int, int], Decimal]] = {}
    for p in proventos:
        mes, ativo = (p.data.year, p.data.month), codigo_atual(p.codigo)
        if (
            mes in janela
            and p.data <= ate
            and p.tipo not in (TipoProvento.RESTITUICAO_CAPITAL, TipoProvento.FORA_DO_ESCOPO)
            and tipos.tipo_ou_sem(ativo) is TipoAtivo.FII
        ):
            do_fundo = saida.setdefault(ativo, {})
            do_fundo[mes] = do_fundo.get(mes, ZERO) + p.liquido
    return saida


def _mes(
    mes: tuple[int, int], recebido: Mapping[str, Mapping[tuple[int, int], Decimal]],
    custos: Mapping[str, Decimal],
) -> MesFii:  # fmt: skip
    pagos = {t: r[mes] for t, r in recebido.items() if mes in r}
    return MesFii(*mes, sum(pagos.values(), ZERO), sum(custos.values(), ZERO),
                  sum((v for t, v in pagos.items() if custos.get(t)), ZERO))  # fmt: skip


def _custos(
    carteira: Iterable[PosicaoAtivo], codigo_atual: Callable[[str], str]
) -> dict[str, Decimal]:
    saida: dict[str, Decimal] = {}
    for p in carteira:
        if p.tipo is TipoAtivo.FII and p.quantidade > 0:
            t = codigo_atual(p.ticker)
            saida[t] = saida.get(t, ZERO) + p.custo
    return saida


def _valores(
    mercado: CarteiraMercado | None, codigo_atual: Callable[[str], str]
) -> dict[str, Decimal]:
    """Só o valor da mesma quantidade que o COIR tem: o de outra daria um peso errado."""
    if mercado is None:
        return {}
    return {codigo_atual(x.ticker): x.valor for x in mercado.linhas
            if x.valor is not None and x.situacao is Situacao.CONFERE}  # fmt: skip


def _media(custos: Iterable[Decimal]) -> Decimal | None:
    com_posicao = [c for c in custos if c > 0]
    return sum(com_posicao, ZERO) / len(com_posicao) if com_posicao else None


def _parte(
    custo: Decimal, valor: Decimal | None, carteira: Iterable[PosicaoAtivo],
    mercado: CarteiraMercado | None,
) -> Decimal | None:  # fmt: skip
    """Pelo mercado só se nenhum ativo comprado ficou sem preço; senão, a parte sairia maior."""
    if mercado is not None and valor is not None:
        if any(x.valor is None and x.quantidade >= 0 for x in mercado.linhas):
            return None
        return valor / mercado.comprado if mercado.comprado else None
    total = sum((p.custo for p in carteira if p.tipo is not TipoAtivo.FUTURO), ZERO)
    return custo / total if total else None
