"""Carteira para a tela: posições numa data, na visão pedida, a distribuição pelo custo (por
ativo, tipo, setor ou corretora) e a trilha do preço médio de um ativo (os movimentos do motor,
com a regra de cada passo e a nota de origem)."""

import re
from collections import defaultdict
from collections.abc import Iterable, Mapping
from dataclasses import dataclass
from datetime import date
from decimal import Decimal
from enum import StrEnum
from pathlib import Path

from sqlalchemy import select

from coir import fontes
from coir.db.modelos import Operacao
from coir.db.sessao import conectar
from coir.domain.fiscal import Movimento, PosicaoAtivo, TermoAberto, TipoAtivo, Visao
from coir.domain.parametros import ReferenciasFiscais
from coir.domain.referencias import Referencias
from coir.servicos.relatorios import info_ativos

TIPOS = {
    TipoAtivo.ACAO: "Ação", TipoAtivo.UNIT: "Unit", TipoAtivo.ETF: "ETF",
    TipoAtivo.ETF_RF: "ETF de renda fixa", TipoAtivo.BDR: "BDR", TipoAtivo.FII: "FII/Fiagro",
    TipoAtivo.OPCAO: "Opção", TipoAtivo.FUTURO: "Futuro",
    TipoAtivo.DIREITO: "Direito/recibo/bônus de subscrição",
    TipoAtivo.FUNDO_INFRA: "FI-Infra/FIP-IE",
    TipoAtivo.FIP: "FIP", TipoAtivo.FIDC: "FIDC",
    TipoAtivo.SEM_TIPO: "Sem tipo",
}  # fmt: skip
RE_ORIGEM = re.compile(r"^(op|termo|nota):(\d+)")
# só a companhia tem setor no cadastro da CVM; fundo, ETF, BDR e derivativo entram pelo tipo
COM_SETOR = frozenset({TIPOS[TipoAtivo.ACAO], TIPOS[TipoAtivo.UNIT]})
SEM_SETOR = "Sem setor"


@dataclass(frozen=True)
class LinhaPosicao:
    ativo: int
    ticker: str
    tipo: str
    corretora: str  # vazio na visão por titular
    conta: int | None
    numero_conta: str
    vencimento: date | None
    quantidade: Decimal
    pm: Decimal
    custo: Decimal
    liquidacao: date | None = None  # compra a termo ainda não liquidada (fora do PM)
    venda_a_termo: bool = False  # venda a termo ainda não liquidada (ações ainda na carteira)
    nota: int | None = None  # termo: a nota da compra, se for uma só


def posicoes(
    carteira: list[PosicaoAtivo],
    contas: dict[int, str],
    titular: int | None,
    termos: Iterable[TermoAberto] = (),
    visao: Visao = Visao.TITULAR,
) -> list[LinhaPosicao]:
    """As posições abertas do titular, por tipo e ticker. A compra a termo ainda não liquidada
    vem numa linha própria logo abaixo do ativo, como na B3: não está na posição nem no PM."""
    linhas = [
        LinhaPosicao(
            ativo=p.ativo,
            ticker=p.ticker,
            tipo=TIPOS[p.tipo],
            corretora=p.corretora or "",
            conta=p.conta,
            numero_conta=contas.get(p.conta, "") if p.conta is not None else "",
            vencimento=p.vencimento,
            quantidade=p.quantidade,
            pm=p.pm,
            custo=p.custo,
        )
        for p in carteira
        if (titular is None or p.titular == titular) and p.quantidade != 0
    ]
    ordem = {id(x): x.tipo for x in linhas}
    grupos: dict[tuple[object, ...], list[TermoAberto]] = defaultdict(list)
    for t in termos:
        if titular is None or t.titular == titular:
            onde = {Visao.TITULAR: (t.titular,), Visao.CORRETORA: (t.titular, t.corretora),
                    Visao.CONTA: (t.titular, t.conta)}[visao]  # fmt: skip
            grupos[(*onde, t.ativo, t.liquidacao, t.cv)].append(t)
    for grupo in grupos.values():
        t = grupo[0]
        quantidade = sum((x.quantidade for x in grupo), Decimal(0))
        custo = sum((x.custo for x in grupo), Decimal(0))
        conta = t.conta if visao is Visao.CONTA else None
        linha = LinhaPosicao(
            ativo=t.ativo,
            ticker=t.ticker,
            tipo=(
                f"Termo · liquida em {t.liquidacao:%d/%m/%Y}"
                if t.cv == "C"
                else f"Venda a termo · entrega em {t.liquidacao:%d/%m/%Y}"
            ),
            corretora=t.corretora if visao is not Visao.TITULAR else "",
            conta=conta,
            numero_conta=contas.get(conta, "") if conta is not None else "",
            vencimento=None,
            quantidade=quantidade,
            pm=custo / quantidade,
            custo=custo,
            liquidacao=t.liquidacao,
            venda_a_termo=t.cv == "V",
            nota=t.nota if len({x.nota for x in grupo}) == 1 else None,
        )
        linhas.append(linha)
        ordem[id(linha)] = TIPOS[t.tipo]
    return sorted(linhas, key=lambda x: (ordem[id(x)], x.ticker, x.corretora, x.numero_conta,
                                         x.liquidacao or date.min))  # fmt: skip


class Agrupamento(StrEnum):
    """Como a rosca da carteira agrupa as posições."""

    ATIVO = "ativo"
    TIPO = "tipo"
    SETOR = "setor"  # ação e unit pelo setor da companhia (CVM); o resto pelo tipo
    CORRETORA = "corretora"  # pede as posições na visão por corretora


@dataclass(frozen=True)
class Fatia:
    nome: str
    valor: Decimal  # o custo ou, na carteira a mercado, o valor na data
    fracao: Decimal  # do total (0,25 = 25%)


@dataclass(frozen=True)
class Distribuicao:
    fatias: list[Fatia]  # da maior para a menor; "Outros" por último
    total: Decimal  # das posições que entram
    vendidas: int = 0  # posições vendidas (quantidade negativa): fora da rosca
    termos: int = 0  # compras e vendas a termo a liquidar: fora da rosca
    custo_zero: int = 0  # compradas sem custo (direito recebido, bonificação sem valor): fora dela
    sem_setor: int = 0  # por setor: ações e units sem setor encontrado (na fatia "Sem setor")


def tickers_com_setor(linhas: Iterable[LinhaPosicao]) -> frozenset[str]:
    """Os tickers que a rosca por setor procura no cadastro da CVM: ação e unit compradas."""
    return frozenset(
        p.ticker
        for p in linhas
        if p.tipo in COM_SETOR and p.liquidacao is None and p.quantidade > 0
    )


def setores(tickers: Iterable[str], refs: Referencias, fiscais: ReferenciasFiscais,
            pasta: Path) -> dict[str, str]:  # fmt: skip
    """Ticker -> setor da companhia: o CNPJ é o do Bens e Direitos (``info_ativos``), e o setor, o
    do cadastro de companhias abertas da CVM, no grupo curto do COIR. Ticker sem CNPJ ou com CNPJ
    sem setor fica de fora."""
    por_cnpj = fontes.setores(pasta)
    return {t: por_cnpj[i.cnpj] for t, i in info_ativos(tickers, refs, fiscais, pasta).items()
            if i.cnpj and i.cnpj in por_cnpj}  # fmt: skip


def repartir(grupos: Mapping[str, Decimal], maximo: int = 10) -> list[Fatia]:
    """Da maior para a menor; mais de ``maximo`` grupos: os menores viram "Outros"."""
    ordem = sorted(grupos.items(), key=lambda g: (-g[1], g[0]))
    if len(ordem) > maximo:
        resto = ordem[maximo:]
        outros = sum((v for _, v in resto), Decimal(0))
        ordem = [*ordem[:maximo], (f"Outros ({len(resto)})", outros)]
    total = sum(grupos.values(), Decimal(0))
    return [Fatia(nome, valor, valor / total) for nome, valor in ordem]


def distribuicao(
    linhas: Iterable[LinhaPosicao],
    agrupar: Agrupamento,
    maximo: int = 10,
    setores: Mapping[str, str] | None = None,
) -> Distribuicao:
    """A carteira repartida pelo custo de aquisição (o mesmo da grade; sem cotação de mercado).
    Entram só as posições compradas com custo: a vendida (receita, quantidade negativa), o termo
    a liquidar (ainda fora da posição, ou já comprometido com a entrega) e a comprada sem custo
    (direito recebido, bonificação sem valor atribuído: não teria fatia) ficam de fora e são
    contadas à parte. Mais de ``maximo`` grupos: os menores viram "Outros".

    Por setor (``setores``: ticker -> setor), a ação e a unit vão para o setor da companhia, ou
    para "Sem setor", contadas à parte; fundo, ETF, BDR, opção, direito e os demais tipos não têm
    setor no cadastro da CVM e entram pelo tipo (o custo da opção e do direito é um prêmio, não
    a ação)."""
    grupos: dict[str, Decimal] = defaultdict(lambda: Decimal(0))
    vendidas = termos = custo_zero = sem_setor = 0
    por_setor = setores or {}
    for p in linhas:
        if p.liquidacao is not None:
            termos += 1
        elif p.quantidade < 0:
            vendidas += 1
        elif p.custo <= 0:  # o motor não deixa custo negativo na comprada (eventos._acima_do_custo)
            custo_zero += 1
        else:
            if agrupar is Agrupamento.SETOR and p.tipo not in COM_SETOR:
                nome = p.tipo
            elif agrupar is Agrupamento.SETOR:
                nome = por_setor.get(p.ticker, "")
                if not nome:
                    sem_setor += 1
                    nome = SEM_SETOR
            else:
                nome = {Agrupamento.ATIVO: p.ticker, Agrupamento.TIPO: p.tipo,
                        Agrupamento.CORRETORA: p.corretora or "Sem corretora"}[agrupar]  # fmt: skip
            grupos[nome] += p.custo
    total = sum(grupos.values(), Decimal(0))
    return Distribuicao(repartir(grupos, maximo), total, vendidas, termos, custo_zero, sem_setor)


def trilha(movimentos: list[Movimento], titular: int | None, posicao: LinhaPosicao,
           ate: date) -> list[Movimento]:  # fmt: skip
    """Os passos do ativo até a data, na mesma visão da posição (conta ou corretora, se houver)."""
    return [
        m
        for m in movimentos
        if (titular is None or m.titular == titular)
        and m.ativo == posicao.ativo
        and m.data <= ate
        and (posicao.conta is None or m.conta == posicao.conta)
        and (not posicao.corretora or m.corretora == posicao.corretora)
    ]


def notas_das_operacoes(banco: Path) -> dict[int, int]:
    """Operação -> nota, para abrir a nota de um movimento."""
    with conectar(banco) as fabrica, fabrica() as s:
        return {op: nota for op, nota in s.execute(select(Operacao.id, Operacao.nota_id))}


def nota_de(origem: str, mapa: dict[int, int]) -> int | None:
    """A nota de origem de um movimento ("op:12,13", "termo:7", "nota:4"); eventos não têm."""
    m = RE_ORIGEM.match(origem)
    if m is None:
        return None
    numero = int(m[2])
    return numero if m[1] == "nota" else mapa.get(numero)
