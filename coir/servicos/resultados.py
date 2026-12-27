"""Tela Resultados: o resultado realizado por ativo e mês, os ganhos e as perdas por tipo, mercado e
dia da semana, e os futuros por mercadoria.

Só soma o que o motor já apurou (``Apuracao.movimentos``), sem regra fiscal nova. Como na apuração:
o prêmio da opção exercida está no resultado da ação, o futuro sai no encerramento e o day trade é
separado do comum. O ETF de renda fixa e o fundo de alíquota zero não passam pela apuração mensal:
aparecem com a categoria própria, e a conferência com a Apuração os desconta.
"""

from collections import defaultdict
from collections.abc import Callable, Iterable, Mapping, Sequence
from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal

from coir.domain.fiscal import (
    ZERO,
    Apuracao,
    Categoria,
    Grupo,
    MesApurado,
    Movimento,
    TipoAtivo,
)
from coir.engine.apuracao import FORA_DA_APURACAO
from coir.servicos.carteira import TIPOS
from coir.servicos.etiquetas import A_DEFINIR, SEM_ETIQUETA
from coir.servicos.painel import evolucao

FORA = "Fora da apuração"  # ETF de renda fixa (imposto na fonte) e fundo de alíquota zero
CATEGORIAS = {Categoria.COMUM: "Comum", Categoria.DAY_TRADE: "Day trade", Categoria.FII: "FII"}
FUTUROS = "Futuros"
MERCADOS = {
    Grupo.A_VISTA: "À vista", Grupo.TERMO: "Termo", Grupo.OPCOES: "Opções",
    Grupo.OPCOES_OUTROS: "Opções", Grupo.INDICE: FUTUROS, Grupo.DOLAR: FUTUROS,
    Grupo.JUROS: FUTUROS, Grupo.COMMODITY: FUTUROS,
}  # fmt: skip
VARIAS = "Mais de uma"  # o passo juntou contas de corretoras diferentes
OUTROS_CUSTOS = "Outros custos lançados"
DIAS = ("Segunda", "Terça", "Quarta", "Quinta", "Sexta", "Sábado", "Domingo")
# nome comum de cada raiz de contrato (3 letras); a que não está aqui aparece pela própria raiz
MERCADORIAS = {
    "WIN": "Mini-índice", "IND": "Índice", "WDO": "Minidólar", "DOL": "Dólar", "CCM": "Milho",
    "BGI": "Boi gordo", "ICF": "Café", "SJC": "Soja", "WSP": "Micro S&P 500", "ISP": "S&P 500",
    "BIT": "Bitcoin", "BTC": "Bitcoin em dólar", "ETR": "Ether", "SOL": "Solana",
}  # fmt: skip
CENTAVO = Decimal("0.01")
MAIORES = 5


@dataclass(frozen=True)
class Encerramento:
    """O resultado de um ativo num dia, numa categoria, corretora e sentido: a venda executada em
    vários negócios conta uma vez."""

    data: date
    ativo: str
    empresa: str
    corretora: str
    categoria: str
    mercado: str
    tipo: str
    cv: str
    quantidade: Decimal
    custos: Decimal
    resultado: Decimal
    origens: tuple[str, ...]  # de Movimento.origem, para abrir a nota
    encerra: bool = True  # False: só taxa ou ajuste de futuro, que não conta como operação
    etiqueta: str = SEM_ETIQUETA  # a estratégia (ver ``etiquetas_resultado``)

    @property
    def mercadoria(self) -> str:
        """Só em futuros: a raiz do contrato (WINZ26 -> WIN)."""
        return self.ativo[:3]


@dataclass(frozen=True)
class Pendente:
    """Ativo que o motor isolou (em geral, falta um evento): há operação fora do cálculo."""

    ativo: str
    colunas: frozenset[int]  # meses (ou anos, desde o início) incompletos


@dataclass(frozen=True)
class Resultados:
    """O período do titular: um ano ou desde o início."""

    ano: int | None  # None: desde o início
    itens: tuple[Encerramento, ...]
    # os mesmos resultados, com o encerramento separado quando as vendas do dia têm etiquetas
    # diferentes: à parte, para marcar não mudar a contagem de operações das outras abas
    por_etiqueta: tuple[Encerramento, ...]
    custos: tuple[tuple[date, Decimal], ...]  # lançados à mão, fora das notas (valor negativo)
    custos_sem_mes: (
        Decimal  # lançados em mês que a apuração não tem (antes da 1ª nota): fora do total
    )
    pendentes: tuple[Pendente, ...]
    apurado: Decimal  # o que a Apuração mensal soma no período, com o ganho isento
    meses: int

    @property
    def diferenca(self) -> Decimal:
        """O total da tabela menos o da Apuração mensal (sem o que não passa por ela)."""
        na_apuracao = (x.resultado for x in self.itens if x.categoria != FORA)
        return (sum(na_apuracao, ZERO) + sum((v for _, v in self.custos), ZERO)) - self.apurado

    @property
    def confere(self) -> bool:
        """Igual à Apuração, salvo o arredondamento dela: até cinco parcelas por mês (comum,
        isento, day trade, FII e PME), cada uma com até meio centavo."""
        return abs(self.diferenca) <= CENTAVO / 2 * 5 * max(self.meses, 1)


def periodo(
    apuracao: Apuracao, titular: int, ano: int | None, empresas: Mapping[str, str],
    etiquetas: Sequence[str] = (),
) -> Resultados:  # fmt: skip
    """``ano`` None: desde o início. ``empresas``: ticker -> nome (sem ele, o próprio ticker).
    ``etiquetas``: a de cada movimento da apuração, na ordem deles (vazio: nenhuma)."""
    com_etiqueta = [
        (m, e)
        for m, e in zip(
            apuracao.movimentos, etiquetas or [SEM_ETIQUETA] * len(apuracao.movimentos), strict=True
        )
        if m.titular == titular and ano in (None, m.data.year)
    ]
    movimentos = [m for m, _ in com_etiqueta]
    itens = tuple(_encerramentos(((m, SEM_ETIQUETA) for m in movimentos), empresas))
    meses = [m for m in apuracao.meses if m.titular == titular and ano in (None, m.ano)]
    apurados = {(m.ano, m.mes) for m in meses}
    lancados = [m for m in movimentos if _custo_lancado(m)]
    usados = [m for m in lancados if (m.data.year, m.data.month) in apurados]
    return Resultados(
        ano=ano,
        itens=itens,
        por_etiqueta=(
            tuple(_encerramentos(com_etiqueta, empresas))
            if any(e != SEM_ETIQUETA for _, e in com_etiqueta)
            else itens
        ),
        custos=tuple((m.data, m.resultado) for m in usados),
        custos_sem_mes=soma(lancados) - soma(usados),
        pendentes=tuple(_pendentes(apuracao, titular, ano)),
        apurado=_apurado(meses),
        meses=len(meses),
    )


def _pendentes(apuracao: Apuracao, titular: int, ano: int | None) -> Iterable[Pendente]:
    for i in apuracao.isolados:
        colunas = frozenset(a if ano is None else mes for a, mes in i.meses if ano in (None, a))
        if i.titular == titular and colunas:
            yield Pendente(i.ticker, colunas)


def tickers(apuracao: Apuracao, titular: int) -> frozenset[str]:
    """Os ativos com resultado, para procurar a empresa no cadastro (futuro não tem empresa)."""
    return frozenset(m.ticker for m in apuracao.movimentos if m.titular == titular and m.resultado
                     and m.ticker and MERCADOS[m.grupo] != FUTUROS)  # fmt: skip


def soma(itens: Iterable[Encerramento | Movimento]) -> Decimal:
    return sum((x.resultado for x in itens), ZERO)


def _custo_lancado(m: Movimento) -> bool:
    return m.origem.startswith("custo:")


def _so_taxa_ou_ajuste(m: Movimento) -> bool:
    """A taxa de permanência e o ajuste sem posição no livro: resultado do futuro no dia, sem
    contrato encerrado (o motor não põe quantidade; no vencimento, a origem não é a nota)."""
    return (m.tipo is TipoAtivo.FUTURO and m.categoria is Categoria.COMUM and not m.quantidade
            and m.origem.startswith("nota:"))  # fmt: skip


def _apurado(meses: Sequence[MesApurado]) -> Decimal:
    return sum((m.total for m in evolucao(meses)), ZERO)


def _encerramentos(
    movimentos: Iterable[tuple[Movimento, str]], empresas: Mapping[str, str]
) -> list[Encerramento]:
    grupos: dict[tuple[date, str, Categoria, Grupo, str | None, str | None, str],
                 list[Movimento]] = defaultdict(list)  # fmt: skip
    for m, etiqueta in movimentos:
        if m.resultado and not _custo_lancado(m):
            chave = (m.data, m.ticker, m.categoria, m.grupo, m.corretora, m.cv, etiqueta)
            grupos[chave].append(m)
    saida: list[Encerramento] = []
    for (*_, etiqueta), passos in grupos.items():
        m = passos[0]
        mercado = MERCADOS[m.grupo]
        saida.append(Encerramento(
            data=m.data, ativo=m.ticker,
            empresa=(nome_da_mercadoria(m.ticker[:3]) if mercado == FUTUROS
                     else empresas.get(m.ticker) or m.ticker),
            corretora=m.corretora or VARIAS,
            categoria=FORA if m.tipo in FORA_DA_APURACAO else CATEGORIAS[m.categoria],
            mercado=mercado, tipo=TIPOS[m.tipo], cv=m.cv or "",
            quantidade=sum((abs(x.quantidade) for x in passos), ZERO),
            custos=sum((x.custos for x in passos), ZERO),
            resultado=soma(passos),
            origens=tuple(x.origem for x in passos),
            encerra=not all(map(_so_taxa_ou_ajuste, passos)),
            etiqueta=etiqueta,
        ))  # fmt: skip
    return sorted(saida, key=lambda x: (x.data, x.ativo, x.categoria, x.corretora, x.cv,
                                        x.etiqueta))  # fmt: skip


def nome_da_mercadoria(raiz: str) -> str:
    nome = MERCADORIAS.get(raiz)
    return f"{nome} ({raiz})" if nome else raiz


def filtrar(itens: Iterable[Encerramento], corretora: str = "", categoria: str = "",
            mercado: str = "") -> list[Encerramento]:  # fmt: skip
    """Os itens que passam pelos filtros da tela (vazio: todos)."""
    return [x for x in itens
            if (not corretora or x.corretora == corretora)
            and (not categoria or x.categoria == categoria)
            and (not mercado or x.mercado == mercado)]  # fmt: skip


# --------------------------------------------------------------------------- ativo por mês (ou ano)
@dataclass(frozen=True)
class LinhaMatriz:
    nome: str
    categoria: str  # vazia com as categorias somadas
    valores: dict[int, Decimal]  # mês (1 a 12) ou ano -> resultado; sem operação, fica de fora
    total: Decimal


@dataclass(frozen=True)
class Matriz:
    colunas: tuple[int, ...]
    linhas: tuple[LinhaMatriz, ...]
    custos: LinhaMatriz | None
    total: LinhaMatriz
    maior: Decimal  # o maior valor, sem o sinal, entre as células dos ativos (força do fundo)


def matriz(
    itens: Sequence[Encerramento], custos: Iterable[tuple[date, Decimal]], *, por_ano: bool,
    por_empresa: bool, separar: bool, pendentes: Iterable[Pendente] = (),
) -> Matriz:  # fmt: skip
    """Uma linha por ativo (ou empresa) e uma coluna por mês (ou ano). ``separar``: uma linha para
    cada categoria do ativo; sem isso, comum e day trade se somam."""
    coluna: Callable[[date], int] = (lambda d: d.year) if por_ano else (lambda d: d.month)
    grupos: dict[tuple[str, str], list[tuple[date, Decimal]]] = defaultdict(list)
    for x in itens:
        nome = x.empresa if por_empresa else x.ativo
        grupos[nome, x.categoria if separar else ""].append((x.data, x.resultado))
    lancados = list(custos)
    todos = [p for ps in grupos.values() for p in ps] + lancados
    linhas = tuple(_linha(nome, categoria, grupos[nome, categoria], coluna)
                   for nome, categoria in sorted(grupos))  # fmt: skip
    anos = [d.year for d, _ in todos] + [a for p in pendentes if por_ano for a in p.colunas]
    return Matriz(
        colunas=_colunas(anos) if por_ano else tuple(range(1, 13)),
        linhas=linhas,
        custos=_linha(OUTROS_CUSTOS, "", lancados, coluna) if lancados else None,
        total=_linha("Total", "", todos, coluna),
        maior=max((abs(v) for x in linhas for v in x.valores.values()), default=ZERO),
    )


def _colunas(anos: Sequence[int]) -> tuple[int, ...]:
    return tuple(range(min(anos), max(anos) + 1)) if anos else ()


def _linha(nome: str, categoria: str, partes: Iterable[tuple[date, Decimal]],
           coluna: Callable[[date], int]) -> LinhaMatriz:  # fmt: skip
    valores: dict[int, Decimal] = defaultdict(lambda: ZERO)
    for dia, valor in partes:
        valores[coluna(dia)] += valor
    return LinhaMatriz(nome, categoria, dict(valores), sum(valores.values(), ZERO))


# -------------------------------------------------------------------------------- ganhos e perdas
@dataclass(frozen=True)
class Parte:
    """Os ganhos e as perdas de um grupo de encerramentos."""

    nome: str
    ganhos: Decimal
    perdas: Decimal  # <= 0
    quantos: int
    com_lucro: int

    @property
    def liquido(self) -> Decimal:
        return self.ganhos + self.perdas

    @property
    def acerto(self) -> Decimal:
        """Fração dos encerramentos com lucro."""
        return Decimal(self.com_lucro) / self.quantos if self.quantos else ZERO


def _parte(nome: str, itens: Sequence[Encerramento]) -> Parte:
    return Parte(
        nome,
        ganhos=sum((x.resultado for x in itens if x.resultado > 0), ZERO),
        perdas=sum((x.resultado for x in itens if x.resultado < 0), ZERO),
        quantos=sum(x.encerra for x in itens),
        com_lucro=sum(  # sobra da divisão não é lucro
            x.encerra and x.resultado >= CENTAVO / 2 for x in itens
        ),
    )


def por(itens: Iterable[Encerramento], chave: Callable[[Encerramento], str]) -> list[Parte]:
    """Um grupo por valor da chave, do maior resultado para o menor."""
    grupos: dict[str, list[Encerramento]] = defaultdict(list)
    for x in itens:
        grupos[chave(x)].append(x)
    return sorted((_parte(nome, xs) for nome, xs in grupos.items()),
                  key=lambda p: (-p.liquido, p.nome))  # fmt: skip


def dia_da_semana(x: Encerramento) -> str:
    return DIAS[x.data.weekday()]


@dataclass(frozen=True)
class GanhosPerdas:
    total: Parte
    por_tipo: list[Parte]
    por_mercado: list[Parte]
    por_dia: list[Parte]  # na ordem da semana
    maiores_ganhos: list[Parte]  # ativos com resultado positivo no período
    maiores_perdas: list[Parte]


def ganhos_e_perdas(itens: Sequence[Encerramento]) -> GanhosPerdas:
    ativos = por(itens, lambda x: x.ativo)
    return GanhosPerdas(
        total=_parte("Total", itens),
        por_tipo=por(itens, lambda x: x.tipo),
        por_mercado=por(itens, lambda x: x.mercado),
        por_dia=sorted(por(itens, dia_da_semana), key=lambda p: DIAS.index(p.nome)),
        maiores_ganhos=[p for p in ativos if p.liquido > 0][:MAIORES],
        maiores_perdas=[p for p in reversed(ativos) if p.liquido < 0][:MAIORES],
    )


def por_etiqueta(itens: Iterable[Encerramento]) -> list[Parte]:
    """Um grupo por etiqueta, do maior resultado para o menor; "A definir" e "Sem etiqueta" ficam
    no fim. Somam o total dos itens: cada encerramento tem uma etiqueta só."""
    fim = (A_DEFINIR, SEM_ETIQUETA)
    return sorted(por(itens, lambda x: x.etiqueta),
                  key=lambda p: fim.index(p.nome) + 1 if p.nome in fim else 0)  # fmt: skip


# ------------------------------------------------------------------------- futuros por mercadoria
@dataclass(frozen=True)
class LinhaFuturo:
    nome: str
    day_trade: Decimal
    comum: Decimal
    # do dia do encerramento, já descontados; os da abertura e dos ajustes diários também estão no
    # resultado, mas sem separação (o motor acumula o ajuste líquido)
    custos: Decimal
    contratos: tuple["LinhaFuturo", ...] = field(default=())

    @property
    def resultado(self) -> Decimal:
        return self.day_trade + self.comum


def mercadorias(itens: Iterable[Encerramento]) -> list[LinhaFuturo]:
    """Uma linha por mercadoria, da de maior resultado para a de menor, com os contratos dela."""
    raizes: dict[str, dict[str, list[Encerramento]]] = defaultdict(lambda: defaultdict(list))
    for x in itens:
        if x.mercado == FUTUROS:
            raizes[x.mercadoria][x.ativo].append(x)
    linhas = [
        _futuro(nome_da_mercadoria(raiz), [x for xs in contratos.values() for x in xs],
                tuple(_futuro(c, xs) for c, xs in sorted(
                    contratos.items(), key=lambda par: min(x.data for x in par[1]))))
        for raiz, contratos in raizes.items()
    ]  # fmt: skip
    return sorted(linhas, key=lambda x: (-x.resultado, x.nome))


def total_futuros(linhas: Iterable[LinhaFuturo]) -> LinhaFuturo:
    dt = comum = custos = ZERO
    for x in linhas:
        dt, comum, custos = dt + x.day_trade, comum + x.comum, custos + x.custos
    return LinhaFuturo("Total", dt, comum, custos)


def _futuro(
    nome: str, itens: Iterable[Encerramento], contratos: tuple[LinhaFuturo, ...] = ()
) -> LinhaFuturo:
    dt = comum = custos = ZERO
    for x in itens:
        custos += x.custos
        if x.categoria == CATEGORIAS[Categoria.DAY_TRADE]:
            dt += x.resultado
        else:
            comum += x.resultado
    return LinhaFuturo(nome, dt, comum, custos, contratos)
