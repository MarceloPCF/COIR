"""Carteira a valor de mercado, na data de um relatório consolidado da B3 que o usuário importou.

O preço e o valor são os que a B3 imprimiu para aquela data; o COIR não baixa cotação nem estima
preço para outro dia. O custo é o fiscal (preço médio por titular). Nada daqui entra no imposto:
é o ganho ou a perda que ainda não aconteceu.

- O valor de cada ativo é a soma do "Valor Atualizado" das linhas dele (corretoras, empréstimo),
  sem conta própria. Opção lançada e ação tomada emprestada entram negativas.
- Só compara com o custo o ativo cuja quantidade é a mesma no COIR e na B3: com quantidades
  diferentes, o valor é de um tanto de ações e o custo é de outro.
- Ativo sem preço no relatório aparece sem valor, nunca com zero.
- Futuros ficam de fora (o ajuste é pago todo dia: não há valor a receber), e as compras a termo
  em aberto também, como no preço médio.
"""

from collections import defaultdict
from collections.abc import Callable, Iterable, Mapping, Sequence
from dataclasses import dataclass
from datetime import date
from decimal import Decimal
from enum import StrEnum
from pathlib import Path

from sqlalchemy import select

from coir.db.modelos import PosicaoB3
from coir.db.sessao import conectar
from coir.domain.b3 import LinhaPosicao
from coir.domain.fiscal import ZERO, PosicaoAtivo, TipoAtivo
from coir.domain.parametros import ReferenciasFiscais, TiposAtivo
from coir.domain.referencias import RE_SERIE_OPCAO, Referencias
from coir.servicos.carteira import TIPOS, Distribuicao, repartir
from coir.servicos.conciliacao import RE_CODIGO, negocios_a_liquidar


class Situacao(StrEnum):
    CONFERE = "confere"  # mesma quantidade no COIR e na B3
    A_LIQUIDAR = "a_liquidar"  # a diferença são negócios que a B3 só liquida depois da data
    DIFERENTE = "diferente"  # quantidades diferentes: ver a Conciliação
    SO_B3 = "so_b3"  # sem posição no COIR (nota que falta, ativo isolado)
    SO_COIR = "so_coir"  # fora do relatório da B3


@dataclass(frozen=True)
class LinhaMercado:
    ticker: str
    tipo: str
    quantidade: Decimal  # no COIR; negativa se vendida
    quantidade_b3: Decimal
    custo: Decimal  # no COIR; negativo se vendida (o que entrou na venda)
    preco: Decimal | None  # de fechamento, na data do relatório
    valor: Decimal | None  # "Valor Atualizado" da B3, com sinal; None: sem preço no relatório
    situacao: Situacao

    @property
    def pm(self) -> Decimal:
        return self.custo / self.quantidade if self.quantidade else ZERO

    @property
    def resultado(self) -> Decimal | None:
        """Ganho ou perda se encerrasse pelo preço da data, sem custos nem imposto. Na posição
        vendida, o que entrou na venda menos o que custaria recomprar."""
        if self.valor is None or self.situacao is not Situacao.CONFERE:
            return None
        return self.valor - self.custo

    @property
    def variacao(self) -> Decimal | None:
        """O resultado como fração do custo (0,1 = 10%); None sem custo."""
        if self.resultado is None or not self.custo:
            return None
        return self.resultado / abs(self.custo)


@dataclass(frozen=True)
class CarteiraMercado:
    data: date
    linhas: tuple[LinhaMercado, ...]
    fora: tuple[tuple[str, Decimal | None], ...] = ()  # do relatório, mas não são ação nem opção
    futuros: int = 0  # contratos futuros no relatório da B3

    @property
    def sem_precos(self) -> bool:
        """O relatório foi importado por uma versão que não guardava o preço: importar de novo."""
        no_relatorio = [x for x in self.linhas if x.quantidade_b3]
        return bool(no_relatorio) and all(x.valor is None for x in no_relatorio)

    @property
    def comprado(self) -> Decimal:
        return sum((x.valor for x in self.linhas if x.valor and x.valor > 0), ZERO)

    @property
    def tem_valor(self) -> bool:
        """O total comprado é conhecido: há comprada com preço, ou só há posições vendidas. Com
        compradas e nenhum preço, o total não é zero, é desconhecido."""
        compradas = [x for x in self.linhas if (x.quantidade or x.quantidade_b3) > 0]
        return bool(self.linhas) and (not compradas or any(x.valor is not None for x in compradas))

    @property
    def custo_comprado(self) -> Decimal:
        """O custo das compradas com preço, inclusive as que valem zero (opção que virou pó): o
        custo de uma sem preço pareceria perda."""
        return sum((x.custo for x in self.linhas if x.valor is not None and x.quantidade > 0), ZERO)

    @property
    def valor_fora(self) -> Decimal:
        return sum((v for _, v in self.fora if v is not None), ZERO)

    @property
    def vendido(self) -> Decimal:
        """O que custaria recomprar as posições vendidas (negativo)."""
        return sum((x.valor for x in self.linhas if x.valor and x.valor < 0), ZERO)

    @property
    def comparaveis(self) -> tuple[LinhaMercado, ...]:
        return tuple(x for x in self.linhas if x.resultado is not None)

    @property
    def resultado(self) -> Decimal:
        """Só dos ativos comparáveis: a tela diz quantos ficaram de fora."""
        return sum((x.resultado for x in self.comparaveis if x.resultado is not None), ZERO)

    @property
    def variacao(self) -> Decimal | None:
        """O resultado sobre o custo dos mesmos ativos; None se nenhum tem com que comparar."""
        custo = sum((abs(x.custo) for x in self.comparaveis), ZERO)
        return self.resultado / custo if custo else None

    @property
    def distribuicao(self) -> Distribuicao:
        """As posições compradas, cada uma pela parte dela no valor da data."""
        compradas = {x.ticker: x.valor for x in self.linhas if x.valor and x.valor > 0}
        return Distribuicao(repartir(compradas), self.comprado)

    def participacao(self, linha: LinhaMercado) -> Decimal | None:
        """Parte do valor comprado (0,25 = 25%); posição vendida e ativo sem preço não têm."""
        if linha.valor is None or linha.valor <= 0:
            return None
        return linha.valor / self.comprado


def montar(
    dia: date,
    b3: Iterable[LinhaPosicao],
    posicoes: Iterable[PosicaoAtivo],
    a_liquidar: Mapping[str, Decimal],
    codigo: Callable[[str], str],
    tipos: TiposAtivo,
) -> CarteiraMercado:
    """``posicoes``: a carteira do titular na data (visão por titular). ``a_liquidar``: comprado
    menos vendido até a data e liquidado depois, por ativo. ``codigo``: o código que o COIR usa
    para o da B3 naquela data (trocas)."""
    futuros: set[str] = set()
    fora: list[tuple[str, Decimal | None]] = []
    grupos: dict[str, list[LinhaPosicao]] = defaultdict(list)
    for x in b3:
        if x.origem == "futuro":
            futuros.add(x.codigo)
        elif RE_CODIGO.match(x.codigo):
            grupos[codigo(x.codigo)].append(x)
        else:
            fora.append((x.codigo, x.valor))
    do_coir: dict[str, PosicaoAtivo] = {}
    for p in posicoes:
        if not p.quantidade:
            continue
        if (outra := do_coir.get(p.ticker)) is not None:  # mesmo código em mais de um ativo
            p = p.model_copy(update={"quantidade": outra.quantidade + p.quantidade,
                                     "custo": outra.custo + p.custo})  # fmt: skip
        do_coir[p.ticker] = p
    linhas = [
        _linha(t, grupos.get(t, []), do_coir.get(t), a_liquidar.get(t, ZERO), tipos)
        for t in set(grupos) | set(do_coir)
    ]
    # empréstimo tomado e devolvido, ou os dois lados iguais: nada em carteira
    linhas = [x for x in linhas if x.quantidade or x.quantidade_b3]
    linhas.sort(key=lambda x: (x.valor is None, -(x.valor or ZERO), x.ticker))
    return CarteiraMercado(dia, tuple(linhas), tuple(fora), len(futuros))


def _linha(
    ticker: str, b3: Sequence[LinhaPosicao], coir: PosicaoAtivo | None, a_liquidar: Decimal,
    tipos: TiposAtivo,
) -> LinhaMercado:  # fmt: skip
    na_b3 = sum((x.quantidade for x in b3), ZERO)
    no_coir = coir.quantidade if coir else ZERO
    if no_coir == na_b3:
        situacao = Situacao.CONFERE
    elif no_coir - a_liquidar == na_b3:
        situacao = Situacao.A_LIQUIDAR
    elif not b3:
        situacao = Situacao.SO_COIR
    else:
        situacao = Situacao.DIFERENTE if no_coir else Situacao.SO_B3
    # uma linha sem valor deixa o ativo sem valor: a soma das outras pareceria a posição toda
    valores = [x.valor for x in b3 if x.valor is not None]
    valor = sum(valores, ZERO) if b3 and len(valores) == len(b3) else None
    if coir:
        tipo = coir.tipo
    else:
        tipo = TipoAtivo.OPCAO if RE_SERIE_OPCAO.match(ticker) else tipos.tipo_ou_sem(ticker)
    return LinhaMercado(
        ticker=ticker, tipo=TIPOS[tipo], quantidade=no_coir, quantidade_b3=na_b3,
        custo=coir.custo if coir else ZERO, preco=_preco(b3), valor=valor, situacao=situacao,
    )  # fmt: skip


def _preco(b3: Sequence[LinhaPosicao]) -> Decimal | None:
    """O preço impresso; na opção, que só traz o valor, o valor por unidade. None se faltar ou se
    as linhas do ativo não concordarem."""
    precos: set[Decimal] = set()
    for x in b3:
        if x.preco is not None:
            precos.add(x.preco)
        elif x.valor is not None and x.quantidade:
            precos.add(x.valor / x.quantidade)
    return precos.pop() if len(precos) == 1 else None


def do_banco(
    banco: Path, refs: Referencias, fiscais: ReferenciasFiscais, titular: int, dia: date,
    posicoes: Iterable[PosicaoAtivo],
) -> CarteiraMercado:  # fmt: skip
    """A carteira na data ``dia``, uma das de ``conciliacao.datas_b3``. ``posicoes``: a do COIR no
    fim do dia, por titular (de todos os titulares, como em ``carteira_banco``)."""
    with conectar(banco) as fabrica, fabrica() as s:
        b3 = [
            LinhaPosicao.model_validate(
                {c: getattr(x, c) for c in LinhaPosicao.model_fields}
            )
            for x in s.scalars(select(PosicaoB3).where(PosicaoB3.titular_id == titular,
                                                       PosicaoB3.data == dia))
        ]  # fmt: skip
        pendentes: dict[str, Decimal] = defaultdict(Decimal)
        for (_, papel), q in negocios_a_liquidar(s, titular, dia, fiscais).items():
            pendentes[papel] += q
    return montar(dia, b3, [p for p in posicoes if p.titular == titular], pendentes,
                  lambda t: refs.ticker_na_data(t, dia), fiscais.tipos)  # fmt: skip
