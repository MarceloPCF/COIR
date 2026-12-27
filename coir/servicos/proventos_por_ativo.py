"""Proventos por ativo, no ano ou em todos os anos: quem mais pagou e quanto isso pesa no total.

Só soma os proventos já classificados. O ano é o da declaração, como na tela Proventos: o JCP
creditado num ano e pago no seguinte conta no do crédito. A restituição de capital e a amortização
ficam de fora, porque reduzem o custo e não são rendimento. O dividendo pago em ações de outra
empresa entra, porque é rendimento; no resumo do mês não entra, porque lá só conta dinheiro.
"""

from collections import defaultdict
from collections.abc import Callable, Iterable
from dataclasses import dataclass
from decimal import Decimal

from coir.domain.fiscal import ZERO
from coir.domain.proventos import Provento, TipoProvento


@dataclass(frozen=True)
class LinhaAtivo:
    ativo: str  # o código atual, se a empresa o trocou
    itens: tuple[Provento, ...]  # do mais recente ao mais antigo
    por_ano: dict[int, Decimal]  # líquido recebido; ano sem provento fica de fora
    por_tipo: dict[TipoProvento, Decimal]
    total: Decimal
    participacao: Decimal  # fração do total (0 a 1)

    @property
    def pagamentos(self) -> int:
        return len(self.itens)


@dataclass(frozen=True)
class PorAtivo:
    anos: tuple[int, ...]  # do primeiro ao último com provento, inclusive os vazios do meio
    linhas: tuple[LinhaAtivo, ...]  # do que mais pagou para o que menos pagou
    por_ano: dict[int, Decimal]
    total: Decimal

    @property
    def pagamentos(self) -> int:
        return sum(x.pagamentos for x in self.linhas)


def por_ativo(
    proventos: Iterable[Provento], codigo_atual: Callable[[str], str], ano: int | None = None
) -> PorAtivo:
    """``ano`` None: desde o início."""
    grupos: dict[str, list[Provento]] = defaultdict(list)
    for p in proventos:
        if p.tipo is not TipoProvento.RESTITUICAO_CAPITAL and ano in (None, p.ano_declaracao):
            grupos[codigo_atual(p.codigo)].append(p)
    todos = [p for ps in grupos.values() for p in ps]
    total = _soma(todos)
    linhas = [
        LinhaAtivo(
            ativo=ativo, itens=tuple(sorted(ps, key=lambda p: p.data, reverse=True)),
            por_ano=_somas(ps, lambda p: p.ano_declaracao),
            por_tipo=_somas(ps, lambda p: p.tipo), total=_soma(ps),
            participacao=_soma(ps) / total if total else ZERO,
        )
        for ativo, ps in grupos.items()
    ]  # fmt: skip
    anos = [p.ano_declaracao for p in todos]
    return PorAtivo(
        anos=tuple(range(min(anos), max(anos) + 1)) if anos else (),
        linhas=tuple(sorted(linhas, key=lambda x: (-x.total, x.ativo))),
        por_ano=_somas(todos, lambda p: p.ano_declaracao),
        total=total,
    )


def _soma(proventos: Iterable[Provento]) -> Decimal:
    return sum((p.liquido for p in proventos), ZERO)


def _somas[C](proventos: Iterable[Provento], chave: Callable[[Provento], C]) -> dict[C, Decimal]:
    somas: dict[C, Decimal] = defaultdict(lambda: ZERO)
    for p in proventos:
        somas[chave(p)] += p.liquido
    return dict(somas)
