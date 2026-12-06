"""Carnê-leão do dividendo de BDR: rendimento de fonte no exterior (AD SRF 25/2000 item 2 I; Lei
7.713/1988 art. 8º; IN RFB 1.500/2014 art. 53 II), com o imposto retido no exterior a compensar.

O valor da B3 é o líquido em R$ (já sem o imposto retido lá fora, o IOF e a tarifa do banco
depositário): o bruto e o imposto em US$ vêm do informe do depositário, digitados pelo usuário.
"""

from datetime import date
from decimal import Decimal

from pydantic import BaseModel, ConfigDict

from coir.domain.fiscal import ZERO
from coir.domain.parametros import CotacaoDolar


class Modelo(BaseModel):
    model_config = ConfigDict(frozen=True, extra="forbid")


class InformeBdr(Modelo):
    """Dados do informe do banco depositário para um crédito de dividendo de BDR (uma linha da
    movimentação da B3, pela ``chave``)."""

    bruto_usd: Decimal  # dividendo bruto, antes do imposto retido, do IOF e da tarifa
    imposto_usd: Decimal = ZERO  # imposto retido no país da fonte
    # o país da fonte tem acordo ou reciprocidade com o Brasil (EUA: reciprocidade, AD SRF
    # 28/2000): só então o imposto pago lá se compensa (Lei 9.250/1995 art. 12 VI e Lei
    # 4.862/1965 art. 5º; RIR/2018 art. 115; IN SRF 208/2002 art. 16 §1º)
    compensa: bool = True


class RecebimentoExterior(Modelo):
    """Dividendo de BDR creditado pela B3; ``informe`` None = o usuário ainda não informou o bruto
    (o mês fica sem cálculo: estimar pelo líquido seria palpite)."""

    data: date  # crédito na B3: o mês do recebimento
    titular: int
    codigo: str
    liquido: Decimal  # R$ creditados (conferência)
    origem: str  # "mov:<id>"
    chave: str = ""
    informe: InformeBdr | None = None


class MesCarneLeao(Modelo):
    """Carnê-leão de um mês com dividendo de BDR, com os passos do cálculo (regra 12)."""

    titular: int
    ano: int
    mes: int
    recebimentos: tuple[RecebimentoExterior, ...]
    cotacao: CotacaoDolar | None = None
    rendimento: Decimal = ZERO  # dividendos brutos do mês em R$ (coluna Exterior da declaração)
    imposto_exterior: Decimal = ZERO  # retido no exterior e compensável, em R$
    imposto_nao_compensavel: Decimal = ZERO  # de país sem acordo nem reciprocidade
    outros: Decimal = ZERO  # outros rendimentos do carnê-leão no mês, informados pelo usuário
    desconto: Decimal = ZERO  # desconto simplificado mensal
    base: Decimal = ZERO
    imposto_tabela: Decimal = ZERO
    reducao: Decimal = ZERO  # Lei 9.250/1995 art. 3º-A (desde 2026)
    carne_leao: Decimal = ZERO  # com os dividendos de BDR (e os outros, se informados)
    carne_leao_sem: Decimal = ZERO  # só com os outros rendimentos: o limite da compensação
    saldo_anterior: Decimal = ZERO  # imposto do exterior de meses anteriores do ano
    compensado: Decimal = ZERO
    saldo: Decimal = ZERO  # a compensar nos meses seguintes do ano e na declaração
    devido: Decimal = ZERO  # carnê-leão menos o compensado
    darf_acumulado_anterior: Decimal = ZERO  # abaixo do mínimo, de meses anteriores
    darf: Decimal = ZERO  # principal da DARF 0190 (zero se abaixo do mínimo)
    darf_acumulado: Decimal = ZERO  # abaixo do mínimo: soma à do mês seguinte
    vencimento: date | None = None
    pendencia: str = ""  # sem cálculo (falta informe, cotação ou tabela) ou valor provisório
    calculado: bool = True
    passos: tuple[str, ...] = ()

    @property
    def sem_informe(self) -> tuple[str, ...]:
        return tuple(r.codigo for r in self.recebimentos if r.informe is None)
