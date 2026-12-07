"""Proventos recebidos (dividendos, JCP, rendimentos de FII, reembolsos de BTC) classificados para
o IRPF a partir das linhas da movimentação da B3."""

from datetime import date
from decimal import Decimal
from enum import StrEnum

from pydantic import BaseModel, ConfigDict

from coir.domain.b3 import LinhaMovimentacao


class Modelo(BaseModel):
    model_config = ConfigDict(frozen=True, extra="forbid")


class TipoProvento(StrEnum):
    DIVIDENDO = "DIVIDENDO"  # isento (Lei 9.249/1995 art. 10)
    JCP = "JCP"  # tributação exclusiva na fonte (Lei 9.249/1995 art. 9º; LC 224/2025)
    RENDIMENTO_FII = "RENDIMENTO_FII"  # isento (Lei 11.033/2004 art. 3º III)
    # FII ou Fiagro sem a isenção (fundo marcado pelo usuário; Fiagro antes de 11/06/2021):
    # IRRF de 20% na fonte, exclusivo (Lei 8.668/1993 arts. 17, 19 II e 20-C)
    RENDIMENTO_FII_TRIBUTADO = "RENDIMENTO_FII_TRIBUTADO"
    # FI-Infra e FIP-IE: alíquota zero, exclusiva na fonte (Lei 12.431/2011 art. 3º §§1º e 2º;
    # Lei 11.478/2007 art. 2º §3º); ficha exclusiva 06 (Manual MIR)
    RENDIMENTO_FUNDO_INFRA = "RENDIMENTO_FUNDO_INFRA"
    REEMBOLSO_BTC = "REEMBOLSO_BTC"  # reembolso de proventos ao doador de ações emprestadas
    ATUALIZACAO = "ATUALIZACAO"  # atualização do provento pela Selic: tributação exclusiva
    RESTITUICAO_CAPITAL = "RESTITUICAO_CAPITAL"  # reduz o custo (IN RFB 1.585/2015 art. 58 §8º)
    # ETF de ações desde 2024: IRRF de 15% na distribuição, definitivo para a pessoa física (Lei
    # 14.754/2023 arts. 18 II, 24 e 32 I); ficha exclusiva 06 pelo líquido
    RENDIMENTO_ETF = "RENDIMENTO_ETF"
    # ETF de renda fixa: exclusiva na fonte na distribuição (Lei 13.043/2014 art. 2º §4º; IN RFB
    # 1.585/2015 arts. 29 III e 30 II); ficha exclusiva 06 pelo líquido
    RENDIMENTO_ETF_RF = "RENDIMENTO_ETF_RF"
    # dividendo de BDR: rendimento de fonte no exterior, carnê-leão no mês e declaração anual
    # (AD SRF 25/2000 item 2 I; Lei 7.713/1988 art. 8º); o valor é o líquido creditado pela B3, o
    # bruto vem do informe do depositário (coir.engine.carne_leao)
    DIVIDENDO_BDR = "DIVIDENDO_BDR"
    FORA_DO_ESCOPO = "FORA_DO_ESCOPO"  # ETF antes de 2024, rendimento em ação: só aviso


class MotivoNaoIsento(StrEnum):
    """Requisito da isenção que o fundo ou o titular não cumpre (Lei 11.033/2004 art. 3º III e
    §1º)."""

    DEZ_POR_CENTO = "DEZ_POR_CENTO"  # titular com 10% ou mais das cotas ou dos rendimentos (II)
    PESSOAS_LIGADAS = "PESSOAS_LIGADAS"  # grupo de pessoas ligadas com 30% ou mais (III, 2024)
    COTISTAS = "COTISTAS"  # fundo com menos cotistas que o mínimo (I)
    FORA_DE_BOLSA = "FORA_DE_BOLSA"  # cotas negociadas fora de bolsa ou balcão organizado
    OUTRO = "OUTRO"


class FundoNaoIsento(Modelo):
    """FII ou Fiagro marcado pelo usuário como sem a isenção dos rendimentos (Lei 11.033/2004
    art. 3º §1º: cotistas, 10% das cotas, 30% das pessoas ligadas, cotas só em bolsa), de
    ``desde`` a ``ate`` (inclusivos; None = em aberto), pela data do pagamento."""

    titular: int
    codigo: str
    desde: date
    ate: date | None = None
    motivo: MotivoNaoIsento = MotivoNaoIsento.OUTRO

    def vale(self, titular: int, codigo: str, dia: date) -> bool:
        return (titular, codigo) == (self.titular, self.codigo) and self.desde <= dia and (
            self.ate is None or dia <= self.ate)  # fmt: skip


class LinhaB3(Modelo):
    """Linha da movimentação já gravada (id para a origem, regra 12)."""

    id: int
    titular: int
    linha: LinhaMovimentacao
    chave: str = ""  # da linha em movimentacao_b3 (correções do usuário apontam para ela)
    # JCP: data do crédito (informada pelo usuário ou a data de aprovação do pacote da B3)
    credito: date | None = None
    credito_origem: str = ""  # "informada", "B3" ou "B3, histórico"
    reembolso_informado: str = ""  # reembolso de BTC: origem informada ("DIVIDENDO" ou "JCP")


class Provento(Modelo):
    data: date  # pagamento (data da movimentação da B3)
    titular: int
    codigo: str
    empresa: str  # nome do produto na B3
    instituicao: str
    tipo: TipoProvento
    quantidade: Decimal
    liquido: Decimal  # creditado em conta
    bruto: Decimal  # JCP: líquido / (1 - alíquota); demais: igual ao líquido
    irrf: Decimal
    aliquota: Decimal
    ano_declaracao: int  # JCP creditado no ano anterior ao pagamento: o ano do crédito
    origem: str  # "mov:<id>"
    observacao: str = ""
    credito: date | None = None  # JCP: data do crédito, quando conhecida
    credito_origem: str = ""  # "informada" (usuário ou DIRPF), "B3", "B3, histórico" ou ""
    chave: str = ""  # da linha em movimentacao_b3 (tela de Proventos: corrigir o crédito)
    reembolso_de: str = ""  # reembolso de BTC: "DIVIDENDO", "JCP" ou "" (não identificado)
    reembolso_informado: bool = False  # a origem do reembolso foi informada pelo usuário

    @property
    def a_receber_em_31_12(self) -> bool:
        """JCP declarado no ano do crédito e pago num ano seguinte (Bens e Direitos 99.07)."""
        return self.ano_declaracao < self.data.year
