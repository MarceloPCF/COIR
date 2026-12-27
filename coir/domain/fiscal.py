"""Entradas e saídas do motor fiscal (coir/engine). Sem I/O; tudo Decimal.

Entradas: notas (com operações e ajustes de futuros já ligados ao ativo), eventos corporativos e
parâmetros. Saídas: movimentos de posição (explicáveis, regra 12), apuração mensal por categoria,
IRRF, DARF e o que vai para a declaração anual.
"""

from datetime import date
from decimal import Decimal
from enum import StrEnum
from typing import Literal

from pydantic import BaseModel, ConfigDict

CV = Literal["C", "V"]
ZERO = Decimal(0)
CENTAVO = Decimal("0.01")


class Modelo(BaseModel):
    model_config = ConfigDict(frozen=True, extra="forbid")


class TipoAtivo(StrEnum):
    ACAO = "ACAO"
    UNIT = "UNIT"
    ETF = "ETF"
    ETF_RF = "ETF_RF"  # ETF de renda fixa (Lei 13.043/2014): tributação exclusiva na fonte
    BDR = "BDR"
    FII = "FII"  # inclui Fiagro
    OPCAO = "OPCAO"
    FUTURO = "FUTURO"
    # direito, recibo e bônus de subscrição (de ação ou de cota de FII): 15% ou 20% em day trade,
    # sem isenção e fora do limite (SC Cosit 145 e 166/2021; recibo pela posição B do parecer do
    # especialista de 09/11/2026)
    DIREITO = "DIREITO"
    # cota de FI-Infra (Lei 12.431/2011 art. 3º) ou de FIP-IE/FIP-PD&I (Lei 11.478/2007 art. 2º),
    # pela lista de fundos da B3: alíquota zero para pessoa física, fora do limite e da
    # compensação de prejuízo (parecer do especialista de 09/11/2026)
    FUNDO_INFRA = "FUNDO_INFRA"
    # cota de FIP comum (não o de infraestrutura), pela lista de fundos da B3: vendida em bolsa
    # por pessoa física, ganho líquido a 15% (IN RFB 1.585/2015 art. 32 §1º I a; Lei 11.312/2006
    # art. 2º §1º I), sem isenção e fora do limite de R$ 20 mil (cota de fundo não é ação: Lei
    # 11.033/2004 art. 3º I; SC Cosit 145 e 166/2021); parecer do especialista de 13/11/2026
    FIP = "FIP"
    # cota de FIDC, pela lista de fundos da B3: sem norma expressa para a venda em bolsa por
    # pessoa física; o motor isola por desenho (parâmetro fidc_venda_bolsa), fora do limite
    FIDC = "FIDC"
    SEM_TIPO = "SEM_TIPO"  # fora das tabelas: o motor isola o ativo, sem palpite de tributação


class Categoria(StrEnum):
    COMUM = "COMUM"
    DAY_TRADE = "DAY_TRADE"
    FII = "FII"


class Visao(StrEnum):
    """Agrupamento das posições. A fiscal (apuração e IRPF) é sempre TITULAR: custo médio único
    por titular e ativo, somando todas as corretoras e contas (IN RFB 1.585/2015 art. 58).
    CORRETORA e CONTA são visões operacionais (tela e comparação com a planilha)."""

    TITULAR = "titular"
    CORRETORA = "corretora"
    CONTA = "conta"


class Grupo(StrEnum):
    """Subtotal da apuração (como no gabarito e no programa da Receita)."""

    A_VISTA = "a_vista"  # ações, units, ETF, BDR, FII (inclui exercício e termo vendido depois)
    OPCOES = "opcoes"  # ativo-objeto ação ou unit (parâmetro opcoes_linha_acoes_tipos_objeto)
    OPCOES_OUTROS = "opcoes_outros"  # ativo-objeto ETF, índice ou outro
    INDICE = "indice"
    DOLAR = "dolar"
    JUROS = "juros"
    COMMODITY = "commodity"
    # venda à vista na data da liquidação do termo (IN RFB 1.585 art. 62 I) e venda a termo,
    # na liquidação (art. 62 II e III)
    TERMO = "termo"


# ------------------------------------------------------------------------------------- entradas
class OperacaoMotor(Modelo):
    """Negócio Bovespa já ligado ao ativo (ativo_id da F3)."""

    id: int  # operação no banco (explicabilidade)
    ordem: int  # ordem na nota
    ativo: int
    ticker: str  # para exibir
    tipo: TipoAtivo
    mercado: str  # VISTA, FRACIONARIO, TERMO, CALL, PUT, EXERC CALL, EXERC PUT
    cv: CV
    quantidade: Decimal
    preco: Decimal
    total: Decimal  # valor bruto da operação (quantidade x preço)
    vencimento: date | None = None  # opção: data de vencimento da série
    opcao: int | None = None  # exercício: ativo da opção exercida
    objeto_tipo: TipoAtivo | None = None  # opção: tipo do ativo-objeto (None: não identificado)
    liquidacao_termo: date | None = None  # termo: liquida nesta data (vencimento ou antecipada)
    pme_ate: date | None = None  # compra elegível à isenção de PME: vendas isentas até esta data
    pme_media_fim: Decimal | None = None  # média dos 30 pregões do fim da isenção (art. 17 §6º)
    marcada_dt: bool = False  # a nota marca o negócio como day trade (observação "D")
    aviso: str = ""  # termo: aviso da data de liquidação (entra quando o termo liquida)
    sem_b3: bool = False  # termo: data presumida (vencimento), sem a liquidação na B3
    # termo: a parte antecipada foi repartida por presunção entre negócios a preços diferentes
    aviso_reparticao: str = ""
    aviso_informada: str = ""  # termo: a data informada pelo usuário não bate com a da B3
    informada: bool = False  # termo: data informada pelo usuário
    # termo: o usuário informou outra parte do contrato, e a tela diz que o resto fica no vencimento
    resto_declarado: bool = False
    aviso_pme: str = ""  # termo: liquidou fora da janela de PME, e a ação entra como tributada


class TipoAjuste(StrEnum):
    NORMAL = "NORMAL"  # negócio que abre ou encerra posição (valor = ajuste do dia do negócio)
    AJUPOS = "AJUPOS"  # ajuste diário da posição carregada
    DAY_TRADE = "DAY_TRADE"
    OUTRO = "OUTRO"  # taxa de permanência e afins: resultado no dia


class AjusteFuturo(Modelo):
    """Linha da nota BM&F com valor de ajuste (negócio normal, day trade ou AJUPOS)."""

    ordem: int
    mercadoria: str  # contrato com vencimento (WINM24)
    grupo: Grupo  # INDICE, DOLAR ou COMMODITY
    tipo: TipoAjuste
    valor: Decimal  # crédito positivo, débito negativo
    volume: Decimal  # base do rateio de custos, em R$ (preço x qtd x multiplicador; AJUPOS = 0)
    cv: CV | None = None  # negócio normal: compra ou venda
    quantidade: Decimal = ZERO  # contratos do negócio
    vencimento: date | None = None  # vencimento do contrato (encerra a posição que sobrar)
    entrega_fisica: bool = False  # contrato liquidado por entrega (ex.: café): fora do escopo
    # (data, fator) de cada mudança do tamanho do contrato: a posição aberta é multiplicada
    conversoes: tuple[tuple[date, Decimal], ...] = ()

    @property
    def day_trade(self) -> bool:
        return self.tipo is TipoAjuste.DAY_TRADE


class NotaMotor(Modelo):
    id: int
    titular: int
    conta: int
    corretora: str
    numero: str
    data: date
    custos: Decimal  # custos da nota sem IRRF (rateados nas operações)
    irrf: Decimal  # 0,005% impresso
    irrf_day_trade: Decimal  # 1% impresso
    operacoes: tuple[OperacaoMotor, ...] = ()
    ajustes: tuple[AjusteFuturo, ...] = ()
    # Tarifa de Transferência de Ativos da B3 impressa na nota (parte de `custos`): não incide no
    # day trade (OC 025/2025-VPC), e vai só às operações comuns (parâmetro tta_fora_do_day_trade)
    tta: Decimal = ZERO


class PosicaoFuturo(Modelo):
    """Contrato futuro em aberto: os ajustes e custos acumulados ainda não realizados."""

    titular: int
    mercadoria: str
    grupo: Grupo
    quantidade: Decimal  # comprado > 0, vendido < 0
    acumulado: Decimal
    vencimento: date | None


class OutroCusto(Modelo):
    """Custo dedutível lançado pelo usuário num mês (ex.: corretagem e tarifas do BTC): reduz o
    resultado da categoria no mês (como a aba BTC_Outros da planilha v2)."""

    id: int
    titular: int
    ano: int
    mes: int
    categoria: Categoria  # COMUM ou DAY_TRADE
    valor: Decimal  # positivo
    descricao: str = ""


class SaldoInicial(Modelo):
    """Prejuízo a compensar em 31/12 de ``ano`` (valores positivos), de quem começa a usar o COIR
    sem o histórico de notas: vale como o prejuízo anterior de janeiro seguinte, por categoria
    (comum, day trade e FII não se compensam entre si; IN RFB 1.585/2015 arts. 37 §2º, 64 e 65).
    Vem da ficha de renda variável de dezembro da última declaração. ``darf_acumulado`` é o imposto
    devido e ainda não pago por ficar abaixo do mínimo da DARF: continua acumulando no ano seguinte
    (Lei 9.430/1996 art. 68 §1º; critério do COIR de 10/11/2026, leitura conservadora)."""

    titular: int
    ano: int
    comum: Decimal = ZERO
    day_trade: Decimal = ZERO
    fii: Decimal = ZERO
    darf_acumulado: Decimal = ZERO

    def de(self, categoria: "Categoria") -> Decimal:
        return {Categoria.COMUM: self.comum, Categoria.DAY_TRADE: self.day_trade,
                Categoria.FII: self.fii}[categoria]  # fmt: skip


class TipoEvento(StrEnum):
    DESDOBRAMENTO = "DESDOBRAMENTO"
    GRUPAMENTO = "GRUPAMENTO"
    BONIFICACAO = "BONIFICACAO"
    SUBSCRICAO = "SUBSCRICAO"
    CUSTODIA_INICIAL = "CUSTODIA_INICIAL"  # posição em 31/12 de quem não tem as notas anteriores
    REDUCAO_CAPITAL = "REDUCAO_CAPITAL"
    TRANSFERENCIA = "TRANSFERENCIA"  # custódia entre contas do mesmo titular
    INCORPORACAO = "INCORPORACAO"  # troca de A por B com o custo (ver NaturezaEvento)
    CISAO = "CISAO"  # parte do custo de A vai para B, pelo percentual da companhia
    LEILAO_FRACAO = "LEILAO_FRACAO"  # fração vendida em leilão pela companhia (alienação)
    OFERTA_PUBLICA = "OFERTA_PUBLICA"  # compra em IPO ou follow-on: não aparece em nota
    # direito ou bônus de subscrição que venceu sem exercício nem venda: o custo pago vira perda
    DIREITO_NAO_EXERCIDO = "DIREITO_NAO_EXERCIDO"
    # direito de subscrição creditado pela companhia ou pelo fundo: entra com custo zero
    DIREITO_RECEBIDO = "DIREITO_RECEBIDO"
    # direito exercido: sai sem resultado, e o custo dele vai para o recibo (ou a ação) subscrito
    EXERCICIO_DIREITO = "EXERCICIO_DIREITO"
    # dividendo pago em bens (ações ou cotas de outra empresa): o bem entra na posição e o valor
    # atribuído no aviso é rendimento isento (Lei 9.249/1995 art. 10)
    DIVIDENDO_EM_BENS = "DIVIDENDO_EM_BENS"


class NaturezaEvento(StrEnum):
    """Natureza da INCORPORACAO (a regra fiscal muda com ela). ``OUTRA_CLASSE`` marca a BONIFICACAO
    ou a SUBSCRICAO noutra classe da companhia, que pode abrir posição."""

    INCORPORACAO_SOCIEDADE = "INCORPORACAO_SOCIEDADE"  # Lei 6.404 art. 227
    INCORPORACAO_ACOES = "INCORPORACAO_ACOES"  # Lei 6.404 art. 252 (divergência RFB x Judiciário)
    FUSAO = "FUSAO"  # Lei 6.404 art. 228
    CONVERSAO = "CONVERSAO"  # de classe na mesma companhia (ex.: PN -> ON)
    AJUSTE_SERIE = "AJUSTE_SERIE"  # série de opção com código ou quantidade ajustados pela B3
    OUTRA_CLASSE = "OUTRA_CLASSE"  # bonificação ou subscrição noutra classe (quem tem PN recebe ON)
    RECIBO_SUBSCRICAO = "RECIBO_SUBSCRICAO"  # o recibo de subscrição vira a ação ou a cota


TIPOS_COM_DESTINO = frozenset(
    {TipoEvento.INCORPORACAO, TipoEvento.CISAO, TipoEvento.EXERCICIO_DIREITO,
     TipoEvento.DIVIDENDO_EM_BENS}
)  # fmt: skip


class Evento(Modelo):
    """Evento corporativo ou de custódia. Ajuste de posição: C soma quantidade e custo, V
    subtrai (como na aba Eventos_B3 do gabarito). Transferência: move a quantidade (None = toda
    a posição) da conta para a conta de destino, com o custo proporcional.

    Incorporação e cisão (sem C/V): ``quantidade`` é a quantidade de origem (a da conta) e
    ``quantidade_destino`` a de B recebida; na cisão, ``percentual_custo`` é a parte do custo de
    A que vai para B. Leilão de fração (sem C/V): ``quantidade`` vendida por ``valor`` líquido.
    Dividendo em bens (sem C/V): o ativo é a companhia que pagou, o de destino é o bem recebido
    (``quantidade_destino``), ``valor`` é o atribuído no aviso (o rendimento isento) e
    ``valor_corrente`` o de mercado na entrega."""

    id: int
    data: date
    titular: int
    conta: int
    corretora: str
    ativo: int
    ticker: str
    tipo: TipoEvento
    tipo_ativo: TipoAtivo = TipoAtivo.ACAO
    cv: CV | None = None
    quantidade: Decimal | None = None
    valor: Decimal = ZERO
    conta_destino: int | None = None
    corretora_destino: str | None = None
    ativo_destino: int | None = None
    ticker_destino: str | None = None
    tipo_ativo_destino: TipoAtivo | None = None
    quantidade_destino: Decimal | None = None
    natureza: NaturezaEvento | None = None
    # oferta de PME, ou ações recebidas no lote isento: vendas isentas até a data (Lei 13.043/2014
    # art. 16)
    pme_ate: date | None = None
    pme_media_fim: Decimal | None = None  # média dos 30 pregões do fim da isenção (art. 17 §6º)
    aviso: str = ""  # o que a apuração mostra sobre o evento (presunção da custódia de PME)
    percentual_custo: Decimal | None = None  # cisão: fração do custo de A que vai para B (0..1)
    valor_corrente: Decimal | None = None  # dividendo em bens: valor de mercado na entrega
    observacao: str = ""
    # custódia inicial de derivativo e de posição vendida (``valor``: na opção lançada e na venda a
    # descoberto, a receita líquida; no futuro, os ajustes acumulados menos os custos, com sinal)
    vencimento: date | None = None  # opção e futuro
    objeto_tipo: TipoAtivo | None = None  # opção: tipo do ativo-objeto (None: não identificado)
    # ação vendida a descoberto: as vendas de ações de cada mês dessas vendas ficaram no limite de
    # isenção? None: o usuário não sabe, e o ganho da recompra é tributado
    vendas_no_limite: bool | None = None
    grupo: Grupo | None = None  # futuro: linha da apuração
    entrega_fisica: bool = False  # futuro
    conversoes: tuple[tuple[date, Decimal], ...] = ()  # futuro: mudanças do tamanho do contrato

    @property
    def custodia_de_futuro(self) -> bool:
        """Só entra no cálculo dos futuros, não na posição do livro."""
        return self.tipo is TipoEvento.CUSTODIA_INICIAL and self.tipo_ativo is TipoAtivo.FUTURO


# --------------------------------------------------------------------------------------- saídas
class ParteLimite(Modelo):
    """Parte da recompra de venda a descoberto que segue o limite de isenção de um mês da venda
    (critério proporcional, decisão do usuário de 01/12/2026)."""

    mes: date  # 1º dia do mês da venda a descoberto
    quantidade: Decimal  # parte da quantidade recomprada que cobre as vendas desse mês
    resultado: Decimal  # parte do resultado da recompra, em centavos
    # posição vendida da custódia inicial: as vendas não estão no livro, e vale o que o usuário
    # informou (True: dentro do limite; False: fora ou não sabe). None: decide a soma do mês
    declarado: bool | None = None


class Movimento(Modelo):
    """Um passo na posição de um ativo (regra 12: todo valor apurado sai daqui)."""

    data: date
    titular: int
    # conta e corretora de origem (rastreabilidade, em qualquer visão); None quando o passo junta
    # contas (day trade entre corretoras antes de 28/07/2010, pó de série comprada em duas contas)
    conta: int | None
    corretora: str | None
    ativo: int | None  # None em futuros (resultado por ajuste, sem posição)
    ticker: str
    origem: str  # "op:<id>[,<id>...]", "evento:<id>", "vencimento", "termo:<id>", "nota:<id>"
    regra: str  # explicação curta da regra aplicada
    categoria: Categoria
    grupo: Grupo
    tipo: TipoAtivo
    cv: CV | None
    quantidade: Decimal
    valor: Decimal  # custo (compra) ou alienação líquida (venda), com custos rateados
    custos: Decimal  # custos rateados da nota
    custo_baixa: Decimal = ZERO  # custo médio baixado (venda) ou receita baixada (recompra)
    resultado: Decimal = ZERO  # ganho/perda realizados neste passo
    venda_acao_a_vista: Decimal = ZERO  # valor bruto que entra no limite de isenção
    isentavel: bool = False  # resultado de ação à vista (comum): isento se vendas <= limite
    mes_limite: date | None = None  # recompra de venda a descoberto: o limite é o do mês da venda
    # recompra de vendas a descoberto de meses diferentes: a parte de cada mês da venda, na
    # proporção da quantidade (vazio quando há um mês só: vale `mes_limite`)
    limites: tuple[ParteLimite, ...] = ()
    isento_pme: bool = False  # venda de ações de PME (Lei 13.043): fora da apuração e do limite
    base_irrf: Decimal = ZERO  # venda comum bruta na base do IRRF 0,005% (repartição por ficha);
    # em opção, o prêmio com sinal (a compra é negativa: a base é a soma do dia, se positiva)
    evento: TipoEvento | None = None  # passo de um evento corporativo: o tipo
    quantidade_apos: Decimal
    custo_apos: Decimal  # custo total da posição (negativo se vendida)

    @property
    def pm_apos(self) -> Decimal:
        return ZERO if self.quantidade_apos == 0 else self.custo_apos / self.quantidade_apos


class PosicaoAtivo(Modelo):
    """Posição aberta numa data, na visão pedida (conta/corretora None quando a visão as soma)."""

    titular: int
    corretora: str | None
    conta: int | None
    ativo: int
    ticker: str
    tipo: TipoAtivo
    vencimento: date | None  # opção: vencimento da série
    quantidade: Decimal  # negativa se vendida
    custo: Decimal  # negativo se vendida (receita)

    @property
    def pm(self) -> Decimal:
        return ZERO if self.quantidade == 0 else self.custo / self.quantidade


class TermoAberto(Modelo):
    """Compra ou venda a termo ainda não liquidada numa data. A compra fica fora da carteira e do
    PM até a liquidação; na venda, as ações continuam na carteira até a entrega. A tela mostra
    cada uma numa linha própria, como a B3 (critério do COIR, F2)."""

    titular: int
    corretora: str
    conta: int
    nota: int
    ativo: int
    ticker: str
    tipo: TipoAtivo
    pregao: date
    liquidacao: date
    quantidade: Decimal
    # compra: preço a termo x quantidade + custos da nota rateados (o que entra no PM);
    # venda: preço a termo x quantidade - custos (o valor da alienação na liquidação)
    custo: Decimal
    cv: CV = "C"


class AtivoIsolado(Modelo):
    """Ativo que o motor não conseguiu apurar a partir de `desde` (ex.: falta um evento
    corporativo): as operações e os eventos dele dessa data em diante ficam fora do cálculo, o
    resto da carteira segue. `meses`: (ano, mês) com operação ou evento deixado de fora."""

    titular: int
    ativo: int
    ticker: str
    desde: date
    motivo: str
    meses: tuple[tuple[int, int], ...] = ()
    categoria: Categoria = Categoria.COMUM  # FII: só a categoria FII; senão comum e day trade


class ResultadoCategoria(Modelo):
    categoria: Categoria
    por_grupo: dict[Grupo, Decimal]
    resultado: Decimal  # soma dos grupos tributáveis no mês (sem o isento)
    # só COMUM: vendas de ações à vista em operações comuns no mês (inclui exercício e termo; sem o
    # day trade)
    vendas_acoes: Decimal = ZERO
    # só COMUM: soma que decide o limite de R$ 20 mil: as comuns mais as vendas de ações em day
    # trade (parâmetro day_trade_na_soma_limite, ligado)
    vendas_limite: Decimal = ZERO
    isento: Decimal = ZERO  # só COMUM: ganho de ações à vista isento
    # só COMUM: meses (1º dia) do limite que deixaram isento o resultado isentável deste mês: o
    # próprio mês e, na recompra de venda a descoberto, o mês de cada venda (marca "isento")
    meses_isentos: tuple[date, ...] = ()
    # só COMUM: saiu isento o ganho da recompra de posição vendida da custódia inicial, pelo limite
    # que o usuário informou (``ParteLimite.declarado``)
    custodia_isenta: bool = False
    prejuizo_anterior: Decimal = ZERO  # saldo (<= 0) de meses anteriores
    base: Decimal = ZERO  # resultado + prejuízo anterior, se positivo
    prejuizo_a_compensar: Decimal = ZERO  # saldo (<= 0) que passa ao mês seguinte
    aliquota: Decimal
    imposto: Decimal = ZERO


class Ficha(StrEnum):
    """Fichas de renda variável do programa IRPF (cada uma com imposto e IR fonte próprios)."""

    COMUNS = "comuns"  # operações comuns e day trade
    FII = "fii"  # fundos imobiliários e Fiagro


class FichaMes(Modelo):
    """Uma ficha do programa IRPF num mês. A DARF usa o saldo único de IRRF; aqui cada ficha
    recebe o IRRF que ela consumiu nesse saldo, mais o retido nela e nunca usado (a soma dos
    saldos das fichas é o saldo único, sem usar o mesmo IRRF duas vezes)."""

    ficha: Ficha
    imposto: Decimal  # imposto devido da ficha
    irrf_day_trade_mes: Decimal = ZERO  # 1%
    irrf_day_trade_anterior: Decimal = ZERO
    irrf_day_trade_a_compensar: Decimal = ZERO
    irrf_mes: Decimal = ZERO  # 0,005% (Lei 11.033/2004)
    irrf_anterior: Decimal = ZERO
    irrf_a_compensar: Decimal = ZERO
    a_pagar: Decimal = ZERO
    pago: Decimal = ZERO  # o a pagar do mês quando a DARF que o cobriu já foi emitida


class MesApurado(Modelo):
    titular: int
    ano: int
    mes: int
    categorias: tuple[ResultadoCategoria, ...]
    imposto: Decimal  # soma das categorias
    irrf_mes: Decimal
    irrf_saldo_anterior: Decimal
    irrf_deduzido: Decimal
    irrf_saldo: Decimal  # passa aos meses seguintes do ano; dezembro vai para a DIRPF
    imposto_devido: Decimal  # imposto - IRRF deduzido
    darf_acumulado_anterior: Decimal  # < R$ 10 de meses anteriores
    darf: Decimal  # a pagar neste mês (0 se abaixo do mínimo)
    darf_acumulado: Decimal  # passa ao mês seguinte
    vencimento: date | None
    # vendas de ações de PME (Lei 13.043/2014 art. 16), líquido do mês (critério do usuário,
    # 03/11/2026): positivo é o ganho isento; negativo é perda que não compensa nada (IN RFB
    # 1.585/2015 art. 67 §2º), nem ganho isento de outro mês: fica só para consulta
    isento_pme: Decimal = ZERO  # >= 0
    perda_pme: Decimal = ZERO  # <= 0
    # parte de day trade (1%) do IRRF, como no programa da Receita (o resto é o de 0,005%)
    irrf_mes_day_trade: Decimal = ZERO
    irrf_saldo_day_trade_anterior: Decimal = ZERO
    irrf_saldo_day_trade: Decimal = ZERO
    fichas: tuple[FichaMes, ...] = ()  # comuns/day trade e FII, como no programa IRPF
    # ativos isolados (pendência): com operação fora do cálculo neste mês, ou isolados antes e
    # que podem mudar este mês pelo prejuízo a compensar e pelo saldo de IRRF
    incompletos: tuple[str, ...] = ()
    dependentes: tuple[str, ...] = ()

    @property
    def provisorio(self) -> bool:
        """O valor pode mudar quando a pendência do ativo isolado for resolvida."""
        return bool(self.incompletos or self.dependentes)

    def ficha(self, ficha: Ficha) -> FichaMes:
        for f in self.fichas:
            if f.ficha is ficha:
                return f
        raise LookupError(f"{self.mes:02d}/{self.ano}: ficha {ficha} não apurada")


class TributacaoExclusiva(Modelo):
    """Venda fora da apuração mensal: ETF de renda fixa (imposto retido pelo administrador, vai
    para a DIRPF) ou cota de FI-Infra e FIP-IE (alíquota zero; o ganho vai para os isentos e o
    prejuízo não compensa nada)."""

    data: date
    titular: int
    ativo: int
    ticker: str
    quantidade: Decimal
    alienacao: Decimal
    custo: Decimal
    resultado: Decimal
    tipo: TipoAtivo = TipoAtivo.ETF_RF


class IrrfAnual(Modelo):
    """Saldo de IRRF não deduzido até dezembro. O de 0,005% é compensado na declaração anual
    (IN RFB 1.585/2015 art. 63 §8º III); o de day trade é definitivo e só pode ser pedido em
    restituição (art. 65 §§9º e 12 II; P&R IRPF 2026 perguntas 714 e 715)."""

    titular: int
    ano: int
    saldo: Decimal  # total
    saldo_comum: Decimal  # 0,005%: vai para a declaração anual
    saldo_day_trade: Decimal  # 1%: pedido de restituição
    comum: Decimal  # IRRF 0,005% retido no ano
    day_trade: Decimal  # IRRF 1% retido no ano
    saldo_comum_fichas: dict[Ficha, Decimal] = {}  # saldo_comum por ficha do programa IRPF


class MultaMora(Modelo):
    """Multa de mora de uma DARF paga (ou a pagar) depois do vencimento."""

    pagamento: date  # data considerada (dia não útil vai para o próximo dia útil)
    ajustado: bool  # a data informada não era dia útil
    dias: int  # dias de atraso contados
    percentual: Decimal  # já limitado ao teto
    valor: Decimal


class JurosMora(Modelo):
    """Juros de mora de uma DARF paga (ou a pagar) depois do vencimento (regra 12: guarda os meses
    e as taxas usados)."""

    pagamento: date  # data considerada (dia não útil vai para o próximo dia útil)
    percentual: Decimal  # Selic dos meses entre o vencimento e o pagamento + 1% do mês do pagamento
    valor: Decimal
    taxas: tuple[tuple[str, Decimal], ...] = ()  # ("MM/AAAA", % a.m.) somados
    meses_sem_taxa: tuple[str, ...] = ()  # depois do último mês da tabela: valor estimado


class Apuracao(Modelo):
    movimentos: tuple[Movimento, ...]
    meses: tuple[MesApurado, ...]
    exclusiva: tuple[TributacaoExclusiva, ...]
    irrf_anual: tuple[IrrfAnual, ...]
    avisos_titular: tuple[tuple[int, str], ...] = ()  # (titular, texto)
    isolados: tuple[AtivoIsolado, ...] = ()

    @property
    def avisos(self) -> tuple[str, ...]:
        """Os avisos de todos os titulares."""
        return tuple(texto for _, texto in self.avisos_titular)

    @staticmethod
    def ano_do_aviso(aviso: str) -> int | None:
        """Ano a que o aviso se refere, pelo começo do texto: "AAAA-MM-DD", "DD/MM/AAAA" ou
        "MM/AAAA". Sem data no começo, None (o aviso vale para todos os anos)."""
        partes = aviso[:10].split(":")[0].strip()
        if len(partes) >= 4 and partes[:4].isdigit() and partes[4:5] in ("", "-"):
            return int(partes[:4])
        pedacos = partes.split("/")
        if len(pedacos) in (2, 3) and all(p.isdigit() for p in pedacos) and len(pedacos[-1]) == 4:
            return int(pedacos[-1])
        return None

    def avisos_de(self, titular: int | None) -> tuple[str, ...]:
        """Os avisos de um titular só (sino, Painel e tela Apuração)."""
        return tuple(texto for dono, texto in self.avisos_titular if dono == titular)

    def pendentes(self, titular: int, ano: int, mes: int) -> list[AtivoIsolado]:
        """Ativos isolados com operação ou evento fora do cálculo neste mês."""
        return [i for i in self.isolados if i.titular == titular and (ano, mes) in i.meses]


def isencao_do_movimento(m: Movimento, comum: ResultadoCategoria | None) -> str:
    """Quanto do resultado isentável do movimento saiu isento na apuração do mês dele: "total",
    "parcial" ou "". Cada parte segue o limite do seu mês de referência: o do movimento, ou, na
    recompra de venda a descoberto, o de cada mês da venda (`limites` ou `mes_limite`). Quem
    chama confere antes se o movimento conta na isenção (`conta_na_isencao`)."""
    if comum is None:
        return ""
    if m.limites:
        isentas = {parte_isenta(p, comum) for p in m.limites}
    else:
        ref = m.mes_limite or m.data
        isentas = {date(ref.year, ref.month, 1) in comum.meses_isentos}
    if True not in isentas:
        return ""
    return "total" if len(isentas) == 1 else "parcial"


def parte_isenta(p: ParteLimite, comum: ResultadoCategoria) -> bool:
    """A parte da recompra saiu isenta no mês apurado?"""
    if p.declarado is None:
        return p.mes in comum.meses_isentos
    return p.declarado and comum.custodia_isenta


def partes_da_recompra(m: Movimento) -> tuple[ParteLimite, ...]:
    """As partes da recompra de venda a descoberto, cada uma com o mês da venda: as de `limites`
    (meses diferentes) ou, com um mês só, a quantidade que cobriu a posição vendida inteira, com
    o resultado todo. Vazio se o movimento não é recompra de venda a descoberto."""
    if m.limites:
        return m.limites
    if m.cv != "C" or m.mes_limite is None:
        return ()
    # a compra que passa do zero: só a parte que cobriu a posição vendida tem resultado
    coberta = m.quantidade - max(m.quantidade_apos, ZERO)
    mes = date(m.mes_limite.year, m.mes_limite.month, 1)
    return (ParteLimite(mes=mes, quantidade=coberta, resultado=m.resultado),)
