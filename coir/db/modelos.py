"""Esquema do banco (SQLAlchemy 2). Mudanças só por migração Alembic (regra 11).

Cadastros: titular, corretora, conta, ativo, ticker_historico, serie_opcao, codigo_escolhido.
Fatos (imutáveis, regra 7): arquivo_importado, nota_corretagem, nota_custo, operacao. Só o
reprocessamento pedido pelo usuário troca uma nota, e a versão anterior vai para
nota_anterior. As etiquetas (etiqueta, operacao_etiquetada) ficam à parte do livro.

O ativo tem chave interna; o ISIN é único e opcional (a nota SINACOR não o traz; o pipeline de
referências da F7 o preenche). O mesmo ticker pode ser de ativos diferentes em épocas diferentes:
a resolução é (ticker, data) -> ativo por ``ticker_historico``.
"""

from datetime import date, datetime
from decimal import Decimal

from sqlalchemy import ForeignKey, Index, MetaData, String, Text, UniqueConstraint
from sqlalchemy.orm import DeclarativeBase, Mapped, mapped_column, relationship

from coir.db.tipos import DecimalTexto

CONVENCAO_NOMES = {
    "ix": "ix_%(column_0_label)s",
    "uq": "uq_%(table_name)s_%(column_0_name)s",
    "fk": "fk_%(table_name)s_%(column_0_name)s_%(referred_table_name)s",
    "pk": "pk_%(table_name)s",
}


class Base(DeclarativeBase):
    metadata = MetaData(naming_convention=CONVENCAO_NOMES)
    type_annotation_map = {Decimal: DecimalTexto}  # noqa: RUF012


class Titular(Base):
    __tablename__ = "titular"

    id: Mapped[int] = mapped_column(primary_key=True)
    cpf: Mapped[str] = mapped_column(String(11), unique=True)  # só dígitos
    nome: Mapped[str] = mapped_column(Text)


class Corretora(Base):
    __tablename__ = "corretora"

    id: Mapped[int] = mapped_column(primary_key=True)
    nome: Mapped[str] = mapped_column(String(40), unique=True)  # nome do perfil (AGORA, XP, BTG...)


class Conta(Base):
    __tablename__ = "conta"
    __table_args__ = (UniqueConstraint("corretora_id", "numero"),)

    id: Mapped[int] = mapped_column(primary_key=True)
    corretora_id: Mapped[int] = mapped_column(ForeignKey("corretora.id"))
    numero: Mapped[str] = mapped_column(String(40))  # como na nota normalizada
    titular_id: Mapped[int] = mapped_column(ForeignKey("titular.id"))

    corretora: Mapped[Corretora] = relationship()
    titular: Mapped[Titular] = relationship()


class Ativo(Base):
    __tablename__ = "ativo"

    id: Mapped[int] = mapped_column(primary_key=True)
    isin: Mapped[str | None] = mapped_column(String(12), unique=True)


class TickerHistorico(Base):
    """Ticker de um ativo numa vigência (início/fim inclusivos; vazio = em aberto).

    No SQLite NULL é distinto de NULL: o índice único não impede duas vigências em aberto do
    mesmo ticker; a sobreposição é verificada em ``repositorio.Ativos`` (falha alto)."""

    __tablename__ = "ticker_historico"
    __table_args__ = (
        UniqueConstraint("ticker", "inicio"),
        Index("ix_ticker_historico_ticker", "ticker"),
    )

    id: Mapped[int] = mapped_column(primary_key=True)
    ativo_id: Mapped[int] = mapped_column(ForeignKey("ativo.id"))
    ticker: Mapped[str] = mapped_column(String(20))
    inicio: Mapped[date | None]
    fim: Mapped[date | None]


class SerieOpcao(Base):
    """Classe do ativo-objeto vista na abertura da série (ex.: 'BBASN380 ON' -> ON)."""

    __tablename__ = "serie_opcao"

    serie: Mapped[str] = mapped_column(String(20), primary_key=True)
    classe: Mapped[str] = mapped_column(String(5))


class CodigoEscolhido(Base):
    """Código que o usuário escolheu para um nome de pregão que valia para mais de um na data
    (a nota não diz qual). Vale para as notas da conta naquele pregão; ``nome``: o nome de pregão
    compacto."""

    __tablename__ = "codigo_escolhido"
    __table_args__ = (UniqueConstraint("corretora", "conta", "nome", "data"),)

    id: Mapped[int] = mapped_column(primary_key=True)
    corretora: Mapped[str] = mapped_column(String(40))  # como na nota normalizada
    conta: Mapped[str] = mapped_column(String(40))
    nome: Mapped[str] = mapped_column(Text)
    data: Mapped[date]  # pregão da nota
    ticker: Mapped[str] = mapped_column(String(20))
    registrado_em: Mapped[datetime]


class CorretoraEscolhida(Base):
    """A corretora que o usuário disse ser a de notas que nenhum perfil reconhece, pela chave
    impressa na nota: o código da corretora na B3 (``codigo:308``) ou o CNPJ (``cnpj:<14
    dígitos>``). ``corretora``: o nome do perfil (como em ``coir/parsing/profiles``) ou ``OUTRA``
    (nenhuma das conhecidas: a nota segue pelos layouts padrão, sem perguntar de novo).
    ``usada_em``: quando uma nota lida por ela foi gravada pela primeira vez; daí em diante, trocar
    ou esquecer a escolha faria a releitura gravar as mesmas notas em dobro."""

    __tablename__ = "corretora_escolhida"

    id: Mapped[int] = mapped_column(primary_key=True)
    chave: Mapped[str] = mapped_column(String(40), unique=True)
    corretora: Mapped[str] = mapped_column(String(40))
    registrado_em: Mapped[datetime]
    usada_em: Mapped[datetime | None] = mapped_column(default=None)


class ArquivoImportado(Base):
    """PDF lido. ``completo``: todas as notas entraram; só então a reimportação o ignora."""

    __tablename__ = "arquivo_importado"

    id: Mapped[int] = mapped_column(primary_key=True)
    sha256: Mapped[str] = mapped_column(String(64), unique=True)
    nome: Mapped[str] = mapped_column(Text)
    tamanho: Mapped[int]
    importado_em: Mapped[datetime]
    completo: Mapped[bool]


class NotaCorretagem(Base):
    """A nota como impressa (``json_nota``: ``NotaExtraida`` completa) e os totais para consulta."""

    __tablename__ = "nota_corretagem"
    __table_args__ = (UniqueConstraint("conta_id", "numero", "data_pregao", "segmento"),)

    id: Mapped[int] = mapped_column(primary_key=True)
    arquivo_id: Mapped[int] = mapped_column(ForeignKey("arquivo_importado.id"))
    conta_id: Mapped[int] = mapped_column(ForeignKey("conta.id"))
    numero: Mapped[str] = mapped_column(String(40))
    data_pregao: Mapped[date]
    segmento: Mapped[str] = mapped_column(String(10))
    paginas: Mapped[str] = mapped_column(Text)  # "3,4"
    hash_conteudo: Mapped[str] = mapped_column(String(64))
    json_nota: Mapped[str] = mapped_column(Text)
    # Bovespa: "Valor das operações" (sem sinal); BM&F: "Valor dos negócios" (crédito +, débito -)
    valor_operacoes: Mapped[Decimal]
    custos_total: Mapped[Decimal]  # sem IRRF (BM&F: inclui impostos)
    irrf: Mapped[Decimal]  # I.R.R.F. s/ operações impresso (0,005%)
    irrf_day_trade: Mapped[Decimal]  # IRRF de day trade impresso (1%); não somar em irrf
    liquido: Mapped[Decimal]  # crédito positivo, débito negativo
    data_liquidacao: Mapped[date | None]

    arquivo: Mapped[ArquivoImportado] = relationship()
    conta: Mapped[Conta] = relationship()
    custos: Mapped[list["NotaCusto"]] = relationship(order_by="NotaCusto.ordem")
    operacoes: Mapped[list["Operacao"]] = relationship(order_by="Operacao.ordem")


class NotaCusto(Base):
    __tablename__ = "nota_custo"

    id: Mapped[int] = mapped_column(primary_key=True)
    nota_id: Mapped[int] = mapped_column(ForeignKey("nota_corretagem.id"), index=True)
    ordem: Mapped[int]
    rotulo: Mapped[str] = mapped_column(Text)
    categoria: Mapped[str] = mapped_column(String(20))
    grupo: Mapped[str] = mapped_column(String(10))
    valor: Mapped[Decimal]


class Operacao(Base):
    """Operação normalizada da nota (livro imutável). ``papel``: ticker na data (após troca);
    ``ticker_impresso``: antes da troca; ``ativo_id``: ativo resolvido."""

    __tablename__ = "operacao"

    id: Mapped[int] = mapped_column(primary_key=True)
    nota_id: Mapped[int] = mapped_column(ForeignKey("nota_corretagem.id"), index=True)
    ordem: Mapped[int]
    categoria: Mapped[str] = mapped_column(String(10))
    cv: Mapped[str] = mapped_column(String(1))
    papel: Mapped[str] = mapped_column(String(20))
    ticker_impresso: Mapped[str] = mapped_column(String(20))
    ativo_id: Mapped[int] = mapped_column(ForeignKey("ativo.id"), index=True)
    mercado: Mapped[str] = mapped_column(String(20))
    preco: Mapped[Decimal]
    quantidade: Mapped[Decimal]
    total: Mapped[Decimal]
    ativo_objeto: Mapped[str | None] = mapped_column(String(20))
    prazo_termo_dias: Mapped[int | None]


class Etiqueta(Base):
    """Nome que o usuário dá a uma estratégia, para ver o resultado dela."""

    __tablename__ = "etiqueta"
    __table_args__ = (UniqueConstraint("titular_id", "nome"),)

    id: Mapped[int] = mapped_column(primary_key=True)
    titular_id: Mapped[int] = mapped_column(ForeignKey("titular.id"))
    nome: Mapped[str] = mapped_column(String(40))


class OperacaoEtiquetada(Base):
    """A etiqueta das operações de um ativo numa nota, por sentido e tipo (comum ou day trade).
    Não aponta para ``operacao``: o reprocessamento apaga as linhas de lá e grava outras. Vale a
    chave da nota mais o que identifica a operação nela, e o livro não muda (regra 7).
    ``ticker``: o impresso, que uma troca de código não altera."""

    __tablename__ = "operacao_etiquetada"
    __table_args__ = (
        UniqueConstraint(
            "conta_id", "numero", "data_pregao", "segmento", "ticker", "cv", "categoria"
        ),
    )

    id: Mapped[int] = mapped_column(primary_key=True)
    etiqueta_id: Mapped[int] = mapped_column(ForeignKey("etiqueta.id"), index=True)
    conta_id: Mapped[int] = mapped_column(ForeignKey("conta.id"))
    numero: Mapped[str] = mapped_column(String(40))
    data_pregao: Mapped[date]
    segmento: Mapped[str] = mapped_column(String(10))
    ticker: Mapped[str] = mapped_column(String(20))
    cv: Mapped[str] = mapped_column(String(1))
    categoria: Mapped[str] = mapped_column(String(10))


class NotaAnterior(Base):
    """Versão de uma nota que o reprocessamento trocou ou removeu (regra 7): sempre dá para
    saber o que ela dizia antes, mesmo depois que os backups girarem."""

    __tablename__ = "nota_anterior"

    id: Mapped[int] = mapped_column(primary_key=True)
    arquivo_id: Mapped[int] = mapped_column(ForeignKey("arquivo_importado.id"))
    conta_id: Mapped[int] = mapped_column(ForeignKey("conta.id"))
    numero: Mapped[str] = mapped_column(String(40))
    data_pregao: Mapped[date]
    segmento: Mapped[str] = mapped_column(String(10))
    paginas: Mapped[str] = mapped_column(Text)
    json_nota: Mapped[str] = mapped_column(Text)
    motivo: Mapped[str] = mapped_column(String(12))  # substituida ou removida
    mudou: Mapped[str] = mapped_column(Text)  # "negócios, resumo financeiro"
    alterada_em: Mapped[datetime]

    arquivo: Mapped[ArquivoImportado] = relationship()


class EventoCorporativo(Base):
    """Evento corporativo ou de custódia (fato lançado pelo usuário, regra 7): ajusta quantidade e
    custo do ativo na conta (C soma, V subtrai) ou transfere a posição para outra conta.
    ``chave``: hash dos campos, para importar o mesmo CSV de novo sem duplicar."""

    __tablename__ = "evento_corporativo"

    id: Mapped[int] = mapped_column(primary_key=True)
    chave: Mapped[str] = mapped_column(String(64), unique=True)
    data: Mapped[date]
    conta_id: Mapped[int] = mapped_column(ForeignKey("conta.id"), index=True)
    ativo_id: Mapped[int] = mapped_column(ForeignKey("ativo.id"), index=True)
    tipo: Mapped[str] = mapped_column(String(20))
    cv: Mapped[str | None] = mapped_column(String(1))
    quantidade: Mapped[Decimal | None]
    valor: Mapped[Decimal]
    conta_destino_id: Mapped[int | None] = mapped_column(ForeignKey("conta.id"))
    observacao: Mapped[str] = mapped_column(Text)
    origem: Mapped[str] = mapped_column(String(20))  # gabarito, ajuste_v2, manual, b3...
    # incorporação e cisão: ativo recebido (B), quantidade de B, natureza e percentual do custo
    ativo_destino_id: Mapped[int | None] = mapped_column(ForeignKey("ativo.id"))
    quantidade_destino: Mapped[Decimal | None]
    natureza: Mapped[str | None] = mapped_column(String(24))
    percentual_custo: Mapped[Decimal | None]
    valor_corrente: Mapped[Decimal | None]  # dividendo em bens: valor de mercado na entrega
    # custódia inicial: vencimento da opção ou do futuro; na ação vendida a descoberto, se as vendas
    # do mês ficaram no limite de isenção (nulo: o usuário não sabe)
    vencimento: Mapped[date | None]
    vendas_no_limite: Mapped[bool | None]

    conta: Mapped[Conta] = relationship(foreign_keys=[conta_id])
    conta_destino: Mapped[Conta | None] = relationship(foreign_keys=[conta_destino_id])
    ativo: Mapped[Ativo] = relationship(foreign_keys=[ativo_id])
    ativo_destino: Mapped[Ativo | None] = relationship(foreign_keys=[ativo_destino_id])


class LiquidacaoInformada(Base):
    """Liquidação de um contrato a termo informada pelo usuário, para quem não tem a movimentação
    da B3 (uma linha por data). Não aponta para ``operacao``, que o reprocessamento apaga e grava de
    novo: vale o que identifica o contrato na nota (conta, pregão, ticker impresso, C/V e prazo). O
    livro não muda (regra 7)."""

    __tablename__ = "liquidacao_informada"
    __table_args__ = (
        UniqueConstraint("conta_id", "data_pregao", "ticker", "cv", "prazo_dias", "data"),
    )

    id: Mapped[int] = mapped_column(primary_key=True)
    conta_id: Mapped[int] = mapped_column(ForeignKey("conta.id"))
    data_pregao: Mapped[date]
    ticker: Mapped[str] = mapped_column(String(20))
    cv: Mapped[str] = mapped_column(String(1))
    prazo_dias: Mapped[int]
    data: Mapped[date]
    quantidade: Mapped[Decimal]
    informada_em: Mapped[datetime]


class PropostaIgnorada(Base):
    """Linha da movimentação da B3 que o usuário marcou para não virar evento (a proposta some da
    tela 7). ``chave``: a da linha em ``movimentacao_b3``."""

    __tablename__ = "proposta_ignorada"

    id: Mapped[int] = mapped_column(primary_key=True)
    titular_id: Mapped[int] = mapped_column(ForeignKey("titular.id"))
    chave: Mapped[str] = mapped_column(String(64), unique=True)
    ignorada_em: Mapped[datetime]


class CreditoJcp(Base):
    """Data do crédito de um JCP informada pelo usuário (informe da empresa), por cima da data de
    aprovação do pacote público da B3. ``chave``: a da linha em ``movimentacao_b3``."""

    __tablename__ = "credito_jcp"

    id: Mapped[int] = mapped_column(primary_key=True)
    titular_id: Mapped[int] = mapped_column(ForeignKey("titular.id"))
    chave: Mapped[str] = mapped_column(String(64), unique=True)
    data_credito: Mapped[date]
    registrado_em: Mapped[datetime]


class OrigemReembolso(Base):
    """Origem de um reembolso de BTC (``DIVIDENDO`` ou ``JCP``) informada pelo usuário, quando o
    valor não a identifica. ``chave``: a da linha em ``movimentacao_b3``."""

    __tablename__ = "origem_reembolso"

    id: Mapped[int] = mapped_column(primary_key=True)
    titular_id: Mapped[int] = mapped_column(ForeignKey("titular.id"))
    chave: Mapped[str] = mapped_column(String(64), unique=True)
    origem: Mapped[str] = mapped_column(String(10))
    registrado_em: Mapped[datetime]


class FundoNaoIsento(Base):
    """FII ou Fiagro que o usuário marcou como sem a isenção dos rendimentos (Lei 11.033/2004 art.
    3º III e §1º) de ``desde`` a ``ate`` (inclusivos; ``ate`` vazio = em aberto), pela data do
    pagamento. ``codigo``: o código de negociação da cota na movimentação da B3."""

    __tablename__ = "fundo_nao_isento"
    __table_args__ = (UniqueConstraint("titular_id", "codigo", "desde"),)

    id: Mapped[int] = mapped_column(primary_key=True)
    titular_id: Mapped[int] = mapped_column(ForeignKey("titular.id"))
    codigo: Mapped[str] = mapped_column(String(20))
    desde: Mapped[date]
    ate: Mapped[date | None]
    motivo: Mapped[str] = mapped_column(String(20))  # MotivoNaoIsento
    registrado_em: Mapped[datetime]


class InformeBdr(Base):
    """Dados do informe do banco depositário para um dividendo de BDR (o carnê-leão é sobre o
    bruto; a B3 só traz o líquido). ``chave``: a da linha em ``movimentacao_b3``."""

    __tablename__ = "informe_bdr"

    id: Mapped[int] = mapped_column(primary_key=True)
    titular_id: Mapped[int] = mapped_column(ForeignKey("titular.id"))
    chave: Mapped[str] = mapped_column(String(64), unique=True)
    bruto_usd: Mapped[Decimal]
    imposto_usd: Mapped[Decimal]
    compensa: Mapped[bool]  # país da fonte com acordo ou reciprocidade
    registrado_em: Mapped[datetime]


class CarneLeaoOutros(Base):
    """Outros rendimentos do carnê-leão no mês (aluguel, pensão, trabalho sem vínculo...),
    informados pelo usuário para a DARF 0190 do mês sair com o total."""

    __tablename__ = "carne_leao_outros"
    __table_args__ = (UniqueConstraint("titular_id", "ano", "mes"),)

    id: Mapped[int] = mapped_column(primary_key=True)
    titular_id: Mapped[int] = mapped_column(ForeignKey("titular.id"))
    ano: Mapped[int]
    mes: Mapped[int]
    valor: Mapped[Decimal]
    registrado_em: Mapped[datetime]


class PrejuizoInicial(Base):
    """Prejuízo a compensar em 31/12 de ``ano`` informado pelo usuário que começa sem o histórico
    de notas (um por titular): comum, day trade e FII, positivos (ficha de dezembro da DIRPF)."""

    __tablename__ = "prejuizo_inicial"

    id: Mapped[int] = mapped_column(primary_key=True)
    titular_id: Mapped[int] = mapped_column(ForeignKey("titular.id"), unique=True)
    ano: Mapped[int]
    comum: Mapped[Decimal]
    day_trade: Mapped[Decimal]
    fii: Mapped[Decimal]
    # imposto abaixo do mínimo da DARF acumulado em 31/12 (Lei 9.430/1996 art. 68 §1º)
    darf_acumulado: Mapped[Decimal] = mapped_column(server_default="0")
    registrado_em: Mapped[datetime]


class IrpfLancado(Base):
    """Item da declaração anual que o usuário marcou como já lançado no programa IRPF (tela 14).
    ``chave``: identifica o item nas fichas do COIR (ex.: "bens:BBAS3", "rv:01")."""

    __tablename__ = "irpf_lancado"
    __table_args__ = (UniqueConstraint("titular_id", "ano", "chave"),)

    id: Mapped[int] = mapped_column(primary_key=True)
    titular_id: Mapped[int] = mapped_column(ForeignKey("titular.id"))
    ano: Mapped[int]
    chave: Mapped[str] = mapped_column(String(120))
    marcado_em: Mapped[datetime]


DARF_RENDA_VARIAVEL = "6015"
DARF_CARNE_LEAO = "0190"


class DarfPagamento(Base):
    """Pagamento de uma DARF (fato lançado pelo usuário): competência, data e valor pagos e o
    comprovante guardado em ``<dados>/comprovantes/`` (nome sem CPF). ``codigo`` diz de qual DARF
    é o pagamento: ``DARF_RENDA_VARIAVEL`` ou ``DARF_CARNE_LEAO``. É uma chave fixa (o código de
    receita quando a tabela foi criada): o código impresso no documento vem do parâmetro vigente
    (``darf_codigo``, ``carne_leao_darf_codigo``), e um código novo da Receita não muda a chave."""

    __tablename__ = "darf_pagamento"
    __table_args__ = (UniqueConstraint("titular_id", "ano", "mes", "codigo"),)

    id: Mapped[int] = mapped_column(primary_key=True)
    titular_id: Mapped[int] = mapped_column(ForeignKey("titular.id"))
    ano: Mapped[int]  # competência (mês de apuração)
    mes: Mapped[int]
    codigo: Mapped[str] = mapped_column(String(4), server_default=DARF_RENDA_VARIAVEL)
    data_pagamento: Mapped[date]
    valor_pago: Mapped[Decimal]
    comprovante: Mapped[str | None] = mapped_column(Text)  # caminho relativo à pasta de dados
    observacao: Mapped[str] = mapped_column(Text)
    registrado_em: Mapped[datetime]


class ArquivoB3(Base):
    """Planilha da Área do Investidor importada (movimentação, negociação ou consolidado)."""

    __tablename__ = "arquivo_b3"

    id: Mapped[int] = mapped_column(primary_key=True)
    sha256: Mapped[str] = mapped_column(String(64), unique=True)
    nome: Mapped[str] = mapped_column(Text)
    tipo: Mapped[str] = mapped_column(String(20))
    titular_id: Mapped[int] = mapped_column(ForeignKey("titular.id"))
    importado_em: Mapped[datetime]
    linhas: Mapped[int]


class MovimentacaoB3(Base):
    """Linha da movimentação da B3 (fato). ``chave``: hash dos campos + ocorrência no arquivo, para
    exportações que se sobrepõem não duplicarem (e linhas iguais legítimas não sumirem)."""

    __tablename__ = "movimentacao_b3"

    id: Mapped[int] = mapped_column(primary_key=True)
    chave: Mapped[str] = mapped_column(String(64), unique=True)
    arquivo_id: Mapped[int] = mapped_column(ForeignKey("arquivo_b3.id"))
    titular_id: Mapped[int] = mapped_column(ForeignKey("titular.id"), index=True)
    data: Mapped[date]
    entrada: Mapped[bool]
    movimentacao: Mapped[str] = mapped_column(Text)
    produto: Mapped[str] = mapped_column(Text)
    codigo: Mapped[str] = mapped_column(String(20))
    instituicao: Mapped[str] = mapped_column(Text)
    quantidade: Mapped[Decimal]
    preco: Mapped[Decimal | None]
    valor: Mapped[Decimal | None]


class NegociacaoB3(Base):
    """Negócio da planilha de negociação da B3 (fato; conferência com as notas)."""

    __tablename__ = "negociacao_b3"

    id: Mapped[int] = mapped_column(primary_key=True)
    chave: Mapped[str] = mapped_column(String(64), unique=True)
    arquivo_id: Mapped[int] = mapped_column(ForeignKey("arquivo_b3.id"))
    titular_id: Mapped[int] = mapped_column(ForeignKey("titular.id"), index=True)
    data: Mapped[date]
    cv: Mapped[str] = mapped_column(String(1))
    mercado: Mapped[str] = mapped_column(Text)
    vencimento: Mapped[date | None]
    instituicao: Mapped[str] = mapped_column(Text)
    codigo: Mapped[str] = mapped_column(String(20))
    quantidade: Mapped[Decimal]
    preco: Mapped[Decimal]
    valor: Mapped[Decimal]


class PosicaoB3(Base):
    """Posição da B3 numa data (relatório consolidado). Reimportar a mesma data substitui."""

    __tablename__ = "posicao_b3"

    id: Mapped[int] = mapped_column(primary_key=True)
    arquivo_id: Mapped[int] = mapped_column(ForeignKey("arquivo_b3.id"))
    titular_id: Mapped[int] = mapped_column(ForeignKey("titular.id"), index=True)
    data: Mapped[date]
    instituicao: Mapped[str] = mapped_column(Text)
    conta: Mapped[str] = mapped_column(String(40))
    codigo: Mapped[str] = mapped_column(String(20))
    isin: Mapped[str] = mapped_column(String(12))
    quantidade: Mapped[Decimal]
    origem: Mapped[str] = mapped_column(String(12))
    preco: Mapped[Decimal | None]  # de fechamento, na data; None: a B3 não informou
    valor: Mapped[Decimal | None]  # "Valor Atualizado" da B3, com o sinal da quantidade


class OutroCusto(Base):
    """Custo dedutível lançado pelo usuário num mês (ex.: corretagem e tarifas do BTC), que
    reduz o resultado da categoria (comum ou day trade) no mês."""

    __tablename__ = "outro_custo"
    __table_args__ = (UniqueConstraint("titular_id", "ano", "mes", "categoria"),)

    id: Mapped[int] = mapped_column(primary_key=True)
    titular_id: Mapped[int] = mapped_column(ForeignKey("titular.id"))
    ano: Mapped[int]
    mes: Mapped[int]
    categoria: Mapped[str] = mapped_column(String(10))  # COMUM ou DAY_TRADE
    valor: Mapped[Decimal]
    descricao: Mapped[str] = mapped_column(Text)
