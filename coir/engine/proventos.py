"""Proventos a partir da movimentação da B3 (critérios do COIR de 19/10/2026).

- Dividendo de empresa brasileira (ação, unit): isento (Lei 9.249/1995 art. 10). De BDR: não é
  isento (o art. 10 só alcança PJ tributada no País); é rendimento do exterior, sujeito ao
  carnê-leão pela leitura literal (Lei 7.713/1988 art. 8º; a Lei 14.754/2023 art. 3º §1º I só
  alcança operações fora do País). O COIR não calcula (faltam o imposto retido no exterior e a
  tabela progressiva): só lista, com aviso (parecer do especialista de 16/11/2026).
- Dividendo ou rendimento de ETF de ações desde 01/01/2024: IRRF de 15% na distribuição,
  definitivo para a pessoa física (Lei 14.754/2023 arts. 18 II, 24 e 32 I); ficha exclusiva 06
  pelo líquido (parâmetro rendimento_etf_exclusivo). Antes de 2024: sem norma lida, só aviso.
  De ETF de renda fixa: exclusiva na fonte na distribuição (Lei 13.043/2014 art. 2º §4º; IN RFB
  1.585/2015 arts. 29 III e 30 II), ficha exclusiva 06 pelo líquido. Nenhum dos dois entra na
  apuração mensal; vale o informe do administrador.
- JCP: tributação exclusiva; a B3 credita o líquido e o preço unitário é o bruto por ação, o que
  mostra a alíquota retida: 15% até 2025, 17,5% desde 2026, pela data do pagamento ou do crédito,
  o que vier primeiro (LC 224/2025 art. 8º). Pago num ano com a alíquota do ano anterior = creditado
  no ano anterior: declarado no ano do crédito, com o crédito a receber em 31/12 (Bens e Direitos
  99.07). Bruto = líquido / (1 - alíquota), centavos arredondados (estimativa: vale o informe).
- Rendimento de FII/Fiagro: isento (Lei 11.033/2004 art. 3º III) se o fundo cumpre os requisitos;
  o fundo marcado pelo usuário, o Fiagro antes de 11/06/2021 e a linha com retenção vão para a
  tributação exclusiva (Lei 8.668/1993 arts. 17, 19 II e 20-C; ver ``_rendimento_fii``).
  "Rendimento" em ação pago junto com um dividendo ou JCP do mesmo código e dia: a atualização do
  provento pela Selic entre o balanço e o pagamento (BB, BB Seguridade, Caixa Seguridade); não é
  lucro distribuído (Lei 9.249 art. 10): tributação exclusiva na fonte como renda fixa (Lei
  8.981/1995 art. 65 §4º c; Lei 11.033/2004 art. 1º), como as fontes retêm (22,5% nos dados
  reais); bruto = quantidade x preço, IRRF = bruto - líquido; ficha exclusiva (código 06 ou 12,
  conforme o informe da empresa).
  "Rendimento" em ação sem esse par: fora, listado com aviso.
- Reembolso de BTC (doador): isento até 2025 (IN RFB 1.585/2015 art. 74); desde 2026 a Lei
  15.265/2025 é omissa para dividendos: isento por equivalência, com aviso (parâmetro).
- Rendimento de FI-Infra e FIP-IE (tipo FUNDO_INFRA): alíquota zero, exclusiva na fonte (Lei
  12.431/2011 art. 3º §§1º, 2º e 2º-A; Lei 11.478/2007 art. 2º §3º); ficha exclusiva 06 pelo
  valor líquido. Preço x quantidade acima do líquido sugere retenção (fundo desenquadrado): aviso.
  Amortização dessas cotas: reduz o custo (FIP-IE: Lei 11.478 art. 2º §2º e IN 1.585 art. 33
  §§2º-3º; FI-Infra: Lei 12.431 art. 3º e IN 1.585 art. 34), listada e proposta como redução de
  capital (parecer do especialista de 09/11/2026). Amortização de FIP comum: também listada e
  proposta como redução de capital, pela parcela de custo do informe (ver engine/movimentos).
- Restituição de capital: reduz o custo das ações (IN 1.585 art. 58 §8º): listada e proposta como
  evento de redução de capital; não é rendimento.
- Linhas "- Transferido": o provento acompanhando a transferência de custódia, em pares que se
  anulam; ignoradas, mas cada par tem de fechar (senão, aviso). Débito de provento fora desse
  padrão falha alto.
- Lei 15.270/2025 (desde 2026): dividendos da mesma empresa no mês acima de R$ 50 mil têm IRRF de
  10% sobre o total. O COIR só avisa, somando os valores líquidos por empresa (raiz do código) e
  mês: acima do limite, ou acima de limite x (1 - 10%) como "possível retenção".
"""

from collections import Counter, defaultdict
from collections.abc import Iterable, Mapping, Sequence
from datetime import date
from decimal import ROUND_DOWN, ROUND_HALF_UP, Decimal

from coir.domain.b3 import LinhaMovimentacao
from coir.domain.fiscal import CENTAVO, ZERO, TipoAtivo
from coir.domain.formato import reais
from coir.domain.parametros import ParametrosFiscais, TiposAtivo
from coir.domain.proventos import FundoNaoIsento, LinhaB3, Provento, TipoProvento
from coir.erros import MotorError

DIVIDENDO, JCP, RENDIMENTO = "Dividendo", "Juros Sobre Capital Próprio", "Rendimento"
REEMBOLSO, RESTITUICAO = "Reembolso", "Restituição de Capital"
AMORTIZACAO = "Amortização"
TRANSFERIDO = " - Transferido"
ISENTO_DIVIDENDO = (TipoAtivo.ACAO, TipoAtivo.UNIT)


Candidatos = Mapping[tuple[str, date], Sequence[tuple[str, Decimal]]]  # (raiz, pagamento)
ARREDONDAMENTO_PRECO = Decimal("0.0005")  # a movimentação imprime o preço com 3 casas


def _origem_reembolso(x: LinhaMovimentacao, params: ParametrosFiscais,
                      candidatos: Candidatos) -> tuple[str, int]:  # fmt: skip
    """Reembolso de BTC: substitui dividendo ou JCP? O valor é a quantidade emprestada vezes o
    valor por ação do provento do mesmo dia e empresa, menos o IR do JCP (Lei 13.043/2014 art. 7º
    §1º II; Lei 15.265/2025 art. 20). Só uma origem com quantidade inteira identifica; nenhuma ou
    mais de uma: ("", 0), com aviso (parecer do especialista e critério do COIR de 21/10/2026)."""
    valor = x.valor or ZERO
    taxas = {t for t in (_vigente(params, "aliquota_irrf_jcp", x.data),
                         _vigente(params, "aliquota_irrf_jcp", date(x.data.year - 1, 12, 31)))
             if t is not None}  # fmt: skip
    achados: dict[str, int] = {}
    for tipo, por_acao in candidatos.get((x.codigo[:4], x.data), ()):
        fatores = [Decimal(1)] if tipo == "DIVIDENDO" else [1 - t for t in taxas]
        for f in fatores:
            if not por_acao or not f:
                continue
            n = int((valor / (por_acao * f)).to_integral_value())
            margem = Decimal("0.01") + n * ARREDONDAMENTO_PRECO * f
            if n >= 1 and abs(valor - n * por_acao * f) <= margem:
                achados[tipo] = n
    if len(achados) == 1:
        [(tipo, n)] = achados.items()
        return tipo, n
    return "", 0


NOME_ORIGEM = {"DIVIDENDO": "dividendos", "JCP": "JCP"}


def _informada(item: LinhaB3, de: str, acoes: int, candidatos: Candidatos,
               avisos: list[str]) -> tuple[str, int]:  # fmt: skip
    """Origem do reembolso informada pelo usuário (informe da empresa ou extrato da corretora):
    prevalece sobre a identificada pelo valor, com aviso quando a contradiz ou quando não há
    provento dessa origem da empresa no dia. A quantidade só fica quando as duas coincidem
    (parecer do especialista e critério do COIR, F9)."""
    x, informada = item.linha, item.reembolso_informado
    nome = NOME_ORIGEM[informada]
    if de and de != informada:
        avisos.append(
            f"{x.data}: reembolso de BTC de {x.codigo}: a origem informada ({nome}) diverge da "
            f"identificada pelo valor ({NOME_ORIGEM[de]}, {acoes} ações); confira o informe"
        )
    elif not de and all(t != informada for t, _ in candidatos.get((x.codigo[:4], x.data), ())):
        avisos.append(
            f"{x.data}: reembolso de BTC de {x.codigo}: não há {nome} da empresa pagos no mesmo "
            "dia nas tabelas da B3; confira o informe"
        )
    return informada, acoes if de == informada else 0


def _vigente(params: ParametrosFiscais, nome: str, dia: date) -> Decimal | None:
    achados = [p for p in params.parametros if p.nome == nome and p.vigente(dia)]
    return Decimal(achados[0].valor) if len(achados) == 1 else None


def _empresa(produto: str) -> str:
    partes = produto.split(" - ", 1)
    return partes[1].strip() if len(partes) > 1 else produto


def proventos(
    linhas: Iterable[LinhaB3],
    tipos: TiposAtivo,
    params: ParametrosFiscais,
    avisos: list[str] | None = None,
    publicos: Candidatos | None = None,
    nao_isentos: Sequence[FundoNaoIsento] = (),
    fiagro: frozenset[str] = frozenset(),
) -> list[Provento]:
    """``nao_isentos``: FII e Fiagro marcados pelo usuário como sem a isenção dos rendimentos;
    ``fiagro``: os códigos que o cadastro da B3 dá como Fiagro (sem isenção antes de 11/06/2021,
    parâmetro ``fiagro_rendimento_isento``). ``publicos``: proventos em dinheiro do pacote da B3
    por (raiz do código, pagamento) -> [(DIVIDENDO ou JCP, valor por ação)], para identificar a
    origem dos reembolsos de BTC; a movimentação do titular entra junto (as linhas de dividendo e
    JCP do mesmo dia)."""
    avisos = avisos if avisos is not None else []
    saida: list[Provento] = []
    pares: Counter[tuple[int, date, str, str, Decimal]] = Counter()
    linhas = list(linhas)
    pagos = {
        (i.titular, i.linha.codigo, i.linha.data)
        for i in linhas
        if i.linha.movimentacao in (DIVIDENDO, JCP) and i.linha.entrada
    }
    por_dia: dict[tuple[str, date], list[tuple[str, Decimal]]] = defaultdict(list)
    for (raiz, dia), lista in (publicos or {}).items():
        por_dia[(raiz, dia)] += lista
    for i in linhas:
        x = i.linha
        if x.movimentacao in (DIVIDENDO, JCP) and x.entrada and x.preco:
            origem = ("JCP" if x.movimentacao == JCP else "DIVIDENDO", x.preco)
            if origem not in por_dia[(x.codigo[:4], x.data)]:
                por_dia[(x.codigo[:4], x.data)].append(origem)
    for item in linhas:
        x = item.linha
        if x.movimentacao.endswith(TRANSFERIDO):
            base = x.movimentacao.removesuffix(TRANSFERIDO)
            pares[(item.titular, x.data, x.codigo, base, abs(x.valor or ZERO))] += (
                1 if x.entrada else -1
            )
            continue
        if x.movimentacao not in (DIVIDENDO, JCP, RENDIMENTO, REEMBOLSO, RESTITUICAO, AMORTIZACAO):
            continue
        if x.movimentacao == AMORTIZACAO and not params.amortizacao_reduz_custo(
            tipos.tipo_ou_sem(x.codigo), x.data
        ):
            continue  # amortização dos demais fundos: fora
        if not x.entrada:
            raise MotorError(
                f"{x.data}: {x.movimentacao} de {x.codigo} a débito (mov:{item.id}) "
                "fora de uma transferência"
            )
        if x.valor is None:
            avisos.append(
                f"{x.data}: {x.movimentacao} de {x.codigo} sem valor na movimentação "
                "(confira no informe da empresa)"
            )
            continue
        saida.append(_provento(item, tipos, params, pagos, por_dia, avisos, nao_isentos, fiagro))
    for (_, dia, codigo, base, valor), saldo in sorted(pares.items()):
        if saldo:
            avisos.append(
                f"{dia}: {base} de {codigo} ({valor}) transferido sem o par de crédito e "
                "débito; confira a movimentação"
            )
    for p in saida:
        if p.observacao and p.tipo is TipoProvento.FORA_DO_ESCOPO:
            avisos.append(f"{p.data}: {p.codigo}: {p.observacao}")
    avisos.extend(_lei_15270(saida, params))
    return saida


def _criar(
    item: LinhaB3, tipo: TipoProvento, bruto: Decimal, aliquota: Decimal, ano: int, observacao: str,
    reembolso_de: str = "",
) -> Provento:  # fmt: skip
    x = item.linha
    liquido = x.valor or ZERO
    return Provento(
        data=x.data,
        titular=item.titular,
        codigo=x.codigo,
        empresa=_empresa(x.produto),
        instituicao=x.instituicao,
        tipo=tipo,
        quantidade=x.quantidade,
        liquido=liquido,
        bruto=bruto,
        irrf=bruto - liquido,
        aliquota=aliquota,
        ano_declaracao=ano,
        origem=f"mov:{item.id}",
        observacao=observacao,
        credito=item.credito if tipo is TipoProvento.JCP else None,
        credito_origem=item.credito_origem if tipo is TipoProvento.JCP else "",
        chave=item.chave,
        reembolso_de=reembolso_de,
        reembolso_informado=bool(item.reembolso_informado) and tipo is TipoProvento.REEMBOLSO_BTC,
    )


def _provento(
    item: LinhaB3, tipos: TiposAtivo, params: ParametrosFiscais, pagos: set[tuple[int, str, date]],
    candidatos: Candidatos, avisos: list[str], nao_isentos: Sequence[FundoNaoIsento] = (),
    fiagro: frozenset[str] = frozenset(),
) -> Provento:  # fmt: skip
    x = item.linha
    if x.movimentacao == JCP:
        return _jcp(item, params)
    tipo_ativo = tipos.tipo_ou_sem(x.codigo)
    nome_tipo = ("ativo sem tipo nas tabelas do COIR" if tipo_ativo is TipoAtivo.SEM_TIPO
                 else tipo_ativo.value)  # fmt: skip
    tipo, obs = TipoProvento.FORA_DO_ESCOPO, ""
    if x.movimentacao == DIVIDENDO:
        if tipo_ativo in ISENTO_DIVIDENDO:
            tipo = TipoProvento.DIVIDENDO
        elif tipo_ativo is TipoAtivo.BDR:
            tipo, obs = TipoProvento.DIVIDENDO_BDR, AVISO_BDR
        elif tipo_ativo in (TipoAtivo.ETF, TipoAtivo.ETF_RF):
            return _rendimento_etf(item, tipo_ativo, params)
        else:
            obs = f"dividendo de {nome_tipo}: o COIR não classifica; confira o informe"
    elif x.movimentacao == RENDIMENTO:
        if tipo_ativo is TipoAtivo.FII:
            return _rendimento_fii(item, params, nao_isentos, fiagro, avisos)
        elif tipo_ativo is TipoAtivo.FUNDO_INFRA:
            return _rendimento_fundo_infra(item, avisos)
        elif tipo_ativo in (TipoAtivo.ETF, TipoAtivo.ETF_RF):
            return _rendimento_etf(item, tipo_ativo, params)
        elif (item.titular, x.codigo, x.data) in pagos and x.preco and x.quantidade:
            bruto = (x.quantidade * x.preco).quantize(CENTAVO, rounding=ROUND_HALF_UP)
            liquido = x.valor or ZERO
            retida = (1 - liquido / bruto) if bruto else ZERO
            return _criar(
                item,
                TipoProvento.ATUALIZACAO,
                max(bruto, liquido),
                retida.quantize(Decimal("0.001")),
                x.data.year,
                "atualização do provento pela Selic: tributação exclusiva na fonte "
                "(código 06 ou 12, conforme o informe da empresa)",
            )
        elif tipo_ativo in (TipoAtivo.FIP, TipoAtivo.FIDC):
            obs = (f"rendimento de {nome_tipo}: tributado na fonte pelo administrador do fundo "
                   "(Lei 14.754/2023 arts. 24 e 26; antes de 2024, IN RFB 1.585/2015 arts. 16 e "
                   "32); o COIR não classifica: declare pelo informe, na ficha de tributação "
                   "exclusiva, pelo valor líquido")  # fmt: skip
        else:
            obs = f"rendimento em {nome_tipo} sem dividendo ou JCP no mesmo dia: fora"
    elif x.movimentacao == REEMBOLSO:
        de, acoes = _origem_reembolso(x, params, candidatos)
        informada = ""
        if item.reembolso_informado:
            de, acoes = _informada(item, de, acoes, candidatos, avisos)
            informada = " (origem informada pelo usuário)"
        de_quantas = f"de {acoes} ações emprestadas" if acoes else "de ações emprestadas"
        if de == "JCP":
            obs = (f"reembolso de JCP {de_quantas} (BTC){informada}: isento para o doador "
                   "(Lei 13.043/2014 art. 7º; desde 2026, Lei 15.265/2025 art. 21 I), no ano do "
                   "recebimento e sem JCP a receber (99.07)")  # fmt: skip
        else:
            origem = (f"reembolso de dividendos {de_quantas} (BTC){informada}" if de else
                      "reembolso de BTC sem identificar se de dividendos ou de JCP (isento nos "
                      "dois casos até 2025; confira o informe)")  # fmt: skip
            obs = origem
            if params.booleano("reembolso_btc_norma_omissa", x.data):
                obs = (f"{origem}: a Lei 15.265/2025 é omissa para dividendos; isento por "
                       "equivalência (confira com o contador)")  # fmt: skip
            if not params.booleano("reembolso_btc_dividendos_isento", x.data):
                obs = f"{origem}: tributável pelo parâmetro vigente"
        return _criar(item, TipoProvento.REEMBOLSO_BTC, x.valor or ZERO, ZERO, x.data.year, obs,
                      reembolso_de=de)  # fmt: skip
    elif x.movimentacao == AMORTIZACAO:
        tipo = TipoProvento.RESTITUICAO_CAPITAL
        obs = ("amortização de cotas: reduz o custo (evento de redução de capital); o que passar "
               "do custo é rendimento (confira o informe do administrador)")  # fmt: skip
    else:  # restituição de capital
        tipo = TipoProvento.RESTITUICAO_CAPITAL
        obs = "reduz o custo das ações (evento de redução de capital), não é rendimento"
    return _criar(item, tipo, x.valor or ZERO, ZERO, x.data.year, obs)


AVISO_BDR = (
    "dividendo de BDR: rendimento de fonte no exterior, não é isento (a Lei 9.249/1995 art. 10 só "
    "alcança empresa tributada no Brasil). Vai ao carnê-leão no mês do recebimento e à declaração "
    "anual (Lei 7.713/1988 art. 8º; IN RFB 1.500/2014 art. 53 II; AD SRF 25/2000). O valor da B3 é "
    "o líquido, já sem o imposto retido no exterior, o IOF e a tarifa: informe o bruto em US$ e o "
    "imposto retido, do informe do banco depositário, para o COIR calcular"
)


def _rendimento_etf(item: LinhaB3, tipo_ativo: TipoAtivo, params: ParametrosFiscais) -> Provento:
    """Distribuição de ETF: tributação exclusiva na fonte, ficha 06 pelo líquido que a B3
    creditou. ETF de renda fixa: Lei 13.043/2014 art. 2º §4º; IN RFB 1.585/2015 arts. 29 III e 30
    II. ETF de ações: só desde 01/01/2024 (Lei 14.754/2023 arts. 18 II, 24 e 32 I; parâmetro
    rendimento_etf_exclusivo); antes, sem norma lida, fica só o aviso. Bruto = quantidade x preço
    quando maior que o líquido (estimativa: vale o informe do administrador)."""
    x = item.linha
    liquido = x.valor or ZERO
    renda_fixa = tipo_ativo is TipoAtivo.ETF_RF
    if not renda_fixa and not params.booleano("rendimento_etf_exclusivo", x.data):
        return _criar(item, TipoProvento.FORA_DO_ESCOPO, liquido, ZERO, x.data.year,
                      "rendimento de ETF de ações antes de 2024: sem regra na IN RFB 1.585/2015 "
                      "(arts. 24 a 27); o COIR não classifica, confira o informe do "
                      "administrador")  # fmt: skip
    bruto = liquido
    if x.preco and x.quantidade:
        bruto = max(liquido, (x.quantidade * x.preco).quantize(CENTAVO, rounding=ROUND_HALF_UP))
    retida = ((1 - liquido / bruto) if bruto else ZERO).quantize(Decimal("0.001"))
    if renda_fixa:
        tipo, obs = TipoProvento.RENDIMENTO_ETF_RF, (
            "rendimento de ETF de renda fixa: tributação exclusiva na fonte, ficha 06 pelo valor "
            "líquido (vale o informe do administrador)")  # fmt: skip
    else:
        tipo, obs = TipoProvento.RENDIMENTO_ETF, (
            "rendimento de ETF: IRRF de 15% na distribuição, definitivo (Lei 14.754/2023); ficha "
            "exclusiva 06 pelo valor líquido (vale o informe do administrador)")  # fmt: skip
    return _criar(item, tipo, bruto, retida, x.data.year, obs)


def _sem_isencao(item: LinhaB3, params: ParametrosFiscais, nao_isentos: Sequence[FundoNaoIsento],
                 fiagro: frozenset[str]) -> str:  # fmt: skip
    """Por que o rendimento deste FII ou Fiagro não é isento pelo que o usuário sabe ("" =
    isento): o fundo marcado no período, pela data do pagamento (Lei 11.033/2004 art. 3º §1º), ou
    o Fiagro antes de 11/06/2021 (parâmetro fiagro_rendimento_isento; Lei 14.130/2021, veto
    derrubado no DOU de 11/06/2021)."""
    x = item.linha
    if any(f.vale(item.titular, x.codigo, x.data) for f in nao_isentos):
        return "fundo marcado como sem a isenção"
    # antes da Lei 14.130 (sem vigência) o código era de FII, isento: só o "false" afasta
    if x.codigo in fiagro and params.regra("fiagro_rendimento_isento", x.data) == "false":
        return "Fiagro antes da isenção, que vale desde 11/06/2021"
    return ""


def _rendimento_fii(item: LinhaB3, params: ParametrosFiscais,
                    nao_isentos: Sequence[FundoNaoIsento], fiagro: frozenset[str],
                    avisos: list[str]) -> Provento:  # fmt: skip
    """Rendimento de FII ou Fiagro (parecer do especialista e decisões do usuário de 01/12/2026).
    Isento (Lei 11.033/2004 art. 3º III) se o fundo cumpre os requisitos; senão, IRRF de 20% na
    fonte, exclusivo para a pessoa física (Lei 8.668/1993 arts. 17, 19 II, 20-C e 20-F): ficha
    exclusiva 06 pelo líquido, sem outra ficha para o IRRF. Bruto = quantidade x preço (o preço
    da linha da B3 é o valor por cota anunciado), quando maior que o líquido (o preço com poucas
    casas não vira retenção negativa) e acima dele por mais que o arredondamento do preço (meio
    milésimo por cota); IRRF = bruto - líquido. Vai para a exclusiva:
    - o fundo marcado pelo usuário no período, ou o Fiagro antes de 11/06/2021;
    - a linha da B3 com retenção (o fundo tratou como não isento), mesmo sem marcação, com aviso.
    Sem retenção num fundo marcado: só aviso do IR que devia ter sido retido; a responsabilidade é
    da fonte (PN Cosit 1/2002), e a pessoa física não recolhe DARF."""
    x = item.linha
    liquido = x.valor or ZERO
    bruto, folga = liquido, CENTAVO
    if x.preco and x.quantidade:
        bruto = max(liquido, (x.quantidade * x.preco).quantize(CENTAVO, rounding=ROUND_HALF_UP))
        # o preço da movimentação vem com 3 casas: até meio milésimo por cota é arredondamento
        folga = max(CENTAVO, x.quantidade * ARREDONDAMENTO_PRECO)
    retido = bruto - liquido > folga
    if not retido:
        bruto = liquido
    motivo = _sem_isencao(item, params, nao_isentos, fiagro)
    if not motivo and not retido:
        return _criar(item, TipoProvento.RENDIMENTO_FII, liquido, ZERO, x.data.year, "")
    aliquota = params.decimal("aliquota_irrf_rendimento_fii", x.data)
    retida = ((1 - liquido / bruto) if bruto else ZERO).quantize(Decimal("0.001"))
    obs = (f"sem isenção ({motivo}): " if motivo else "") + (
        "tributação exclusiva, código 06, pelo valor líquido")  # fmt: skip
    if retido and abs(retida - aliquota) > Decimal("0.0005"):
        obs += (f"; retenção de {retida * 100:.1f}%, diferente de {aliquota * 100:.0f}%: confira "
                "o informe do administrador")  # fmt: skip
    elif retido and not motivo:
        obs += (f"; retenção de {aliquota * 100:.0f}% na B3: o fundo tratou o rendimento como "
                "não isento; confira o informe do administrador")  # fmt: skip
    elif not retido and x.preco and x.quantidade:
        devido = (bruto * aliquota).quantize(CENTAVO, rounding=ROUND_DOWN)
        obs += (f"; sem retenção: o IR de {aliquota * 100:.0f}% (cerca de {reais(devido)}) devia "
                "ter sido retido pelo fundo, que responde por ele (PN Cosit 1/2002); procure o "
                "administrador. A pessoa física não recolhe DARF")  # fmt: skip
    elif not retido:
        obs += ("; a B3 não trouxe o valor por cota: confira no informe do administrador se "
                "houve retenção")  # fmt: skip
    if retido or motivo:
        avisos.append(f"{x.data}: rendimento de {x.codigo}: {obs}")
    return _criar(item, TipoProvento.RENDIMENTO_FII_TRIBUTADO, bruto, retida, x.data.year, obs)


def _rendimento_fundo_infra(item: LinhaB3, avisos: list[str]) -> Provento:
    """Alíquota zero: o líquido é o rendimento, sem IRRF. Preço x quantidade acima do líquido
    indica retenção, o que só acontece com o fundo desenquadrado (Lei 12.431 art. 3º §§5º e 6º;
    Lei 11.478 art. 2º §§4º e 5º): a retenção é definitiva e a ficha continua a mesma, pelo
    líquido; o COIR avisa."""
    x = item.linha
    liquido = x.valor or ZERO
    obs = "FI-Infra ou FIP-IE: alíquota zero, ficha exclusiva 06 pelo valor líquido"
    if x.preco and x.quantidade:
        bruto = (x.quantidade * x.preco).quantize(CENTAVO, rounding=ROUND_HALF_UP)
        if bruto - liquido > CENTAVO:
            obs += (f"; preço x quantidade ({bruto}) acima do líquido: houve retenção (fundo "
                    "desenquadrado?), confira o informe do administrador")  # fmt: skip
            avisos.append(f"{x.data}: {x.codigo}: {obs}")
    return _criar(item, TipoProvento.RENDIMENTO_FUNDO_INFRA, liquido, ZERO, x.data.year, obs)


def _jcp(item: LinhaB3, params: ParametrosFiscais) -> Provento:
    x = item.linha
    valor = x.valor or ZERO
    if item.credito is not None:
        return _jcp_com_credito(item, item.credito, params)
    no_pagamento = params.decimal("aliquota_irrf_jcp", x.data)
    no_ano_anterior = _vigente(params, "aliquota_irrf_jcp", date(x.data.year - 1, 12, 31))
    aliquota, ano, obs = no_pagamento, x.data.year, ""
    if x.preco and x.quantidade and no_ano_anterior is not None and no_ano_anterior != no_pagamento:
        retida = 1 - valor / (x.quantidade * x.preco)
        if abs(retida - no_ano_anterior) < abs(retida - no_pagamento):
            aliquota, ano = no_ano_anterior, x.data.year - 1
            obs = (
                f"creditado em {ano} (retenção de {no_ano_anterior * 100:.1f}%): declarado em "
                f"{ano}, com o crédito a receber em 31/12/{ano}"
            )
    bruto = (valor / (1 - aliquota)).quantize(CENTAVO, rounding=ROUND_HALF_UP)
    return _criar(item, TipoProvento.JCP, bruto, aliquota, ano, obs)


def _jcp_com_credito(item: LinhaB3, credito: date, params: ParametrosFiscais) -> Provento:
    """JCP com a data do crédito conhecida (informe da empresa ou, pela B3, a mais tarde entre a
    aprovação e a data com): declarado no ano do crédito (IN SRF 41/1998 art. 3º; Lei 9.249/1995
    art. 9º §2º; a receber em 31/12 se pago depois: art. 3º parágrafo único), com a alíquota da
    data do crédito ou do pagamento, o que vier primeiro (LC 224/2025 art. 8º). Retenção implícita
    com a alíquota do ano anterior: só aviso (a empresa tratou o crédito como do ano anterior;
    critério do COIR de 21/10/2026). Crédito depois do pagamento falha alto."""
    x = item.linha
    if credito > x.data:
        raise MotorError(f"{x.data}: JCP de {x.codigo} (mov:{item.id}) creditado em {credito}, "
                         "depois do pagamento")  # fmt: skip
    aliquota = params.decimal("aliquota_irrf_jcp", credito)
    obs = f"creditado em {credito:%d/%m/%Y} ({item.credito_origem or 'informada'})"
    if credito.year < x.data.year:
        obs += f": declarado em {credito.year}, com o crédito a receber em 31/12/{credito.year}"
    if x.preco and x.quantidade:
        retida = 1 - (x.valor or ZERO) / (x.quantidade * x.preco)
        if abs(retida - aliquota) > Decimal("0.005"):
            obs += (f"; retenção implícita de {retida * 100:.1f}% difere da alíquota de "
                    f"{aliquota * 100:.1f}%")  # fmt: skip
            anterior = _vigente(params, "aliquota_irrf_jcp", date(credito.year - 1, 12, 31))
            if anterior is not None and abs(retida - anterior) <= Decimal("0.005"):
                obs += f": a empresa tratou o crédito como de {credito.year - 1}"
            obs += " (confira o informe)"
    bruto = ((x.valor or ZERO) / (1 - aliquota)).quantize(CENTAVO, rounding=ROUND_HALF_UP)
    return _criar(item, TipoProvento.JCP, bruto, aliquota, credito.year, obs)


def _lei_15270(saida: list[Provento], params: ParametrosFiscais) -> list[str]:
    somas: defaultdict[tuple[int, str, int, int], Decimal] = defaultdict(Decimal)
    for p in saida:
        # reembolso de dividendos de ações emprestadas soma no aviso (decisão de 21/10/2026)
        if p.tipo is TipoProvento.DIVIDENDO or p.reembolso_de == "DIVIDENDO":
            somas[(p.titular, p.codigo[:4], p.data.year, p.data.month)] += p.liquido
    avisos: list[str] = []
    for (_, raiz, ano, mes), soma in sorted(somas.items()):
        limite = _vigente(params, "dividendos_limite_mensal_mesma_pj", date(ano, mes, 1))
        aliquota = _vigente(params, "aliquota_irrf_dividendos_acima_limite", date(ano, mes, 1))
        if limite is None or aliquota is None:
            continue
        if soma > limite:
            situacao = "acima do limite"
        elif soma > limite * (1 - aliquota):
            situacao = "possível retenção (o valor da B3 é líquido)"
        else:
            continue
        avisos.append(
            f"{mes:02d}/{ano}: dividendos de {raiz} somam {reais(soma)} no mês, {situacao} "
            f"de {reais(limite)} (Lei 15.270/2025: IRRF de {aliquota * 100:.0f}% sobre o "
            "total; dividendos de lucros até 2025 aprovados até 31/12/2025 ficam fora)"
        )
    return avisos
