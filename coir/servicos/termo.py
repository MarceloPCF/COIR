"""Data da liquidação do termo: vencimento do contrato ou liquidação antecipada pela B3.

A nota traz só o prazo do contrato; a liquidação no vencimento é o pregão + prazo (pregão seguinte
se o dia não for útil). O comprador pode antecipar a liquidação, total ou em parte, e a alienação
do vendedor se dá nessa data (IN RFB 1.585/2015 art. 59 §2º IV: "no vencimento ou liquidação
antecipada"). A movimentação da Área do Investidor B3 registra a entrega das ações numa linha
"Liquidação Termo" (crédito para o comprador, débito para o vendedor), com o código da ação
seguido de "T" no produto. Quem não tem essa planilha informa a data na tela Cadastros
(``servicos/termo_informado``): ela vale só para o que a B3 não mostra. Sem nenhuma das duas, fica o
vencimento, que é o desfecho normal do contrato. Só há aviso quando existe algo a conferir (ver
``liquidacoes``), e um por contrato, mesmo que a nota o traga em vários negócios.
"""

import re
import unicodedata
from collections import defaultdict
from collections.abc import Callable, Iterable, Mapping, Sequence
from dataclasses import dataclass, field
from datetime import date, timedelta
from decimal import ROUND_DOWN, Decimal

from coir.domain.fiscal import ZERO
from coir.domain.formato import quantos

RE_TICKER_TERMO = re.compile(r"^([A-Z0-9]{4}\d{1,2})T$")  # PETR4T -> PETR4
LIQUIDACAO_TERMO = "liquidacao termo"
ONDE_INFORMAR = "informe a data em Cadastros, aba Termo"

# titular, corretora, ativo, lado, pregão e vencimento
type ChaveContrato = tuple[int, str, int, str, date, date]
type ChaveNegocios = tuple[ChaveContrato, int | None]  # a conta só separa se houver data informada


def _normal(texto: str) -> str:
    sem_acento = unicodedata.normalize("NFKD", texto)
    return " ".join("".join(c for c in sem_acento if not unicodedata.combining(c)).lower().split())


def e_liquidacao_termo(movimentacao: str) -> bool:
    return _normal(movimentacao) == LIQUIDACAO_TERMO


def codigos_do_produto(produto: str, codigo: str) -> list[str]:
    """Códigos candidatos da ação numa linha de termo da B3, na ordem de preferência: o código com
    "T" no fim, sem o "T" ("Xxxxx Xxxxx - PETR4T - PETROBRAS", "Termo de Ação PETR4T"), e por
    último o código que o importador gravou."""
    saida: list[str] = []
    for parte in produto.replace(" - ", " ").split():
        m = RE_TICKER_TERMO.match(parte.strip())
        if m and m[1] not in saida:
            saida.append(m[1])
    if codigo and codigo not in saida:
        saida.append(codigo)
    return saida


@dataclass(frozen=True)
class LinhaLiquidacao:
    """Linha "Liquidação Termo" da movimentação da B3, já ligada ao ativo e à corretora."""

    titular: int
    corretora: str | None  # pela tabela de instituições; None se a instituição não tem cadastro
    ativo: int | None  # None se nenhum código do produto é ativo conhecido na data
    entrada: bool  # crédito: o comprador recebe as ações
    data: date
    quantidade: Decimal
    preco: Decimal | None = None  # preço unitário da linha, quando a B3 informa


@dataclass(frozen=True)
class Contrato:
    """Compra ou venda a termo de uma linha de negócio da nota. A ordem executada em vários
    negócios vira várias linhas do mesmo contrato (mesmo ``grupo``)."""

    chave: int  # identificador da linha (id da operação)
    titular: int
    corretora: str
    ativo: int
    ticker: str
    cv: str
    pregao: date
    vencimento: date
    quantidade: Decimal
    preco: Decimal | None = None  # preço a termo do negócio
    conta: int = 0

    @property
    def grupo(self) -> ChaveContrato:
        """O que identifica o contrato, no casamento com a B3 e no aviso. O preço fica de fora: a
        ordem pode ser executada a preços diferentes."""
        return (self.titular, self.corretora, self.ativo, self.cv, self.pregao, self.vencimento)

    @property
    def da_conta(self) -> tuple[ChaveContrato, int]:
        """O contrato como o usuário o vê, numa conta: a B3 não diz a conta, mas a data informada é
        só da conta em que foi digitada."""
        return self.grupo, self.conta


@dataclass(frozen=True)
class Liquidacao:
    """Como o negócio liquida: partes (data, quantidade), na ordem, e os avisos, se houver."""

    partes: tuple[tuple[date, Decimal], ...]
    sem_b3: bool = False  # a B3 não mostra a liquidação: a última parte usa o vencimento
    aviso: str = ""  # o que conferir nesse caso; vazio se não há nada
    aviso_reparticao: str = ""  # a data é conhecida, mas não o negócio do contrato
    informadas: frozenset[date] = frozenset()  # datas que o usuário informou (a B3 não mostra)
    aviso_informada: str = ""  # o que o usuário informou é diferente do que a B3 mostra
    resto_declarado: bool = False  # sem_b3, mas o usuário informou as outras partes: nada a avisar


@dataclass
class _Saldo:
    linha: LinhaLiquidacao
    restante: Decimal
    dono: ChaveNegocios | None = None  # o contrato a que as datas informadas ligam a linha


@dataclass
class _Negocio:
    """Um negócio do contrato durante o casamento: o que falta liquidar e as partes já datadas."""

    contrato: Contrato
    falta: Decimal
    partes: dict[date, Decimal] = field(default_factory=lambda: defaultdict[date, Decimal](Decimal))

    def liquidar(self, dia: date, quantidade: Decimal) -> None:
        if quantidade > 0:
            self.falta -= quantidade
            self.partes[dia] += quantidade


def ler_linhas(
    linhas: Iterable[tuple[int, str, str, str, str, bool, date, Decimal, Decimal | None]],
    corretora_b3: Callable[[str], str | None],
    ativo: Callable[[str, date], int | None],
) -> list[LinhaLiquidacao]:
    """(titular, movimentação, produto, código, instituição, entrada, data, quantidade,
    preço) da movimentação da B3 -> linhas de liquidação de termo, ligadas à corretora e ao ativo
    (None quando a instituição ou o código não têm cadastro)."""
    saida: list[LinhaLiquidacao] = []
    for titular, mov, produto, codigo, instituicao, entrada, dia, quantidade, preco in linhas:
        if not e_liquidacao_termo(mov):
            continue
        achado = next((a for c in codigos_do_produto(produto, codigo)
                       if (a := ativo(c, dia)) is not None), None)  # fmt: skip
        saida.append(LinhaLiquidacao(titular=titular, corretora=corretora_b3(instituicao),
                                     ativo=achado, entrada=entrada, data=dia,
                                     quantidade=abs(quantidade), preco=preco))  # fmt: skip
    return saida


def liquidacoes(
    contratos: Sequence[Contrato],
    linhas: Sequence[LinhaLiquidacao],
    periodo: dict[int, tuple[date, date]],
    vendas: dict[tuple[int, int], list[date]] | None = None,
    informadas: Mapping[tuple[ChaveContrato, int], Sequence[tuple[date, Decimal]]] | None = None,
    pregao: Callable[[date], bool] = lambda dia: dia.weekday() < 5,
) -> dict[int, Liquidacao]:
    """Liga cada contrato às linhas "Liquidação Termo" do mesmo titular, corretora, ativo e lado
    (crédito na compra, débito na venda) entre o dia seguinte ao pregão e o vencimento. O contrato
    é o ``grupo``: os negócios da mesma ordem entram somados. Os contratos são atendidos pela
    ordem do vencimento e do pregão; em cada um, a linha com a quantidade exata do contrato vem
    antes, e as demais na ordem da data (no contrato de vários negócios, ver ``_casar``).

    O que a B3 não mostra liquida no vencimento: com a movimentação do período importada, avisa que
    a liquidação não apareceu nela. Sem ela (parecer do especialista de 17/11/2026), a venda a termo
    sempre avisa (quem antecipa é o comprador); a compra a termo só avisa quando o titular vendeu o
    ativo à vista entre o pregão e o vencimento (``vendas``: datas das vendas por titular e ativo).
    Sem essa venda não há sinal de antecipação, e a entrada das ações na carteira no vencimento não
    é motivo de aviso, nem quando ele cai em outro ano (decisão do usuário de 16/12/2026; o
    especialista não achou norma em contrário). Se a venda deixou a posição vendida, o motor troca
    esse aviso por um mais forte (`coir/engine/movimentos/termo.py`), mantendo o vencimento (decisão
    do usuário de 18/11/2026, seguindo o especialista). A compra a termo que fecha uma posição já
    vendida antes dela quem avisa é o motor, que conhece a posição: aqui só vai a marca ``sem_b3``.
    ``periodo``: primeira e última data da movimentação importada de cada titular (um intervalo só:
    um buraco entre duas planilhas não é visto, por isso o aviso diz "não encontrou", e não que a B3
    não mostra).

    ``informadas``: (data, quantidade) que o usuário digitou para o contrato, numa conta: com ela,
    contas diferentes da mesma corretora são contratos separados. Entre dois contratos, a linha da
    B3 vai para o que tem a data informada igual a ela (``_reservar``). A movimentação da B3
    prevalece: a parte informada na mesma data, ou de mesma quantidade até 3 pregões antes ou
    depois (o intervalo entre o pedido e a entrega), é a mesma liquidação, e vale a data da B3. O
    resto entra só no que falta. Diferença entre as duas sai com aviso. Com alguma parte informada,
    o que ainda falta liquida no vencimento sem aviso: é o que a tela Cadastros diz (parecer do
    especialista de 27/12/2026).

    Um aviso por contrato: os negócios dele recebem o mesmo texto, com a soma do que falta em
    todos, e o motor, que não repete texto igual, mostra um só.

    Casamento por heurística quando há dois contratos iguais do mesmo ativo e corretora sem linha
    de quantidade exata: o de vencimento anterior consome primeiro. Linhas a mais (ajuste do
    contrato por provento, sem norma nem caso real) ficam sem uso."""
    saldos: dict[tuple[int, str | None, int | None, bool], list[_Saldo]] = defaultdict(list)
    soltas: dict[int, int] = defaultdict(int)  # linhas sem corretora ou ativo cadastrado
    for linha in sorted(linhas, key=lambda x: x.data):
        saldos[(linha.titular, linha.corretora, linha.ativo, linha.entrada)].append(
            _Saldo(linha, linha.quantidade)
        )
        if linha.corretora is None or linha.ativo is None:
            soltas[linha.titular] += 1
    informadas = informadas or {}
    com_data = {grupo for grupo, _ in informadas}
    grupos: dict[ChaveNegocios, list[_Negocio]] = defaultdict(list)
    for c in sorted(contratos, key=lambda c: (c.vencimento, c.pregao, c.chave)):
        conta = c.conta if c.grupo in com_data else None
        grupos[c.grupo, conta].append(_Negocio(c, c.quantidade))
    if informadas:
        _reservar(grupos, saldos, informadas, pregao)
    saida: dict[int, Liquidacao] = {}
    for chave_grupo, negocios in grupos.items():
        c = negocios[0].contrato
        do_contrato = [
            s
            for s in saldos.get((c.titular, c.corretora, c.ativo, c.cv == "C"), [])
            if _no_prazo(c, s) and s.restante > 0 and s.dono in (None, chave_grupo)
        ]
        presumidas = _casar(negocios, do_contrato)
        do_usuario = informadas.get(c.da_conta, ())
        do_periodo = _no_periodo(c, periodo.get(c.titular))
        digitadas, conferir = _usar_informadas(negocios, do_usuario, presumidas, pregao, do_periodo)
        sem_b3 = {n.contrato.chave: n.falta for n in negocios if n.falta > 0}
        vendidas = (vendas or {}).get((c.titular, c.ativo), [])
        aviso = ""
        if sem_b3 and not do_usuario:
            aviso = _aviso(c, sum(sem_b3.values(), ZERO), periodo.get(c.titular), vendidas,
                           soltas.get(c.titular, 0))  # fmt: skip
        for n in negocios:
            n.liquidar(c.vencimento, n.falta)
        reparticao = _aviso_reparticao(negocios, presumidas, vendidas)
        for n in negocios:
            chave = n.contrato.chave
            saida[chave] = Liquidacao(
                partes=tuple(sorted(n.partes.items())), sem_b3=chave in sem_b3,
                aviso=aviso if chave in sem_b3 else "", aviso_reparticao=reparticao,
                informadas=digitadas & n.partes.keys(),
                aviso_informada=_aviso_informada(c, conferir),
                resto_declarado=chave in sem_b3 and bool(do_usuario),
            )  # fmt: skip
    return saida


def _no_prazo(c: Contrato, s: _Saldo) -> bool:
    return c.pregao < s.linha.data <= c.vencimento


def _reservar(
    grupos: Mapping[ChaveNegocios, Sequence[_Negocio]],
    saldos: Mapping[tuple[int, str | None, int | None, bool], Sequence[_Saldo]],
    informadas: Mapping[tuple[ChaveContrato, int], Sequence[tuple[date, Decimal]]],
    pregao: Callable[[date], bool],
) -> None:  # fmt: skip
    """Com mais de um contrato do mesmo ativo aberto, a movimentação da B3 não diz de qual é a
    linha, e a heurística a daria ao que vence antes. O que o usuário informou desempata:

    1. a linha de mesma quantidade e data (ou até 3 pregões) é do contrato com essa data informada;
    2. se um contrato tem todas as ações com data informada e nenhuma é a da linha, ela é do outro
       contrato, sem data informada, que tenha exatamente essa quantidade."""
    disputas: dict[tuple[int, str, int, bool], list[ChaveNegocios]] = defaultdict(list)
    for chave, negocios in grupos.items():
        c = negocios[0].contrato
        disputas[c.titular, c.corretora, c.ativo, c.cv == "C"].append(chave)
    for disputa, chaves in disputas.items():
        if len(chaves) < 2:
            continue
        digitadas = {k: informadas.get(grupos[k][0].contrato.da_conta, ()) for k in chaves}
        linhas = saldos.get(disputa, ())
        for exata in (True, False):  # a mesma data, de qualquer contrato, vem antes da aproximada
            for k in chaves:
                c = grupos[k][0].contrato
                tomadas = {s.linha.data for s in linhas if s.dono == k}
                for dia, quantidade in digitadas[k]:
                    livres = [s for s in linhas if s.dono is None and _no_prazo(c, s)
                              and s.restante == quantidade and dia not in tomadas
                              and (s.linha.data == dia if exata
                                   else _perto(s.linha.data, dia, pregao))]  # fmt: skip
                    if livres:
                        min(livres, key=lambda s: abs((s.linha.data - dia).days)).dono = k
        for s in linhas:
            na_disputa = [k for k in chaves if _no_prazo(grupos[k][0].contrato, s)]
            if s.dono is not None or not any(
                sum((q for _, q in digitadas[k]), ZERO) >= _falta(grupos[k]) for k in na_disputa
            ):
                continue
            com_dono = {x.dono for x in linhas}
            s.dono = next((k for k in na_disputa if not digitadas[k] and k not in com_dono
                           and _falta(grupos[k]) == s.restante), None)  # fmt: skip


def _casar(negocios: Sequence[_Negocio], saldos: Sequence[_Saldo]) -> dict[date, Decimal]:
    """Dá as linhas da B3 (na ordem da data) aos negócios de um contrato. Devolve o que foi
    repartido por presunção (data -> quantidade).

    Na B3 quem antecipa escolhe o contrato e a quantidade, mas a movimentação não traz o número do
    contrato. Com vários negócios, a ordem é (parecer do especialista de 16/12/2026):

    1. a linha do contrato inteiro (a soma dos negócios), sem preço ou com o preço de um deles;
    2. as linhas que o preço identifica: quantidade e preço de um negócio e, depois, só o preço, se
       a quantidade couber no que falta dos negócios a esse preço (no caso real conferido, a B3
       listou uma linha por negócio, com o preço a termo de cada um);
    3. a linha igual a tudo o que falta;
    4. a linha com a quantidade de um negócio só;
    5. o resto, na proporção do que falta em cada negócio. Nenhuma norma diz qual negócio liquida
       primeiro: é critério do COIR, por analogia com a IN RFB 1.585/2015 arts. 56 §4º e 58.

    As linhas identificadas, de qualquer data, vêm antes da repartição presumida."""
    varios = len(negocios) > 1
    inteiras = [s for s in saldos if s.restante == _falta(negocios)]
    if varios:
        inteiras = [s for s in inteiras if s.linha.preco is None or _ao_preco(s, negocios)]
    if inteiras:
        _usar(inteiras[0], negocios)
        return {}
    if varios:
        _identificar(negocios, saldos)
    presumidas: dict[date, Decimal] = defaultdict(Decimal)
    for s in saldos:
        precos = {n.contrato.preco for n in negocios if n.falta > 0}
        usado = _usar(s, negocios)
        if len(precos) > 1 and _falta(negocios) > 0 and usado > 0:
            presumidas[s.linha.data] += usado
    return presumidas


PREGOES_DO_PEDIDO = 3  # do pedido de liquidação antecipada à entrega das ações, no máximo


def _no_periodo(c: Contrato, periodo: tuple[date, date] | None) -> bool:
    """A movimentação importada vai do pregão ao vencimento do contrato?"""
    return periodo is not None and periodo[0] <= c.pregao and c.vencimento <= periodo[1]


def _pregoes_entre(a: date, b: date, pregao: Callable[[date], bool]) -> int:
    inicio, fim = min(a, b), max(a, b)
    return sum(pregao(inicio + timedelta(days=n)) for n in range(1, (fim - inicio).days + 1))


def _perto(a: date, b: date, pregao: Callable[[date], bool]) -> bool:
    """Datas da mesma liquidação: do pedido à entrega, no máximo ``PREGOES_DO_PEDIDO``."""
    if abs((a - b).days) > 7 * PREGOES_DO_PEDIDO:
        return False
    return _pregoes_entre(a, b, pregao) <= PREGOES_DO_PEDIDO


def _ja_na_b3(
    informadas: Sequence[tuple[date, Decimal]], da_b3: Mapping[date, Decimal],
    pregao: Callable[[date], bool],
) -> tuple[list[tuple[date, Decimal]], list[str]]:  # fmt: skip
    """Tira do que o usuário informou as liquidações que a B3 também mostra: as da mesma data e, das
    que sobram, as de mesma quantidade em data próxima. Devolve o resto e o que conferir."""
    livres, conferir = dict(da_b3), list[str]()
    resto: list[tuple[date, Decimal]] = []
    outras: list[tuple[date, Decimal]] = []
    for dia, quantidade in sorted(informadas):
        mostrada = livres.pop(dia, None)
        if mostrada is None:
            outras.append((dia, quantidade))
        elif quantidade > mostrada:
            resto.append((dia, quantidade - mostrada))
            conferir.append(f"em {dia:%d/%m/%Y}, você informou {_acoes(quantidade)} e a B3 mostra "
                            f"{_acoes(mostrada)}")  # fmt: skip
    for dia, quantidade in outras:
        vizinhas = [d for d in livres if _perto(d, dia, pregao)]
        perto = [d for d in vizinhas if livres[d] == quantidade]
        if perto:
            iguais = [min(perto, key=lambda d: (abs((d - dia).days), d))]
        elif sum((livres[d] for d in vizinhas), ZERO) == quantidade:  # entregue em mais de um dia
            iguais = sorted(vizinhas)
        else:
            resto.append((dia, quantidade))
            continue
        for d in iguais:
            del livres[d]
        em = " e ".join(f"{d:%d/%m/%Y}" for d in iguais)
        conferir.append(f"as {_acoes(quantidade)} que você informou em {dia:%d/%m/%Y} são as que a "
                        f"B3 mostra em {em}, e vale a data da B3")  # fmt: skip
    return sorted(resto), conferir


def _acoes(quantidade: Decimal) -> str:
    return f"{quantidade.normalize():f} {'ação' if quantidade == 1 else 'ações'}"


def _usar_informadas(
    negocios: Sequence[_Negocio], informadas: Sequence[tuple[date, Decimal]],
    presumidas: dict[date, Decimal], pregao: Callable[[date], bool], b3_cobre: bool,
) -> tuple[frozenset[date], list[str]]:  # fmt: skip
    """Dá ao que falta as partes que o usuário informou e a B3 não mostra, na ordem da data. Devolve
    as datas usadas e o que conferir (a diferença para a B3); soma em ``presumidas`` o que foi
    repartido por proporção. ``b3_cobre``: a movimentação importada cobre o contrato todo, e a parte
    que não está nela merece conferência."""
    da_b3: dict[date, Decimal] = defaultdict(Decimal)
    for n in negocios:
        for dia, quantidade in n.partes.items():
            da_b3[dia] += quantidade
    c = negocios[0].contrato
    datas: set[date] = set()
    sobra = ZERO
    resto, conferir = _ja_na_b3(informadas, da_b3, pregao)
    for dia, quantidade in resto:
        saldo = _Saldo(
            LinhaLiquidacao(titular=c.titular, corretora=c.corretora, ativo=c.ativo,
                            entrada=c.cv == "C", data=dia, quantidade=quantidade),
            quantidade,
        )  # fmt: skip
        precos = {n.contrato.preco for n in negocios if n.falta > 0}
        exatos = _da_quantidade(saldo, negocios)
        usado = _usar(saldo, exatos if len(exatos) == 1 else negocios)
        if usado > 0:
            datas.add(dia)
            if len(precos) > 1 and len(exatos) != 1 and _falta(negocios) > 0:
                presumidas[dia] += usado
            if b3_cobre and dia not in da_b3:
                conferir.append(f"a movimentação da B3 importada não mostra as {_acoes(usado)} de "
                                f"{dia:%d/%m/%Y}, e vale a data que você informou")  # fmt: skip
        sobra += saldo.restante
    if sobra and da_b3:
        datas_b3 = ", ".join(f"{d:%d/%m/%Y}" for d in sorted(da_b3))
        conferir.append(f"a B3 mostra a liquidação em {datas_b3}, e {_acoes(sobra)} do que você "
                        "informou não cabem no contrato e ficaram de fora")  # fmt: skip
    elif sobra:  # a nota foi relida com menos ações do que quando a data foi informada
        conferir.append(f"o que você informou passa do contrato em {_acoes(sobra)}, que ficaram de "
                        "fora")  # fmt: skip
    return frozenset(datas), conferir


def _aviso_informada(c: Contrato, conferir: Sequence[str]) -> str:
    if not conferir:
        return ""
    lado = "compra" if c.cv == "C" else "venda"
    return (
        f"Termo: liquidação informada para a {lado} a termo de {c.pregao:%d/%m/%Y} ({c.ticker}, "
        f"{c.corretora}): {'; '.join(conferir)}. Confira no extrato da corretora e, se preciso, "
        "corrija em Cadastros, aba Termo"
    )


def _identificar(negocios: Sequence[_Negocio], saldos: Sequence[_Saldo]) -> None:
    """Passos 2 a 4 de ``_casar``: as linhas que o preço ou a quantidade ligam a um negócio."""
    for s in saldos:
        _usar(s, _da_quantidade(s, _ao_preco(s, negocios))[:1])
    for s in saldos:
        ao_preco = _ao_preco(s, negocios)
        if s.restante <= _falta(ao_preco):
            _usar(s, ao_preco)
    resto = next((s for s in saldos if 0 < s.restante == _falta(negocios)), None)
    if resto:
        _usar(resto, negocios)
    for s in saldos:
        exatos = _da_quantidade(s, negocios)
        if len(exatos) == 1:
            _usar(s, exatos)


def _falta(negocios: Iterable[_Negocio]) -> Decimal:
    return sum((n.falta for n in negocios), ZERO)


def _ao_preco(saldo: _Saldo, negocios: Sequence[_Negocio]) -> list[_Negocio]:
    preco = saldo.linha.preco
    return [] if preco is None else [n for n in negocios if n.contrato.preco == preco]


def _da_quantidade(saldo: _Saldo, negocios: Sequence[_Negocio]) -> list[_Negocio]:
    return [n for n in negocios if n.falta == saldo.restante]


def _usar(saldo: _Saldo, negocios: Sequence[_Negocio]) -> Decimal:
    """Usa a linha da B3 nos negócios e devolve a quantidade usada. A preços diferentes, na
    proporção do que falta em cada um, em ações inteiras: as que sobram do arredondamento vão para
    os maiores restos (empate: o primeiro da nota). Ao mesmo preço tanto faz, e vai na ordem da
    nota, sem partir os negócios à toa."""
    abertos = [n for n in negocios if n.falta > 0]
    total = _falta(abertos)
    usado = min(saldo.restante, total)
    if usado <= 0:
        return ZERO
    sobra = usado
    if len({n.contrato.preco for n in abertos}) == 1:
        partes = [ZERO] * len(abertos)
        ordem, maximo = list(range(len(abertos))), usado
    else:
        exatas = [usado * n.falta / total for n in abertos]
        partes = [e.to_integral_value(ROUND_DOWN) for e in exatas]
        sobra -= sum(partes, ZERO)
        ordem = sorted(range(len(partes)), key=lambda i: (partes[i] - exatas[i], i))
        maximo = Decimal(1)
    for i in ordem:
        mais = min(sobra, maximo, abertos[i].falta - partes[i])
        partes[i] += mais
        sobra -= mais
    for n, parte in zip(abertos, partes, strict=True):
        n.liquidar(saldo.linha.data, parte)
    saldo.restante -= usado
    return usado


def _aviso_reparticao(
    negocios: Sequence[_Negocio], presumidas: dict[date, Decimal], vendas: Sequence[date]
) -> str:
    """Aviso da repartição presumida entre negócios a preços diferentes, só quando ela pode mudar o
    resultado ou a posição declarada (parecer do especialista de 16/12/2026): na compra, venda à
    vista entre a primeira parte presumida e a última liquidação, ou 31/12 entre elas; na venda a
    termo, partes em meses diferentes."""
    if not presumidas:
        return ""
    c = negocios[0].contrato
    primeira, ultima = min(presumidas), max(d for n in negocios for d in n.partes)
    if c.cv == "C":
        muda = primeira.year != ultima.year or any(primeira <= d <= ultima for d in vendas)
    else:
        muda = (primeira.year, primeira.month) != (ultima.year, ultima.month)
    if not muda:
        return ""
    lado = "compra" if c.cv == "C" else "venda"
    total = sum((n.contrato.quantidade for n in negocios), ZERO)
    datas = ", ".join(f"{d:%d/%m/%Y}" for d in sorted(presumidas))
    return (
        f"Termo: consta a liquidação de {sum(presumidas.values(), ZERO).normalize():f} das "
        f"{total.normalize():f} ações da {lado} a termo de {c.pregao:%d/%m/%Y} ({c.ticker}, "
        f"{c.corretora}) em {datas}, sem identificar o negócio da nota. Como os preços são "
        "diferentes, o COIR repartiu a quantidade na proporção de cada negócio. Confira no extrato "
        "da corretora qual contrato foi liquidado: o resultado das vendas e o custo das ações "
        "podem mudar"
    )


def _aviso(
    c: Contrato,
    falta: Decimal,
    periodo: tuple[date, date] | None,
    vendas: Sequence[date],
    soltas: int = 0,
) -> str:
    """O aviso do contrato ``c`` (``falta``: a soma das linhas dele sem a liquidação na B3), ou
    vazio se não há nada a conferir."""
    lado = "compra" if c.cv == "C" else "venda"
    qtd = f"{falta.normalize():f}"
    if _no_periodo(c, periodo):
        sem_cadastro = (
            f' Há {quantos(soltas, "linha", "linhas")} "Liquidação Termo" que o COIR não ligou a '
            "uma corretora "
            "ou a um ativo cadastrado: confira a instituição e o código delas"
            if soltas
            else ""
        )
        return (
            f"Termo: o COIR não encontrou na movimentação da B3 importada a liquidação de {qtd} "
            f"ações da {lado} a termo de {c.pregao:%d/%m/%Y} ({c.ticker}, {c.corretora}) e "
            f"usou o vencimento, {c.vencimento:%d/%m/%Y}. Confira o extrato da corretora e se "
            "a movimentação importada cobre todo o período do contrato. Se souber a data da "
            f"liquidação, {ONDE_INFORMAR}.{sem_cadastro}"
        )
    if c.cv == "C":
        vendeu = min((d for d in vendas if c.pregao <= d < c.vencimento), default=None)
        if vendeu is None:
            return ""  # sem sinal de antecipação: liquidar no vencimento é o normal do contrato
        return (
            f"Termo: houve venda à vista de {c.ticker} em {vendeu:%d/%m/%Y}, antes do "
            f"vencimento da compra a termo de {c.pregao:%d/%m/%Y} ({c.corretora}), e o COIR "
            f"usou o vencimento, {c.vencimento:%d/%m/%Y}, como data de liquidação. Se o "
            "contrato foi liquidado antes, o preço médio dessa venda muda (IN RFB 1.585/2015 "
            "art. 62 I e §1º): importe a movimentação da B3 que cobre o período do contrato ou "
            f"{ONDE_INFORMAR}"
        )
    return (
        f"Termo: o COIR usou o vencimento, {c.vencimento:%d/%m/%Y}, como data de liquidação de "
        f"{qtd} ações da venda a termo de {c.pregao:%d/%m/%Y} ({c.ticker}, "
        f"{c.corretora}). Se o contrato foi liquidado antes, o ganho e o preço médio mudam de "
        "data: importe a movimentação da B3 que cobre o período do contrato ou "
        f"{ONDE_INFORMAR}"
    )
