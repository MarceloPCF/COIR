"""Nota extraída -> operações normalizadas (ticker, mercado, categoria, total).

Sem chute: nome de pregão que nenhuma tabela conhece levanta ReferenciaError dizendo o que fazer
(atualizar as tabelas; persistindo, mandar a nota pelo Suporte). O nome é procurado nas tabelas
curadas e no histórico de nomes de pregão da B3, pela data do negócio. Exercício de opção:
ativo-objeto = 4 letras do código + dígito
da classe (ON->3, PN->4, ...); sem classe na linha, a classe da abertura da série; por último
data/opcoes_raiz.csv.

Código impresso: a especificação pode trazer o código de negociação no fim, depois de " - " (BB
desde 2026: "AMBEV S/A ON - ABEV3"). Vale para qualquer corretora: o código tem de estar nas tabelas
e, quando o nome antes do " - " é conhecido, ser o desse nome na data; senão a nota é recusada.
O código também pode vir no meio, entre o nome e a classe (Clear 2020: "FII BCFFII BCFF11 CI ER"):
conferido do mesmo jeito, contra o nome sem ele, quando a especificação inteira não é um nome de
pregão conhecido.
"""

import re
from collections.abc import Callable, Iterable
from datetime import date
from functools import partial

from coir.domain.fiscal import TipoAjuste
from coir.domain.nota import NegocioBMF, NegocioBovespa, NotaExtraida, OperacaoExtraida, Segmento
from coir.domain.referencias import Referencias
from coir.erros import NomeAmbiguoError, NomeSemCadastroError, ReferenciaError
from coir.parsing import futuros
from coir.parsing.numeros import compactar
from coir.parsing.observacoes import marca_suspeita

RE_TICKER = re.compile(r"^[A-Z0-9]{4}\d{1,2}F?$")
# direito de subscrição com o preço de subscrição no nome: "IRBBRASIL RE DO 6,93", "FII X DM 9,88"
RE_DIREITO = re.compile(r"^(?P<base>.+?)\s+D(?P<letra>[A-Z])\s+\d+,\d{2}$")
RE_OPCAO = re.compile(
    r"^(?P<serie>[A-Z0-9]{4}[A-X]\d{1,4}(?:W\d)?)(?P<e>E)?(?P<classe>ON|PN[A-C]?|UNT)?$"
)  # W1..W5: opção semanal
# código de negociação no fim da especificação, depois de " - ": "FII ALIANZA CI - ALZR11"
RE_CODIGO_IMPRESSO = re.compile(r"^(?P<nome>.*\S)\s+-\s+(?P<codigo>[A-Z0-9]{5,12})$")

# (negócio, posição dele na nota, nome compacto em dúvida, códigos candidatos) -> código ou None
Desempate = Callable[[NegocioBovespa, int, str, tuple[str, ...]], str | None]
_Escolher = Callable[[str, tuple[str, ...]], str | None]


def classes_das_series(notas: Iterable[NotaExtraida], refs: Referencias) -> dict[str, str]:
    """Série de opção -> classe do ativo-objeto, vista na abertura (ex.: 'BBASN380 ON' -> ON)."""
    series: dict[str, str] = {}
    for nota in sorted(notas, key=lambda n: n.data_pregao):
        for n in nota.negocios_bovespa:
            tokens = n.especificacao.split()
            m = RE_OPCAO.match(tokens[0]) if tokens else None
            if m and len(tokens) > 1 and tokens[1] in refs.classes:
                series.setdefault(m["serie"], tokens[1])
    return series


def operacoes(
    nota: NotaExtraida,
    refs: Referencias,
    series: dict[str, str],
    desempate: Desempate | None = None,
) -> list[OperacaoExtraida]:
    """``desempate``: quem decide o código quando o nome de pregão valia para mais de um na data
    (a importação olha a planilha de negociação da B3 e a escolha guardada). Sem ele, ou sem
    resposta, a nota é recusada com ``NomeAmbiguoError``: o COIR não escolhe no palpite."""
    if nota.segmento is Segmento.BMF:
        futuros.conversao_do_volume(nota, refs)  # confere o câmbio implícito de cada linha
        return [_bmf(nota, n, refs) for n in nota.negocios_bmf if _negocio_bmf(n)]
    return [
        _bovespa(nota, n, refs, series, partial(desempate, n, i) if desempate else None)
        for i, n in enumerate(nota.negocios_bovespa)
    ]


def operacoes_novas(
    nota: NotaExtraida,
    refs: Referencias,
    series: dict[str, str],
    desempate: Desempate | None = None,
) -> list[OperacaoExtraida]:
    """``operacoes`` da nota que está entrando (PDF ou digitada), com as conferências só da entrada.
    As já gravadas, relidas ao abrir e a cada importação, usam ``operacoes``: uma nota que uma
    versão anterior aceitou não pode impedir as outras de entrar."""
    if nota.segmento is Segmento.BMF:
        futuros.conferir_entrada(nota, refs)
    return operacoes(nota, refs, series, desempate)


def _negocio_bmf(n: NegocioBMF) -> bool:
    """Ajuste de posição e taxa de permanência não são negócios."""
    return n.quantidade != 0 and futuros.tipo(n) in (TipoAjuste.NORMAL, TipoAjuste.DAY_TRADE)


def _comum(nota: NotaExtraida) -> dict[str, object]:
    return {"corretora": nota.corretora, "conta": nota.conta, "nota": nota.numero,
            "data": nota.data_pregao}  # fmt: skip


def _bmf(nota: NotaExtraida, n: NegocioBMF, refs: Referencias) -> OperacaoExtraida:
    contrato = futuros.contrato(n, refs, nota.data_pregao)
    if contrato is None:
        raise ReferenciaError(
            f"contrato futuro {n.mercadoria} sem cadastro em contratos_futuros.csv"
        )
    return OperacaoExtraida(
        **_comum(nota),  # type: ignore[arg-type]
        categoria="DAY_TRADE" if n.day_trade else "COMUM",
        cv=n.cv,
        papel=n.mercadoria,
        mercado=contrato.mercado,
        preco=n.preco,
        quantidade=n.quantidade,
        total=n.preco * n.quantidade * contrato.multiplicador,
        ativo_objeto=None,
    )


def _bovespa(
    nota: NotaExtraida,
    n: NegocioBovespa,
    refs: Referencias,
    series: dict[str, str],
    escolher: _Escolher | None,
) -> OperacaoExtraida:
    mercado = refs.mercados_bovespa.get(n.mercado.upper())
    if mercado is None:
        raise ReferenciaError(f"tipo de mercado {n.mercado!r} sem cadastro em mercados_bovespa.csv")
    impresso, objeto = _papel(n, mercado, refs, series, nota.data_pregao, escolher)
    papel = refs.ticker_na_data(impresso, nota.data_pregao)
    return OperacaoExtraida(
        **_comum(nota),  # type: ignore[arg-type]
        categoria="DAY_TRADE" if n.day_trade else "COMUM",
        cv=n.cv,
        papel=papel,
        mercado=mercado,
        preco=n.preco,
        quantidade=n.quantidade,
        total=n.valor,
        ativo_objeto=objeto,
        prazo_termo_dias=int(n.prazo) if mercado == "TERMO" and n.prazo.isdecimal() else None,
        ticker_impresso=impresso if impresso != papel else None,
    )


def _papel(
    n: NegocioBovespa,
    mercado: str,
    refs: Referencias,
    series: dict[str, str],
    dia: date,
    escolher: _Escolher | None,
) -> tuple[str, str | None]:
    nome, codigo = codigo_impresso(n.especificacao)
    tokens = nome.split()
    primeiro = tokens[0] if tokens else ""
    if mercado in ("CALL", "PUT", "EXERC CALL", "EXERC PUT"):
        m = RE_OPCAO.match(primeiro)
        if not m:
            raise ReferenciaError(f"código de opção inválido: {n.especificacao!r}")
        classe = m["classe"] or (tokens[1] if len(tokens) > 1 else None) or series.get(m["serie"])
        objeto = _ativo_objeto(m["serie"], classe, refs, dia)
        if codigo is not None:
            _confere_codigo_da_opcao(n.especificacao, codigo, m["serie"], objeto)
        if mercado.startswith("EXERC"):
            if objeto is None:
                raise ReferenciaError(f"exercício {primeiro}: ativo-objeto não identificado")
            return objeto, m["serie"]
        return m["serie"], objeto
    if codigo is not None:
        if not RE_TICKER.match(codigo):  # série de opção num mercado que não é de opção
            raise ReferenciaError(
                f"ativo {n.especificacao!r}: o código impresso {codigo} é de opção, mas o tipo "
                f"de mercado é {n.mercado!r}. Mande a nota pela tela Suporte"
            )
        return _pelo_codigo(n, nome, codigo, refs, dia), None
    if RE_TICKER.match(primeiro):  # BTG imprime o código (às vezes o fracionário "LREN3F" na VISTA)
        suspeita = next((t for t in tokens[1:] if marca_suspeita(t)), None)
        if suspeita is not None:
            raise ReferenciaError(_marca_de_day_trade(n.especificacao, suspeita))
        return _sem_fracionario(primeiro), None
    no_meio = _codigo_no_meio(n, tokens, refs, dia)
    if no_meio is not None:
        return _pelo_codigo(n, *no_meio, refs, dia), None
    return _ticker_por_nome(n, refs, dia, escolher), None


def _codigo_no_meio(
    n: NegocioBovespa, tokens: list[str], refs: Referencias, dia: date
) -> tuple[str, str] | None:
    """Código impresso no meio da especificação (Clear 2020: "FII BCFFII BCFF11 CI ER") -> (nome
    sem ele, código). Só quando a especificação inteira não é um nome de pregão conhecido na data:
    há nomes com pedaço em forma de código ("ISHARE SP500 CI", "BB FIXA11 CI"). Com mais de um
    pedaço desses, vale o único que está nas tabelas; senão a nota é recusada."""
    posicoes = [i for i, t in enumerate(tokens) if i > 0 and RE_TICKER.match(t)]
    if not posicoes or _candidatos_do_nome(n.especificacao, n.observacao, refs, dia):
        return None
    if len(posicoes) > 1:
        conhecidos = _tickers_conhecidos(refs)
        posicoes = [i for i in posicoes if _sem_fracionario(tokens[i]) in conhecidos]
        if len(posicoes) != 1:  # nenhum conhecido: a coleta baixa os nomes do ano da nota
            raise (ReferenciaError if posicoes else NomeSemCadastroError)(
                f"ativo {n.especificacao!r}: mais de um pedaço com forma de código de negociação, "
                "e o COIR não escolhe entre eles. Atualize as tabelas da B3 na tela Atualizações "
                "e importe de novo; se continuar, mande a nota pela tela Suporte."
            )
    i = posicoes[0]
    suspeita = next((t for t in tokens[i + 1 :] if marca_suspeita(t)), None)
    if suspeita is not None:
        raise ReferenciaError(_marca_de_day_trade(n.especificacao, suspeita))
    return " ".join(tokens[:i] + tokens[i + 1 :]), tokens[i]


def codigo_impresso(especificacao: str) -> tuple[str, str | None]:
    """Especificação -> (nome, código impresso depois de " - "), se houver um com forma de ticker
    ("ALZR11", "LREN3F") ou de série de opção ("PETRA250"); sem ele, (especificação, None). Nome de
    pregão com " - " no meio ("B2W - COMPANON") não tem código e segue inteiro."""
    m = RE_CODIGO_IMPRESSO.match(especificacao.strip())
    if m and (RE_TICKER.match(m["codigo"]) or RE_OPCAO.match(m["codigo"])):
        return m["nome"], m["codigo"]
    return especificacao, None


_CONHECIDOS: dict[int, tuple[Referencias, frozenset[str]]] = {}


def _tickers_conhecidos(refs: Referencias) -> frozenset[str]:
    """Códigos das tabelas (curadas, histórico de nomes da B3 e trocas). Guarda o resultado por
    objeto (a referência guardada impede que outro objeto reaproveite o mesmo id)."""
    guardado = _CONHECIDOS.get(id(refs))
    if guardado is not None and guardado[0] is refs:
        return guardado[1]
    conhecidos = frozenset(
        {*refs.ativos.values()}
        | {t for periodos in refs.nomes_historicos.values() for _, _, t in periodos}
        | {c for t in refs.trocas for c in (t.ticker_impresso, t.ticker)}
    )
    if len(_CONHECIDOS) >= 8:
        _CONHECIDOS.clear()
    _CONHECIDOS[id(refs)] = (refs, conhecidos)
    return conhecidos


def _pelo_codigo(n: NegocioBovespa, nome: str, codigo: str, refs: Referencias, dia: date) -> str:
    """O código impresso, conferido: tem de estar nas tabelas e, quando o nome (o que sobra sem o
    código) é conhecido na data (ou o primeiro token já é um código), ser o mesmo ativo.
    Fracionário (final F) é o mesmo ativo do lote padrão. O nome é procurado com as mesmas
    tentativas da leitura pelo nome (``_candidatos_do_nome``)."""
    especificacao = n.especificacao
    ticker = _sem_fracionario(codigo)
    if ticker not in _tickers_conhecidos(refs):
        raise NomeSemCadastroError(  # a coleta baixa os nomes do ano da nota e tenta de novo
            f"ativo {especificacao!r}: o código impresso {codigo} não está nas tabelas do COIR. "
            "Atualize as tabelas da B3 na tela Atualizações e importe de novo; se continuar, "
            "mande a nota pela tela Suporte."
        )
    tokens = nome.split()
    if tokens and RE_TICKER.match(tokens[0]):
        candidatos: tuple[str, ...] = (_sem_fracionario(tokens[0]),)
    else:  # nome desconhecido: vale o código
        candidatos = _candidatos_do_nome(nome, n.observacao, refs, dia)
    atual = refs.ticker_na_data(ticker, dia)
    if candidatos and atual not in {refs.ticker_na_data(c, dia) for c in candidatos}:
        raise ReferenciaError(
            f"ativo {especificacao!r}: o código impresso {codigo} não é o do nome {nome!r} em "
            f"{dia:%d/%m/%Y} ({', '.join(candidatos)}). O COIR não escolhe entre os dois: "
            "atualize as tabelas da B3 na tela Atualizações e importe de novo; se continuar, "
            "mande a nota pela tela Suporte."
        )
    return ticker


def _confere_codigo_da_opcao(
    especificacao: str, codigo: str, serie: str, objeto: str | None
) -> None:
    """Na opção, o código impresso é a série (com ou sem o E do exercício) ou o ativo-objeto."""
    m = RE_OPCAO.match(codigo)
    if (m and m["serie"] == serie) or (objeto is not None and _sem_fracionario(codigo) == objeto):
        return
    raise ReferenciaError(
        f"opção {especificacao!r}: o código impresso {codigo} não é o da série {serie}. Mande a "
        "nota pela tela Suporte."
    )


def _ativo_objeto(serie: str, classe: str | None, refs: Referencias, dia: date) -> str | None:
    if classe and classe in refs.classes:
        objeto = serie[:4] + refs.classes[classe]
        # série de raiz que continua depois da troca da classe (RAIZ PN -> RAIZ55): o código novo
        if any(t.ticker_impresso == objeto and dia > t.ate for t in refs.trocas):
            return refs.ticker_na_data(objeto, date.min)
        return objeto
    return refs.opcoes_raiz.get(serie[:4])


def _sem_fracionario(ticker: str) -> str:
    """Código do fracionário (final F) é o mesmo ativo do lote padrão: mesmo PM."""
    return ticker[:-1] if ticker.endswith("F") else ticker


def _procurar(especificacao: str, refs: Referencias, dia: date) -> str | None:
    """Nome de pregão -> ticker, tirando os sufixos de governança do fim um a um: primeiro as
    tabelas curadas, depois o histórico da B3 pela data do negócio."""
    chave = compactar(especificacao)
    while True:
        if chave in refs.ativos:
            return refs.ativos[chave]
        ticker = refs.nome_na_data(chave, dia)
        if ticker is not None:
            return ticker
        sufixo = next((s for s in refs.sufixos if chave.endswith(s) and len(chave) > len(s)), None)
        if sufixo is None:
            return None
        chave = chave[: -len(sufixo)]


def _marca_de_day_trade(especificacao: str, marca: str) -> str:
    return (f"{especificacao!r}: {marca!r} parece marca de day trade que o COIR não conhece. Mande "
            "a nota pela tela Suporte; a nota não entrou para o day trade não virar operação "
            "comum")  # fmt: skip


def _ticker_por_nome(
    n: NegocioBovespa, refs: Referencias, dia: date, escolher: _Escolher | None
) -> str:
    candidatos = _candidatos_do_nome(n.especificacao, n.observacao, refs, dia)
    if len(candidatos) == 1:
        return candidatos[0]
    tokens = n.especificacao.split()
    if not candidatos and len(tokens) > 1 and marca_suspeita(tokens[-1]):
        raise ReferenciaError(_marca_de_day_trade(n.especificacao, tokens[-1]))
    ambiguo = _dois_codigos(n.especificacao, refs, dia) if candidatos else None
    if ambiguo is None:
        raise NomeSemCadastroError(_sem_cadastro(n.especificacao, refs))
    nome, codigos = ambiguo
    achado = escolher(nome, codigos) if escolher else None
    if achado not in codigos:
        raise NomeAmbiguoError(
            f"ativo {n.especificacao!r}: em {dia:%d/%m/%Y} este nome de pregão valia para "
            f"mais de um código ({', '.join(codigos)}), e a nota não diz qual. O COIR não "
            "escolhe no palpite: importe a planilha de negociação da B3 desse período (o "
            "código sai do negócio) ou escolha o código na tela Importar, e importe a nota "
            "de novo",
            n.especificacao, nome, codigos,
        )  # fmt: skip
    return achado


def _candidatos_do_nome(
    especificacao: str, observacao: str, refs: Referencias, dia: date
) -> tuple[str, ...]:
    """Nome de pregão -> (ticker,), os códigos de um nome que valia para mais de um na data, ou ()
    se nenhuma tabela o conhece. Tenta o nome, o nome com o começo das marcas (que pode ser o fim
    do nome: "RAIZEN PNA P", "GOOGLE DRN A" + D), o nome sem um último pedaço curto que não pareça
    marca de day trade (marca nova, fora da legenda) e o direito de subscrição com o preço."""
    achado = _procurar(especificacao, refs, dia)
    for k in range(len(observacao), 0, -1):
        if achado is None and observacao[:k].isalnum():
            achado = _procurar(f"{especificacao} {observacao[:k]}", refs, dia)
    tokens = especificacao.split()
    if achado is None and len(tokens) > 1 and len(tokens[-1]) <= 3:
        if marca_suspeita(tokens[-1]):
            return ()
        achado = _procurar(" ".join(tokens[:-1]), refs, dia)
    direito = RE_DIREITO.match(especificacao.strip()) if achado is None else None
    if direito is not None:
        achado = refs.direito_na_data(compactar(direito["base"]), direito["letra"], dia)
    if achado is not None:
        return (achado,)
    ambiguo = _dois_codigos(especificacao, refs, dia)
    return ambiguo[1] if ambiguo else ()


def _dois_codigos(
    especificacao: str, refs: Referencias, dia: date
) -> tuple[str, tuple[str, ...]] | None:
    """O nome de pregão valia para mais de um código na data (ex.: dois BDR da mesma companhia):
    o nome compacto em dúvida e os códigos. Tira os sufixos do fim, como ``_procurar``."""
    chave = compactar(especificacao)
    while True:
        codigos = refs.tickers_do_nome_na_data(chave, dia)
        if len(codigos) > 1:
            return chave, codigos
        sufixo = next((s for s in refs.sufixos if chave.endswith(s) and len(chave) > len(s)), None)
        if sufixo is None:
            return None
        chave = chave[: -len(sufixo)]


def _sem_cadastro(especificacao: str, refs: Referencias) -> str:
    """Só sugere nome muito parecido: sugestão fraca já levou a procurar o ativo errado."""
    from rapidfuzz import process  # só para o nome sem cadastro: não pesa na abertura

    parecidos = process.extract(compactar(especificacao), list(refs.ativos), limit=3,
                                score_cutoff=90)  # fmt: skip
    nomes = ", ".join(refs.ativos[s] + "=" + s for s, _, _ in parecidos)
    dica = f" Parecidos, não usados: {nomes}."
    return (
        f"ativo {especificacao!r} não encontrado nas tabelas do COIR. Atualize as tabelas na "
        "tela Atualizações e importe de novo; se continuar, mande a nota pela tela Suporte."
        + (dica if parecidos else "")
    )
