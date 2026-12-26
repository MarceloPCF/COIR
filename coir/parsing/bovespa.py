"""Gramática Bovespa (SINACOR) com as variantes vistas nas notas: Ágora, grupo XP (Rico, XP antiga e
nova), BTG e "b3rv" (Clear, com negócios "B3 RV LISTADO" e o resumo em blocos). A linha de negócio e
o resumo seguem a mesma ordem; muda onde o valor fica em relação ao rótulo e onde estão cabeçalho e
conta.
"""

import re
from collections.abc import Sequence
from dataclasses import dataclass
from datetime import date
from decimal import ROUND_DOWN, ROUND_HALF_UP, Decimal
from typing import Literal

from coir.domain.fiscal import CENTAVO
from coir.domain.nota import (
    DC,
    CategoriaCusto,
    Custo,
    GrupoCusto,
    Montante,
    NegocioBovespa,
    ResumoBovespa,
)
from coir.erros import ExtracaoError, NotaNaoConferidaError
from coir.parsing import observacoes, rotulos
from coir.parsing.numeros import (
    RE_DATA,
    RE_DECIMAL,
    RE_INTEIRO,
    RE_MONTANTE,
    data_br,
    decimal_br,
    montantes,
)
from coir.parsing.rotulos import padrao, procurar

Variante = Literal["agora", "xp", "btg", "b3rv", "bb", "inter", "posicao"]

MERCADOS = (
    r"OPCAO\s*DE\s*COMPRA|OPCAO\s*DE\s*VENDA|EXERC\s*OPC\s*COMPRA|EXERC\s*OPC\s*VENDA|"
    r"VISTA|VIS|FRACIONARIO|TERMO|LEILAO"  # a Inter imprime "VIS" no lugar de "VISTA"
)
_FIM_XP = (
    rf"(?P<qtd>{RE_INTEIRO})\s+(?P<preco>{RE_DECIMAL})\s+(?P<valor>{RE_DECIMAL})\s+(?P<dc>[DC])"
)
_FIM_AGORA = (
    rf"(?P<qtd>{RE_INTEIRO})\s+(?P<preco>{RE_DECIMAL})\s+(?P<dc>[DC])\s+(?P<valor>{RE_DECIMAL})"
)
# o layout b3rv imprime a praça "B3 RV LISTADO" colada no C/V: "B3 RV LISTADOC VISTA"
# a Inter grafa a praça "1-Bovespa"; as outras, "BOVESPA" (maiúsculas exatas, sem IGNORECASE)
_PRACA = r"(?:(?:\d-)?(?:BOVESPA|Bovespa)\s+|B3\s*RV\s*LISTADO\s*)"
_INICIO = rf"^\s*{_PRACA}(?P<cv>[CV])\s+(?P<mercado>{MERCADOS})\s+(?P<meio>.*?)\s+"
RE_INICIO_NEGOCIO = re.compile(rf"^\s*{_PRACA}[CV]\s")
RE_NEGOCIO = {
    "xp": re.compile(_INICIO + _FIM_XP + r"\s*$"),
    "btg": re.compile(_INICIO + _FIM_XP + r"\s*$"),
    "agora": re.compile(_INICIO + _FIM_AGORA + r"\s*$"),
    "b3rv": re.compile(_INICIO + _FIM_XP + r"\s*$"),
    "bb": re.compile(_INICIO + _FIM_XP + r"\s*$"),
    "inter": re.compile(_INICIO + _FIM_XP + r"\s*$"),
}
RE_PRAZO = re.compile(r"^(?P<prazo>\d{2}/\d{2}|\d{1,4})\s+")
RE_LIQUIDO = re.compile(
    rf"{padrao('liquido_para')}\s*(?P<data>\d{{2}}/\d{{2}}/\d{{4}})\s*"
    rf"(?P<valor>{RE_DECIMAL})\s*\|?\s*(?P<dc>[DC])?"
)
RE_IRRF = re.compile(
    rf"{padrao('irrf_operacoes')}\s*,?\s*base\s*(?:R\$)?\s*(?P<base>{RE_DECIMAL})"
    rf"(?:\s+(?P<valor>{RE_DECIMAL})(?:\s*(?P<dc>[DC]))?)?"
)
# a XP cola "IRRFDay Trade": aqui o rótulo pode começar no meio da palavra
_DAY_TRADE_PROJECAO = padrao("day_trade", colado=True), padrao("projecao")
# o layout b3rv imprime esta linha com ponto decimal e sem milhar ("Projeção R$ 0.00")
RE_DECIMAL_PONTO = r"-?\d+\.\d{2}(?![\d.,])"
RE_IRRF_DT = re.compile(
    rf"{_DAY_TRADE_PROJECAO[0]}.*?{_DAY_TRADE_PROJECAO[1]}\s*R\$\s*"
    rf"(?:(?P<valor>{RE_DECIMAL})|(?P<ponto>{RE_DECIMAL_PONTO}))"
)
RE_TEM_IRRF_DT = re.compile(rf"{_DAY_TRADE_PROJECAO[0]}[\s\S]*?{_DAY_TRADE_PROJECAO[1]}")
RE_ISS_AGORA = re.compile(
    rf"{padrao('iss')}\s*\([^)]*\)\s*(?P<valor>{RE_DECIMAL})(?:\s*(?P<dc>[DC]))?"
)
RE_SO_VALOR = re.compile(rf"^\s*{RE_MONTANTE.pattern}\s*$")
RE_CONTA = re.compile(r"^\s*(?P<codigo>\d{1,4}-\d)\s+(?P<conta>\d+)\s*$")
RE_CONTA_AGORA = re.compile(r"^\s*(?P<conta>\d+)-(?P<dv>\d)\s+\D")
RE_CONTA_B3RV = re.compile(r"^\s*\d{1,4}\s*-\s*\d\s+(?P<conta>\d+)\s*-\s*\d(?:\s+\d+)?\s*$")
# BB: "<código>-<dígito> <conta com pontos>-<dígito>" ("638-7 1.234.567-8")
RE_CONTA_BB = re.compile(r"^\s*\d{1,4}-\d\s+(?P<conta>\d{1,3}(?:\.\d{3})*)-\d\s*$")
# BB: número da nota "<DDMMAAAA>/<número>" ("01072020/12.345"): a data é a do pregão
RE_NUMERO_BB = re.compile(r"^\s*(?P<data>\d{8})/(?P<numero>\d{1,3}(?:\.\d{3})*)\s*$")
RE_FOLHA_DATA_BB = re.compile(r"^\s*(?P<folha>\d+)\s+(?P<data>\d{2}/\d{2}/\d{4})\s*$")
# Inter DTVM: rótulos e valores na mesma linha ("Data pregão: 05/02/2020 Nº Nota: 1000012 Folha: 1")
RE_CABECALHO_INTER = re.compile(
    rf"{padrao('data_pregao')}:?\s*(?P<data>\d{{2}}/\d{{2}}/\d{{4}})\s+"
    rf"{padrao('numero_nota')}:?\s*(?P<numero>\d[\d.]*)\s+{padrao('folha')}:?\s*(?P<folha>\d+)"
)
# Inter: a conta é o código do cliente, no começo da linha do nome ("000123456-7 NOME ...")
RE_CONTA_INTER = re.compile(r"^\s*(?P<conta>\d{4,9})-\d\s+[^\W\d_]")
# notas de rodapé que o layout Inter põe nos rótulos ("Taxa de Liquidação(2)", "Total(1+2+3) A",
# "Liquido (A+B) para", "Termo/Opções/Futuro") e que não fazem parte do valor
RE_NOTAS_INTER = re.compile(r"\((?:\d(?:\+\d)*|A\+B)\)|/Futuro")
# "IR Sobre Corretagem 0,00" vem antes da "Corretagem" e não é a corretagem
RE_IR_CORRETAGEM_INTER = re.compile(
    r"^\s*IR\s*sobre\s*corretagem\s+(?P<valor>\S+).*$", re.IGNORECASE | re.MULTILINE
)
# corretoras sem nota real com IRRF sobre operações: o valor poderia virar custo sem aviso
IRRF_NAO_CONFERIDO = frozenset({"BB"})
RE_LIQUIDO_B3RV = re.compile(
    rf"{padrao('liquido_para')}\s*(?P<valor>{RE_DECIMAL})\s*(?P<dc>[DC])\s*$"
)
# preço cotado por lote: valor = quantidade x preço / fator (RAIZ55: 100; lote de mil: "*")
FATORES_COTACAO = (1, 10, 100, 1000)

# (rótulos em rotulos.yaml, nome gravado no custo, categoria, grupo); vale o primeiro rótulo que
# tiver valor na nota
RegraCusto = tuple[tuple[str, ...], str, CategoriaCusto, GrupoCusto]
CUSTOS_COMUNS: tuple[RegraCusto, ...] = (
    (("taxa_liquidacao",), "Taxa de liquidação/CCP", CategoriaCusto.LIQUIDACAO, "cblc"),
    (("taxa_registro",), "Taxa de Registro", CategoriaCusto.REGISTRO, "cblc"),
    (("taxa_termo_opcoes",), "Taxa de termo/opções", CategoriaCusto.TERMO_OPCOES, "bolsa"),
    (("taxa_ana",), "Taxa A.N.A.", CategoriaCusto.ANA, "bolsa"),
    (("emolumentos",), "Emolumentos", CategoriaCusto.EMOLUMENTOS, "bolsa"),
)
CUSTOS_DESPESAS: dict[Variante, tuple[RegraCusto, ...]] = {
    "agora": (
        (("corretagem",), "Corretagem", CategoriaCusto.CORRETAGEM, "despesas"),
        (("outras",), "Outras", CategoriaCusto.OUTROS, "despesas"),
    ),
    "inter": (
        (("corretagem",), "Corretagem", CategoriaCusto.CORRETAGEM, "despesas"),
        (("iss",), "ISS", CategoriaCusto.IMPOSTOS, "despesas"),
        (("outras",), "Outras", CategoriaCusto.OUTROS, "despesas"),
    ),
    "xp": (
        (("taxa_transferencia_ativos",), "Taxa de Transf. de Ativos", CategoriaCusto.TRANSFERENCIA,
         "bolsa"),
        (("taxa_operacional", "corretagem"), "Taxa Operacional", CategoriaCusto.CORRETAGEM,
         "despesas"),
        (("execucao",), "Execução", CategoriaCusto.EXECUCAO, "despesas"),
        (("taxa_custodia",), "Taxa de Custódia", CategoriaCusto.CUSTODIA, "despesas"),
        (("impostos",), "Impostos", CategoriaCusto.IMPOSTOS, "despesas"),
        (("outros",), "Outros", CategoriaCusto.OUTROS, "despesas"),
    ),
    "btg": (
        (("taxa_transferencia_ativos",), "Taxa de Transferencia de Ativos",
         CategoriaCusto.TRANSFERENCIA, "cblc"),
        (("clearing",), "Clearing", CategoriaCusto.CORRETAGEM, "despesas"),
        (("execucao",), "Execução", CategoriaCusto.EXECUCAO, "despesas"),
        (("execucao_casa",), "Execução casa", CategoriaCusto.EXECUCAO, "despesas"),
    ),
}  # fmt: skip
# layout b3rv, por bloco do resumo financeiro: (rótulo, nome gravado, categoria); o começo da
# linha basta ("ISS ( SÃO PAULO )") e "Execução casa" vem antes de "Execução"
CUSTOS_B3RV: dict[GrupoCusto, tuple[tuple[str, str, CategoriaCusto], ...]] = {
    "cblc": (
        ("taxa_liquidacao", "Taxa de liquidação/CCP", CategoriaCusto.LIQUIDACAO),
        ("taxa_registro", "Taxa de Registro", CategoriaCusto.REGISTRO),
    ),
    "bolsa": (
        ("taxa_termo_opcoes", "Taxa de termo/opções", CategoriaCusto.TERMO_OPCOES),
        ("taxa_ana", "Taxa A.N.A.", CategoriaCusto.ANA),
        ("emolumentos", "Emolumentos", CategoriaCusto.EMOLUMENTOS),
    ),
    "despesas": (
        ("clearing", "Clearing", CategoriaCusto.CORRETAGEM),
        ("execucao_casa", "Execução casa", CategoriaCusto.EXECUCAO),
        ("execucao", "Execução", CategoriaCusto.EXECUCAO),
        ("iss", "ISS", CategoriaCusto.IMPOSTOS),
        ("outros", "Outros", CategoriaCusto.OUTROS),
    ),
}
# rótulos do resumo dos negócios, na ordem impressa (XP e b3rv leem os 8 valores pela posição)
RESUMO_NEGOCIOS = (
    "debentures",
    "vendas_a_vista",
    "compras_a_vista",
    "opcoes_compras",
    "opcoes_vendas",
    "operacoes_a_termo",
    "valor_operacoes_titulos_publicos",  # sem uso no cálculo: as outras gramáticas nem o procuram
    "valor_operacoes",
)


@dataclass(frozen=True)
class Cabecalho:
    numero: str
    folha: int
    data_pregao: date


# --------------------------------------------------------------------------- cabeçalho e conta
def _linhas(texto: str) -> list[str]:
    return [linha for linha in texto.splitlines() if linha.strip()]


def numero_nota(texto: str) -> str:
    """'38.724' / '057990' -> '38724' / '57990' (como o gabarito guarda)."""
    digitos = texto.strip().replace(".", "")
    if not digitos.isdecimal():  # "²" é isdigit, e o int não o lê
        raise ExtracaoError(f"número de nota inválido: {texto!r}")
    return str(int(digitos))


def _folha(texto: str) -> int:
    if not texto.strip().isdecimal():
        raise ExtracaoError(f"número de folha inválido: {texto.strip()!r}")
    return int(texto)


def _vizinha(linhas: Sequence[str], i: int, rotulo: str) -> str:
    if not 0 <= i < len(linhas):
        raise ExtracaoError(f"cabeçalho: valor de {rotulo!r} ausente")
    return linhas[i]


def cabecalho(texto: str, variante: Variante) -> Cabecalho:
    """Rótulo quebrado em duas linhas: o valor de depois vem após a segunda, o de antes, antes da
    primeira."""
    linhas = _linhas(texto)
    if variante == "bb":  # número na linha de baixo do rótulo; folha e data juntas, abaixo da data
        i_nota, _ = procurar(linhas, "numero_nota")
        m_nota = RE_NUMERO_BB.match(_vizinha(linhas, i_nota + 1, "Nr.Nota"))
        _, fim_data = procurar(linhas, "data_pregao")
        m_folha = RE_FOLHA_DATA_BB.match(_vizinha(linhas, fim_data + 1, "Data pregão"))
        if m_nota is None or m_folha is None:
            raise ExtracaoError("cabeçalho da nota (BB) fora do padrão")
        data = data_br(m_folha["data"])
        if m_nota["data"] != data.strftime("%d%m%Y"):
            raise ExtracaoError("cabeçalho (BB): a data do número da nota não é a do pregão")
        return Cabecalho(numero_nota(m_nota["numero"]), _folha(m_folha["folha"]), data)
    if variante == "inter":  # rótulo, valor e rótulo seguinte na mesma linha
        m_inter = RE_CABECALHO_INTER.search(texto)
        if m_inter is None:
            raise ExtracaoError("cabeçalho da nota (Inter) fora do padrão")
        return Cabecalho(
            numero_nota(m_inter["numero"]), _folha(m_inter["folha"]), data_br(m_inter["data"])
        )
    if variante == "b3rv":  # número antes dos rótulos, data depois, folha antes do título da nota
        ini, fim = procurar(linhas, "numero_nota", "data_pregao")
        i_titulo = procurar(linhas, "nota_de_corretagem", inicio=ini)[0]
        return Cabecalho(
            numero_nota(_vizinha(linhas, ini - 1, "Nr. nota")),
            _folha(_vizinha(linhas, i_titulo - 1, "Folha")),
            data_br(_vizinha(linhas, fim + 1, "Data pregão")),
        )
    if variante == "agora":
        _, fim = procurar(linhas, "numero_nota", "folha", "data_pregao")
        partes = _vizinha(linhas, fim + 1, "Nr.Nota").split()
        if len(partes) < 3:
            raise ExtracaoError("cabeçalho da nota (Ágora) incompleto")
        return Cabecalho(numero_nota(partes[0]), _folha(partes[1]), data_br(partes[2]))
    btg = variante == "btg"  # BTG: o valor vem antes do rótulo

    def vizinha(achado: tuple[int, int], rotulo: str) -> str:
        return _vizinha(linhas, achado[0] - 1 if btg else achado[1] + 1, rotulo)

    nota = procurar(linhas, "numero_nota")
    folha = procurar(linhas, "folha", inicio=0 if btg else nota[0])
    data = procurar(linhas, "data_pregao", inicio=0 if btg else folha[0])
    return Cabecalho(
        numero_nota(vizinha(nota, "Nr. nota")),
        _folha(vizinha(folha, "Folha")),
        data_br(vizinha(data, "Data pregão")),
    )


def conta(texto: str, variante: Variante) -> str:
    """Conta do cliente sem zeros à esquerda (como o gabarito guarda)."""
    linhas = _linhas(texto)
    if variante == "bb":  # a conta vem na linha de baixo de "Código cliente", com pontos
        m = RE_CONTA_BB.match(_vizinha(linhas, procurar(linhas, "codigo_cliente")[1] + 1, "conta"))
        if m is None:
            raise ExtracaoError("conta do cliente (BB) não encontrada")
        return str(int(m["conta"].replace(".", "")))
    if variante == "inter":  # código do cliente na linha do nome (sem rótulo); a conta do banco
        for linha in linhas:  # ("077 00001 ...") não tem o formato do código
            m = RE_CONTA_INTER.match(linha)
            if m:
                return str(int(m["conta"]))
        raise ExtracaoError("conta do cliente (Inter) não encontrada")
    if variante == "b3rv":
        m = RE_CONTA_B3RV.match(
            _vizinha(linhas, procurar(linhas, "codigo_cliente")[1] + 1, "conta")
        )
        if m is None:
            raise ExtracaoError("conta do cliente não encontrada")
        return str(int(m["conta"]))
    if variante == "agora":
        for linha in reversed(linhas):
            m = RE_CONTA_AGORA.match(linha)
            if m:
                return str(int(m["conta"]))  # sem o dígito, como no gabarito
        raise ExtracaoError("conta do cliente (Ágora) não encontrada")
    for linha in reversed(linhas):
        m = RE_CONTA.match(linha)
        if m:
            return str(int(m["conta"]))
    raise ExtracaoError("conta do cliente não encontrada")


# ---------------------------------------------------------------------------------- negócios
def negocio_da_linha(
    linha: str, variante: Variante, marcas: frozenset[str] = frozenset()
) -> NegocioBovespa | None:
    """O negócio de uma linha, None se ela não for do layout (para o diagnóstico ler linha a linha);
    quantidade x preço que não bate com o valor lança ExtracaoError."""
    m = RE_NEGOCIO[variante].match(linha)
    return _negocio(m, marcas) if m else None


def negocios(texto: str, variante: Variante) -> list[NegocioBovespa]:
    saida: list[NegocioBovespa] = []
    marcas = observacoes.legenda(texto)
    for linha in texto.splitlines():
        if "BOVESPA" not in linha.upper() and "B3" not in linha.upper():
            continue
        m = RE_NEGOCIO[variante].match(linha)
        if not m:
            if RE_INICIO_NEGOCIO.match(linha):
                raise ExtracaoError(f"linha de negócio fora do padrão: {linha.strip()!r}")
            continue
        saida.append(_negocio(m, marcas))
    return saida


def _confere_valor(
    quantidade: Decimal, preco: Decimal, valor: Decimal, lote_mil: bool, especificacao: str
) -> None:
    """O valor impresso prevalece: quantidade x preço só confere a leitura. Vale o valor exato
    (arredondado ou truncado ao centavo) e também a diferença que o arredondamento do preço
    explica, como no preço médio de execuções agregadas (3 a 17,45 impressos com valor 52,34). O
    fator é o do lote de cotação (RAIZ55 cota por 100; a Ágora marca o lote de mil com "*")."""
    fatores = (1000,) if lote_mil else FATORES_COTACAO
    for fator in fatores:
        bruto = quantidade * preco / fator
        if valor in {bruto.quantize(CENTAVO, ROUND_HALF_UP), bruto.quantize(CENTAVO, ROUND_DOWN)}:
            return
    expoente = preco.as_tuple().exponent
    casas = -expoente if isinstance(expoente, int) else 0
    meio_tick = Decimal(5) / 10 ** (casas + 1)
    # só o fator conhecido da linha: lote com o valor exato acima já passou, e fator solto com folga
    # esconderia preço ou quantidade lidos errado
    fator = fatores[0]
    if abs(quantidade * preco / fator - valor) <= quantidade * meio_tick / fator + CENTAVO:
        return
    raise ExtracaoError(
        f"negócio {especificacao}: quantidade x preço = {quantidade * preco / fatores[0]} difere "
        f"do valor {valor} além do que o arredondamento do preço explica"
    )


def _negocio(m: re.Match[str], marcas: frozenset[str] = frozenset()) -> NegocioBovespa:
    return montar_negocio(
        cv=m["cv"], mercado=m["mercado"], meio=m["meio"], quantidade=m["qtd"], preco=m["preco"],
        valor=m["valor"], dc=m["dc"], marcas=marcas,
    )  # fmt: skip


def montar_negocio(
    *,
    cv: str,
    mercado: str,
    meio: str,
    quantidade: str,
    preco: str,
    valor: str,
    dc: str,
    marcas: frozenset[str],
) -> NegocioBovespa:
    """O negócio a partir das colunas impressas; ``meio`` traz prazo, especificação e obs."""
    mercado = re.sub(r"\s+", " ", mercado).strip()
    if mercado == "VIS":  # abreviação da Inter
        mercado = "VISTA"
    meio = meio.strip()
    prazo = ""
    p = RE_PRAZO.match(meio)
    a_vista = mercado in {"VISTA", "FRACIONARIO"}  # "01/00" neles é ruído (XP 2017, Clear 2018)
    if p and (not a_vista or "/" in p["prazo"]):
        prazo = "" if a_vista else p["prazo"]
        meio = meio[p.end() :]
    tokens, obs, lote_mil = observacoes.separar(meio.split(), marcas)
    especificacao = " ".join(tokens)
    qtd, preco_, valor_ = decimal_br(quantidade), decimal_br(preco), decimal_br(valor)
    _confere_valor(qtd, preco_, valor_, lote_mil, especificacao)
    return NegocioBovespa(
        cv=cv,  # type: ignore[arg-type]
        mercado=mercado,
        prazo=prazo,
        especificacao=especificacao,
        observacao=obs,
        quantidade=qtd,
        preco=preco_,
        valor=valor_,
        dc=dc,  # type: ignore[arg-type]
        lote_mil=lote_mil,
    )


# ---------------------------------------------------------------------------------- resumo
def _valor(texto: str, chaves: Sequence[str]) -> Montante | None:
    for chave in chaves:
        v = rotulos.valor_apos(texto, chave)
        if v is not None:
            return v
    return None


def _obrigatorio(texto: str, chave: str) -> Montante:
    v = rotulos.valor_apos(texto, chave)
    if v is None:
        raise ExtracaoError(f"valor de {rotulos.referencia(chave)!r} não encontrado no resumo")
    return v


def _bloco_antes(linhas: list[str], chave: str) -> list[Montante]:
    """Valores (um por linha) logo antes da linha do rótulo (XP: resumo dos negócios)."""
    i = procurar(linhas, chave)[0]
    valores: list[Montante] = []
    j = i - 1
    while j >= 0 and RE_SO_VALOR.match(linhas[j]):
        valores.insert(0, montantes(linhas[j])[0])
        j -= 1
    return valores


def _bloco_depois(linhas: list[str], chave: str) -> list[Montante]:
    """Valores (um por linha) logo depois da linha do rótulo (BTG: ISS, IRRF e Outras)."""
    alvo = rotulos.regex(chave)
    for i, linha in enumerate(linhas):
        if alvo.search(linha):
            valores: list[Montante] = []
            for seguinte in linhas[i + 1 :]:
                if not RE_SO_VALOR.match(seguinte):
                    break
                valores.append(montantes(seguinte)[0])
            return valores
    return []


def custo(rotulo: str, categoria: CategoriaCusto, grupo: GrupoCusto, v: Montante) -> Custo:
    return Custo(
        rotulo=rotulo, categoria=categoria, grupo=grupo, valor=-v.assinado if v.dc else v.valor
    )


def _colunas(trecho: Sequence[str]) -> list[tuple[str, Montante]]:
    """Bloco do layout b3rv: os rótulos, depois os valores, depois os D/C, cada um em sua linha, na
    mesma ordem. O valor pode vir na linha do rótulo; o IRRF, com base e valor, é lido à parte. Sem
    um valor e um D/C por rótulo, a nota não entra: casar errado trocaria um custo por outro.

    A linha do IRRF às vezes tem o seu D/C na coluna dos indicadores, na posição dela, e às vezes
    não (nas notas reais conferidas, 8 com e 78 sem, sempre "D"): com um D/C a mais que os rótulos
    e uma linha de IRRF no bloco, o da posição dela sai, desde que seja "D" (o IRRF é sempre
    débito). Um "C" ali não é do IRRF: a nota não entra."""
    rotulos: list[tuple[str, str | None]] = []
    soltos: list[str] = []
    indicadores: list[DC] = []
    posicao_irrf: int | None = None  # quantos rótulos vêm antes da linha do IRRF
    for linha in trecho:
        s = linha.strip()
        if s == "D" or s == "C":
            indicadores.append(s)
        elif RE_SO_VALOR.match(s):
            soltos.append(s)
        elif RE_IRRF.search(s):
            posicao_irrf = len(rotulos)
        else:
            na_linha = re.search(rf"\s(?P<valor>{RE_DECIMAL})$", s)
            rotulos.append((s[: na_linha.start()], na_linha["valor"]) if na_linha else (s, None))
    if (
        posicao_irrf is not None
        and len(indicadores) == len(rotulos) + 1
        and indicadores[posicao_irrf] == "D"
    ):
        del indicadores[posicao_irrf]
    faltam_valor = sum(valor is None for _, valor in rotulos)
    if faltam_valor != len(soltos) or len(rotulos) != len(indicadores):
        raise ExtracaoError(
            f"resumo financeiro: {len(rotulos)} rótulos para {len(soltos)} valores soltos e "
            f"{len(indicadores)} D/C"
        )
    fila = iter(soltos)
    return [
        (rotulo, Montante(valor=decimal_br(valor or next(fila)), dc=dc))
        for (rotulo, valor), dc in zip(rotulos, indicadores, strict=True)
    ]


def _bloco_custos(
    colunas: Sequence[tuple[str, Montante]], grupo: GrupoCusto
) -> tuple[list[Custo], Montante]:
    """Custos e total de um bloco; rótulo desconhecido recusa a nota, para não perder um custo."""
    custos: list[Custo] = []
    total: Montante | None = None
    for rotulo, valor in colunas:
        if rotulos.linha_inteira(rotulo, "total"):
            total = valor
            continue
        for chave, nome, categoria in CUSTOS_B3RV[grupo]:
            if rotulos.no_inicio(rotulo, chave):
                custos.append(custo(nome, categoria, grupo, valor))
                break
        else:
            raise ExtracaoError(f"resumo financeiro: custo desconhecido {rotulo!r}")
    if total is None:
        raise ExtracaoError(f"resumo financeiro: bloco {grupo} sem total")
    return custos, total


def _resumo_b3rv(texto: str) -> ResumoBovespa:
    """Layout b3rv. Os rótulos do resumo dos negócios saem fora da ordem no texto, mas os 8 valores
    seguem a ordem de sempre (RESUMO_NEGOCIOS), e a conciliação confere compras e vendas."""
    linhas = _linhas(texto)
    fin = procurar(linhas, "resumo_financeiro")
    # "Clearing" aqui é só o título do bloco
    i_cblc = procurar(linhas, "clearing", inicio=fin[0])[1] + 1
    bolsa = procurar(linhas, "bolsa", inicio=i_cblc)
    desp = procurar(linhas, "corretagem_despesas", inicio=bolsa[0])
    quadro = procurar(linhas, "resumo_negocios", inicio=desp[0])
    i_obs = procurar(linhas, "observacoes", inicio=quadro[0])[0]
    primeiro = _colunas(linhas[i_cblc : bolsa[0]])
    if not primeiro or not rotulos.no_inicio(primeiro[0][0], "valor_liquido_operacoes"):
        raise ExtracaoError("'Valor líquido das operações' não encontrado no resumo")
    custos_cblc, total_cblc = _bloco_custos(primeiro[1:], "cblc")
    custos_bolsa, total_bolsa = _bloco_custos(_colunas(linhas[bolsa[1] + 1 : desp[0]]), "bolsa")
    custos_desp, total_desp = _bloco_custos(_colunas(linhas[desp[1] + 1 : quadro[0]]), "despesas")
    custos = [*custos_cblc, *custos_bolsa, *custos_desp]
    transferencia = rotulos.valor_apos(texto, "taxa_transferencia_ativos")
    if transferencia is not None:
        custos.append(
            # impressa depois do quadro, fora do Total CBLC, e descontada no líquido
            custo("Taxa de Transferência de Ativos", CategoriaCusto.TRANSFERENCIA, "liquido",
                   transferencia)
        )  # fmt: skip
    valores = [montantes(s)[0].valor for s in linhas[quadro[1] + 1 : i_obs] if RE_SO_VALOR.match(s)]
    if len(valores) != len(RESUMO_NEGOCIOS):
        raise ExtracaoError(f"resumo dos negócios com {len(valores)} valores (esperado 8)")
    negs = dict(zip(RESUMO_NEGOCIOS, valores, strict=True))
    i_liq = next((i for i, s in enumerate(linhas) if RE_LIQUIDO_B3RV.search(s)), None)
    data = next((s for s in linhas[(i_liq or 0) + 1 :] if RE_DATA.fullmatch(s.strip())), None)
    if i_liq is None or data is None:
        raise ExtracaoError("'Líquido para' não encontrado")
    liquido = RE_LIQUIDO_B3RV.search(linhas[i_liq])
    assert liquido is not None
    irrf, base = irrf_operacoes(texto, "b3rv")
    return ResumoBovespa(
        valor_operacoes=negs["valor_operacoes"],
        compras=negs["compras_a_vista"] + negs["opcoes_compras"],
        vendas=negs["vendas_a_vista"] + negs["opcoes_vendas"],
        termo=negs["operacoes_a_termo"],
        valor_liquido_operacoes=primeiro[0][1],
        custos=tuple(custos),
        total_cblc=total_cblc,
        total_bovespa=total_bolsa,
        total_despesas=total_desp,
        irrf=irrf,
        irrf_base=base,
        irrf_no_liquido=False,  # decidido na conciliação
        irrf_day_trade=irrf_day_trade(texto),
        liquido=Montante(valor=decimal_br(liquido["valor"]), dc=liquido["dc"]),  # type: ignore[arg-type]
        data_liquidacao=data_br(data),
    )


def _unico_valor(texto: str, linhas: list[str], chave: str) -> Decimal:
    """Valor na linha do rótulo ou, sem ele, o único valor logo depois dele."""
    v = rotulos.valor_apos(texto, chave)
    if v is not None:
        return v.valor
    bloco = _bloco_depois(linhas, chave)
    if len(bloco) != 1:
        raise ExtracaoError(f"valor de {rotulos.referencia(chave)!r} não encontrado no resumo (BB)")
    return bloco[0].valor


def _resumo_bb(texto: str) -> ResumoBovespa:
    """Resumo da nota BB. A nota não imprime D/C nos totais, e os valores dos negócios vêm em
    bloco depois dos rótulos. O sentido da nota (compra ou venda) é o do próprio resumo: vendas
    menos compras dá o valor líquido impresso, e o líquido e o total do CBLC seguem esse sentido.
    Custo do CBLC = diferença entre o líquido e o total do CBLC (liquidação e registro vêm
    somados); Bovespa e corretagem/despesas são os totais impressos. A conciliação confere a
    nota: líquido = CBLC + Bovespa + despesas, ao centavo."""
    linhas = _linhas(texto)
    irrf, _base = irrf_operacoes(texto, "bb")
    conferir_irrf("BB", irrf)
    compras = _obrigatorio(texto, "compras_a_vista").valor
    vendas = _obrigatorio(texto, "vendas_a_vista").valor
    opcoes = _bloco_depois(linhas, "opcoes_vendas")  # opções: compras, vendas
    if len(opcoes) != 2:
        raise ExtracaoError(f"resumo BB: {len(opcoes)} valores de opções (esperado 2)")
    fechamento = _bloco_depois(linhas, "valor_operacoes")  # termo, títulos públicos, operações
    if len(fechamento) != 3:
        raise ExtracaoError(f"resumo BB: {len(fechamento)} valores após 'Valor das operações' (3)")
    compras += opcoes[0].valor
    vendas += opcoes[1].valor
    termo, valor_operacoes = fechamento[0].valor, fechamento[2].valor
    if valor_operacoes != compras + vendas + termo:
        raise ExtracaoError("resumo BB: valor das operações não fecha com compras e vendas")
    vl = _obrigatorio(texto, "valor_liquido_operacoes").valor
    if vl == 0 or vl != abs(vendas - compras):
        raise ExtracaoError("resumo BB: valor líquido das operações não fecha com vendas e compras")
    dc: DC = "C" if vendas > compras else "D"
    valor_liquido = Montante(valor=vl, dc=dc)
    total_cblc = Montante(valor=_obrigatorio(texto, "total_cblc").valor, dc=dc)
    total_bovespa = Montante(valor=_obrigatorio(texto, "total_bovespa").valor, dc="D")
    total_despesas = Montante(valor=_unico_valor(texto, linhas, "total_despesas"), dc="D")
    cblc = valor_liquido.assinado - total_cblc.assinado
    if cblc < 0:
        raise ExtracaoError("resumo BB: total do CBLC maior que o valor líquido das operações")
    custos: list[Custo] = []
    if cblc:
        custos.append(
            Custo(
                rotulo="Taxas de liquidação e registro (total CBLC)",
                categoria=CategoriaCusto.LIQUIDACAO,
                grupo="cblc",
                valor=cblc,
            )
        )
    if total_bovespa.valor:
        custos.append(
            Custo(
                rotulo="Total Bovespa / Soma",
                categoria=CategoriaCusto.EMOLUMENTOS,
                grupo="bolsa",
                valor=total_bovespa.valor,
            )
        )
    if total_despesas.valor:
        custos.append(
            Custo(
                rotulo="Total corretagem / despesas",
                categoria=CategoriaCusto.CORRETAGEM,
                grupo="despesas",
                valor=total_despesas.valor,
            )
        )
    liquido = RE_LIQUIDO.search(texto)
    if not liquido:
        raise ExtracaoError("'Líquido para' não encontrado")
    dc_liquido: DC = dc if liquido["dc"] is None else ("D" if liquido["dc"] == "D" else "C")
    return ResumoBovespa(
        valor_operacoes=valor_operacoes,
        compras=compras,
        vendas=vendas,
        termo=termo,
        valor_liquido_operacoes=valor_liquido,
        custos=tuple(custos),
        total_cblc=total_cblc,
        total_bovespa=total_bovespa,
        total_despesas=total_despesas,
        irrf=Decimal(0),
        irrf_base=None,
        irrf_no_liquido=False,  # decidido na conciliação
        irrf_day_trade=irrf_day_trade(texto),
        liquido=Montante(valor=decimal_br(liquido["valor"]), dc=dc_liquido),
        data_liquidacao=data_br(liquido["data"]),
    )


def _debito_inter(m: Montante, rotulo: str) -> Montante:
    """A Inter imprime alguns débitos com sinal de menos além do D ("-0,01 D" no total da Bolsa,
    "-1.234,56 D" no valor líquido, no "Total A" e no líquido de uma nota de compra): o menos só
    repete o D, e o valor é gravado positivo. Menos com C ou sem D/C não foi visto: falha alto."""
    if m.valor >= 0:
        return m
    if m.dc != "D":
        raise ExtracaoError(f"resumo Inter: {rotulo} negativo sem D, não visto antes")
    return Montante(valor=-m.valor, dc="D")


def _resumo_inter(texto: str) -> ResumoBovespa:
    """Resumo da nota Inter DTVM: cada rótulo traz o valor e o D/C na mesma linha. As notas de
    rodapé saem antes de ler os valores. "Total A" é o subtotal do CBLC (líquido das operações
    menos liquidação e registro). Débito pode vir também com sinal de menos (``_debito_inter``).
    Corretagem, ISS e outras não têm total impresso: o total de despesas é a soma delas. A
    conciliação confere o líquido."""
    limpo = RE_NOTAS_INTER.sub("", texto)
    if any(m["valor"] != "0,00" for m in RE_IR_CORRETAGEM_INTER.finditer(limpo)):
        raise ExtracaoError("resumo Inter: IR sobre corretagem com valor, não visto antes")
    limpo = RE_IR_CORRETAGEM_INTER.sub("", limpo)
    negs = {
        c: _obrigatorio(limpo, c).valor
        for c in RESUMO_NEGOCIOS
        if c != "valor_operacoes_titulos_publicos"
    }
    compras = negs["compras_a_vista"] + negs["opcoes_compras"]
    vendas = negs["vendas_a_vista"] + negs["opcoes_vendas"]
    termo = negs["operacoes_a_termo"]
    if negs["valor_operacoes"] != compras + vendas + termo:
        raise ExtracaoError("resumo Inter: valor das operações não fecha com compras e vendas")
    vl = _debito_inter(_obrigatorio(limpo, "valor_liquido_operacoes"), "valor líquido")
    if vl.dc is None or vl.valor == 0 or vl.valor != abs(vendas - compras):
        raise ExtracaoError("resumo Inter: valor líquido não fecha com vendas e compras")
    subtotal = rotulos.valor_apos(limpo, "subtotal_a")
    if subtotal is None or subtotal.dc is None:
        raise ExtracaoError("resumo Inter: 'Total A' (subtotal do CBLC) não encontrado")
    subtotal = _debito_inter(subtotal, "'Total A'")
    bolsa = _debito_inter(_obrigatorio(limpo, "total_bovespa"), "total da Bolsa")
    if bolsa.dc == "C":
        raise ExtracaoError("resumo Inter: total da Bolsa com crédito, não visto antes")
    custos: list[Custo] = []
    for chaves, nome, categoria, grupo in (*CUSTOS_COMUNS, *CUSTOS_DESPESAS["inter"]):
        v = _valor(limpo, chaves)
        if v is not None:
            custos.append(custo(nome, categoria, grupo, v))
    despesas = sum((c.valor for c in custos if c.grupo == "despesas"), Decimal(0))
    liquido = RE_LIQUIDO.search(limpo)
    if not liquido:
        raise ExtracaoError("'Líquido para' não encontrado")
    if liquido["dc"] is None:
        raise ExtracaoError("'Líquido para' sem D/C (Inter)")
    liquido_para = _debito_inter(
        Montante(valor=decimal_br(liquido["valor"]), dc=liquido["dc"]),  # type: ignore[arg-type]
        "líquido",
    )
    irrf, base = irrf_operacoes(limpo, "inter")
    return ResumoBovespa(
        valor_operacoes=negs["valor_operacoes"],
        compras=compras,
        vendas=vendas,
        termo=termo,
        valor_liquido_operacoes=vl,
        custos=tuple(custos),
        total_cblc=subtotal,
        total_bovespa=bolsa,
        total_despesas=Montante(valor=despesas, dc="D"),
        irrf=irrf,
        irrf_base=base,
        irrf_no_liquido=False,  # decidido na conciliação
        irrf_day_trade=irrf_day_trade(limpo),
        liquido=liquido_para,
        data_liquidacao=data_br(liquido["data"]),
    )


def conferir_irrf(corretora: str, irrf: Decimal) -> None:
    """Recusa de propósito, em qualquer leitura, o IRRF que nenhuma nota real conferiu."""
    if irrf and corretora in IRRF_NAO_CONFERIDO:
        raise NotaNaoConferidaError(
            f"nota da {corretora} com I.R.R.F. s/ operações ainda não conferida pelo COIR; mande "
            "a nota pela tela Suporte"
        )


def irrf_operacoes(texto: str, variante: Variante) -> tuple[Decimal, Decimal | None]:
    """Valor e base do IRRF sobre operações, na linha "I.R.R.F. s/ operações, base ..."."""
    m_irrf = RE_IRRF.search(texto)
    if m_irrf is None:
        if rotulos.regex("irrf_operacoes", colado=True).search(texto):
            raise ExtracaoError("linha de I.R.R.F. s/ operações fora do padrão")
        return Decimal(0), None
    if m_irrf["valor"]:
        return decimal_br(m_irrf["valor"]), decimal_br(m_irrf["base"])
    if variante != "btg":  # só a BTG imprime o valor do IRRF longe da base
        raise ExtracaoError("I.R.R.F. s/ operações sem valor legível após a base")
    return Decimal(0), decimal_br(m_irrf["base"])


def irrf_day_trade(texto: str) -> Decimal:
    m_dt = RE_IRRF_DT.search(texto)
    if m_dt is None and RE_TEM_IRRF_DT.search(texto):
        raise ExtracaoError("linha de IRRF day trade (projeção) fora do padrão")
    if m_dt is None:
        return Decimal(0)
    return decimal_br(m_dt["valor"]) if m_dt["valor"] else Decimal(m_dt["ponto"])


def resumo(texto: str, variante: Variante) -> ResumoBovespa:
    """Resumo dos negócios + resumo financeiro da última folha da nota."""
    if variante == "b3rv":
        return _resumo_b3rv(texto)
    if variante == "bb":
        return _resumo_bb(texto)
    if variante == "inter":
        return _resumo_inter(texto)
    linhas = _linhas(texto)
    if variante == "xp":
        bloco = _bloco_antes(linhas, "resumo_negocios")
        if len(bloco) != len(RESUMO_NEGOCIOS):
            raise ExtracaoError(f"resumo dos negócios com {len(bloco)} valores (esperado 8)")
        negs = dict(zip(RESUMO_NEGOCIOS, (b.valor for b in bloco), strict=True))
    else:
        negs = {c: _obrigatorio(texto, c).valor for c in RESUMO_NEGOCIOS
                if c != "valor_operacoes_titulos_publicos"}  # fmt: skip
    custos: list[Custo] = []
    for chaves, nome, categoria, grupo in (*CUSTOS_COMUNS, *CUSTOS_DESPESAS[variante]):
        v = _valor(texto, chaves)
        if v is not None:
            custos.append(custo(nome, categoria, grupo, v))
    irrf, base = irrf_operacoes(texto, variante)
    if variante == "agora":
        iss = RE_ISS_AGORA.search(texto)
        if iss:
            custos.append(
                Custo(
                    rotulo="ISS",
                    categoria=CategoriaCusto.IMPOSTOS,
                    grupo="despesas",
                    valor=decimal_br(iss["valor"]),
                )
            )
    if variante == "btg":  # ISS, IRRF e Outras: valores sem rótulo depois de "Execução casa"
        orfaos = _bloco_depois(linhas, "execucao_casa")
        if len(orfaos) != 3:
            raise ExtracaoError(
                f"BTG: {len(orfaos)} valores sem rótulo após Execução casa (esperado 3)"
            )
        custos.append(custo("ISS", CategoriaCusto.IMPOSTOS, "despesas", orfaos[0]))
        irrf = orfaos[1].valor
        custos.append(custo("Outras Bovespa", CategoriaCusto.OUTROS, "despesas", orfaos[2]))
    liquido = RE_LIQUIDO.search(texto)
    if not liquido:
        raise ExtracaoError("'Líquido para' não encontrado")
    vlo = _obrigatorio(texto, "valor_liquido_operacoes")
    return ResumoBovespa(
        valor_operacoes=negs["valor_operacoes"],
        compras=negs["compras_a_vista"] + negs["opcoes_compras"],
        vendas=negs["vendas_a_vista"] + negs["opcoes_vendas"],
        termo=negs["operacoes_a_termo"],
        valor_liquido_operacoes=vlo,
        custos=tuple(custos),
        total_cblc=_obrigatorio(texto, "total_cblc"),
        total_bovespa=_obrigatorio(texto, "total_bovespa"),
        total_despesas=_obrigatorio(texto, "total_despesas"),
        irrf=irrf,
        irrf_base=base,
        irrf_no_liquido=False,  # decidido na conciliação
        irrf_day_trade=irrf_day_trade(texto),
        liquido=Montante(valor=decimal_br(liquido["valor"]), dc=liquido["dc"]),  # type: ignore[arg-type]
        data_liquidacao=data_br(liquido["data"]),
    )
