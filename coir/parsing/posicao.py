"""Gramática "posicao": o formulário SINACOR lido como está impresso (``coir.parsing.visual``).

Serve para a corretora sem perfil e para o layout novo de uma corretora conhecida, quando nenhuma
gramática escrita para a ordem do texto lê a nota. O valor fica à direita do rótulo, na mesma linha,
ou embaixo dele, no cabeçalho e nas quatro linhas do resumo da BM&F.

Nada é adivinhado. Rótulo que aparece com dois valores diferentes, valor sem rótulo ou data de
liquidação incoerente com a do pregão recusam a nota, e custo com rótulo que o COIR não conhece
aparece na conciliação, porque o total impresso não fecha.
"""

import re
import unicodedata
from collections.abc import Sequence
from dataclasses import dataclass
from datetime import date
from decimal import Decimal

from coir.domain.fiscal import ZERO
from coir.domain.nota import (
    DC,
    CategoriaCusto,
    Custo,
    GrupoCusto,
    Montante,
    NegocioBovespa,
    ResumoBovespa,
)
from coir.erros import ExtracaoError
from coir.parsing import bovespa, rotulos
from coir.parsing.cliente import RE_CPF
from coir.parsing.numeros import RE_DECIMAL, RE_INTEIRO, RE_MONTANTE, data_br, decimal_br, montante

RE_CELULA = re.compile(r"\S+(?: \S+)*")  # células: separadas por dois espaços ou mais
FOLGA_COLUNA = 8  # colunas que o valor pode começar antes do rótulo de cima (centralizado)
DISTANCIA_MAXIMA = 40  # colunas depois do fim do rótulo: mais longe, já é outro quadro
DIAS_LIQUIDACAO = 15  # folga larga: só pega a data trocada, não confere o prazo de liquidação

# a BB imprime a data do pregão antes do número: "01072020/12.345"
RE_NUMERO = re.compile(r"(?:\d{8}/)?\d+(?:\.\d{3})*")
RE_FOLHA = re.compile(r"\d{1,3}")
RE_DATA = re.compile(r"\d{2}/\d{2}/\d{4}")
# "85-0 <conta>", "308 - 9 <conta> - <dígito>", "<conta>": o código da corretora é opcional
RE_CONTA = re.compile(
    r"(?:\d{1,4}\s*-\s*\d\s+)?(?P<conta>\d{1,3}(?:\.\d{3})+|\d{3,})(?:\s*-\s*\d)?"
)
RE_SO_CODIGO = re.compile(r"\d{1,4}\s*-\s*\d")  # o código da corretora sem a conta
# sem o rótulo "Código cliente" (Inter), a conta abre a linha do nome e do CPF do cliente
RE_CONTA_NOME_CPF = re.compile(
    rf"^\s*(?P<conta>\d{{4,9}})-\d\s+[^\W\d_].*{RE_CPF.pattern}", re.MULTILINE
)
# depois do rótulo: "Taxa de Liquidação(2)", "ISS* (SÃO PAULO - SP)", "Data pregão:"
_COMPLEMENTO = r"\s*\*?\s*(?:\([^()]*\))?\s*:?\s*"
_ANTES_DO_ROTULO = re.compile(r"(?:^|\s{2}|[\d|]\s|\s[DC]\s)\s*$")  # começo de célula ou valor

_PRACA = r"(?i:(?:\d\s*-\s*)?bovespa|b3\s*rv\s*listado|(?:\d\s*-\s*)?b3)"
_MERCADO = (
    r"(?i:op[cç][aã]o\s*de\s*compra|op[cç][aã]o\s*de\s*venda|exerc\s*opc\s*compra|"
    r"exerc\s*opc\s*venda|vista|vis|fracion[aá]rio|termo|leil[aã]o)"
)
# a coluna Q (liquidação no agente do qualificado) vem antes da praça e quase sempre vazia
_INICIO = rf"^\s*(?:[A-Z0-9#*]\s+)?{_PRACA}\s*(?P<cv>[CV])\s+"
RE_PARECE_NEGOCIO = re.compile(_INICIO)
RE_NEGOCIO = re.compile(
    _INICIO + rf"(?P<mercado>{_MERCADO})\s+(?P<meio>.*?)\s+(?P<qtd>{RE_INTEIRO})\s+"
    rf"(?P<preco>{RE_DECIMAL})\s+"
    rf"(?:(?P<valor>{RE_DECIMAL})\s+(?P<dc>[DC])|(?P<dc2>[DC])\s+(?P<valor2>{RE_DECIMAL}))\s*$"
)
RE_LIQUIDO = re.compile(
    rf"{rotulos.padrao('liquido_para')}\s*:?\s*(?P<data>\d{{2}}/\d{{2}}/\d{{4}})\s*:?\s*"
    rf"(?P<valor>{RE_DECIMAL})(?:\s*\|?\s*(?P<dc>[DC])(?![^\W\d_]))?"
)
RE_NOTA_DE_RODAPE = re.compile(r"\((?:\d(?:\+\d)*|A\+B)\)|/Futuro")  # "Total(1+2+3) A" (Inter)

# (rótulo, nome gravado, categoria, grupo) de todos os custos que as corretoras conhecidas imprimem
CUSTOS: tuple[tuple[str, str, CategoriaCusto, GrupoCusto], ...] = (
    ("taxa_liquidacao", "Taxa de liquidação/CCP", CategoriaCusto.LIQUIDACAO, "cblc"),
    ("taxa_registro", "Taxa de Registro", CategoriaCusto.REGISTRO, "cblc"),
    ("taxa_termo_opcoes", "Taxa de termo/opções", CategoriaCusto.TERMO_OPCOES, "bolsa"),
    ("taxa_ana", "Taxa A.N.A.", CategoriaCusto.ANA, "bolsa"),
    ("emolumentos", "Emolumentos", CategoriaCusto.EMOLUMENTOS, "bolsa"),
    ("corretagem", "Corretagem", CategoriaCusto.CORRETAGEM, "despesas"),
    ("taxa_operacional", "Taxa Operacional", CategoriaCusto.CORRETAGEM, "despesas"),
    ("clearing", "Clearing", CategoriaCusto.CORRETAGEM, "despesas"),
    ("execucao", "Execução", CategoriaCusto.EXECUCAO, "despesas"),
    ("execucao_casa", "Execução casa", CategoriaCusto.EXECUCAO, "despesas"),
    ("taxa_custodia", "Taxa de Custódia", CategoriaCusto.CUSTODIA, "despesas"),
    ("impostos", "Impostos", CategoriaCusto.IMPOSTOS, "despesas"),
    ("iss", "ISS", CategoriaCusto.IMPOSTOS, "despesas"),
    ("outras", "Outras", CategoriaCusto.OUTROS, "despesas"),
    ("outros", "Outros", CategoriaCusto.OUTROS, "despesas"),
)
TRANSFERENCIA = "Taxa de Transferência de Ativos"


@dataclass(frozen=True)
class _Celula:
    texto: str
    inicio: int


def _celulas(linha: str) -> list[_Celula]:
    return [_Celula(m.group(0), m.start()) for m in RE_CELULA.finditer(linha)]


def _linhas(texto: str) -> list[str]:
    return [linha for linha in texto.splitlines() if linha.strip()]


# ------------------------------------------------------------------------- rótulo -> valor
def _embaixo(rotulo: _Celula, vizinhos: Sequence[_Celula], linha: str) -> str | None:
    """O que está na linha de baixo entre o começo deste rótulo e o do seguinte. O quadro da nota
    pode ter um valor em duas células: "85-0" e "<conta> -8" são uma conta só."""

    def dono(v: _Celula) -> _Celula | None:
        antes = [r for r in vizinhos if r.inicio <= v.inicio + FOLGA_COLUNA]
        if antes:
            return max(antes, key=lambda r: r.inicio)
        # à esquerda do primeiro rótulo: só é dele se chegar até ele (um endereço ao lado não é)
        chega = v.inicio + len(v.texto) >= vizinhos[0].inicio - FOLGA_COLUNA
        return vizinhos[0] if chega else None

    sob = [v for v in _celulas(linha) if dono(v) == rotulo
           and v.inicio - rotulo.inicio - len(rotulo.texto) <= DISTANCIA_MAXIMA]  # fmt: skip
    return " ".join(v.texto for v in sob) or None


def _do_quadro(texto: str, chave: str, padrao: re.Pattern[str]) -> str:
    """O valor de um campo do cabeçalho: ao lado do rótulo ou embaixo dele. Dois rótulos com
    valores diferentes: não dá para saber qual vale."""
    linhas = _linhas(texto)
    alvo = rotulos.regex(chave)
    ao_lado = re.compile(rf"{_COMPLEMENTO}(?P<valor>{padrao.pattern})(?![\w./,-])")
    achados: set[str] = set()
    for i, linha in enumerate(linhas):
        for m in alvo.finditer(linha):
            lado = ao_lado.match(linha, m.end())
            if lado:
                achados.add(lado["valor"])
                continue
            if i + 1 == len(linhas):
                continue
            celulas = _celulas(linha)
            dona = next(c for c in celulas if c.inicio <= m.start() < c.inicio + len(c.texto))
            valor = _embaixo(dona, celulas, linhas[i + 1])
            if valor is not None and padrao.fullmatch(valor):
                achados.add(valor)
    nome = rotulos.referencia(chave)
    if not achados:
        raise ExtracaoError(f"valor de {nome!r} não encontrado ao lado nem embaixo do rótulo")
    if len(achados) > 1:
        raise ExtracaoError(f"{nome!r} aparece com {len(achados)} valores diferentes")
    return achados.pop()


def _do_resumo(texto: str, chave: str) -> Montante | None:
    """O valor à direita do rótulo. O rótulo abre a célula ou vem logo depois do valor da coluna
    anterior: "IR sobre Corretagem 0,00" não é a corretagem."""
    alvo = re.compile(rotulos.padrao(chave) + _COMPLEMENTO)
    achados = [
        montante(valor.group(0))
        for linha in texto.splitlines()
        for m in alvo.finditer(linha)
        if _ANTES_DO_ROTULO.search(linha[: m.start()])
        and (valor := RE_MONTANTE.match(linha, m.end()))
    ]
    diferentes = len({(m.valor, m.dc) for m in achados})
    if diferentes > 1:
        raise ExtracaoError(
            f"{rotulos.referencia(chave)!r} aparece no resumo com {diferentes} valores diferentes"
        )
    return _debito(achados[0], chave) if achados else None


def _debito(m: Montante, chave: str) -> Montante:
    """Débito impresso com sinal de menos além do D ("-0,01 D"): o menos só repete o D."""
    if m.valor >= 0:
        return m
    if m.dc != "D":
        raise ExtracaoError(f"{rotulos.referencia(chave)!r} negativo sem D")
    return Montante(valor=-m.valor, dc="D")


def _obrigatorio(texto: str, chave: str) -> Montante:
    valor = _do_resumo(texto, chave)
    if valor is None:
        raise ExtracaoError(f"valor de {rotulos.referencia(chave)!r} não encontrado no resumo")
    return valor


# --------------------------------------------------------------------------- cabeçalho e conta
def cabecalho(texto: str) -> bovespa.Cabecalho:
    data = data_br(_do_quadro(texto, "data_pregao", RE_DATA))
    prefixo, _, numero = _do_quadro(texto, "numero_nota", RE_NUMERO).rpartition("/")
    if prefixo and prefixo != data.strftime("%d%m%Y"):
        raise ExtracaoError("a data do número da nota não é a do pregão")
    return bovespa.Cabecalho(
        bovespa.numero_nota(numero), int(_do_quadro(texto, "folha", RE_FOLHA)), data
    )


def conta(texto: str) -> str:
    """Conta do cliente, sem o código da corretora, o dígito e os zeros à esquerda."""
    if rotulos.regex("codigo_cliente").search(texto):
        impresso = _do_quadro(texto, "codigo_cliente", RE_CONTA)
        if RE_SO_CODIGO.fullmatch(impresso):  # a conta está em outra coluna: "999-9" não é conta
            raise ExtracaoError("conta do cliente: só o código da corretora embaixo do rótulo")
        valor = RE_CONTA.fullmatch(impresso)
    else:
        valor = RE_CONTA_NOME_CPF.search(texto)
    if valor is None:
        raise ExtracaoError("conta do cliente não encontrada")
    return str(int(valor["conta"].replace(".", "")))


# ---------------------------------------------------------------------------------- negócios
def _mercado(impresso: str) -> str:
    """ "Opção de Compra" -> "OPCAO DE COMPRA", como as outras notas imprimem."""
    sem_acento = unicodedata.normalize("NFKD", impresso).encode("ascii", "ignore").decode()
    return sem_acento.upper()


def negocio_da_linha(linha: str, marcas: frozenset[str] = frozenset()) -> NegocioBovespa | None:
    m = RE_NEGOCIO.match(linha)
    if m is None:
        return None
    return bovespa.montar_negocio(
        cv=m["cv"], mercado=_mercado(m["mercado"]), meio=m["meio"],
        quantidade=m["qtd"], preco=m["preco"], valor=m["valor"] or m["valor2"],
        dc=m["dc"] or m["dc2"], marcas=marcas,
    )  # fmt: skip


# ------------------------------------------------------------------------------------ resumo
def _custo_total(m: Montante) -> Decimal:
    """Total de custos: sem D/C impresso, é débito."""
    return -m.valor if m.dc == "C" else m.valor


def _com_sentido(m: Montante, esperado: Decimal) -> Montante:
    """Total impresso sem D/C (BB): o sentido é o da conta que leva a ele. Se não for, a
    conciliação não fecha e a nota não entra."""
    return m if m.dc else Montante(valor=m.valor, dc="C" if esperado >= 0 else "D")


def _custos(texto: str) -> list[Custo]:
    custos: list[Custo] = []
    for chave, nome, categoria, grupo in CUSTOS:
        v = _do_resumo(texto, chave)
        if v is not None:
            custos.append(bovespa.custo(nome, categoria, grupo, v))
    return custos


def _grupo_da_transferencia(
    valor: Decimal, custos: Sequence[Custo], cblc: Decimal, bolsa: Decimal
) -> GrupoCusto:
    """Em que total a corretora somou a taxa de transferência de ativos: na Bolsa (XP), no CBLC
    (BTG) ou em nenhum (Clear antiga). Vale o total que só fecha com ela."""

    def falta(grupo: GrupoCusto, total: Decimal) -> bool:
        soma = sum((c.valor for c in custos if c.grupo == grupo), ZERO)
        return abs(total - soma - valor) < abs(total - soma)

    if falta("bolsa", bolsa):
        return "bolsa"
    return "cblc" if falta("cblc", cblc) else "liquido"


def resumo(texto: str) -> ResumoBovespa:
    limpo = RE_NOTA_DE_RODAPE.sub("", texto)
    negs = {c: _obrigatorio(limpo, c).valor for c in bovespa.RESUMO_NEGOCIOS
            if c != "valor_operacoes_titulos_publicos"}  # fmt: skip
    compras = negs["compras_a_vista"] + negs["opcoes_compras"]
    vendas = negs["vendas_a_vista"] + negs["opcoes_vendas"]
    vlo = _com_sentido(_obrigatorio(limpo, "valor_liquido_operacoes"), vendas - compras)
    cblc = _do_resumo(limpo, "total_cblc") or _obrigatorio(limpo, "subtotal_a")
    bolsa = _obrigatorio(limpo, "total_bovespa")
    custos = _custos(limpo)
    taxas = sum((c.valor for c in custos if c.grupo == "cblc"), ZERO)
    cblc = _com_sentido(cblc, vlo.assinado - taxas)
    transferencia = _do_resumo(limpo, "taxa_transferencia_ativos")
    if transferencia is not None:
        c = bovespa.custo(TRANSFERENCIA, CategoriaCusto.TRANSFERENCIA, "bolsa", transferencia)
        grupo = _grupo_da_transferencia(c.valor, custos, vlo.assinado - cblc.assinado,
                                        _custo_total(bolsa))  # fmt: skip
        custos.append(c.model_copy(update={"grupo": grupo}))
    despesas = _do_resumo(limpo, "total_despesas")
    if despesas is None:  # há nota sem este total (Inter); o líquido confere a soma
        soma = sum((c.valor for c in custos if c.grupo == "despesas"), ZERO)
        despesas = Montante(valor=abs(soma), dc="D" if soma >= 0 else "C")
    liquidos = {m.group("data", "valor", "dc") for m in RE_LIQUIDO.finditer(limpo)}
    if len(liquidos) != 1:
        raise ExtracaoError("'Líquido para' com data e valor não encontrado" if not liquidos
                            else "'Líquido para' aparece com valores diferentes")  # fmt: skip
    data, valor, dc = liquidos.pop()
    sinal: DC | None = {"D": "D", "C": "C"}.get(dc)  # type: ignore[assignment]
    esperado = cblc.assinado - _custo_total(bolsa) - _custo_total(despesas)
    irrf, base = bovespa.irrf_operacoes(limpo, "posicao")
    return ResumoBovespa(
        valor_operacoes=negs["valor_operacoes"],
        compras=compras,
        vendas=vendas,
        termo=negs["operacoes_a_termo"],
        valor_liquido_operacoes=vlo,
        custos=tuple(custos),
        total_cblc=cblc,
        total_bovespa=bolsa,
        total_despesas=despesas,
        irrf=irrf,
        irrf_base=base,
        irrf_no_liquido=False,  # decidido na conciliação
        irrf_day_trade=bovespa.irrf_day_trade(limpo),
        liquido=_com_sentido(
            _debito(Montante(valor=decimal_br(valor), dc=sinal), "liquido_para"), esperado
        ),
        data_liquidacao=data_br(data),
    )


def conferir_datas(pregao: date, liquidacao: date | None) -> None:
    """A liquidação vem poucos dias depois do pregão: fora disso, uma das datas é outra."""
    if liquidacao is None or not 0 <= (liquidacao - pregao).days <= DIAS_LIQUIDACAO:
        raise ExtracaoError("a data de liquidação não combina com a data do pregão")
