"""Esqueleto das linhas de uma nota: o que vai ao suporte quando o COIR não lê a nota.

A segurança vem de só manter o que está numa lista permitida, nunca de procurar e apagar o que é
pessoal: todo dígito vira ``9`` e toda palavra fora do vocabulário do formulário SINACOR vira
``x``. Pontuação e espaços ficam, para o suporte ver a forma da linha ("99/99/9999", "9.999,99 C").

O vocabulário tem duas listas (``esqueleto.yaml``): as palavras da linha de negócio (C/V, VISTA,
OPCAO...), que ficam em qualquer linha, e as do formulário (rótulos de ``rotulos.yaml``, títulos de
quadro, legenda), que só ficam numa linha em que todas as palavras são do vocabulário. Na linha do
nome do cliente, que tem palavras de fora, um sobrenome que seja palavra de rótulo vira x junto.

Este módulo não usa ``coir.parsing.anonimizar``: aquele troca os dados pessoais que acha, e aqui
nada é procurado.
"""

import re
import unicodedata
from collections.abc import Iterable
from functools import cache
from importlib import resources

import yaml

from coir.erros import ConfiguracaoError
from coir.parsing import rotulos

MASCARA_PALAVRA = "x"
RE_PALAVRA = re.compile(r"[^\W\d_]+")
RE_DIGITO = re.compile(r"\d")
# sintaxe das formas de rotulos.yaml: os colchetes, a barra das alternativas e o "*" de prefixo
RE_SINTAXE = re.compile(r"[\[\]|]")
# linha de negócio: Bovespa ("1-BOVESPA C VISTA ...", "B3 RV LISTADOC VISTA ...") ou BM&F
# ("C WINZ23 ..."); a praça pode vir em caixa mista ("1-Bovespa")
RE_LINHA_NEGOCIO = re.compile(
    r"^\s*(?:(?i:(?:\d-)?bovespa\b|b3\s*rv\s*listado)|[CV]\s+[A-Z0-9]{3,}\b)"
)


def normal(palavra: str) -> str:
    """Forma de comparação: sem acento, sem caixa."""
    return unicodedata.normalize("NFKD", palavra).encode("ascii", "ignore").decode().casefold()


@cache
def _yaml() -> dict[str, frozenset[str]]:
    arquivo = resources.files("coir.parsing").joinpath("esqueleto.yaml")
    dados: object = yaml.safe_load(arquivo.read_text(encoding="utf-8"))
    if not isinstance(dados, dict) or set(dados) != {"negocios", "formulario"}:  # pyright: ignore[reportUnknownArgumentType]
        raise ConfiguracaoError("esqueleto.yaml: esperadas as listas negocios e formulario")
    saida: dict[str, frozenset[str]] = {}
    for chave, lista in dados.items():  # pyright: ignore[reportUnknownVariableType]
        if not isinstance(lista, list) or not all(
            isinstance(p, str) and RE_PALAVRA.fullmatch(p)
            for p in lista  # pyright: ignore[reportUnknownVariableType]
        ):
            raise ConfiguracaoError(f"esqueleto.yaml: {chave!r} precisa de palavras soltas")
        saida[str(chave)] = frozenset(normal(str(p)) for p in lista)  # pyright: ignore[reportUnknownArgumentType]
    return saida


@cache
def _dos_rotulos() -> tuple[frozenset[str], tuple[str, ...]]:
    """Palavras das formas de rotulos.yaml, e os começos de palavra ("opera*") à parte."""
    inteiras: set[str] = set()
    prefixos: set[str] = set()
    for chave in rotulos.chaves():
        for forma in rotulos.formas(chave):
            for token in RE_SINTAXE.sub(" ", forma).split():
                alvo = prefixos if token.endswith("*") else inteiras
                alvo.update(normal(p) for p in RE_PALAVRA.findall(token))
    return frozenset(inteiras), tuple(sorted(prefixos))


def de_negocio() -> frozenset[str]:
    return _yaml()["negocios"]


def do_formulario() -> frozenset[str]:
    return _yaml()["formulario"] | _dos_rotulos()[0]


def _no_formulario(palavra: str) -> bool:
    n = normal(palavra)
    return n in do_formulario() or any(n.startswith(p) for p in _dos_rotulos()[1])


def _de_negocio(linha: str, m: re.Match[str]) -> bool:
    palavra = m.group(0)
    seguinte = linha[m.end() : m.end() + 1]
    if palavra == "R" and seguinte == "$":  # "R$"
        return True
    if palavra == "B" and seguinte.isdigit():  # "B3"
        return True
    return normal(palavra) in de_negocio()


def mascarar(linha: str) -> str:
    """A linha com os dígitos trocados por 9 e as palavras fora do vocabulário por x. As palavras
    de negócio só valem soltas na linha de negócio; fora dela ("Bela Vista" num endereço) contam
    como as do formulário."""
    negocio = RE_LINHA_NEGOCIO.match(linha) is not None
    trechos = [
        (m, negocio and _de_negocio(linha, m),
         _no_formulario(m.group(0)) or _de_negocio(linha, m))
        for m in RE_PALAVRA.finditer(linha)
    ]  # fmt: skip
    # uma palavra de fora (ou um e-mail) e a linha deixa de ser só formulário
    so_formulario = "@" not in linha and all(negocio or formulario
                                             for _, negocio, formulario in trechos)  # fmt: skip
    pedacos: list[str] = []
    fim = 0
    for m, negocio, formulario in trechos:
        pedacos.append(linha[fim : m.start()])
        email = "@" in _trecho_sem_espaco(linha, m)
        fica = not email and (negocio or (formulario and so_formulario))
        pedacos.append(m.group(0) if fica else MASCARA_PALAVRA)
        fim = m.end()
    pedacos.append(linha[fim:])
    return RE_DIGITO.sub("9", "".join(pedacos))


def _trecho_sem_espaco(linha: str, m: re.Match[str]) -> str:
    """O pedaço da linha entre espaços que contém a palavra (para achar um e-mail)."""
    inicio = linha.rfind(" ", 0, m.start()) + 1
    fim = linha.find(" ", m.end())
    return linha[inicio : fim if fim >= 0 else len(linha)]


def mascarar_linhas(linhas: Iterable[str]) -> list[str]:
    return [mascarar(x) for x in linhas]


def palavras_mantidas(texto: str) -> set[str]:
    """As palavras que sobraram num texto já mascarado (para a conferência final)."""
    return {normal(p) for p in RE_PALAVRA.findall(texto) if p != MASCARA_PALAVRA}
