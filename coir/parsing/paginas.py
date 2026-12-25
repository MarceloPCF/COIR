"""Perfis de corretora (profiles/*.yaml) e classificação de cada página do PDF.

Um PDF pode ter várias notas e misturar Bovespa e BM&F; por isso corretora e segmento são decididos
por página, pelas âncoras do perfil (razão social, CNPJ) e pelo cabeçalho de colunas dos negócios.
Sem âncora (a corretora mudou o nome impresso, como a Clear em 2026), vale o código da corretora
na B3, impresso antes da conta do cliente ("3-5 000000" na XP, "85-0 ..." na BTG). Corretora que
nenhum perfil cobre é tentada pelos layouts padrão (`pagina_generica`), e a conciliação decide.
"""

import logging
import re
from collections.abc import Iterable, Mapping
from dataclasses import dataclass
from enum import StrEnum
from functools import cache
from importlib import resources
from typing import Literal

import yaml
from pydantic import BaseModel, ConfigDict, ValidationError

from coir.domain.nota import Segmento
from coir.erros import ExtracaoError
from coir.parsing import rotulos
from coir.parsing.numeros import compactar

_log = logging.getLogger(__name__)

Gramatica = Literal["agora", "xp", "btg", "b3rv", "bb", "inter", "posicao"]
# opção flexível (BTG): "Mercadoria:" e depois a modalidade, ex.: "FCA - Com Garantia"
# código da corretora na B3 e dígito antes da conta do cliente, como em bovespa.RE_CONTA; no layout
# b3rv a conta também tem dígito e o assessor vem depois: "308 - 9 123456 - 7 1"
RE_CODIGO_CORRETORA = re.compile(
    r"^\s*(?P<codigo>\d{1,4})[ \t]*-[ \t]*\d[ \t]+\d+(?:[ \t]*-[ \t]*\d(?:[ \t]+\d+)?)?\s*$",
    re.MULTILINE,
)
# o código no próprio rótulo, sem a conta ("Número da Corretora 88-4 Cliente", na CM Capital): só
# para dizer na mensagem qual código a nota traz; quem identifica a corretora é RE_CODIGO_CORRETORA
RE_CODIGO_NO_ROTULO = re.compile(
    r"N.?mero\s*da\s*Corretora[ \t]+(?P<codigo>\d{1,4})-\d\b", re.IGNORECASE
)
RE_OPCAO_FLEXIVEL = re.compile(r"^\s*F[A-Z]{2}\s*-\s*(?:Com|Sem)\s+Garantia", re.MULTILINE)
# Nota de Negociação de Títulos Públicos (Tesouro Direto), de qualquer corretora: fora do escopo
TESOURO_DIRETO = (
    "nota de Tesouro Direto (títulos públicos): fora do escopo do COIR; não é preciso importar"
)
RE_CNPJ = re.compile(r"\b\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2}\b")
# layouts pela ordem do texto; depois deles, a corretora sem perfil é lida pela posição ("posicao")
GRAMATICAS_PADRAO: tuple[Gramatica, ...] = ("xp", "btg", "agora")  # layouts de nota que o COIR lê
PREFIXO_GENERICO = "CORRETORA "  # nome da corretora sem perfil (``nome_generico``)
OUTRA = "OUTRA"  # escolha do usuário: a corretora não é nenhuma das que o COIR conhece


class CorretoraDesconhecida(ExtracaoError):
    """Nenhum perfil cobre a página: nem o nome, nem o CNPJ, nem o código da B3."""


class Perfil(BaseModel):
    model_config = ConfigDict(frozen=True, extra="forbid")

    corretora: str
    prioridade: int
    ancoras: tuple[str, ...]
    gramaticas: dict[Segmento, Gramatica]
    codigos: tuple[str, ...] = ()  # código da corretora na B3 (sem o dígito)


class TipoPagina(StrEnum):
    NOTA = "nota"
    OPCAO_FLEXIVEL = "opcao_flexivel"  # fora do escopo da v3.0: avisada, nunca ignorada calada


@dataclass(frozen=True)
class Pagina:
    perfil: Perfil
    segmento: Segmento
    gramatica: Gramatica
    tipo: TipoPagina


@cache
def _carregar() -> tuple[tuple[Perfil, ...], tuple[str, ...]]:
    """Perfis válidos e os nomes dos arquivos que não validaram. Um perfil com erro não derruba
    os outros: ele fica de fora e o motivo aparece só nas notas que ele deveria reconhecer."""
    pasta = resources.files("coir.parsing").joinpath("profiles")
    perfis: list[Perfil] = []
    falhas: list[str] = []
    for arquivo in sorted(pasta.iterdir(), key=lambda a: a.name):
        if not arquivo.name.endswith(".yaml"):
            continue
        try:
            perfis.append(
                Perfil.model_validate(yaml.safe_load(arquivo.read_text(encoding="utf-8")))
            )
        except (ValidationError, yaml.YAMLError) as erro:
            falhas.append(arquivo.name)
            _log.error("perfil ignorado: %s (%s)", arquivo.name, erro.__class__.__name__)
    return tuple(sorted(perfis, key=lambda p: (p.prioridade, p.corretora))), tuple(falhas)


def carregar_perfis() -> tuple[Perfil, ...]:
    return _carregar()[0]


def perfis_com_erro() -> tuple[str, ...]:
    return _carregar()[1]


def tesouro_direto(texto: str) -> bool:
    """A página é da "Nota de Negociação de Títulos Públicos" (Tesouro Direto): o título ou, se
    ele vier partido, "títulos públicos" com um campo próprio dela ("Valor do título", "Tx Agente
    Custódia"). A nota de ações só fala em "títulos públ." no resumo, abreviado."""
    c = compactar(texto)
    if "notadenegociacaodetitulospublicos" in c:
        return True
    return "titulospublicos" in c and ("valordotitulo" in c or "txagentecustodia" in c)


def codigos(texto: str) -> list[str]:
    """Códigos da B3 impressos na página, ao lado da conta ou no rótulo."""
    return sorted(
        {m["codigo"] for m in RE_CODIGO_CORRETORA.finditer(texto)}
        | {m["codigo"] for m in RE_CODIGO_NO_ROTULO.finditer(texto)}
    )


def _pelo_codigo(texto: str, perfis: tuple[Perfil, ...]) -> Perfil:
    """Segunda tentativa, sem nome nem CNPJ conhecidos: o código da corretora na B3."""
    na_conta = {m["codigo"] for m in RE_CODIGO_CORRETORA.finditer(texto)}
    achados = [p for p in perfis if na_conta & set(p.codigos)]
    if len({p.corretora for p in achados}) == 1:
        return achados[0]
    impresso = ", ".join(codigos(texto))
    impresso = f" (código {impresso} na B3)" if impresso else ""
    raise CorretoraDesconhecida(
        f"corretora não identificada{impresso}: nem o nome, nem o CNPJ, nem o código da B3 "
        "batem com uma corretora conhecida. Mande a nota pela tela Suporte"
    )


def pela_ancora(texto: str, perfis: tuple[Perfil, ...] | None = None) -> Perfil | None:
    """O perfil cuja âncora (nome ou CNPJ) está impressa na página."""
    compacto = compactar(texto)
    todos = perfis or carregar_perfis()
    return next((p for p in todos if any(compactar(a) in compacto for a in p.ancoras)), None)


def perfil_da_pagina(
    texto: str,
    perfis: tuple[Perfil, ...] | None = None,
    escolhas: Mapping[str, str] | None = None,
    do_pdf: str | None = None,
) -> Perfil:
    """``escolhas``: a corretora que o usuário disse ser a da página sem âncora (ver
    ``escolhido``); ``OUTRA`` deixa a página para os layouts padrão."""
    todos = perfis or carregar_perfis()
    perfil = pela_ancora(texto, todos)
    if perfil is None:
        achado = escolhido(texto, todos, escolhas or {}, do_pdf)
        if achado is not None:
            return achado[1]
        try:
            perfil = _pelo_codigo(texto, todos)
        except CorretoraDesconhecida as erro:
            com_erro = perfis_com_erro() if perfis is None else ()
            if com_erro:
                raise CorretoraDesconhecida(
                    f"{erro}. Atenção: perfil com erro, ignorado: {', '.join(com_erro)}; se a "
                    "nota for dessa corretora, reinstale o COIR (baixe o zip de novo)"
                ) from erro
            raise
    return perfil


def classificar(
    texto: str,
    perfis: tuple[Perfil, ...] | None = None,
    escolhas: Mapping[str, str] | None = None,
    do_pdf: str | None = None,
) -> Pagina:
    return _pagina(texto, perfil_da_pagina(texto, perfis, escolhas, do_pdf))


def chave_corretora(textos: Iterable[str]) -> str | None:
    """A chave com que a escolha da corretora fica guardada, pelo mesmo critério de
    ``nome_generico``: o código da B3 (``codigo:308``) ou, sem um código único, o CNPJ
    (``cnpj:<14 dígitos>``). Sem um único dos dois, None: não há como guardar a escolha."""
    paginas = list(textos)
    achados = {c for t in paginas for c in codigos(t)}
    if len(achados) == 1:
        return f"codigo:{achados.pop()}"
    cnpjs = {re.sub(r"\D", "", m.group(0)) for t in paginas for m in RE_CNPJ.finditer(t)}
    return f"cnpj:{cnpjs.pop()}" if len(cnpjs) == 1 else None


def escolhido(
    texto: str,
    perfis: tuple[Perfil, ...],
    escolhas: Mapping[str, str],
    do_pdf: str | None = None,
) -> tuple[str, Perfil] | None:
    """A chave e o perfil da corretora que o usuário escolheu para a página: pela chave da
    própria folha ou, sem escolha para ela, pela do PDF inteiro (``do_pdf``: o código da B3
    costuma vir só na folha com a conta). None: nenhuma escolha de corretora conhecida."""
    for chave in (chave_corretora([texto]), do_pdf):
        nome = escolhas.get(chave) if chave is not None else None
        perfil = next((p for p in perfis if p.corretora == nome), None)
        if chave is not None and perfil is not None:
            return chave, perfil
    return None


def nome_generico(textos: Iterable[str]) -> str | None:
    """Nome da corretora sem perfil nestas páginas: pelo código da B3 ou, sem ele, pelo CNPJ. Sem
    um único código nem um único CNPJ, None: corretoras diferentes não podem virar a mesma conta.

    Quando a corretora ganha perfil, as notas gravadas com este nome continuam com ele; a mesma
    nota lida de novo pelo perfil não entra em dobro: ``coir.servicos.repetidas`` a compara com
    as gravadas com nome que começa por ``PREFIXO_GENERICO``."""
    chave = chave_corretora(textos)
    return nome_da_chave(chave) if chave is not None else None


def nome_da_chave(chave: str) -> str:
    """O nome com que as notas da corretora sem perfil são gravadas: "CORRETORA 308" pelo código
    da B3, "CORRETORA CNPJ <dígitos>" pelo CNPJ (sempre com ``PREFIXO_GENERICO``)."""
    tipo, _, valor = chave.partition(":")
    return f"{PREFIXO_GENERICO}{valor}" if tipo == "codigo" else f"{PREFIXO_GENERICO}CNPJ {valor}"


def pagina_generica(texto: str, gramatica: Gramatica, nome: str) -> Pagina:
    """A página de uma corretora que nenhum perfil cobre, lida por um dos layouts padrão."""
    segmentos: dict[Segmento, Gramatica] = {Segmento.BOVESPA: gramatica}
    if gramatica != "agora":  # o layout da Ágora é só Bovespa
        segmentos[Segmento.BMF] = gramatica
    perfil = Perfil(corretora=nome, prioridade=0, ancoras=(), gramaticas=segmentos)
    return _pagina(texto, perfil)


def layout_b3rv(texto: str) -> bool:
    """Rótulos "Nr. Nota Data pregão" numa linha só, sem "Folha" entre eles: o layout em que os
    negócios começam por "B3 RV LISTADO" e o resumo vem em blocos. Vale para qualquer corretora."""
    return any(
        rotulos.linha_inteira(linha, "numero_nota", "data_pregao") for linha in texto.splitlines()
    )


def _pagina(texto: str, perfil: Perfil) -> Pagina:
    flexivel = "Mercadoria:" in texto and RE_OPCAO_FLEXIVEL.search(texto)
    tipo = TipoPagina.OPCAO_FLEXIVEL if flexivel else TipoPagina.NOTA
    bmf = rotulos.regex("cv_mercadoria", colado=True).search(texto)  # âncora: mesmo colado
    segmento = Segmento.BMF if bmf else Segmento.BOVESPA
    gramatica: Gramatica | None = perfil.gramaticas.get(segmento)
    if segmento is Segmento.BOVESPA and gramatica != "posicao" and layout_b3rv(texto):
        gramatica = "b3rv"
    if gramatica is None:
        raise ExtracaoError(f"{perfil.corretora}: perfil sem gramática para {segmento.value}")
    return Pagina(perfil, segmento, gramatica, tipo)
