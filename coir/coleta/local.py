"""As tabelas da bolsa de uma coleta local (ADR 0006), a partir das anteriores e das respostas.

Puro: lê as tabelas anteriores de uma pasta e devolve os textos novos, sem rede nem relógio (a
data vem na coleta). As tabelas de histórico (instrumentos, emissores, eventos, proventos, nomes
de pregão) só crescem: o que já estava fica, o que a bolsa deixou de listar também. As derivadas
(nome de pregão vigente -> ticker, raiz de opção, tipo do ativo) são refeitas do histórico.

Parte que não veio nesta coleta (``None``) deixa a tabela dela como estava: a coleta só de nomes
de pregão de um ano (nota com nome desconhecido) não precisa baixar o resto.
"""

from __future__ import annotations

import csv
import io
from collections.abc import Iterable, Mapping, Sequence
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from coir.coleta.gerar import (
    COLUNAS_EMISSORES,
    COLUNAS_EVENTOS,
    COLUNAS_HISTORICO,
    COLUNAS_INSTRUMENTOS,
    COLUNAS_NOMES,
    COLUNAS_PROVENTOS,
    RESPOSTA_RUIM,
    GeracaoError,
    Resumo,
    ativos,
    atualizar_instrumentos,
    data_do_cadastro,
    eventos_excluidos,
    juntar_emissores,
    juntar_eventos,
    juntar_historico,
    juntar_nomes,
    juntar_proventos,
    ler_csv,
    ler_emissores,
    ler_eventos,
    ler_historico,
    ler_instrumentos,
    ler_proventos,
    nomes_de_pregao,
    nomes_renda_fixa,
    opcoes_raiz,
    texto_csv,
    tipos,
)

ATIVOS = "ativos_b3.csv"
EMISSORES = "emissores_b3.csv"
EVENTOS = "eventos_b3.csv"
INSTRUMENTOS = "instrumentos_b3.csv"
NOMES = "nomes_pregao_b3.csv"
OPCOES = "opcoes_raiz_b3.csv"
PROVENTOS = "proventos_b3.csv"
HISTORICO = "proventos_historico_b3.csv"
TIPOS = "tipos_ativo_b3.csv"
COLUNAS = {
    ATIVOS: ("nome_pregao", "ticker"),
    EMISSORES: COLUNAS_EMISSORES,
    EVENTOS: COLUNAS_EVENTOS,
    INSTRUMENTOS: COLUNAS_INSTRUMENTOS,
    NOMES: COLUNAS_NOMES,
    OPCOES: ("raiz", "ticker"),
    PROVENTOS: COLUNAS_PROVENTOS,
    HISTORICO: COLUNAS_HISTORICO,
    TIPOS: ("ticker", "tipo", "observacao"),
}
ARQUIVOS = tuple(COLUNAS)
# só crescem: coleta nova com menos linhas que a anterior é recusada
HISTORICOS = (EMISSORES, EVENTOS, INSTRUMENTOS, NOMES, PROVENTOS, HISTORICO)
TIPO_DE_FUNDO = "B3: FUNDS"  # observação do tipo que saiu da categoria de fundos do cadastro
# refeitas do histórico a cada coleta: queda maior que esta fração é recusada (formato mudou?)
QUEDA_MAXIMA = (1, 5)  # 20%


@dataclass(frozen=True)
class ColetaLocal:
    """O que a bolsa devolveu numa coleta (bruto, para o gerador ser testável sem rede e para
    refazer as tabelas a partir das respostas guardadas)."""

    data: date
    instrumentos: bytes | None = None  # cadastro que o usuário importou (None: segue o em uso)
    empresas: Sequence[Mapping[str, object]] | None = None  # lista geral de companhias
    # a lista da última coleta, só para os nomes do cadastro importado (não conta como vista)
    companhias: Sequence[Mapping[str, object]] | None = None
    tipos_fundo: Sequence[Mapping[str, object]] | None = None  # listas gerais de fundos
    fundos: Sequence[Mapping[str, object]] = ()  # detalhe dos fundos consultados
    eventos: Mapping[str, Sequence[Mapping[str, object]]] = field(
        default_factory=dict[str, Sequence[Mapping[str, object]]]
    )  # emissor -> resposta (eventos e proventos recentes)
    historico: Mapping[str, Sequence[Mapping[str, object]]] = field(
        default_factory=dict[str, Sequence[Mapping[str, object]]]
    )  # emissor -> linhas da aba "Proventos em dinheiro"
    nomes: Sequence[Mapping[str, str]] = ()  # do COTAHIST dos anos pedidos


def _sem_tabela(colunas: Sequence[str]) -> str:
    return texto_csv(colunas, [])


def gerar_local(anterior: Path | None, coleta: ColetaLocal) -> tuple[dict[str, str], Resumo]:
    """Os textos das 9 tabelas e o resumo. ``anterior`` é a pasta em uso (None: começa do zero).
    Resposta fora do formato falha alto como GeracaoError."""
    try:
        return _gerar(anterior, coleta)
    except GeracaoError:
        raise
    except RESPOSTA_RUIM as erro:
        raise GeracaoError(f"resposta da bolsa fora do formato: {erro!r}") from erro


def _ler(anterior: Path | None, nome: str) -> list[dict[str, str]]:
    if anterior is None or not (anterior / nome).is_file():
        return []
    return ler_csv(anterior / nome)


def _texto(anterior: Path | None, nome: str) -> str:
    if anterior is None or not (anterior / nome).is_file():
        return _sem_tabela(COLUNAS[nome])
    return (anterior / nome).read_text(encoding="utf-8")


def data_em_uso(instrumentos: Sequence[Mapping[str, str]]) -> str:
    """A data do cadastro de instrumentos já na tabela ("" sem nenhum)."""
    return max((r["visto_ate"] for r in instrumentos), default="")


def _gerar(anterior: Path | None, coleta: ColetaLocal) -> tuple[dict[str, str], Resumo]:
    resumo = Resumo()
    arquivos = {nome: _texto(anterior, nome) for nome in ARQUIVOS}
    instrumentos = _ler(anterior, INSTRUMENTOS)
    # vale a data do arquivo, não a da importação; mais antigo que o em uso não volta no tempo
    if coleta.instrumentos is not None and (
        dia := data_do_cadastro(coleta.instrumentos)
    ).isoformat() >= data_em_uso(instrumentos):
        atuais, opcoes = ler_instrumentos(coleta.instrumentos)
        instrumentos = atualizar_instrumentos(instrumentos, atuais, dia, resumo)
        arquivos[INSTRUMENTOS] = texto_csv(COLUNAS_INSTRUMENTOS, instrumentos)
        arquivos[OPCOES] = texto_csv(COLUNAS[OPCOES], opcoes_raiz(opcoes, resumo))
    companhias = coleta.companhias if coleta.empresas is None else coleta.empresas
    if companhias is not None:
        arquivos[ATIVOS] = texto_csv(COLUNAS[ATIVOS], ativos(
            instrumentos, nomes_de_pregao(companhias), resumo))  # fmt: skip
    eventos = [e for emissor, resp in sorted(coleta.eventos.items())
               for e in ler_eventos(emissor, resp)]  # fmt: skip
    if eventos:
        arquivos[EVENTOS] = texto_csv(COLUNAS_EVENTOS, juntar_eventos(
            _ler(anterior, EVENTOS), eventos, resumo, eventos_excluidos()))  # fmt: skip
    proventos = [p for emissor, resp in sorted(coleta.eventos.items())
                 for p in ler_proventos(emissor, resp)]  # fmt: skip
    if proventos:
        arquivos[PROVENTOS] = texto_csv(COLUNAS_PROVENTOS, juntar_proventos(
            _ler(anterior, PROVENTOS), proventos, resumo))  # fmt: skip
    historico = [p for emissor, resp in sorted(coleta.historico.items())
                 for p in ler_historico(emissor, resp)]  # fmt: skip
    if historico:
        arquivos[HISTORICO] = texto_csv(COLUNAS_HISTORICO, juntar_historico(
            _ler(anterior, HISTORICO), historico, resumo))  # fmt: skip
    emissores = _ler(anterior, EMISSORES)
    if coleta.empresas is not None or coleta.fundos:
        emissores = juntar_emissores(emissores, ler_emissores(
            coleta.empresas or (), coleta.fundos, resumo), coleta.data, resumo)  # fmt: skip
        arquivos[EMISSORES] = texto_csv(COLUNAS_EMISSORES, emissores)
    nomes = _ler(anterior, NOMES)
    novos_nomes = [*coleta.nomes, *nomes_renda_fixa(coleta.fundos, coleta.data)]
    if novos_nomes:
        nomes = juntar_nomes(nomes, novos_nomes, resumo)
        arquivos[NOMES] = texto_csv(COLUNAS_NOMES, nomes)
    # o tipo do fundo vem da lista geral (todos os fundos, sem CNPJ) e do histórico de emissores
    tipo_emissor = {e["emissor"]: e["tipo"] for e in emissores}
    for f in coleta.tipos_fundo or ():
        tipo_emissor[str(f.get("acronym") or "")] = str(f.get("typeName") or "")
    if coleta.instrumentos is not None or novos_nomes or coleta.tipos_fundo is not None:
        linhas = tipos(instrumentos, nomes,
                       [{"emissor": e, "tipo": t} for e, t in tipo_emissor.items()])  # fmt: skip
        if coleta.tipos_fundo is None:  # sem a lista oficial, o tipo do fundo já sabido fica
            linhas = _com_tipos_de_fundo(linhas, _ler(anterior, TIPOS))
        arquivos[TIPOS] = texto_csv(COLUNAS[TIPOS], linhas)
    return arquivos, resumo


def _com_tipos_de_fundo(
    novas: list[dict[str, str]], anteriores: list[dict[str, str]]
) -> list[dict[str, str]]:
    """O tipo que a lista oficial deu ao fundo decide a alíquota, e o nome abreviado do cadastro
    pode dizer outra coisa: vale o anterior até a lista voltar."""
    fundos = {r["ticker"]: r for r in anteriores if r["observacao"] == TIPO_DE_FUNDO}
    saida = [fundos.pop(r["ticker"], r) for r in novas]
    return saida + list(fundos.values())


def contar(texto: str) -> int:
    """Linhas de dados de um CSV (sem o cabeçalho)."""
    return max(0, len(list(csv.reader(io.StringIO(texto)))) - 1)


def recusas(anteriores: Mapping[str, str], novos: Mapping[str, str]) -> list[str]:
    """Por que a coleta nova não pode substituir a em uso (vazio: pode). Coluna faltando, tabela
    de histórico que encolheu, tabela derivada que caiu mais de 20% de uma vez."""
    motivos: list[str] = []
    for nome, colunas in COLUNAS.items():
        texto = novos.get(nome)
        if texto is None:
            motivos.append(f"{nome}: ausente")
            continue
        cabecalho = next(csv.reader(io.StringIO(texto)), [])
        if tuple(cabecalho) != tuple(colunas):
            motivos.append(f"{nome}: colunas fora do esperado")
            continue
        antes, depois = contar(anteriores.get(nome, "")), contar(texto)
        if nome in HISTORICOS and depois < antes:
            motivos.append(f"{nome}: {antes} linhas antes, {depois} agora")
        elif nome not in HISTORICOS and depois * QUEDA_MAXIMA[1] < antes * (
                QUEDA_MAXIMA[1] - QUEDA_MAXIMA[0]):  # fmt: skip
            motivos.append(f"{nome}: caiu de {antes} para {depois} linhas")
    return motivos


def linhas_de(texto: str) -> Iterable[dict[str, str]]:
    return csv.DictReader(io.StringIO(texto))
