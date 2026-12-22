"""Consultas às páginas públicas da bolsa, só com a biblioteca padrão (ADR 0006).

Roda no computador do usuário. As listas gerais (companhias, fundos de cada tipo) são iguais para
todo mundo; as consultas por emissor (eventos, proventos, detalhe do
fundo) levam só o código de 4 letras da companhia ou do fundo, ou o nome de pregão dela. Nenhuma
consulta leva CPF, conta, quantidade ou valor da carteira.

O cadastro de instrumentos não é pedido daqui: a bolsa recusa o pedido automático. O usuário baixa o
arquivo pelo navegador e importa (``coir.servicos.coleta_b3.importar_cadastro``).

Quem baixa é ``obter`` (injetável: os testes passam respostas gravadas, sem rede). Resposta fora do
formato falha alto como ``ColetaError``; a consulta por emissor que não vem depois das novas
tentativas vai para a lista de falhas (fica para a próxima coleta), e ``MAX_FALHAS_SEGUIDAS``
seguidas param aquela fonte (a bolsa fora do ar). Recusa (HTTP 4xx) não é repetida nem contornada:
sai na hora como ``BolsaRecusouError``.
"""

from __future__ import annotations

import base64
import http.client
import json
import time
import urllib.error
import urllib.request
from collections.abc import Callable, Collection, Iterable, Mapping
from typing import Any, cast

from coir.coleta.gerar import (
    RESPOSTA_RUIM,
    GeracaoError,
    Resumo,
    ler_emissores,
    ler_eventos,
    ler_historico,
    ler_proventos,
)

AGENTE = "COIR (tabelas publicas da bolsa; coir.com.br)"
B3_EMPRESAS = "https://sistemaswebb3-listados.b3.com.br/listedCompaniesProxy/CompanyCall"
B3_FUNDOS = "https://sistemaswebb3-listados.b3.com.br/fundsListedProxy/Search"
B3_COTAHIST = "https://bvmf.bmfbovespa.com.br/InstDados/SerHist/COTAHIST_A{ano}.ZIP"
# viram ativo; o FIDC por último: o Fiagro em forma de FIDC já veio na lista de Fiagro
TIPOS_FUNDO = ("FII", "FIAGRO", "ETF", "ETF-RF", "ETF-FII", "FI-INFRA", "FIP", "FIDC")
# do FIP, só o de infraestrutura tem alíquota zero (Lei 11.478/2007 art. 2º); o comum paga 15%
# como ganho líquido (IN RFB 1.585/2015 art. 32 §1º I a) e fica com o tipo FIP
FIP_ALIQUOTA_ZERO = {"FIP IE": "FIP-IE", "FIP PD&I": "FIP-PDI", "FIP PDI": "FIP-PDI"}
# ETF de renda fixa não está no COTAHIST: o nome impresso na nota só sai do detalhe do fundo. Nota
# com nome desconhecido pede o detalhe de todos eles; fora isso, só o dos que o usuário tem
RENDA_FIXA = "ETF-RF"
# a bolsa fora do ar: para em vez de insistir em cada emissor (cada falha já são três esperas)
MAX_FALHAS_SEGUIDAS = 3
SEM_RECUSA = (404, 408)  # dos 4xx, os que não são a bolsa negando o pedido: arquivo ausente, demora
ESPERA = 30  # segundos sem chegar nada (não o download todo): importar notas espera a coleta
Baixar = Callable[[str], bytes]


class ColetaError(GeracaoError):
    """A coleta não pôde terminar (sem internet, bolsa fora do ar, resposta fora do formato)."""


class BolsaRecusouError(ColetaError):
    """A bolsa negou o pedido (bloqueio, limite, mudança de regra): não se insiste."""


def baixar(
    url: str, tentativas: int = 3, pausa: float = 2.0, conferir: Callable[[], None] | None = None
) -> bytes:
    """GET com timeout e novas tentativas curtas (a bolsa às vezes devolve 5xx). Pedido negado não
    é repetido. ``conferir`` roda antes de cada tentativa e interrompe com uma exceção."""
    erro: Exception | None = None
    for n in range(tentativas):
        if conferir is not None:
            conferir()
        try:
            pedido = urllib.request.Request(url, headers={"User-Agent": AGENTE})
            with urllib.request.urlopen(pedido, timeout=ESPERA) as resposta:
                return cast(bytes, resposta.read())
        except (OSError, http.client.HTTPException) as e:  # rede, SSL, download cortado no meio
            if (isinstance(e, urllib.error.HTTPError) and 400 <= e.code < 500
                    and e.code not in SEM_RECUSA):  # fmt: skip
                raise BolsaRecusouError(f"a bolsa recusou o pedido (HTTP {e.code})") from e
            erro = e
            time.sleep(pausa * (n + 1))
    raise ColetaError(f"falha ao baixar {url.split('?')[0]}: {erro}")


def _b64(consulta: Mapping[str, object]) -> str:
    return base64.b64encode(json.dumps(consulta).encode()).decode()


def _json(bruto: bytes, origem: str) -> Any:
    try:
        return json.loads(bruto)
    except (json.JSONDecodeError, UnicodeDecodeError) as erro:
        raise ColetaError(f"{origem}: resposta não é JSON") from erro


def _paginas(url: str, consulta: Mapping[str, object], origem: str, obter: Baixar,
             por_pagina: int = 120) -> list[Mapping[str, object]]:  # fmt: skip
    """Todas as páginas de uma lista geral; qualquer página fora do formato falha alto."""
    saida: list[Mapping[str, object]] = []
    pagina, total = 1, 1
    while pagina <= total:
        resposta = _json(obter(url + _b64({**consulta, "pageNumber": pagina,
                                           "pageSize": por_pagina})), origem)  # fmt: skip
        try:
            total = int(resposta["page"]["totalPages"] or 0)
            saida += list(resposta["results"] or [])
        except (KeyError, TypeError, ValueError) as erro:
            raise ColetaError(f"{origem}: resposta fora do formato ({erro!r})") from erro
        pagina += 1
    return saida


def empresas(obter: Baixar = baixar) -> list[Mapping[str, object]]:
    """Todas as companhias (nome de pregão e CNPJ por código de emissor)."""
    lista = _paginas(f"{B3_EMPRESAS}/GetInitialCompanies/", {"language": "pt-br"}, "empresas",
                     obter)  # fmt: skip
    if not lista:
        raise ColetaError("empresas: lista vazia")
    return lista


def tipos_de_fundo(obter: Baixar = baixar) -> list[Mapping[str, object]]:
    """Os fundos listados de cada tipo (sigla, id e tipo; sem o CNPJ, que só o detalhe traz). O
    FIP vem com o tipo da bolsa ("FIP IE"): o de alíquota zero fica como FIP-IE ou FIP-PDI e os
    demais como FIP. Fundo que já veio numa lista anterior (o Fiagro em forma de FIDC) não entra
    de novo como FIP ou FIDC."""
    saida: list[Mapping[str, object]] = []
    vistos: set[str] = set()
    for tipo in TIPOS_FUNDO:
        lista = _paginas(f"{B3_FUNDOS}/GetListFunds/", {"language": "pt-br", "typeFund": tipo},
                         f"fundos {tipo}", obter)  # fmt: skip
        for f in lista:
            sigla = str(f.get("acronym") or "").strip()
            rotulo = tipo
            if tipo == "FIP":
                rotulo = FIP_ALIQUOTA_ZERO.get(str(f.get("typeName") or "").strip(), "FIP")
            if not sigla or (rotulo in ("FIP", "FIDC") and sigla in vistos):
                continue
            vistos.add(sigla)
            saida.append({"acronym": sigla, "id": f.get("id"), "typeName": rotulo,
                          "typeFund": tipo, "fundName": f.get("fundName")})  # fmt: skip
    if not saida:
        raise ColetaError("fundos: listas vazias")
    return saida


class Consultas:
    """Consultas por emissor com novas tentativas e o limite de falhas seguidas. ``pausa`` entre
    consultas (a bolsa limita quem consulta rápido demais)."""

    def __init__(self, obter: Baixar = baixar, pausa: float = 0.2, tentativas: int = 2,
                 esperar: Callable[[float], None] | None = None) -> None:  # fmt: skip
        self.obter, self.pausa, self.tentativas = obter, pausa, tentativas
        self.esperar = esperar or time.sleep
        # por tipo de consulta: a que responde não esconde a outra que está fora
        self.seguidas: dict[str, int] = {}

    def _consultar(self, url: str, origem: str) -> Any:
        """JSON com novas tentativas (resposta vazia acontece); None se não veio. A rede já foi
        tentada de novo em ``baixar``: aqui só se repete a resposta ilegível."""
        for n in range(self.tentativas):
            try:
                bruto = self.obter(url)
            except BolsaRecusouError:
                raise
            except ColetaError:
                self.esperar(self.pausa)
                return None
            try:
                resposta = _json(bruto, origem)
            except ColetaError:
                self.esperar(self.pausa * 10 * (n + 1))
                continue
            self.esperar(self.pausa)
            return resposta
        return None

    def _resultado(self, ok: bool, origem: str) -> None:
        tipo = origem.split()[0]  # "eventos de PETR" -> eventos
        if ok:
            self.seguidas[tipo] = 0
            return
        self.seguidas[tipo] = self.seguidas.get(tipo, 0) + 1
        if self.seguidas[tipo] >= MAX_FALHAS_SEGUIDAS:
            raise ColetaError(f"a bolsa não respondeu {MAX_FALHAS_SEGUIDAS} consultas seguidas "
                              f"(a última: {origem}): coleta interrompida")  # fmt: skip

    def eventos(self, emissor: str) -> list[Mapping[str, object]] | None:
        """Eventos em ações, subscrições e proventos em dinheiro recentes de uma companhia
        (lista vazia: a companhia não tem nada; None: a bolsa não respondeu)."""
        url = f"{B3_EMPRESAS}/GetListedSupplementCompany/" + _b64(
            {"issuingCompany": emissor, "language": "pt-br"})  # fmt: skip
        resposta = self._consultar(url, f"eventos de {emissor}")
        ok = isinstance(resposta, list) and _legivel(
            lambda: (ler_eventos(emissor, resposta), ler_proventos(emissor, resposta)))  # fmt: skip
        self._resultado(ok, f"eventos de {emissor}")
        return cast(list[Mapping[str, object]], resposta) if ok else None

    def historico(self, emissor: str, nome: str, por_pagina: int = 120,
                  ) -> list[Mapping[str, object]] | None:  # fmt: skip
        """Aba "Proventos em dinheiro" de uma companhia pelo nome de pregão, todas as páginas: o
        histórico que a consulta de eventos não traz (lá, só os últimos meses)."""
        linhas: list[Mapping[str, object]] = []
        pagina, total = 1, 1
        while pagina <= total:
            consulta = {"language": "pt-br", "pageNumber": pagina, "pageSize": por_pagina,
                        "tradingName": nome}  # fmt: skip
            resposta = self._consultar(f"{B3_EMPRESAS}/GetListedCashDividends/{_b64(consulta)}",
                                       f"proventos de {emissor}")  # fmt: skip
            try:
                total = int(resposta["page"]["totalPages"] or 0)
                linhas += list(resposta["results"] or [])
            except (KeyError, TypeError, ValueError):
                self._resultado(False, f"proventos de {emissor}")
                return None
            pagina += 1
        ok = _legivel(lambda: ler_historico(emissor, linhas))
        self._resultado(ok, f"proventos de {emissor}")
        return linhas if ok else None

    def fundo(self, lista: Mapping[str, object]) -> Mapping[str, object] | None:
        """Detalhe de um fundo da lista (CNPJ, nome e código de negociação)."""
        sigla = str(lista.get("acronym") or "")
        consulta = {"language": "pt-br", "idFNET": str(lista.get("id")), "idCEM": sigla,
                    "typeFund": lista.get("typeFund")}  # fmt: skip
        detalhe = self._consultar(f"{B3_FUNDOS}/GetDetailFund/{_b64(consulta)}", f"fundo {sigla}")
        d = cast(Mapping[str, object], detalhe if isinstance(detalhe, dict) else {})
        fundo = {"acronym": sigla, "cnpj": d.get("cnpj"), "typeName": lista.get("typeName"),
                 "fundName": lista.get("fundName"), "tradingName": d.get("tradingName"),
                 "tradingCode": d.get("tradingCode")}  # fmt: skip
        ok = bool(d) and _legivel(lambda: ler_emissores((), [fundo], Resumo()))
        self._resultado(ok, f"fundo {sigla}")
        return fundo if ok else None


def _legivel(ler: Callable[[], object]) -> bool:
    """A resposta serve ao gerador? A que não serve conta como não respondida: guardada, ela
    impediria as tabelas de todos os outros emissores."""
    try:
        ler()
    except (GeracaoError, *RESPOSTA_RUIM):
        return False
    return True


def fundos_a_detalhar(lista: Iterable[Mapping[str, object]], emissores: Collection[str],
                      renda_fixa: bool = False) -> list[Mapping[str, object]]:  # fmt: skip
    """Da lista geral, os fundos que pedem o detalhe: os do usuário e, com ``renda_fixa`` (nome
    desconhecido numa nota), todos os ETFs de renda fixa."""
    return [f for f in lista if f.get("acronym") in emissores
            or (renda_fixa and f.get("typeName") == RENDA_FIXA)]  # fmt: skip


def cotahist(ano: int, obter: Baixar = baixar) -> bytes:
    """Arquivo anual de cotações (zip de uns 60 a 90 MB): os nomes de pregão daquele ano."""
    return obter(B3_COTAHIST.format(ano=ano))
