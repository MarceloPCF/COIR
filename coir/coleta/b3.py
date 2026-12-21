"""Consultas às páginas públicas da bolsa, só com a biblioteca padrão (ADR 0006).

Roda no computador do usuário. As listas gerais (cadastro de instrumentos, companhias, fundos de
cada tipo) são iguais para todo mundo; as consultas por emissor (eventos, proventos, detalhe do
fundo) levam só o código de 4 letras da companhia ou do fundo, ou o nome de pregão dela. Nenhuma
consulta leva CPF, conta, quantidade ou valor da carteira.

Quem baixa é ``obter`` (injetável: os testes passam respostas gravadas, sem rede). Resposta fora do
formato falha alto como ``ColetaError``; a consulta por emissor que não vem depois das novas
tentativas vai para a lista de falhas (fica para a próxima coleta), e ``MAX_FALHAS_SEGUIDAS``
seguidas abortam a coleta (a bolsa fora do ar).
"""

from __future__ import annotations

import base64
import http.client
import json
import time
import urllib.error
import urllib.request
from collections.abc import Callable, Collection, Iterable, Mapping
from datetime import date, timedelta
from typing import Any, cast

from coir.coleta.gerar import GeracaoError

AGENTE = "COIR (tabelas publicas da bolsa; coir.com.br)"
B3_ARQUIVOS = "https://arquivos.b3.com.br/api/download"
B3_EMPRESAS = "https://sistemaswebb3-listados.b3.com.br/listedCompaniesProxy/CompanyCall"
B3_FUNDOS = "https://sistemaswebb3-listados.b3.com.br/fundsListedProxy/Search"
B3_COTAHIST = "https://bvmf.bmfbovespa.com.br/InstDados/SerHist/COTAHIST_A{ano}.ZIP"
# viram ativo; o FIDC por último: o Fiagro em forma de FIDC já veio na lista de Fiagro
TIPOS_FUNDO = ("FII", "FIAGRO", "ETF", "ETF-RF", "ETF-FII", "FI-INFRA", "FIP", "FIDC")
# do FIP, só o de infraestrutura tem alíquota zero (Lei 11.478/2007 art. 2º); o comum paga 15%
# como ganho líquido (IN RFB 1.585/2015 art. 32 §1º I a) e fica com o tipo FIP
FIP_ALIQUOTA_ZERO = {"FIP IE": "FIP-IE", "FIP PD&I": "FIP-PDI", "FIP PDI": "FIP-PDI"}
# ETF de renda fixa não está no COTAHIST: o nome impresso na nota só sai do detalhe do fundo, e o
# detalhe de todos eles vem em toda coleta (são poucos)
DETALHE_SEMPRE = ("ETF-RF",)
MAX_FALHAS_SEGUIDAS = 20  # a bolsa fora do ar: aborta em vez de insistir em cada emissor
Baixar = Callable[[str], bytes]


class ColetaError(GeracaoError):
    """A coleta não pôde terminar (sem internet, bolsa fora do ar, resposta fora do formato)."""


def baixar(url: str, tentativas: int = 3, pausa: float = 2.0) -> bytes:
    """GET com timeout e novas tentativas curtas (a bolsa às vezes devolve 5xx)."""
    erro: Exception | None = None
    for n in range(tentativas):
        try:
            pedido = urllib.request.Request(url, headers={"User-Agent": AGENTE})
            with urllib.request.urlopen(pedido, timeout=120) as resposta:
                return cast(bytes, resposta.read())
        except (OSError, http.client.HTTPException) as e:  # rede, SSL, download cortado no meio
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


def instrumentos(dia: date, obter: Baixar = baixar) -> tuple[date, bytes]:
    """Cadastro de Instrumentos do último pregão até ``dia`` (volta até 7 dias). Dia sem arquivo
    (feriado, fim de semana) pode vir como erro: tenta o dia anterior."""
    falha: GeracaoError | None = None
    for atras in range(8):
        quando = dia - timedelta(days=atras)
        url = f"{B3_ARQUIVOS}/requestname?fileName=InstrumentsConsolidatedFile&date={quando}"
        try:
            pedido = _json(obter(url), "cadastro de instrumentos")
            token = pedido.get("token") if isinstance(pedido, dict) else None
            if not token:
                continue
            bruto = obter(f"{B3_ARQUIVOS}/?token={token}")
        except GeracaoError as erro:
            falha = erro
            continue
        if bruto.startswith(b"Status do Arquivo"):
            return quando, bruto
    raise ColetaError(f"cadastro de instrumentos indisponível nos 7 dias antes de {dia}"
                      + (f"; último erro: {falha}" if falha else ""))  # fmt: skip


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
        self.seguidas = 0

    def _consultar(self, url: str, origem: str) -> Any:
        """JSON com novas tentativas (resposta vazia acontece); None se não veio."""
        for n in range(self.tentativas):
            try:
                resposta = _json(self.obter(url), origem)
            except GeracaoError:
                self.esperar(self.pausa * 10 * (n + 1))
                continue
            self.esperar(self.pausa)
            return resposta
        return None

    def _resultado(self, ok: bool, origem: str) -> None:
        if ok:
            self.seguidas = 0
            return
        self.seguidas += 1
        if self.seguidas >= MAX_FALHAS_SEGUIDAS:
            raise ColetaError(f"a bolsa não respondeu {MAX_FALHAS_SEGUIDAS} consultas seguidas "
                              f"(a última: {origem}): coleta interrompida")  # fmt: skip

    def eventos(self, emissor: str) -> list[Mapping[str, object]] | None:
        """Eventos em ações, subscrições e proventos em dinheiro recentes de uma companhia
        (lista vazia: a companhia não tem nada; None: a bolsa não respondeu)."""
        url = f"{B3_EMPRESAS}/GetListedSupplementCompany/" + _b64(
            {"issuingCompany": emissor, "language": "pt-br"})  # fmt: skip
        resposta = self._consultar(url, f"eventos de {emissor}")
        ok = resposta is not None and isinstance(resposta, list)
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
        self._resultado(True, f"proventos de {emissor}")
        return linhas

    def fundo(self, lista: Mapping[str, object]) -> Mapping[str, object] | None:
        """Detalhe de um fundo da lista (CNPJ, nome e código de negociação)."""
        sigla = str(lista.get("acronym") or "")
        consulta = {"language": "pt-br", "idFNET": str(lista.get("id")), "idCEM": sigla,
                    "typeFund": lista.get("typeFund")}  # fmt: skip
        detalhe = self._consultar(f"{B3_FUNDOS}/GetDetailFund/{_b64(consulta)}", f"fundo {sigla}")
        ok = isinstance(detalhe, dict) and bool(detalhe)
        self._resultado(ok, f"fundo {sigla}")
        if not ok:
            return None
        d = cast(Mapping[str, object], detalhe)
        return {"acronym": sigla, "cnpj": d.get("cnpj"), "typeName": lista.get("typeName"),
                "fundName": lista.get("fundName"), "tradingName": d.get("tradingName"),
                "tradingCode": d.get("tradingCode")}  # fmt: skip


def fundos_a_detalhar(lista: Iterable[Mapping[str, object]],
                      emissores: Collection[str]) -> list[Mapping[str, object]]:  # fmt: skip
    """Da lista geral, os fundos que pedem o detalhe: os do usuário e os de renda fixa."""
    return [f for f in lista
            if f.get("acronym") in emissores or f.get("typeName") in DETALHE_SEMPRE]  # fmt: skip


def cotahist(ano: int, obter: Baixar = baixar) -> bytes:
    """Arquivo anual de cotações (zip de uns 60 a 90 MB): os nomes de pregão daquele ano."""
    return obter(B3_COTAHIST.format(ano=ano))
