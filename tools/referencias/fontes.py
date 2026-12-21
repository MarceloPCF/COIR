"""Download das fontes públicas do pacote (CVM e Banco Central), só com a biblioteca padrão.

As tabelas da bolsa não vêm mais no pacote: cada computador as coleta (ADR 0006, ``coir.coleta``).
O que resta da bolsa aqui é o COTAHIST que confere a data com dos eventos do FRE da CVM
(``historico_eventos``). Respostas fora do formato falham alto (o pacote não é gerado com dado
pela metade).
"""

from __future__ import annotations

import json
import logging
import time
import urllib.error
import urllib.request
from collections.abc import Callable, Iterable, Mapping
from datetime import date
from pathlib import Path
from typing import Any, cast

from coir.coleta import historico as hist
from coir.coleta.b3 import B3_COTAHIST
from coir.coleta.gerar import EventoB3, GeracaoError
from coir.coleta.historico import Revisao
from tools.referencias import cvm

log = logging.getLogger(__name__)
AGENTE = "COIR (tabelas de referencia publicas; github.com/MarceloPCF/COIR)"
BCB_SELIC = "https://api.bcb.gov.br/dados/serie/bcdata.sgs.4390/dados?formato=json"
# PTAX de fechamento do dólar (compra e venda) de cada dia útil de um período, pela API Olinda
BCB_PTAX = (
    "https://olinda.bcb.gov.br/olinda/servico/PTAX/versao/v1/odata/CotacaoDolarPeriodo("
    "dataInicial=@dataInicial,dataFinalCotacao=@dataFinalCotacao)?@dataInicial='{inicio}'"
    "&@dataFinalCotacao='{fim}'&$format=json&$select=cotacaoCompra,dataHoraCotacao"
)
DOLAR_DESDE = date(2007, 12, 1)  # a quinzena de dezembro de 2007 vale para janeiro de 2008
CVM_FRE = "https://dados.cvm.gov.br/dados/CIA_ABERTA/DOC/FRE/DADOS/fre_cia_aberta_{ano}.zip"
ANOS_FRE = range(2010, 2024)  # o FRE de 2024 em diante não tem mais a tabela de desdobramentos
CVM_FCA = "https://dados.cvm.gov.br/dados/CIA_ABERTA/DOC/FCA/DADOS/fca_cia_aberta_{ano}.zip"
FCA_DESDE = 2018  # o FCA traz o código de negociação de 2018 em diante
CVM_CADASTRO = "https://dados.cvm.gov.br/dados/CIA_ABERTA/CAD/DADOS/cad_cia_aberta.csv"
CVM_FII = "https://dados.cvm.gov.br/dados/FII/DOC/INF_MENSAL/DADOS/inf_mensal_fii_{ano}.zip"
FII_DESDE = 2016  # primeiro informe mensal de FII nos dados abertos
CVM_FIAGRO = ("https://dados.cvm.gov.br/dados/FIAGRO/DOC/INF_MENSAL/DADOS/"
              "inf_mensal_fiagro_{mes}.zip")  # fmt: skip
MESES_FIAGRO = 13  # a CVM mantém só os últimos doze meses (o do mês corrente pode faltar)
Baixar = Callable[[str], bytes]


def baixar(url: str, tentativas: int = 3, pausa: float = 2.0) -> bytes:
    """GET com timeout e novas tentativas curtas (a B3 às vezes devolve 5xx)."""
    erro: Exception | None = None
    for n in range(tentativas):
        try:
            pedido = urllib.request.Request(url, headers={"User-Agent": AGENTE})
            with urllib.request.urlopen(pedido, timeout=120) as resposta:
                return cast(bytes, resposta.read())
        except (urllib.error.URLError, TimeoutError) as e:
            erro = e
            time.sleep(pausa * (n + 1))
    raise GeracaoError(f"falha ao baixar {url}: {erro}")


def _json(bruto: bytes, origem: str) -> Any:
    try:
        return json.loads(bruto)
    except json.JSONDecodeError as erro:
        raise GeracaoError(f"{origem}: resposta não é JSON") from erro


def selic(obter: Baixar = baixar) -> list[Mapping[str, str]]:
    resposta = _json(obter(BCB_SELIC), "Selic")
    if not isinstance(resposta, list):
        raise GeracaoError("Selic: resposta inesperada")
    return cast(list[Mapping[str, str]], resposta)


def dolar(ate: date, obter: Baixar = baixar) -> list[Mapping[str, object]]:
    """PTAX de fechamento do dólar de cada dia útil de ``DOLAR_DESDE`` até ``ate`` (uma consulta
    só, uns 5 mil dias). Lista vazia ou fora do formato falha alto."""
    url = BCB_PTAX.format(inicio=f"{DOLAR_DESDE:%m-%d-%Y}", fim=f"{ate:%m-%d-%Y}")
    resposta = _json(obter(url), "PTAX do dólar")
    valores = resposta.get("value") if isinstance(resposta, dict) else None
    if not isinstance(valores, list) or not valores:
        raise GeracaoError("PTAX do dólar: resposta inesperada")
    return cast(list[Mapping[str, object]], valores)


def setores_cvm(obter: Baixar = baixar) -> list[dict[str, str]]:
    """Setor de atividade de cada companhia (``SETOR_ATIV`` do cadastro de companhias abertas da
    CVM). O cadastro é refeito todo dia útil: não vai para o cache. Sem nenhum setor, o formato
    mudou, e a coleta falha em vez de gravar a tabela vazia."""
    linhas = cvm.ler_setores(obter(CVM_CADASTRO))
    if not linhas:
        raise GeracaoError(f"cadastro de companhias abertas da CVM: {cvm.FORMATO_MUDOU}")
    return linhas


def _em_cache(url: str, cache: Path | None, obter: Baixar) -> bytes:
    """Arquivo anual grande (FRE, COTAHIST): baixa uma vez para ``cache`` e reaproveita."""
    if cache is None:
        return obter(url)
    destino = cache / url.rsplit("/", 1)[1]
    if not destino.is_file():
        cache.mkdir(parents=True, exist_ok=True)
        destino.write_bytes(obter(url))
    return destino.read_bytes()


def historico_eventos(emissor_por_cnpj: Mapping[str, str], ate: date, cache: Path | None = None,
                      obter: Baixar = baixar, pares: Iterable[tuple[str, str]] = (),
                      ) -> tuple[list[EventoB3], list[Revisao], hist.Series,
                                 list[str]]:  # fmt: skip
    """Desdobramentos, grupamentos e bonificações desde 2008: FRE da CVM (2010 a 2023, cada um com
    os três exercícios anteriores) com a data com conferida no COTAHIST da B3 (2007 até ``ate``).
    ``pares`` (ISIN antigo, ISIN novo) das trocas de código encadeiam as séries. A companhia que
    saiu da bolsa entra pelo código que o FCA dá ao CNPJ (``historico.deslistadas``). Devolve
    também as séries de todas as ações e units e o calendário, para a varredura
    (``historico.saltos``)."""
    linhas = [x for ano in ANOS_FRE
              for x in hist.ler_fre(_em_cache(CVM_FRE.format(ano=ano), cache, obter))]  # fmt: skip
    codigos = [hist.ler_fca_codigos(_em_cache(CVM_FCA.format(ano=ano), cache, obter))
               for ano in range(FCA_DESDE, ate.year + 1)]  # fmt: skip
    pares = list(pares)
    series: hist.Series = {}
    pregoes: set[str] = set()
    for ano in range(2007, ate.year + 1):
        hist.ler_cotahist(_em_cache(B3_COTAHIST.format(ano=ano), cache, obter), series, pregoes)
        log.info("COTAHIST %d: %d ISIN", ano, len(series))
    for serie in series.values():
        serie.sort(key=lambda p: p.dia)
    series = hist.encadear(series, pares)
    fora = hist.deslistadas(codigos, emissor_por_cnpj, series)
    log.info("companhias fora do cadastro de hoje, pelo FCA: %d", len(fora))
    eventos, revisao = hist.eventos_fre(linhas, {**emissor_por_cnpj, **fora}, series, pregoes)
    return eventos, revisao, series, sorted(pregoes)


def cadastros_cvm(ate: date, cache: Path | None = None, obter: Baixar = baixar,
                  ) -> tuple[list[dict[str, str]], list[dict[str, str]], set[str],
                             list[str]]:  # fmt: skip
    """Códigos de negociação das companhias (FCA de 2018 até ``ate``, com a razão social do
    cadastro de companhias abertas), cotas de FII e Fiagro em bolsa (informes mensais) e os ISIN
    que mais de um fundo declarou (ficam de fora). O
    cadastro e o ano corrente mudam: só os anos fechados vão para o ``cache``. Mês de Fiagro sem
    arquivo vai para a lista de faltas (o informe do mês ainda não saiu)."""

    def anual(url: str, ano: int) -> bytes:
        return _em_cache(url, cache if ano < ate.year else None, obter)

    razoes = cvm.razoes_sociais(obter(CVM_CADASTRO))
    valores = cvm.ler_valores((anual(CVM_FCA.format(ano=a), a)
                               for a in range(FCA_DESDE, ate.year + 1)), razoes)  # fmt: skip
    fiagro: list[bytes] = []
    faltas: list[str] = []
    for n in range(MESES_FIAGRO):
        ano, mes = divmod(ate.year * 12 + ate.month - 1 - n, 12)
        try:
            fiagro.append(obter(CVM_FIAGRO.format(mes=f"{ano}{mes + 1:02d}")))
        except GeracaoError:
            faltas.append(f"informe de Fiagro de {mes + 1:02d}/{ano}")
    anos_fii = range(FII_DESDE, ate.year + 1)
    fundos, ambiguos = cvm.ler_fundos((anual(CVM_FII.format(ano=a), a) for a in anos_fii), fiagro)
    return valores, fundos, ambiguos, faltas
