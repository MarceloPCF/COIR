"""Tabelas de referência usadas na normalização (carregadas de data/ fora do domínio)."""

import re
import unicodedata
from collections.abc import Callable
from datetime import date
from decimal import Decimal
from typing import Literal

from pydantic import BaseModel, ConfigDict

from coir.domain.parametros import CotacaoDolar

RE_SERIE_OPCAO = re.compile(r"^[A-Z0-9]{4}[A-X]\d")
DIAS_NOME_PROXIMO = 365
# o que a B3 escreve depois do nome no direito de subscrição (nome compacto): DIR, DIR ORD,
# DIR PRE, DIR P/A, DIR UNT, DIR CI, DIR DEB, DIR BNS, DIR 11... Só isso: "X DIRECIONAL ON"
# é outra empresa, não o direito de X
RE_SUFIXO_DIREITO = re.compile(
    r"dir(?:ord|pre|pr|prb|pna|pnb|pa|pb|p/[a-z]|unt|untdb|ci|deb|bns|[a-z]?\d{2,3})?"
)


def opcao_de_compra(serie: str) -> bool:
    """Letra do mês da série: A a L, opção de compra (call); M a X, de venda (put)."""
    return serie[4:5] <= "L"


def especie_opcao(serie: str) -> str:
    return "compra" if opcao_de_compra(serie) else "venda"


RE_VENCIMENTO = re.compile(r"^[FGHJKMNQUVXZ](?P<ano>\d{2})(?!\d)")  # letra do mês e ano


class ContratoFuturo(BaseModel):
    """Contrato futuro da B3 (data/contratos_futuros*.csv).

    ``moeda``: da cotação (café e soja CME em US$; o ajuste impresso na nota já vem em R$).
    ``liquidacao``: FISICA = entrega da mercadoria no vencimento (fora do escopo: o COIR avisa).
    ``grupo``: linha da apuração e do IRPF (indice, dolar, commodity = "outros")."""

    model_config = ConfigDict(frozen=True, extra="forbid")

    raiz: str
    mercado: str
    multiplicador: Decimal
    moeda: Literal["BRL", "USD"] = "BRL"
    liquidacao: Literal["FINANCEIRA", "FISICA"] = "FINANCEIRA"
    grupo: str = "indice"
    inicio: date | None = None
    fim: date | None = None
    # (data, fator): a bolsa mudou o tamanho do contrato nessa data e multiplicou a quantidade das
    # posições abertas pelo fator (coluna fator_posicao)
    conversoes: tuple[tuple[date, Decimal], ...] = ()

    def vigente(self, dia: date) -> bool:
        return (self.inicio is None or self.inicio <= dia) and (self.fim is None or dia <= self.fim)

    def e_codigo(self, ticker: str) -> bool:
        """O código é deste contrato (WINZ24)? Com início conhecido, o vencimento tem de ser depois
        dele: BITH11 e SOLH11 são fundos, não contratos de março de 2011."""
        if not ticker.startswith(self.raiz):
            return False
        if self.inicio is None:
            return True
        m = RE_VENCIMENTO.match(ticker[len(self.raiz) :])
        return m is not None and 2000 + int(m["ano"]) >= self.inicio.year


class TrocaTicker(BaseModel):
    """O ticker impresso vale como outro até uma data (ex.: JSLG3 era SIMH3 até 18/09/2020)."""

    model_config = ConfigDict(frozen=True, extra="forbid")

    ticker_impresso: str
    ticker: str
    ate: date


class Referencias(BaseModel):
    model_config = ConfigDict(frozen=True, extra="forbid")

    ativos: dict[str, str]  # nome de pregão compacto (sem espaços, minúsculo) -> ticker
    opcoes_raiz: dict[str, str]  # raiz de 4 letras -> ticker do ativo-objeto (último recurso)
    classes: dict[str, str]  # ON -> 3, PN -> 4, ..., UNT -> 11
    mercados_bovespa: dict[str, str]  # tipo de mercado impresso -> mercado normalizado
    contratos: tuple[ContratoFuturo, ...]
    sufixos: tuple[str, ...]  # sufixos de governança removidos do nome de pregão (compactos)
    trocas: tuple[TrocaTicker, ...] = ()
    instituicoes_b3: dict[str, str] = {}  # prefixo do nome compactado -> corretora (perfil)
    # histórico da B3: nome compacto -> (primeiro negócio, último negócio, ticker), datas ISO
    nomes_historicos: dict[str, tuple[tuple[str, str, str], ...]] = {}
    # dólar (PTAX, BCB) de uma data por mês, da mais antiga à mais nova: ordem de grandeza do câmbio
    # nas notas de contratos em US$ (não entra em nenhum cálculo)
    dolar: tuple[CotacaoDolar, ...] = ()

    def dolar_em(self, dia: date) -> CotacaoDolar | None:
        """A última cotação até ``dia`` (antes da tabela, a primeira); None sem a tabela."""
        ate = [c for c in self.dolar if c.data <= dia]
        return ate[-1] if ate else next(iter(self.dolar), None)

    def nome_na_data(self, chave: str, dia: date) -> str | None:
        """Ticker do nome de pregão em ``dia``. Nome usado por dois tickers: vale o do período; fora
        de todos, o mais próximo em até um ano (ativo sem negócio naqueles dias). Dois no mesmo
        período, ou longe de todos: None, sem palpite. Nome de um ticker só vale sempre."""
        periodos = self.nomes_historicos.get(chave)
        if not periodos:
            return None
        hoje = dia.isoformat()
        dentro = {t for desde, ate, t in periodos if desde <= hoje <= ate}
        if len(dentro) > 1:
            return None
        if dentro:
            return next(iter(dentro))

        def distancia(p: tuple[str, str, str]) -> int:
            inicio, fim = date.fromisoformat(p[0]), date.fromisoformat(p[1])
            return min(abs((dia - inicio).days), abs((dia - fim).days))

        if len({p[2] for p in periodos}) == 1:
            return periodos[0][2]
        perto = min(periodos, key=distancia)
        return perto[2] if distancia(perto) <= DIAS_NOME_PROXIMO else None

    def tickers_do_nome_na_data(self, chave: str, dia: date) -> tuple[str, ...]:
        """Os códigos que usavam o nome de pregão em ``dia`` (mais de um: o nome não decide)."""
        hoje = dia.isoformat()
        periodos = self.nomes_historicos.get(chave, ())
        return tuple(sorted({t for desde, ate, t in periodos if desde <= hoje <= ate}))

    def direito_na_data(self, base: str, letra: str, dia: date) -> str | None:
        """Direito de subscrição que a nota imprime com o preço no nome ("IRBBRASIL RE DO 6,93"): o
        ticker do direito de ``base`` (nome compacto da empresa ou do fundo) negociado em ``dia``.
        A B3 o lista como "<nome> DIR ORD", "DIR PRE", "DIR"...; com direitos de duas classes no
        mesmo dia, a letra da nota decide (O = ordinária, P = preferencial). Nenhum, ou mais de
        um sem a letra decidir: None, sem palpite."""
        hoje = dia.isoformat()
        achados = {
            (nome, ticker)
            for nome, periodos in self.nomes_historicos.items()
            if nome.startswith(base) and RE_SUFIXO_DIREITO.fullmatch(nome[len(base) :])
            for desde, ate, ticker in periodos
            if desde <= hoje <= ate
        }
        if len({t for _, t in achados}) > 1:
            classe = {"O": "dirord", "P": "dirpre"}.get(letra)
            achados = {(n, t) for n, t in achados if classe and n == base + classe}
        tickers = {t for _, t in achados}
        return next(iter(tickers)) if len(tickers) == 1 else None

    def corretora_b3(self, instituicao: str) -> str | None:
        """Instituição como a B3 escreve ("XP INVESTIMENTOS CCTVM S/A.") -> corretora do COIR."""
        chave = re.sub(r"[^A-Z0-9]", "", unicodedata.normalize("NFKD", instituicao.upper())
                       .encode("ascii", "ignore").decode())  # fmt: skip
        return next((c for p, c in self.instituicoes_b3.items() if chave.startswith(p)), None)

    def ticker_na_data(self, ticker: str, dia: date) -> str:
        """Código atual de ``ticker`` negociado em ``dia``, seguindo trocas em cadeia (VVAR3 em 2019
        -> VIIA3 em 2021 -> BHIA3 em 2023)."""
        for _ in range(len(self.trocas) + 1):
            novo = self._um_passo(ticker, dia)
            if novo == ticker:
                break
            ticker = novo
        return ticker

    def _um_passo(self, ticker: str, dia: date) -> str:
        for t in self.trocas:
            if t.ticker_impresso == ticker and dia <= t.ate:
                return t.ticker
        if RE_SERIE_OPCAO.match(ticker):  # a série segue a troca do ativo-objeto
            for t in self.trocas:
                if ticker[:4] == t.ticker_impresso[:4] and dia <= t.ate:
                    return t.ticker[:4] + ticker[4:]  # RRRPT32 -> BRAVT32
        return ticker


def codigo_atual(refs: Referencias) -> Callable[[str], str]:
    """O código mais recente do ativo pela tabela de trocas (planilhas e declarações usam ora o
    antigo, ora o novo; a série de opção segue a raiz)."""

    def atual(ticker: str) -> str:
        for _ in range(len(refs.trocas) + 1):
            novo = refs.ticker_na_data(ticker, date.min)
            if novo == ticker:
                break
            ticker = novo
        return ticker

    return atual
