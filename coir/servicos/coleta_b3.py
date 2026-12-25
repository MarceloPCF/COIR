"""Coleta das tabelas da bolsa neste computador (ADR 0006).

Cada computador coleta o que usa: as listas gerais da bolsa (companhias, fundos de cada tipo) e, só
dos emissores que aparecem nas notas e nos arquivos da B3 de todos os titulares (inclusive posições
encerradas), os eventos, os proventos e o detalhe do fundo. As consultas levam só o código do
emissor ou o nome de pregão: nada de CPF, conta ou quantidade.

Pastas em ``<dados>/b3_local``:

- ``atual/``: as 9 tabelas em uso e ``coleta.json`` (data, cobertura por emissor, falhas);
- ``anterior/``: as da coleta anterior (botão "voltar à anterior");
- ``novo/``: o preparo; só vira ``atual`` depois de validado, numa troca de nomes de pasta;
- ``semente/``: as tabelas da bolsa de uma versão anterior (o histórico que a bolsa já não lista):
  a cópia que a 3.1.9 deixa ao abrir, a do pacote baixado antes ou a que o usuário trouxe da pasta
  ou do zip que ainda tem (``trazer``);
- ``bruto/<data>/``: as respostas do dia, compactadas, com o SHA-256 de cada uma em
  ``indice.json`` (refazer as tabelas sem rede, depurar). Outra coleta no mesmo dia (importar de
  novo, coleta interrompida) reaproveita as listas gerais e só consulta quem ainda não respondeu;
- ``progresso.json``: quem ficou sem resposta na coleta em andamento.

O cadastro de instrumentos (que ativo é cada ticker e ISIN) entra só por arquivo, que o usuário
baixa pelo navegador (``importar_cadastro``): a bolsa recusa o pedido automático.

Correção automática só da coleta: nova tentativa, refazer pelas respostas guardadas, voltar à
anterior. Nunca inventa evento nem ajusta quantidade.
"""

from __future__ import annotations

import gzip
import hashlib
import json
import logging
import shutil
import threading
import zipfile
from collections.abc import Callable, Collection, Iterable, Iterator, Mapping, Sequence
from contextlib import contextmanager
from dataclasses import dataclass, field, replace
from datetime import date, datetime
from functools import partial
from pathlib import Path
from typing import Any

from sqlalchemy import select, union

from coir import arquivos, referencias
from coir.coleta import b3 as consultas
from coir.coleta.gerar import (
    RESPOSTA_RUIM,
    GeracaoError,
    data_do_cadastro,
    ler_csv,
    nomes_de_pregao,
)
from coir.coleta.historico import ler_nomes
from coir.coleta.local import (
    ARQUIVOS,
    EVENTOS,
    HISTORICO,
    INSTRUMENTOS,
    PROVENTOS,
    ColetaLocal,
    contar,
    data_em_uso,
    gerar_local,
    juntar_tabelas,
    recusas,
)
from coir.config import AutorizacaoB3, autorizacao_b3
from coir.db.modelos import (
    EventoCorporativo,
    MovimentacaoB3,
    NegociacaoB3,
    NotaCorretagem,
    Operacao,
    PosicaoB3,
    TickerHistorico,
)
from coir.db.sessao import conectar
from coir.domain.referencias import ContratoFuturo
from coir.erros import CoirError, ConfiguracaoError, NomeSemCadastroError
from coir.fontes.composicao import RE_TICKER_PADRAO
from coir.fontes.provedores import b3 as provedor
from coir.parsing.extrair import Rejeitada

log = logging.getLogger(__name__)
BASE = "b3_local"
ESTADO = "coleta.json"
INDICE = "indice.json"
PROGRESSO = "progresso.json"
CADASTRO = "cadastro"  # respostas de um dia só com o cadastro importado, sem coleta
RECUSAS = "recusas"  # as fontes que a bolsa recusou no dia: só se tenta de novo no outro
EMPRESAS, FUNDOS = "empresas listadas", "fundos listados"  # as fontes; e as cotações de cada ano
FORMATO = 1
DIAS_AO_ABRIR = 7  # ao abrir o app, coleta em segundo plano se a última tem mais dias que isto
ANO_NOMES_DESDE = 2008  # primeiro ano com nota (o COTAHIST de antes não serve)
RE_RAIZ_VALIDA = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
ROTULO_SEMENTE = "semente.txt"  # de onde veio a semente (ex.: "pacote de 11/11/2026")
_TRAVA = threading.Lock()  # uma coleta por vez neste processo (abrir o app x importar notas)


class ColetaB3Error(CoirError):
    """A coleta não terminou; as tabelas em uso continuam as mesmas."""


class SemAutorizacaoError(ColetaB3Error):
    """O usuário não autorizou a consulta à bolsa (não foi perguntado, recusou ou retirou)."""


# a pergunta, igual nas telas e na linha de comando. Mudou o que ``consultas`` envia, muda aqui
PERGUNTA = "Consultar a B3 para atualizar os dados dos seus ativos?"
EXPLICACAO = (
    ("Para que serve",
     "Buscar desdobramentos, grupamentos, bonificações, proventos e nomes de pregão, que entram no "
     "preço médio, no imposto e na leitura das notas."),
    ("O que vai para a B3",
     "Os códigos das empresas e dos fundos que aparecem nas suas notas e planilhas (PETR, por "
     "exemplo), de todos os titulares e também dos que você já vendeu, com o código antigo ou novo "
     "de quem trocou, e o nome de pregão dessas empresas. Se uma nota trouxer um nome "
     "desconhecido, vai também o ano dela, e o COIR consulta todos os ETFs de renda fixa da B3, "
     "seus ou não. Como em qualquer site, a B3 vê o endereço de internet deste computador, e o "
     "pedido diz que vem do COIR."),
    ("O que não vai",
     "CPF, seu nome, corretora, conta, quantidades, preços e valores."),
    ("Se você não autorizar",
     "O COIR continua com os dados que já tem, e eventos mais novos podem faltar. Dá para mudar a "
     "escolha quando quiser na tela Atualizações."),
)  # fmt: skip


def _exigir_autorizacao() -> None:
    """A trava única: nenhum caminho (abertura, importação, botões, linha de comando) consulta a
    bolsa sem o "sim" gravado."""
    escolha = autorizacao_b3()
    if escolha is AutorizacaoB3.AUTORIZADO:
        return
    motivo = ("você não autorizou a consulta à B3" if escolha is AutorizacaoB3.RECUSADO
              else "a consulta à B3 ainda não foi autorizada")  # fmt: skip
    raise SemAutorizacaoError(f"{motivo}; dá para autorizar na tela Atualizações ou "
                              "com 'coir tabelas-b3 autorizar'")  # fmt: skip


def _so_autorizado(obter: consultas.Baixar | None) -> consultas.Baixar:
    """Conferido antes de cada pedido, novas tentativas inclusive: retirar a autorização para a
    coleta que está em andamento."""

    def pedir(url: str) -> bytes:
        if obter is None:
            # lido aqui, não na definição: o bloqueio de rede dos testes vale para ele
            return consultas.baixar(url, conferir=_exigir_autorizacao)
        _exigir_autorizacao()
        return obter(url)

    return pedir


def _sem_gravar(erro: OSError) -> ColetaB3Error:
    """A pasta de dados não aceitou a gravação, nem insistindo (``coir.arquivos``)."""
    if isinstance(erro, PermissionError):
        return ColetaB3Error(
            "outro programa está usando a pasta de dados (o Dropbox, o OneDrive e o antivírus "
            "fazem isso por instantes). Espere um pouco e tente de novo: nada se perdeu"
        )
    return ColetaB3Error(f"não foi possível gravar na pasta de dados: {erro.strerror or erro}")


@contextmanager
def _travada() -> Iterator[None]:
    """A trava da coleta sem esperar: com uma coleta em andamento (minutos), voltar ou refazer
    falham na hora em vez de prender a tela."""
    if not _TRAVA.acquire(blocking=False):
        raise ColetaB3Error("há uma coleta da bolsa em andamento; tente quando ela terminar")
    try:
        yield
    except OSError as erro:
        raise _sem_gravar(erro) from erro
    finally:
        _TRAVA.release()


@dataclass(frozen=True)
class Situacao:
    """O que a tela mostra: a data da coleta em uso, quem ficou sem resposta e se há anterior."""

    data: date | None
    emissores: int
    falhas: tuple[str, ...]
    anterior: date | None
    semente: str = ""
    fontes: Mapping[str, str] = field(default_factory=dict[str, str])  # a que falhou -> por quê

    @property
    def data_semente(self) -> date | None:
        """A de "pacote de dd/mm/aaaa" (None sem semente ou de data desconhecida)."""
        try:
            d, m, a = self.semente.removeprefix("pacote de ").split("/")
            return date(int(a), int(m), int(d))
        except ValueError:
            return None


@dataclass
class Resultado:
    data: date
    emissores: int = 0
    consultados: int = 0
    falhas: list[str] = field(default_factory=list[str])
    eventos_novos: int = 0
    nomes_novos: int = 0
    anos_nomes: list[int] = field(default_factory=list[int])
    mudou: bool = False
    fontes: dict[str, str] = field(default_factory=dict[str, str])  # a que falhou -> por quê


@dataclass(frozen=True)
class Trazidas:
    """O que o histórico da versão anterior acrescentou às tabelas em uso."""

    eventos: int
    proventos: int
    divergentes: int = 0  # eventos antigos que contradizem um em uso: ficaram de fora


def fonte_cotacoes(ano: int) -> str:
    return f"cotações de {ano}"


def aviso_fontes(fontes: Mapping[str, str]) -> str:
    """As fontes que não vieram e por quê ("" se todas vieram)."""
    return "; ".join(f"{nome}: {motivo}" for nome, motivo in fontes.items())


def serviu(r: Resultado, anos: Collection[int]) -> bool:
    """A coleta trouxe o que se pediu? Com ``anos`` (nomes de pregão que faltam nas notas), vale
    ter vindo algum deles; sem, vale não ter falhado nenhuma fonte."""
    if anos:
        return any(fonte_cotacoes(a) not in r.fontes for a in anos)
    return not r.fontes


class Pastas:
    def __init__(self, dados: Path) -> None:
        self.base = dados / BASE
        self.atual = self.base / "atual"
        self.anterior = self.base / "anterior"
        self.novo = self.base / "novo"
        self.troca = self.base / "troca"
        self.semente = self.base / "semente"
        self.bruto = self.base / "bruto"
        self.progresso = self.base / PROGRESSO


# ------------------------------------------------------------------------------- situação
def _ler_json(caminho: Path) -> Any:
    try:
        return json.loads(caminho.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None


def _estado(pasta: Path) -> dict[str, Any]:
    info = _ler_json(pasta / ESTADO)
    return info if isinstance(info, dict) else {}


def _data(info: Mapping[str, Any]) -> date | None:
    try:
        return date.fromisoformat(str(info["data"]))
    except (KeyError, ValueError):
        return None


def situacao(dados: Path) -> Situacao:
    p = Pastas(dados)
    info, antes = _estado(p.atual), _estado(p.anterior)
    return Situacao(data=_data(info), emissores=len(info.get("emissores", {})),
                    falhas=tuple(info.get("falhas", ())), anterior=_data(antes),
                    semente=str(info.get("semente", "")),
                    fontes=dict(info.get("fontes", {})))  # fmt: skip


def recuperar(dados: Path) -> bool:
    """O programa fechou no meio de uma troca de pastas (``atual`` sumiu), ou algum arquivo de
    ``atual`` está danificado. Põe de volta a nova (já validada antes da troca) ou a anterior.
    Devolve se mexeu em algo."""
    p = Pastas(dados)
    if p.atual.is_dir():
        if arquivos.integra(p.atual):
            return False
        return separar_danificada(dados)
    return _recompor(p)


def separar_danificada(dados: Path) -> bool:
    """Tira do lugar as tabelas em uso, danificadas, e volta às anteriores (sem elas, a próxima
    coleta refaz tudo)."""
    p = Pastas(dados)
    if not p.atual.is_dir():
        return False
    fora = p.base / "danificada"
    try:
        arquivos.apagar_pasta(fora)
        arquivos.renomear(p.atual, fora)
    except OSError as erro:
        log.warning("tabelas da bolsa danificadas, presas por outro programa: %s", erro)
        return False
    log.warning("tabelas da bolsa danificadas: tiradas de uso")
    _recompor(p)
    referencias.limpar_caches()
    return True


def _recompor(p: Pastas) -> bool:
    for origem in (p.novo, p.troca, p.anterior):
        if origem.is_dir() and (origem / ESTADO).is_file() and arquivos.integra(origem):
            try:
                provedor.validar(origem)
            except CoirError as erro:
                log.warning("tabelas da bolsa em %s fora: %s", origem.name, erro)
                continue
            try:
                arquivos.renomear(origem, p.atual)
            except OSError as erro:  # pasta presa: a próxima abertura tenta de novo
                log.warning("tabelas da bolsa não recompostas de %s: %s", origem.name, erro)
                return False
            log.warning("tabelas da bolsa recompostas de %s (troca interrompida)", origem.name)
            referencias.limpar_caches()
            return True
    return False


def precisa_coletar(dados: Path, hoje: date, dias: int = DIAS_AO_ABRIR) -> bool:
    """Sem coleta ainda, ou a última tem mais de ``dias`` dias."""
    data = situacao(dados).data
    return data is None or (hoje - data).days > dias


def anos_sem_nome(rejeitadas: Iterable[Rejeitada]) -> list[int]:
    """Os anos das notas recusadas por nome de pregão sem cadastro: o COTAHIST desses anos traz os
    nomes que faltam (baixado só quando falta)."""
    return sorted({r.data.year for r in rejeitadas
                   if r.data is not None and isinstance(r.erro, NomeSemCadastroError)})  # fmt: skip


# --------------------------------------------------------------------------- quem consultar
def tickers_do_banco(banco: Path) -> set[str]:
    """Os códigos dos ativos do usuário: os das notas, dos eventos lançados e dos arquivos da B3,
    de todos os titulares (posição encerrada também: o evento dela ainda muda o custo do que foi
    vendido), com o código antigo e o novo de quem trocou. O histórico de códigos inteiro não
    serve: a importação grava nele as trocas do pacote todo, de empresas que o usuário nunca teve,
    e a autorização é só para as dele."""
    if not banco.is_file():
        return set()
    with conectar(banco) as fabrica, fabrica() as sessao:
        do_usuario = union(
            select(Operacao.ativo_id),
            select(EventoCorporativo.ativo_id),
            select(EventoCorporativo.ativo_destino_id).where(
                EventoCorporativo.ativo_destino_id.is_not(None)
            ),
        )
        codigos: set[str] = set(sessao.scalars(
            select(TickerHistorico.ticker).where(TickerHistorico.ativo_id.in_(do_usuario))
        ))  # fmt: skip
        for coluna in (MovimentacaoB3.codigo, NegociacaoB3.codigo, PosicaoB3.codigo):
            codigos.update(sessao.scalars(select(coluna).distinct()))
    return {c.strip().upper() for c in codigos if c}


def raizes(tickers: Iterable[str], futuros: Collection[ContratoFuturo] = ()) -> set[str]:
    """Código de 4 letras do emissor de cada ticker (PETR4 -> PETR, HGLG11 -> HGLG, opção
    PETRK380 -> PETR). Contrato futuro (WINZ24) fica de fora; ETF que começa igual (BITH11), não."""
    saida: set[str] = set()
    for t in tickers:
        if len(t) < 5 or t[0] not in RE_RAIZ_VALIDA or any(c.e_codigo(t) for c in futuros):
            continue
        saida.add(t[:4])
    return saida


# --------------------------------------------------------------------------------- respostas
class Bruto:
    """Respostas de uma coleta, compactadas, com o SHA-256 de cada uma (``indice.json``)."""

    def __init__(self, pasta: Path) -> None:
        self.pasta = pasta
        self.indice: dict[str, str] = _ler_json(pasta / INDICE) or {}

    def gravar(self, nome: str, conteudo: bytes, sha: str | None = None) -> None:
        destino = self.pasta / f"{nome}.gz"
        arquivos.gravar(destino, gzip.compress(conteudo, mtime=0))
        self.indice[nome] = sha or hashlib.sha256(conteudo).hexdigest()
        _gravar_json(self.pasta / INDICE, self.indice)

    def gravar_json(self, nome: str, valor: object) -> None:
        self.gravar(nome, json.dumps(valor, ensure_ascii=False, sort_keys=True).encode())

    def ler(self, nome: str) -> bytes | None:
        caminho = self.pasta / f"{nome}.gz"
        if nome not in self.indice or not caminho.is_file():
            return None
        try:
            conteudo = gzip.decompress(caminho.read_bytes())
        except (OSError, EOFError) as erro:
            raise ColetaB3Error(f"resposta guardada ilegível: {caminho.name} ({erro})") from erro
        if nome.startswith("nomes/"):
            return conteudo  # o SHA-256 guardado é o do zip do COTAHIST, não o da extração
        if hashlib.sha256(conteudo).hexdigest() != self.indice[nome]:
            raise ColetaB3Error(f"resposta guardada alterada: {caminho.name}")
        return conteudo

    def ler_json(self, nome: str) -> Any:
        conteudo = self.ler(nome)
        return None if conteudo is None else json.loads(conteudo)

    def nomes(self, prefixo: str) -> list[str]:
        return sorted(n.removeprefix(prefixo) for n in self.indice if n.startswith(prefixo))


def _gravar_json(caminho: Path, valor: object) -> None:
    arquivos.gravar(
        caminho, json.dumps(valor, ensure_ascii=False, indent=1, sort_keys=True).encode()
    )


def ler_bruto(pasta: Path) -> ColetaLocal:
    """A coleta guardada numa pasta de respostas (para gerar ou refazer as tabelas)."""
    bruto = Bruto(pasta)
    info = bruto.ler_json("coleta") or bruto.ler_json(CADASTRO) or {}
    try:
        dia = date.fromisoformat(str(info["data"]))
    except (KeyError, ValueError) as erro:
        raise ColetaB3Error(f"respostas sem data em {pasta.name}") from erro
    try:  # sem ela, a data está dentro do arquivo (importado até a versão 3.2.0)
        do_arquivo = (bruto.ler_json(CADASTRO) or {}).get("arquivo")
        cadastro_de = date.fromisoformat(str(do_arquivo)) if do_arquivo else None
    except ValueError as erro:
        raise ColetaB3Error(f"cadastro sem data em {pasta.name}") from erro
    eventos = {e: v for e in bruto.nomes("eventos/") if (v := bruto.ler_json(f"eventos/{e}"))
               is not None}  # fmt: skip
    historico = {e: v for e in bruto.nomes("historico/")
                 if (v := bruto.ler_json(f"historico/{e}")) is not None}  # fmt: skip
    fundos = [v for f in bruto.nomes("fundos/") if (v := bruto.ler_json(f"fundos/{f}"))]
    nomes = [linha for a in bruto.nomes("nomes/") for linha in bruto.ler_json(f"nomes/{a}") or []]
    return ColetaLocal(data=dia, instrumentos=bruto.ler("instrumentos"),
                       cadastro_de=cadastro_de,
                       empresas=bruto.ler_json("empresas"),
                       companhias=bruto.ler_json("companhias"),
                       tipos_fundo=bruto.ler_json("fundos"),
                       fundos=fundos, eventos=eventos, historico=historico,
                       nomes=nomes)  # fmt: skip


# ---------------------------------------------------------------------------------- semente
def semear(dados: Path) -> str:
    """Primeira vez: as tabelas da bolsa do pacote baixado antes desta versão viram o ponto de
    partida (o histórico que a bolsa não lista mais: evento antigo, nome de pregão antigo). Sem
    pacote baixado, começa vazio. Devolve de onde veio ("" sem semente).

    A versão 3.1.9 já deixa a semente pronta ao abrir. Se o programa caiu no meio da troca dela,
    sobra só a cópia anterior, inteira, em ``semente.velha``: ela volta a valer."""
    p = Pastas(dados)
    velha = p.base / "semente.velha"
    if velha.is_dir() and not p.semente.exists() and not p.atual.exists():
        arquivos.renomear(velha, p.semente)
        log.info("semente das tabelas da bolsa recuperada de uma troca interrompida")
    if p.atual.is_dir() or p.semente.is_dir():
        return ""
    origem = dados / referencias.PASTA_BAIXADA
    achados = [n for n in ARQUIVOS if (origem / n).is_file()]
    if not achados:
        return ""
    info = referencias.info_pacote(origem)
    rotulo = f"pacote de {info[1]:%d/%m/%Y}" if info else "pacote baixado"
    temporaria = p.base / "semente.tmp"
    arquivos.apagar_pasta(temporaria)
    temporaria.mkdir(parents=True)
    for n in achados:
        shutil.copy2(origem / n, temporaria / n)
    try:
        provedor.validar(temporaria)
    except CoirError as erro:
        arquivos.apagar_pasta(temporaria, tolerar=True)
        log.warning("tabelas da bolsa do pacote baixado não servem de semente: %s", erro)
        return ""
    arquivos.renomear(temporaria, p.semente)
    (p.base / ROTULO_SEMENTE).write_text(rotulo, encoding="utf-8")
    log.info("tabelas da bolsa semeadas do %s", rotulo)
    return rotulo


def usar_semente(dados: Path) -> bool:
    """Sem nenhuma tabela da bolsa em uso, passa a usar as da semente, sem consultar nada: quem não
    autoriza a consulta continua com os dados que já tinha. Não conta como coleta."""
    p = Pastas(dados)
    if p.atual.is_dir() or not _TRAVA.acquire(blocking=False):
        return False  # com uma coleta em andamento, é ela que parte da semente
    try:
        semear(dados)
        if p.atual.is_dir() or not p.semente.is_dir():
            return False
        _aplicar(p, [ColetaLocal(data=date.min)], None, Resultado(data=date.min), dia="")
    except (CoirError, OSError) as erro:  # o app abre; a coleta tenta de novo
        log.warning("tabelas da bolsa guardadas não entraram em uso: %s", erro)
        return False
    finally:
        _TRAVA.release()
    log.info("tabelas da bolsa em uso: as guardadas da versão anterior")
    return True


def trazer(dados: Path, antigas: Mapping[str, str], rotulo: str) -> Trazidas:
    """Junta às tabelas em uso o histórico de uma versão anterior que o usuário ainda tem
    (``historico_b3.procurar``). Nada do que está em uso sai; ``voltar`` desfaz. Não consulta a
    bolsa nem conta como coleta."""
    p = Pastas(dados)
    with _travada():
        recuperar(dados)
        semear(dados)
        antes = _textos(_base(p))
        try:
            depois, resumo = juntar_tabelas(antes, antigas)
            semente, _ = juntar_tabelas(_textos(p.semente), antigas)
        except GeracaoError as erro:
            raise ColetaB3Error(f"as tabelas dessa versão não servem: {erro}") from erro
        info = _estado(p.atual)
        resultado = Resultado(data=date.min, falhas=list(info.get("falhas", [])),
                              fontes=dict(info.get("fontes", {})))  # fmt: skip
        try:
            # antes da troca: ``refazer`` parte da semente, e sem ela perderia o histórico
            _guardar_semente(p, semente, rotulo)
            _instalar(p, depois, antes, {**info, "semente": rotulo}, resultado,
                      dia=str(info.get("data", "")))  # fmt: skip
        except OSError as erro:
            raise ColetaB3Error(f"não foi possível gravar o histórico ({erro}); as tabelas em uso "
                                "continuam") from erro  # fmt: skip
    for divergencia in resumo.divergencias:
        log.warning("evento da versão anterior fora, diverge do em uso: %s", divergencia)
    trazidas = Trazidas(
        eventos=contar(depois[EVENTOS]) - contar(antes.get(EVENTOS, "")),
        proventos=sum(contar(depois[n]) - contar(antes.get(n, "")) for n in (PROVENTOS, HISTORICO)),
        divergentes=len(resumo.divergencias),
    )  # fmt: skip
    log.info("histórico da bolsa trazido de %s: %d evento(s) e %d provento(s)", rotulo,
             trazidas.eventos, trazidas.proventos)  # fmt: skip
    return trazidas


def _guardar_semente(p: Pastas, textos: Mapping[str, str], rotulo: str) -> None:
    """Troca a semente de uma vez; queda no meio deixa ``semente.velha``, que ``semear`` retoma."""
    nova, velha = p.base / "semente.tmp", p.base / "semente.velha"
    for sobra in (nova, velha):
        arquivos.apagar_pasta(sobra)
    _gravar_tabelas(nova, textos)
    try:
        provedor.validar(nova)
    except CoirError as erro:
        arquivos.apagar_pasta(nova, tolerar=True)
        raise ColetaB3Error(f"as tabelas dessa versão não servem: {erro}") from erro
    if p.semente.exists():
        arquivos.renomear(p.semente, velha)
    try:
        arquivos.renomear(nova, p.semente)
    except OSError:
        if velha.exists() and not p.semente.exists():
            arquivos.renomear(velha, p.semente)
        raise
    (p.base / ROTULO_SEMENTE).write_text(rotulo, encoding="utf-8")
    arquivos.apagar_pasta(velha, tolerar=True)


# ------------------------------------------------------------------------------------ coleta
@dataclass
class Progresso:
    """A coleta em andamento: a pasta das respostas e quem já foi consultado."""

    pasta: str
    data: str
    feitos: list[str] = field(default_factory=list[str])
    falhas: list[str] = field(default_factory=list[str])

    @classmethod
    def ler(cls, caminho: Path) -> Progresso | None:
        info = _ler_json(caminho)
        try:
            return cls(**info) if isinstance(info, dict) else None
        except TypeError:
            return None

    def gravar(self, caminho: Path) -> None:
        _gravar_json(caminho, self.__dict__)


Avisar = Callable[[str], None]
Avancar = Callable[[int, int], None]  # quantos emissores já foram e o total


def coletar(
    dados: Path, banco: Path, agora: datetime, *, obter: consultas.Baixar | None = None,
    anos_nomes: Iterable[int] = (), extras: Iterable[str] = (), pausa: float = 0.2,
    esperar: Callable[[float], None] | None = None, avisar: Avisar | None = None,
    avancar: Avancar | None = None,
) -> Resultado:  # fmt: skip
    """Uma coleta. As fontes (empresas, fundos, cotações de cada ano) são independentes: a que
    falha fica com os dados anteriores e vai para ``Resultado.fontes``. Nenhuma respondeu:
    ColetaB3Error, e nada muda (a interrompida continua de onde parou na próxima). Sem a
    autorização do usuário: SemAutorizacaoError, sem nenhum pedido."""
    _exigir_autorizacao()
    if not _TRAVA.acquire(blocking=False):
        raise ColetaB3Error("já há uma coleta da bolsa em andamento")
    try:
        return _coletar(dados, banco, agora, _so_autorizado(obter), set(anos_nomes), set(extras),
                        pausa, esperar, avisar or (lambda _t: None),
                        avancar or (lambda _n, _total: None))  # fmt: skip
    except GeracaoError as erro:
        raise ColetaB3Error(f"coleta da bolsa não terminou: {erro}") from erro
    except OSError as erro:
        raise _sem_gravar(erro) from erro
    finally:
        _TRAVA.release()


def _coletar(dados: Path, banco: Path, agora: datetime, obter: consultas.Baixar,
             anos: set[int], extras: set[str], pausa: float,
             esperar: Callable[[float], None] | None, avisar: Avisar,
             avancar: Avancar) -> Resultado:  # fmt: skip
    p = Pastas(dados)
    recuperar(dados)
    semear(dados)
    hoje = agora.date()
    progresso = Progresso.ler(p.progresso)
    if progresso is None or progresso.data != hoje.isoformat():
        progresso = Progresso(pasta=hoje.isoformat(), data=hoje.isoformat())
    bruto = Bruto(p.bruto / progresso.pasta)
    progresso.gravar(p.progresso)
    resultado = Resultado(data=hoje)
    recusas_do_dia: dict[str, str] = bruto.ler_json(RECUSAS) or {}

    def tentar(fonte: str, acao: Callable[[], None]) -> None:
        """Uma fonte de cada vez: a falha de uma não impede as outras, e a que recusou hoje não é
        procurada de novo hoje."""
        if fonte in recusas_do_dia:
            resultado.fontes[fonte] = recusas_do_dia[fonte]
            return
        try:
            acao()
        except consultas.BolsaRecusouError as erro:
            resultado.fontes[fonte] = recusas_do_dia[fonte] = f"{erro}; nova tentativa amanhã"
            bruto.gravar_json(RECUSAS, recusas_do_dia)
        except GeracaoError as erro:
            resultado.fontes[fonte] = str(erro)
        except RESPOSTA_RUIM as erro:  # veio, mas noutro formato
            resultado.fontes[fonte] = f"resposta fora do formato esperado ({type(erro).__name__})"
        if fonte in resultado.fontes:
            log.warning("fonte da bolsa sem dados novos: %s: %s", fonte, resultado.fontes[fonte])

    nomes: dict[str, str] = {}
    lista_fundos: list[Mapping[str, object]] = []

    def baixar_empresas() -> None:
        lista = bruto.ler_json("empresas")
        if lista is None:
            lista = consultas.empresas(obter)
        nomes.update(nomes_de_pregao(lista))  # antes de guardar: fora do formato falha aqui
        if "empresas" not in bruto.indice:
            bruto.gravar_json("empresas", lista)

    def baixar_fundos() -> None:
        lista = bruto.ler_json("fundos")
        if lista is None:
            lista = consultas.tipos_de_fundo(obter)
            bruto.gravar_json("fundos", lista)
        lista_fundos.extend(lista)

    avisar("Baixando a lista de companhias e de fundos")
    tentar(EMPRESAS, baixar_empresas)
    tentar(FUNDOS, baixar_fundos)

    refs = referencias.carregar(referencias.pasta_efetiva(dados))
    alvos = raizes(tickers_do_banco(banco) | extras, refs.contratos)
    # quem ficou sem resposta da última vez vai para o fim: no começo, as mesmas três parariam
    # toda coleta (limite de falhas seguidas) antes de chegar às outras. Das demais, primeiro a
    # nunca consultada e a de consulta mais antiga: se a bolsa parar no meio, a próxima completa
    antes = _estado(p.atual)
    devendo = {*progresso.falhas, *antes.get("falhas", ())}
    consulta_em: Mapping[str, str] = antes.get("emissores", {})
    companhias = sorted(alvos & set(nomes),
                        key=lambda e: (e in devendo, consulta_em.get(e, ""), e))  # fmt: skip
    siglas = {str(f.get("acronym")) for f in lista_fundos}
    fundos = consultas.fundos_a_detalhar(lista_fundos, alvos & siglas, renda_fixa=bool(anos))
    resultado.emissores = len(alvos & (set(nomes) | siglas))

    # já respondeu hoje (outra coleta do dia, ou a interrompida): não consulta de novo
    feitos = {e for e in companhias
              if {f"eventos/{e}", f"historico/{e}"} <= bruto.indice.keys()}  # fmt: skip
    feitos |= {s for f in fundos if f"fundos/{(s := str(f.get('acronym')))}" in bruto.indice}
    falhas = set(progresso.falhas) - feitos
    progresso.feitos = sorted(feitos)
    total = len(companhias) + len(fundos)

    def consultar_empresas() -> None:
        consulta = consultas.Consultas(obter, pausa, esperar=esperar)
        for n, emissor in enumerate(companhias, 1):
            if emissor in feitos:
                continue
            avisar(f"Consultando a bolsa: {n} de {total} ({emissor})")
            avancar(n, total)
            try:
                eventos = consulta.eventos(emissor)
                if eventos is not None:
                    bruto.gravar_json(f"eventos/{emissor}", eventos)
                historico = consulta.historico(emissor, nomes[emissor])
                if historico is not None:
                    bruto.gravar_json(f"historico/{emissor}", historico)
            except consultas.ColetaError:  # a que para a fonte também ficou sem resposta
                _marcar(progresso, feitos, falhas, emissor, False)
                raise
            _marcar(progresso, feitos, falhas, emissor,
                    eventos is not None and historico is not None)  # fmt: skip
            progresso.gravar(p.progresso)

    def consultar_fundos() -> None:
        consulta = consultas.Consultas(obter, pausa, esperar=esperar)
        for n, fundo in enumerate(fundos, len(companhias) + 1):
            sigla = str(fundo.get("acronym"))
            if sigla in feitos:
                continue
            avisar(f"Consultando a bolsa: {n} de {total} ({sigla})")
            avancar(n, total)
            detalhe = consulta.fundo(fundo)
            if detalhe is not None:
                bruto.gravar_json(f"fundos/{sigla}", detalhe)
            _marcar(progresso, feitos, falhas, sigla, detalhe is not None)
            progresso.gravar(p.progresso)

    if EMPRESAS not in resultado.fontes:
        tentar(EMPRESAS, consultar_empresas)
    if FUNDOS not in resultado.fontes:
        tentar(FUNDOS, consultar_fundos)
    resultado.consultados = total

    sufixos = {r["sufixo"] for r in ler_csv(
        referencias.pasta_efetiva(dados) / "sufixos_especificacao.csv")}  # fmt: skip

    def baixar_cotacoes(ano: int) -> None:
        avisar(f"Baixando os nomes de pregão de {ano} (arquivo grande, alguns minutos)")
        zipado = consultas.cotahist(ano, obter)
        try:
            linhas = ler_nomes(zipado, sufixos)
        except (zipfile.BadZipFile, IndexError, UnicodeDecodeError, OSError) as erro:
            raise consultas.ColetaError(f"COTAHIST de {ano} ilegível: {erro}") from erro
        bruto.gravar(f"nomes/{ano}", json.dumps(linhas, ensure_ascii=False).encode(),
                     sha=hashlib.sha256(zipado).hexdigest())  # fmt: skip
        resultado.anos_nomes.append(ano)

    for ano in sorted(a for a in anos if ANO_NOMES_DESDE <= a <= hoje.year):
        if f"nomes/{ano}" not in bruto.indice:
            tentar(fonte_cotacoes(ano), partial(baixar_cotacoes, ano))

    if resultado.fontes and not set(bruto.indice) - {RECUSAS, CADASTRO, "instrumentos",
                                                     "companhias"}:  # fmt: skip
        raise consultas.ColetaError(aviso_fontes(resultado.fontes))
    avisar("Conferindo e gravando as tabelas da bolsa")
    em_uso = _estado(p.atual)
    dia = None
    if {EMPRESAS, FUNDOS} & resultado.fontes.keys():
        # faltou uma das listas: a data continua a da última coleta completa (as telas não dizem
        # que está em dia, e a próxima abertura tenta de novo), e quem faltava segue faltando
        dia = str(em_uso.get("data", ""))
        falhas |= set(em_uso.get("falhas", ())) - feitos
    resultado.falhas = sorted(falhas)
    bruto.gravar_json("coleta", {"data": hoje.isoformat(),
                                 "completa": dia in (None, hoje.isoformat())})  # fmt: skip
    # o cadastro importado hoje já entrou na importação dele
    coleta = replace(ler_bruto(bruto.pasta), instrumentos=None, companhias=None)
    resumo = _aplicar(p, [coleta], progresso, resultado, dia=dia)
    resultado.eventos_novos, resultado.nomes_novos = len(resumo[0]), len(resumo[1])
    p.progresso.unlink(missing_ok=True)
    return resultado


def _marcar(progresso: Progresso, feitos: set[str], falhas: set[str], emissor: str,
            ok: bool) -> None:  # fmt: skip
    feitos.add(emissor)
    progresso.feitos = sorted(feitos)
    if ok:
        falhas.discard(emissor)
    else:
        falhas.add(emissor)
    progresso.falhas = sorted(falhas)


def _aplicar(p: Pastas, coletas: Sequence[ColetaLocal], progresso: Progresso | None,
             resultado: Resultado, info: Mapping[str, Any] | None = None,
             comparar: Mapping[str, str] | None = None,
             dia: str | None = None) -> tuple[list[str], list[str]]:  # fmt: skip
    """Gera as tabelas sobre as em uso (ou sobre a semente), valida e troca as pastas. ``info`` e
    ``comparar`` (refazer): o estado e as tabelas da coleta que está sendo substituída. ``dia``: a
    data de coleta a registrar (None: a do resultado; "": nenhuma coleta ainda)."""
    base = _base(p)
    anteriores = _textos(base)
    eventos: list[str] = []
    nomes: list[str] = []
    pasta = base
    preparo = p.base / "preparo"
    textos: dict[str, str] = dict(anteriores)
    for coleta in coletas:
        textos, resumo = gerar_local(pasta, coleta)
        eventos += resumo.eventos_novos
        nomes += resumo.nomes_novos
        arquivos.apagar_pasta(preparo)
        _gravar_tabelas(preparo, textos)
        pasta = preparo
    info = dict(_estado(p.atual) if info is None else info)
    if base == p.semente:  # em uso, só diz que tem o histórico a que partiu dele
        info["semente"] = _rotulo_semente(p)
    _instalar(p, textos, anteriores, info, resultado, comparar, progresso, dia)
    return eventos, nomes


def _instalar(p: Pastas, textos: Mapping[str, str], anteriores: Mapping[str, str],
              info: Mapping[str, Any], resultado: Resultado,
              comparar: Mapping[str, str] | None = None, progresso: Progresso | None = None,
              dia: str | None = None) -> None:  # fmt: skip
    """Confere os textos novos e troca as pastas (``anteriores``: os em uso)."""
    motivos = recusas(anteriores if comparar is None else comparar, textos)
    arquivos.apagar_pasta(p.base / "preparo", tolerar=True)
    if motivos:
        raise ColetaB3Error("coleta recusada (as tabelas em uso continuam): " + "; ".join(motivos))
    cobertura: dict[str, str] = dict(info.get("emissores", {}))
    if progresso is not None:
        for emissor in set(progresso.feitos) - set(progresso.falhas):
            cobertura[emissor] = resultado.data.isoformat()
    dia = resultado.data.isoformat() if dia is None else dia
    estado = {"formato": FORMATO, "data": dia, "emissores": cobertura,
              "falhas": resultado.falhas, "fontes": resultado.fontes,
              "semente": str(info.get("semente", ""))}  # fmt: skip
    arquivos.apagar_pasta(p.novo)
    _gravar_tabelas(p.novo, textos)
    _gravar_json(p.novo / ESTADO, estado)
    arquivos.selar(p.novo)
    try:
        provedor.validar(p.novo)
    except CoirError as erro:
        arquivos.apagar_pasta(p.novo, tolerar=True)
        raise ColetaB3Error(f"coleta recusada (as tabelas em uso continuam): {erro}") from erro
    resultado.mudou = textos != anteriores
    _trocar(p)


def _textos(pasta: Path | None) -> dict[str, str]:
    return {n: (pasta / n).read_text(encoding="utf-8") for n in ARQUIVOS
            if pasta is not None and (pasta / n).is_file()}  # fmt: skip


def _rotulo_semente(p: Pastas) -> str:
    """De onde veio a semente (gravado por ``semear``); "" sem semente."""
    if not p.semente.is_dir():
        return ""
    try:
        return (p.base / ROTULO_SEMENTE).read_text(encoding="utf-8").strip() or "pacote baixado"
    except OSError:
        return "pacote baixado"


def _gravar_tabelas(pasta: Path, textos: Mapping[str, str]) -> None:
    pasta.mkdir(parents=True, exist_ok=True)
    for nome, texto in textos.items():
        (pasta / nome).write_text(texto, encoding="utf-8", newline="")


def _trocar(p: Pastas) -> None:
    """``novo`` passa a ser ``atual``; o ``atual`` vira ``anterior``. A anterior velha só é apagada
    depois da troca; falha no meio desfaz (ou, se nem isso der, ``recuperar`` refaz)."""
    velha = p.base / "anterior.apagar"
    arquivos.apagar_pasta(velha)
    try:
        if p.anterior.exists():
            arquivos.renomear(p.anterior, velha)
        if p.atual.exists():
            arquivos.renomear(p.atual, p.anterior)
        try:
            arquivos.renomear(p.novo, p.atual)
        except OSError:
            if p.anterior.exists() and not p.atual.exists():
                arquivos.renomear(p.anterior, p.atual)
            if velha.exists() and not p.anterior.exists():
                arquivos.renomear(velha, p.anterior)
            raise
    except OSError as erro:
        recuperar(p.base.parent)
        raise ColetaB3Error(f"não foi possível trocar as tabelas da bolsa ({erro}); seguem as "
                            "de antes") from erro  # fmt: skip
    finally:
        referencias.limpar_caches()
    arquivos.apagar_pasta(velha, tolerar=True)


# ------------------------------------------------------------------ cadastro de instrumentos
@dataclass(frozen=True)
class Cadastro:
    """O cadastro de instrumentos em uso: a data do arquivo (None sem nenhum) e os ativos das
    notas e das movimentações de depois dela que ele não tem (hora de importar um novo)."""

    data: date | None
    faltam: tuple[str, ...] = ()


@dataclass(frozen=True)
class CadastroImportado:
    data: date
    novos: int  # ativos que o cadastro em uso não tinha
    mudou: bool


def _base(p: Pastas) -> Path | None:
    return p.atual if p.atual.is_dir() else (p.semente if p.semente.is_dir() else None)


def _instrumentos(pasta: Path | None) -> list[dict[str, str]]:
    if pasta is None or not (pasta / INSTRUMENTOS).is_file():
        return []
    return ler_csv(pasta / INSTRUMENTOS)


def cadastro(dados: Path, banco: Path) -> Cadastro:
    """O evento da bolsa vem por ISIN, e é o cadastro que diz de que ticker ele é: ativo novo fora
    do cadastro pode ficar sem o desdobramento dele. Só ação, unit e fundo (o código padrão, o
    mesmo da ligação ISIN -> ticker); não conta quem só aparece antes da data do cadastro (já
    podia não ser negociado)."""
    tabela = _instrumentos(Pastas(dados).atual)
    data = date.fromisoformat(em_uso) if (em_uso := data_em_uso(tabela)) else None
    if not banco.is_file():
        return Cadastro(data)
    notas = select(Operacao.papel).join(NotaCorretagem, Operacao.nota_id == NotaCorretagem.id)
    movimentos = select(MovimentacaoB3.codigo)
    if data is not None:
        notas = notas.where(NotaCorretagem.data_pregao > data)
        movimentos = movimentos.where(MovimentacaoB3.data > data)
    with conectar(banco) as fabrica, fabrica() as sessao:
        codigos = {*sessao.scalars(notas.distinct()), *sessao.scalars(movimentos.distinct())}
    conhecidos = {r["ticker"] for r in tabela}
    faltam = {c for c in codigos - conhecidos if RE_TICKER_PADRAO.match(c or "")}
    return Cadastro(data, tuple(sorted(faltam)))


def importar_cadastro(dados: Path, conteudo: bytes, hoje: date,
                      nome: str = "") -> CadastroImportado:  # fmt: skip
    """O arquivo "Cadastro de Instrumentos" da bolsa, que o usuário baixou pelo navegador. Entra
    como uma coleta: conferido antes, trocado de uma vez, guardado para ``refazer`` e desfeito por
    ``voltar``. Não conta como coleta (a data dela e os emissores consultados não mudam). ``nome`` é
    o do arquivo: no formato de hoje, só ele diz a data."""
    p = Pastas(dados)
    with _travada():
        recuperar(dados)
        semear(dados)
        try:
            data = data_do_cadastro(conteudo, nome)
            em_uso = data_em_uso(_instrumentos(_base(p)))
            if data > hoje:
                raise ColetaB3Error(f"o cadastro é de {data:%d/%m/%Y}, uma data futura")
            if data.isoformat() < em_uso:
                raise ColetaB3Error(
                    f"o cadastro é de {data:%d/%m/%Y}, mais antigo que o em uso "
                    f"({date.fromisoformat(em_uso):%d/%m/%Y})")  # fmt: skip
            companhias = _ultima_lista(p)
            coleta = ColetaLocal(data=hoje, instrumentos=conteudo, cadastro_de=data,
                                 companhias=companhias)  # fmt: skip
            antes = _textos(_base(p))
            depois, _ = gerar_local(_base(p), coleta)
            novos = contar(depois[INSTRUMENTOS]) - contar(antes.get(INSTRUMENTOS, ""))
            if p.atual.is_dir() and depois == antes:
                return CadastroImportado(data, 0, mudou=False)
            info = _estado(p.atual)
            resultado = Resultado(data=hoje, falhas=list(info.get("falhas", [])),
                                  fontes=dict(info.get("fontes", {})))  # fmt: skip
            _aplicar(p, [coleta], None, resultado, dia=str(info.get("data", "")))
        except GeracaoError as erro:
            raise ColetaB3Error(f"arquivo recusado (o cadastro em uso continua): {erro}") from erro
        try:  # só depois de aceito: arquivo recusado não pode voltar no refazer
            bruto = Bruto(p.bruto / hoje.isoformat())
            bruto.gravar_json(CADASTRO, {"data": hoje.isoformat(), "arquivo": data.isoformat()})
            if companhias is not None and "empresas" not in bruto.indice:
                bruto.gravar_json("companhias", companhias)
            bruto.gravar("instrumentos", conteudo)
        except OSError as erro:
            log.warning("cadastro importado em uso, mas não guardado para refazer: %s", erro)
    log.info("cadastro de instrumentos de %s importado: %d ativo(s) novo(s)", data, novos)
    return CadastroImportado(data, novos, mudou=True)


def _ultima_lista(p: Pastas) -> Any:
    """A lista de companhias da coleta mais recente (o nome de pregão de cada emissor)."""
    pastas = sorted((d for d in p.bruto.iterdir() if d.is_dir()), reverse=True) \
        if p.bruto.is_dir() else []  # fmt: skip
    for d in pastas:
        bruto = Bruto(d)
        for nome in ("empresas", "companhias"):
            if (lista := bruto.ler_json(nome)) is not None:
                return lista
    return None


def voltar(dados: Path) -> None:
    """Troca as tabelas da bolsa em uso pelas da coleta anterior (e vice-versa)."""
    p = Pastas(dados)
    if not p.anterior.is_dir():
        raise ColetaB3Error("não há coleta anterior da bolsa")
    faltam = [n for n in (*ARQUIVOS, ESTADO) if not (p.anterior / n).is_file()]
    try:
        if faltam:
            raise ConfiguracaoError(f"faltam {', '.join(faltam)}")
        provedor.validar(p.anterior)
    except CoirError as erro:
        raise ColetaB3Error(f"a coleta anterior da bolsa está incompleta: {erro}") from erro
    with _travada():
        try:
            arquivos.apagar_pasta(p.troca)
            if p.atual.exists():
                arquivos.renomear(p.atual, p.troca)
            try:
                arquivos.renomear(p.anterior, p.atual)
            except OSError:
                if p.troca.exists() and not p.atual.exists():
                    arquivos.renomear(p.troca, p.atual)
                raise
            if p.troca.exists():
                arquivos.renomear(p.troca, p.anterior)
        except OSError as erro:
            recuperar(dados)
            raise ColetaB3Error(f"não foi possível voltar ({erro}); seguem as de antes") from erro
        finally:
            referencias.limpar_caches()


def refazer(dados: Path, hoje: date) -> Resultado:
    """Refaz as tabelas da bolsa sem rede: da semente (ou do zero), aplicando as respostas
    guardadas de todas as coletas, em ordem. Para tabela em uso estragada ou apagada."""
    p = Pastas(dados)
    pastas = sorted(d for d in p.bruto.iterdir() if d.is_dir()) if p.bruto.is_dir() else []
    coletas: list[ColetaLocal] = []
    dias: list[date] = []  # das coletas completas; o cadastro importado não é uma
    for d in pastas:
        bruto = Bruto(d)
        info_coleta = bruto.ler_json("coleta")
        tem_coleta = info_coleta is not None
        if (
            not tem_coleta and bruto.ler_json(CADASTRO) is None
        ):  # coleta interrompida antes de terminar
            log.warning("respostas de %s fora: coleta sem fim registrado", d.name)
            continue
        coletas.append(ler_bruto(d))  # resposta alterada ou ilegível falha alto
        if tem_coleta and info_coleta.get("completa", True):
            dias.append(coletas[-1].data)
    if not coletas:
        raise ColetaB3Error("nenhuma coleta guardada para refazer as tabelas da bolsa")
    resultado = Resultado(data=max(dias or [c.data for c in coletas]))
    with _travada():
        info: dict[str, Any] | None = None
        comparar: dict[str, str] | None = None
        if p.atual.is_dir():  # parte da semente: a em uso pode estar estragada
            info = _estado(p.atual)
            resultado.falhas = list(info.get("falhas", []))
            resultado.fontes = dict(info.get("fontes", {}))
            try:  # em uso boa: as refeitas não podem encolher em relação a ela
                provedor.validar(p.atual)
                comparar = _textos(p.atual)
            except CoirError:
                log.warning("tabelas da bolsa em uso inválidas: refeitas sem comparar com elas")
            arquivos.apagar_pasta(p.troca)
            try:
                arquivos.renomear(p.atual, p.troca)
            except OSError as erro:
                raise ColetaB3Error(f"não foi possível refazer ({erro}); nada mudou") from erro
        try:
            _aplicar(p, coletas, None, resultado, info, comparar, None if dias else "")
        except (CoirError, GeracaoError, OSError):
            if p.troca.is_dir() and not p.atual.exists():
                arquivos.renomear(p.troca, p.atual)
            referencias.limpar_caches()
            raise
        if p.troca.is_dir():
            arquivos.apagar_pasta(p.anterior)
            arquivos.renomear(p.troca, p.anterior)
    log.info("tabelas da bolsa refeitas de %d coleta(s) guardada(s) até %s", len(coletas), hoje)
    return resultado
