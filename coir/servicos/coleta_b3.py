"""Coleta das tabelas da bolsa neste computador (ADR 0006).

Cada computador coleta o que usa: as listas gerais da bolsa (cadastro de instrumentos, companhias,
fundos de cada tipo) e, só dos emissores que aparecem nas notas e nos arquivos da B3 de todos os
titulares (inclusive posições encerradas), os eventos, os proventos e o detalhe do fundo. As
consultas levam só o código do emissor ou o nome de pregão: nada de CPF, conta ou quantidade.

Pastas em ``<dados>/b3_local``:

- ``atual/``: as 9 tabelas em uso e ``coleta.json`` (data, cobertura por emissor, falhas);
- ``anterior/``: as da coleta anterior (botão "voltar à anterior");
- ``novo/``: o preparo; só vira ``atual`` depois de validado, numa troca de nomes de pasta;
- ``semente/``: as tabelas da bolsa do pacote baixado antes desta versão (o histórico que a bolsa
  já não lista), copiadas uma vez;
- ``bruto/<data>/``: as respostas do dia, compactadas, com o SHA-256 de cada uma em
  ``indice.json`` (refazer as tabelas sem rede, depurar). Outra coleta no mesmo dia (importar de
  novo, coleta interrompida) reaproveita as listas gerais e só consulta quem ainda não respondeu;
- ``progresso.json``: quem ficou sem resposta na coleta em andamento.

Correção automática só da coleta: nova tentativa, refazer pelas respostas guardadas, voltar à
anterior. Nunca inventa evento nem ajusta quantidade.
"""

from __future__ import annotations

import gzip
import hashlib
import json
import logging
import os
import shutil
import threading
import zipfile
from collections.abc import Callable, Collection, Iterable, Iterator, Mapping, Sequence
from contextlib import contextmanager
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Any

from sqlalchemy import select

from coir import referencias
from coir.coleta import b3 as consultas
from coir.coleta.gerar import GeracaoError, ler_csv, nomes_de_pregao
from coir.coleta.historico import ler_nomes
from coir.coleta.local import ARQUIVOS, ColetaLocal, gerar_local, recusas
from coir.db.modelos import MovimentacaoB3, NegociacaoB3, PosicaoB3, TickerHistorico
from coir.db.sessao import conectar
from coir.erros import CoirError, ConfiguracaoError, NomeSemCadastroError
from coir.fontes.provedores import b3 as provedor
from coir.parsing.extrair import Rejeitada

log = logging.getLogger(__name__)
BASE = "b3_local"
ESTADO = "coleta.json"
INDICE = "indice.json"
PROGRESSO = "progresso.json"
FORMATO = 1
DIAS_AO_ABRIR = 7  # ao abrir o app, coleta em segundo plano se a última tem mais dias que isto
ANO_NOMES_DESDE = 2008  # primeiro ano com nota (o COTAHIST de antes não serve)
RE_RAIZ_VALIDA = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
ROTULO_SEMENTE = "semente.txt"  # de onde veio a semente (ex.: "pacote de 11/11/2026")
TENTATIVAS_RENOMEAR = 5
_TRAVA = threading.Lock()  # uma coleta por vez neste processo (abrir o app x importar notas)


class ColetaB3Error(CoirError):
    """A coleta não terminou; as tabelas em uso continuam as mesmas."""


@contextmanager
def _travada() -> Iterator[None]:
    """A trava da coleta sem esperar: com uma coleta em andamento (minutos), voltar ou refazer
    falham na hora em vez de prender a tela."""
    if not _TRAVA.acquire(blocking=False):
        raise ColetaB3Error("há uma coleta da bolsa em andamento; tente quando ela terminar")
    try:
        yield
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
                    semente=str(info.get("semente", "")))  # fmt: skip


def recuperar(dados: Path) -> bool:
    """O programa fechou no meio de uma troca de pastas: ``atual`` sumiu. Põe de volta a nova
    (já validada antes da troca) ou a anterior. Devolve se mexeu em algo."""
    p = Pastas(dados)
    if p.atual.is_dir():
        return False
    for origem in (p.novo, p.troca, p.anterior):
        if origem.is_dir() and (origem / ESTADO).is_file():
            try:
                provedor.validar(origem)
            except CoirError as erro:
                log.warning("tabelas da bolsa em %s fora: %s", origem.name, erro)
                continue
            try:
                _renomear(origem, p.atual)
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
    """Todos os códigos que já apareceram nas notas e nos arquivos da B3, de todos os titulares
    (posição encerrada também: o evento dela ainda muda o custo do que foi vendido)."""
    if not banco.is_file():
        return set()
    with conectar(banco) as fabrica, fabrica() as sessao:
        codigos: set[str] = set(sessao.scalars(select(TickerHistorico.ticker).distinct()))
        for coluna in (MovimentacaoB3.codigo, NegociacaoB3.codigo, PosicaoB3.codigo):
            codigos.update(sessao.scalars(select(coluna).distinct()))
    return {c.strip().upper() for c in codigos if c}


def raizes(tickers: Iterable[str], futuros: Collection[str] = ()) -> set[str]:
    """Código de 4 letras do emissor de cada ticker (PETR4 -> PETR, HGLG11 -> HGLG, opção
    PETRK380 -> PETR). Contrato futuro (WINZ24) fica de fora pela raiz do contrato."""
    saida: set[str] = set()
    for t in tickers:
        if len(t) < 5 or t[0] not in RE_RAIZ_VALIDA or any(t.startswith(f) for f in futuros):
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
        destino.parent.mkdir(parents=True, exist_ok=True)
        temporario = destino.with_name(destino.name + ".tmp")
        temporario.write_bytes(gzip.compress(conteudo, mtime=0))
        os.replace(temporario, destino)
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
    caminho.parent.mkdir(parents=True, exist_ok=True)
    temporario = caminho.with_name(caminho.name + ".tmp")
    temporario.write_text(json.dumps(valor, ensure_ascii=False, indent=1, sort_keys=True),
                          encoding="utf-8")  # fmt: skip
    os.replace(temporario, caminho)


def ler_bruto(pasta: Path) -> ColetaLocal:
    """A coleta guardada numa pasta de respostas (para gerar ou refazer as tabelas)."""
    bruto = Bruto(pasta)
    info = bruto.ler_json("coleta") or {}
    try:
        dia = date.fromisoformat(str(info["data"]))
    except (KeyError, ValueError) as erro:
        raise ColetaB3Error(f"respostas sem data em {pasta.name}") from erro
    eventos = {e: v for e in bruto.nomes("eventos/") if (v := bruto.ler_json(f"eventos/{e}"))
               is not None}  # fmt: skip
    historico = {e: v for e in bruto.nomes("historico/")
                 if (v := bruto.ler_json(f"historico/{e}")) is not None}  # fmt: skip
    fundos = [v for f in bruto.nomes("fundos/") if (v := bruto.ler_json(f"fundos/{f}"))]
    nomes = [linha for a in bruto.nomes("nomes/") for linha in bruto.ler_json(f"nomes/{a}") or []]
    return ColetaLocal(data=dia, instrumentos=bruto.ler("instrumentos"),
                       empresas=bruto.ler_json("empresas"), tipos_fundo=bruto.ler_json("fundos"),
                       fundos=fundos, eventos=eventos, historico=historico,
                       nomes=nomes)  # fmt: skip


# ---------------------------------------------------------------------------------- semente
def semear(dados: Path) -> str:
    """Primeira vez: as tabelas da bolsa do pacote baixado antes desta versão viram o ponto de
    partida (o histórico que a bolsa não lista mais: evento antigo, nome de pregão antigo). Sem
    pacote baixado, começa vazio. Devolve de onde veio ("" sem semente)."""
    p = Pastas(dados)
    if p.atual.is_dir() or p.semente.is_dir():
        return ""
    origem = dados / referencias.PASTA_BAIXADA
    achados = [n for n in ARQUIVOS if (origem / n).is_file()]
    if not achados:
        return ""
    info = referencias.info_pacote(origem)
    rotulo = f"pacote de {info[1]:%d/%m/%Y}" if info else "pacote baixado"
    temporaria = p.base / "semente.tmp"
    shutil.rmtree(temporaria, ignore_errors=True)
    temporaria.mkdir(parents=True)
    for n in achados:
        shutil.copy2(origem / n, temporaria / n)
    try:
        provedor.validar(temporaria)
    except CoirError as erro:
        shutil.rmtree(temporaria, ignore_errors=True)
        log.warning("tabelas da bolsa do pacote baixado não servem de semente: %s", erro)
        return ""
    temporaria.rename(p.semente)
    (p.base / ROTULO_SEMENTE).write_text(rotulo, encoding="utf-8")
    log.info("tabelas da bolsa semeadas do %s", rotulo)
    return rotulo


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


def coletar(
    dados: Path, banco: Path, agora: datetime, *, obter: consultas.Baixar = consultas.baixar,
    anos_nomes: Iterable[int] = (), extras: Iterable[str] = (), pausa: float = 0.2,
    esperar: Callable[[float], None] | None = None, avisar: Avisar | None = None,
) -> Resultado:  # fmt: skip
    """Uma coleta. Sem internet, bolsa fora do ar ou resposta fora do formato: ColetaB3Error, e
    as tabelas em uso continuam as mesmas (a interrompida continua de onde parou na próxima)."""
    if not _TRAVA.acquire(blocking=False):
        raise ColetaB3Error("já há uma coleta da bolsa em andamento")
    try:
        return _coletar(dados, banco, agora, obter, set(anos_nomes), set(extras), pausa,
                        esperar, avisar or (lambda _t: None))  # fmt: skip
    except GeracaoError as erro:
        raise ColetaB3Error(f"coleta da bolsa não terminou: {erro}") from erro
    finally:
        _TRAVA.release()


def _coletar(dados: Path, banco: Path, agora: datetime, obter: consultas.Baixar,
             anos: set[int], extras: set[str], pausa: float,
             esperar: Callable[[float], None] | None, avisar: Avisar) -> Resultado:  # fmt: skip
    p = Pastas(dados)
    recuperar(dados)
    semear(dados)
    hoje = agora.date()
    progresso = Progresso.ler(p.progresso)
    if progresso is None or progresso.data != hoje.isoformat():
        progresso = Progresso(pasta=hoje.isoformat(), data=hoje.isoformat())
    bruto = Bruto(p.bruto / progresso.pasta)
    bruto.gravar_json("coleta", {"data": hoje.isoformat()})
    progresso.gravar(p.progresso)
    resultado = Resultado(data=hoje)

    avisar("Baixando o cadastro de instrumentos da bolsa")
    if bruto.ler("instrumentos") is None:
        _, conteudo = consultas.instrumentos(hoje, obter)
        bruto.gravar("instrumentos", conteudo)
    avisar("Baixando a lista de companhias e de fundos")
    empresas = bruto.ler_json("empresas")
    if empresas is None:
        empresas = consultas.empresas(obter)
        bruto.gravar_json("empresas", empresas)
    lista_fundos = bruto.ler_json("fundos")
    if lista_fundos is None:
        lista_fundos = consultas.tipos_de_fundo(obter)
        bruto.gravar_json("fundos", lista_fundos)

    refs = referencias.carregar(referencias.pasta_efetiva(dados))
    futuros = {c.raiz for c in refs.contratos}
    alvos = raizes(tickers_do_banco(banco) | extras, futuros)
    nomes = nomes_de_pregao(empresas)
    companhias = sorted(alvos & set(nomes))
    siglas = {str(f.get("acronym")) for f in lista_fundos}
    fundos = consultas.fundos_a_detalhar(lista_fundos, alvos & siglas)
    resultado.emissores = len(alvos & (set(nomes) | siglas))

    consulta = consultas.Consultas(obter, pausa, esperar=esperar)
    # já respondeu hoje (outra coleta do dia, ou a interrompida): não consulta de novo
    feitos = {e for e in companhias
              if {f"eventos/{e}", f"historico/{e}"} <= bruto.indice.keys()}  # fmt: skip
    feitos |= {s for f in fundos if f"fundos/{(s := str(f.get('acronym')))}" in bruto.indice}
    falhas = set(progresso.falhas) - feitos
    progresso.feitos = sorted(feitos)
    total = len(companhias) + len(fundos)
    for n, emissor in enumerate(companhias, 1):
        if emissor in feitos:
            continue
        avisar(f"Consultando a bolsa: {n} de {total} ({emissor})")
        eventos = consulta.eventos(emissor)
        historico = consulta.historico(emissor, nomes[emissor])
        if eventos is not None:
            bruto.gravar_json(f"eventos/{emissor}", eventos)
        if historico is not None:
            bruto.gravar_json(f"historico/{emissor}", historico)
        _marcar(progresso, feitos, falhas, emissor, eventos is not None and historico is not None)
        progresso.gravar(p.progresso)
    for n, fundo in enumerate(fundos, len(companhias) + 1):
        sigla = str(fundo.get("acronym"))
        if sigla in feitos:
            continue
        avisar(f"Consultando a bolsa: {n} de {total} ({sigla})")
        detalhe = consulta.fundo(fundo)
        if detalhe is not None:
            bruto.gravar_json(f"fundos/{sigla}", detalhe)
        _marcar(progresso, feitos, falhas, sigla, detalhe is not None)
        progresso.gravar(p.progresso)
    resultado.consultados = total

    sufixos = {r["sufixo"] for r in ler_csv(
        referencias.pasta_efetiva(dados) / "sufixos_especificacao.csv")}  # fmt: skip
    for ano in sorted(a for a in anos if ANO_NOMES_DESDE <= a <= hoje.year):
        if f"nomes/{ano}" in bruto.indice:
            continue
        avisar(f"Baixando os nomes de pregão de {ano} (arquivo grande, alguns minutos)")
        zipado = consultas.cotahist(ano, obter)
        try:
            linhas = ler_nomes(zipado, sufixos)
        except (zipfile.BadZipFile, IndexError, UnicodeDecodeError, OSError) as erro:
            raise ColetaB3Error(f"COTAHIST de {ano} ilegível: {erro}") from erro
        bruto.gravar(f"nomes/{ano}", json.dumps(linhas, ensure_ascii=False).encode(),
                     sha=hashlib.sha256(zipado).hexdigest())  # fmt: skip
        resultado.anos_nomes.append(ano)

    avisar("Conferindo e gravando as tabelas da bolsa")
    resultado.falhas = sorted(falhas)
    resumo = _aplicar(p, [ler_bruto(bruto.pasta)], progresso, resultado)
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
             comparar: Mapping[str, str] | None = None) -> tuple[list[str], list[str]]:  # fmt: skip
    """Gera as tabelas sobre as em uso (ou sobre a semente), valida e troca as pastas. ``info`` e
    ``comparar`` (refazer): o estado e as tabelas da coleta que está sendo substituída."""
    base = p.atual if p.atual.is_dir() else (p.semente if p.semente.is_dir() else None)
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
        shutil.rmtree(preparo, ignore_errors=True)
        _gravar_tabelas(preparo, textos)
        pasta = preparo
    motivos = recusas(anteriores if comparar is None else comparar, textos)
    if motivos:
        shutil.rmtree(preparo, ignore_errors=True)
        raise ColetaB3Error("coleta recusada (as tabelas em uso continuam): " + "; ".join(motivos))
    info = _estado(p.atual) if info is None else info
    cobertura: dict[str, str] = dict(info.get("emissores", {}))
    if progresso is not None:
        for emissor in set(progresso.feitos) - set(progresso.falhas):
            cobertura[emissor] = resultado.data.isoformat()
    estado = {"formato": FORMATO, "data": resultado.data.isoformat(), "emissores": cobertura,
              "falhas": resultado.falhas,
              "semente": info.get("semente") or _rotulo_semente(p)}  # fmt: skip
    shutil.rmtree(p.novo, ignore_errors=True)
    _gravar_tabelas(p.novo, textos)
    shutil.rmtree(preparo, ignore_errors=True)
    _gravar_json(p.novo / ESTADO, estado)
    try:
        provedor.validar(p.novo)
    except CoirError as erro:
        shutil.rmtree(p.novo, ignore_errors=True)
        raise ColetaB3Error(f"coleta recusada (as tabelas em uso continuam): {erro}") from erro
    resultado.mudou = textos != anteriores
    _trocar(p)
    return eventos, nomes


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


def _renomear(origem: Path, destino: Path) -> None:
    """Rename com novas tentativas curtas: no Windows, antivírus e indexador prendem por instantes
    a pasta recém-gravada (WinError 5/32)."""
    for n in range(TENTATIVAS_RENOMEAR):
        try:
            origem.rename(destino)
            return
        except OSError:
            if n == TENTATIVAS_RENOMEAR - 1:
                raise
            threading.Event().wait(0.2 * (n + 1))


def _trocar(p: Pastas) -> None:
    """``novo`` passa a ser ``atual``; o ``atual`` vira ``anterior``. A anterior velha só é apagada
    depois da troca; falha no meio desfaz (ou, se nem isso der, ``recuperar`` refaz)."""
    velha = p.base / "anterior.apagar"
    shutil.rmtree(velha, ignore_errors=True)
    try:
        if p.anterior.exists():
            _renomear(p.anterior, velha)
        if p.atual.exists():
            _renomear(p.atual, p.anterior)
        try:
            _renomear(p.novo, p.atual)
        except OSError:
            if p.anterior.exists() and not p.atual.exists():
                _renomear(p.anterior, p.atual)
            if velha.exists() and not p.anterior.exists():
                _renomear(velha, p.anterior)
            raise
    except OSError as erro:
        recuperar(p.base.parent)
        raise ColetaB3Error(f"não foi possível trocar as tabelas da bolsa ({erro}); seguem as "
                            "de antes") from erro  # fmt: skip
    finally:
        referencias.limpar_caches()
    shutil.rmtree(velha, ignore_errors=True)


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
            shutil.rmtree(p.troca, ignore_errors=True)
            if p.atual.exists():
                _renomear(p.atual, p.troca)
            try:
                _renomear(p.anterior, p.atual)
            except OSError:
                if p.troca.exists() and not p.atual.exists():
                    _renomear(p.troca, p.atual)
                raise
            if p.troca.exists():
                _renomear(p.troca, p.anterior)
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
    coletas = []
    for d in pastas:
        if Bruto(d).ler_json("coleta") is None:  # coleta interrompida antes de terminar
            log.warning("respostas de %s fora: coleta sem fim registrado", d.name)
            continue
        coletas.append(ler_bruto(d))  # resposta alterada ou ilegível falha alto
    if not coletas:
        raise ColetaB3Error("nenhuma coleta guardada para refazer as tabelas da bolsa")
    resultado = Resultado(data=max(c.data for c in coletas))
    with _travada():
        info: dict[str, Any] | None = None
        comparar: dict[str, str] | None = None
        if p.atual.is_dir():  # parte da semente: a em uso pode estar estragada
            info = _estado(p.atual)
            resultado.falhas = list(info.get("falhas", []))
            try:  # em uso boa: as refeitas não podem encolher em relação a ela
                provedor.validar(p.atual)
                comparar = _textos(p.atual)
            except CoirError:
                log.warning("tabelas da bolsa em uso inválidas: refeitas sem comparar com elas")
            shutil.rmtree(p.troca, ignore_errors=True)
            try:
                _renomear(p.atual, p.troca)
            except OSError as erro:
                raise ColetaB3Error(f"não foi possível refazer ({erro}); nada mudou") from erro
        try:
            _aplicar(p, coletas, None, resultado, info, comparar)
        except (CoirError, GeracaoError):
            if p.troca.is_dir() and not p.atual.exists():
                _renomear(p.troca, p.atual)
            referencias.limpar_caches()
            raise
        if p.troca.is_dir():
            shutil.rmtree(p.anterior, ignore_errors=True)
            _renomear(p.troca, p.anterior)
    log.info("tabelas da bolsa refeitas de %d coleta(s) guardada(s) até %s", len(coletas), hoje)
    return resultado
