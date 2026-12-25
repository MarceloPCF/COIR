"""Atualização das tabelas de referência pelo pacote público (F7b, "Atualizar tudo").

Só download de dados públicos: o app consulta os releases ``referencias-AAAA.MM.DD`` do repositório
oficial no GitHub e baixa o zip; nada da carteira sai do PC. O zip só é usado se cada arquivo bater
com o SHA-256 do manifesto, o formato for um dos que esta versão lê e as tabelas carregarem sem
erro. A troca é de uma vez (``referencias/atual``), e a anterior fica em ``referencias/anterior``
para voltar.
Sem rede: mensagem, nada muda (vale o pacote em uso ou o da instalação).
"""

import csv
import hashlib
import http.client
import io
import json
import logging
import re
import urllib.error
import urllib.request
import zipfile
import zlib
from collections.abc import Callable
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Any

from coir import arquivos, fontes, referencias
from coir.config import VERSAO
from coir.erros import AtualizacaoError, ConfiguracaoError
from coir.fontes.provedores import b3

log = logging.getLogger(__name__)
REPOSITORIO = "MarceloPCF/COIR"
RELEASES = f"https://api.github.com/repos/{REPOSITORIO}/releases?per_page=100"
DOWNLOAD = f"https://github.com/{REPOSITORIO}/releases/download/{{prefixo}}"
PREFIXO = "referencias-"
MANIFESTO = "manifesto.json"
LIMITE = 50 * 1024 * 1024  # bytes do zip e do conteúdo descompactado (o pacote tem ~0,1 MB)
RE_NOME = re.compile(r"^[A-Za-z0-9_]+\.(csv|json|toml|md)$")  # arquivos de data/ (sem pasta)
Baixar = Callable[[str], bytes]


def baixar(url: str) -> bytes:
    """GET só para o GitHub (https), com limite de tamanho."""
    if not url.startswith(("https://api.github.com/", "https://github.com/")):
        raise AtualizacaoError(f"endereço fora do GitHub recusado: {url}")
    pedido = urllib.request.Request(
        url, headers={"User-Agent": f"COIR/{VERSAO}", "Accept": "application/octet-stream, */*"}
    )
    try:
        with urllib.request.urlopen(pedido, timeout=60) as resposta:
            dados: bytes = resposta.read(LIMITE + 1)
    except urllib.error.HTTPError as erro:
        motivo = (
            "limite de consultas à área de downloads atingido; tente mais tarde"
            if erro.code == 403
            else f"a área de downloads respondeu {erro.code}"
        )
        raise AtualizacaoError(f"{motivo}; nada foi alterado") from erro
    except (OSError, http.client.HTTPException) as erro:  # rede, SSL, resposta cortada
        raise AtualizacaoError(
            f"sem conexão com a área de downloads do COIR ({erro}); nada foi alterado"
        ) from erro
    if len(dados) > LIMITE:
        raise AtualizacaoError("resposta grande demais; nada foi alterado")
    return dados


@dataclass(frozen=True)
class PacoteRemoto:
    nome: str  # referencias-AAAA.MM.DD
    data: date
    url_zip: str


@dataclass(frozen=True)
class Situacao:
    em_uso: date | None
    baixado: bool  # o pacote em uso é o baixado (senão, o da instalação)
    instalacao: date | None
    anterior: date | None  # pacote para "Voltar à anterior"


@dataclass(frozen=True)
class Mudancas:
    """O que um pacote muda em relação ao que está em uso (resumo antes de aplicar)."""

    eventos_novos: int  # dos documentos da CVM (os da bolsa vêm da coleta local)
    selic_nova: tuple[str, ...]
    arquivos: tuple[str, ...]


def _pastas(dados: Path) -> tuple[Path, Path, Path]:
    base = dados / referencias.PASTA_BAIXADA.parent
    return base / "atual", base / "anterior", base


def situacao(dados: Path) -> Situacao:
    atual, anterior, _ = _pastas(dados)
    em_uso = referencias.pasta_efetiva(dados)
    info = referencias.info_pacote(em_uso)
    inst = referencias.info_pacote(referencias.pasta_efetiva(None))  # a da instalação
    ant = referencias.info_pacote(anterior)
    aceita = ant is not None and ant[0] in referencias.FORMATOS_ACEITOS
    return Situacao(em_uso=info[1] if info else None, baixado=em_uso == atual,
                    instalacao=inst[1] if inst else None,
                    anterior=ant[1] if ant and aceita else None)  # fmt: skip


def ler_json(bruto: bytes) -> Any:
    """A resposta da área de downloads; a página de aviso de um provedor ou proxy não é JSON."""
    try:
        return json.loads(bruto)
    except (ValueError, RecursionError) as erro:
        raise AtualizacaoError("resposta inesperada da área de downloads") from erro


def verificar(obter: Baixar = baixar) -> PacoteRemoto | None:
    """O release de referências mais novo (None se não houver nenhum)."""
    lista = ler_json(obter(RELEASES))
    pacotes: list[PacoteRemoto] = []
    for r in lista if isinstance(lista, list) else []:
        if not isinstance(r, dict):
            continue
        tag = str(r.get("tag_name", ""))
        if not tag.startswith(PREFIXO) or r.get("draft") or r.get("prerelease"):
            continue
        try:
            dia = date.fromisoformat(tag.removeprefix(PREFIXO).replace(".", "-"))
        except ValueError:
            continue
        ativos = r.get("assets") if isinstance(r.get("assets"), list) else []
        urls = [str(a.get("browser_download_url", "")) for a in ativos or []
                if isinstance(a, dict) and str(a.get("name", "")).endswith(".zip")]  # fmt: skip
        # só o download do próprio release no repositório oficial
        urls = [u for u in urls if u.startswith(DOWNLOAD.format(prefixo=f"{tag}/"))]
        if urls:
            pacotes.append(PacoteRemoto(tag, dia, urls[0]))
    return max(pacotes, key=lambda p: p.data, default=None)


def mais_novo(dados: Path, remoto: PacoteRemoto | None) -> bool:
    s = situacao(dados)
    return remoto is not None and (s.em_uso is None or remoto.data > s.em_uso)


def _conferir(bruto: bytes) -> dict[str, bytes]:
    """Conteúdo do zip, conferido contra o manifesto (hash, formato, arquivo sobrando)."""
    try:
        with zipfile.ZipFile(io.BytesIO(bruto)) as z:
            itens = [i for i in z.infolist() if not i.is_dir()]
            nomes = [i.filename for i in itens]
            if len(set(nomes)) != len(nomes) or not all(RE_NOME.match(n) for n in nomes):
                raise AtualizacaoError("pacote com nome de arquivo inválido ou repetido")
            if sum(i.file_size for i in itens) > LIMITE:
                raise AtualizacaoError("pacote grande demais")
            conteudo = {i.filename: z.read(i) for i in itens}
    except (zipfile.BadZipFile, zlib.error, EOFError, RuntimeError, OSError, ValueError) as erro:
        raise AtualizacaoError("o pacote baixado não é um zip válido") from erro
    if MANIFESTO not in conteudo:
        raise AtualizacaoError("pacote sem manifesto")
    try:
        manifesto = json.loads(conteudo.pop(MANIFESTO))
    except ValueError as erro:
        raise AtualizacaoError("manifesto ilegível") from erro
    if not isinstance(manifesto, dict) or not isinstance(manifesto.get("arquivos"), dict):
        raise AtualizacaoError("manifesto fora do formato")
    if manifesto.get("formato") not in referencias.FORMATOS_ACEITOS:
        *antes, ultimo = (str(f) for f in sorted(referencias.FORMATOS_ACEITOS))
        aceitos = f"{', '.join(antes)} e {ultimo}"
        raise AtualizacaoError(f"pacote no formato {manifesto.get('formato')}; esta versão lê os "
                               f"formatos {aceitos} (atualize o COIR)")  # fmt: skip
    esperados = {str(k): str(v) for k, v in manifesto["arquivos"].items()}
    if set(esperados) != set(conteudo):
        raise AtualizacaoError("arquivos do pacote não conferem com o manifesto")
    for nome, dados in conteudo.items():
        if hashlib.sha256(dados).hexdigest() != esperados[nome]:
            raise AtualizacaoError(f"{nome}: SHA-256 não confere; nada foi alterado")
    return conteudo


def _linhas(pasta: Path, nome: str) -> set[tuple[str, ...]]:
    caminho = pasta / nome
    if not caminho.is_file():
        return set()
    # a tabela em uso pode estar danificada, e é o pacote novo que a conserta
    with caminho.open(encoding="utf-8", errors="replace", newline="") as f:
        return {tuple(r) for r in list(csv.reader(f))[1:]}


EVENTOS_CVM = "eventos_cvm.csv"


def _chave_evento(r: tuple[str, ...]) -> tuple[str, ...]:
    """Emissor, ISIN, tipo, fator, data com e ISIN emitido (colunas iguais nos dois arquivos)."""
    return (*r[:5], r[6] if len(r) > 6 else "")


def _encolhidas(atual: Path, nova: Path) -> list[str]:
    """Tabelas que perderam mais da metade das linhas: foram geradas pela metade na origem (o hash
    confere, mas os dados não estão lá). Cadastro e histórico só crescem. A tabela que o pacote
    deixou de trazer não entra: quem a exige é a carga."""
    return [p.name for p in sorted(atual.glob("*.csv"))
            if p.name not in b3.ARQUIVOS and (nova / p.name).is_file()
            and (antes := len(_linhas(atual, p.name))) > 10
            and 2 * len(_linhas(nova, p.name)) < antes]  # fmt: skip


def _mudancas(atual: Path, nova: Path) -> Mudancas:
    """O resumo antes de aplicar. As tabelas da bolsa não vêm no pacote (são coletadas neste
    computador, ADR 0006): as de pacote antigo não entram no resumo nem são abertas."""

    def novas(nome: str) -> set[tuple[str, ...]]:
        return _linhas(nova, nome) - _linhas(atual, nome)

    arquivos = tuple(sorted(
        p.name for p in nova.iterdir()
        if p.name not in b3.ARQUIVOS
        and (not (atual / p.name).is_file() or (atual / p.name).read_bytes() != p.read_bytes())
    ))  # fmt: skip
    eventos = {_chave_evento(r) for r in novas(EVENTOS_CVM)} - {
        _chave_evento(r) for r in _linhas(atual, EVENTOS_CVM)}  # fmt: skip
    return Mudancas(eventos_novos=len(eventos),
                    selic_nova=tuple(sorted(r[0] for r in novas("selic_mensal.csv"))),
                    arquivos=arquivos)  # fmt: skip


def preparar(dados: Path, remoto: PacoteRemoto, obter: Baixar = baixar) -> Mudancas:
    """Baixa e confere o pacote em ``referencias/novo`` (sem usar ainda) e diz o que muda."""
    _, _, base = _pastas(dados)
    conteudo = _conferir(obter(remoto.url_zip))
    nova = base / "novo"
    try:
        if nova.exists():
            arquivos.apagar_pasta(nova)
        nova.mkdir(parents=True)
        for nome, bruto in conteudo.items():
            (nova / nome).write_bytes(bruto)
    except OSError as erro:
        raise AtualizacaoError(f"não foi possível gravar o pacote: {erro}") from erro
    info = referencias.info_pacote(nova)
    try:
        if info is None or info[0] not in referencias.FORMATOS_ACEITOS or info[1] != remoto.data:
            raise AtualizacaoError("pacote.json não confere com o release")
        # sem o cache de carregar(): a pasta "novo" é a mesma a cada pacote preparado
        referencias.conferir_pasta(nova)
        fontes.validar_pacote(nova)
        if encolhidas := _encolhidas(referencias.pasta_efetiva(dados), nova):
            raise AtualizacaoError(f"tabela incompleta: {', '.join(encolhidas)}")
    except (AtualizacaoError, ConfiguracaoError, ValueError, KeyError) as erro:
        arquivos.apagar_pasta(nova, tolerar=True)
        raise AtualizacaoError(f"pacote recusado: {erro}") from erro
    mudancas = _mudancas(referencias.pasta_efetiva(dados), nova)
    try:
        arquivos.selar(nova)
    except OSError as erro:
        raise AtualizacaoError(f"não foi possível gravar o pacote: {erro}") from erro
    return mudancas


def aplicar(dados: Path) -> None:
    """Passa o pacote preparado a ser o em uso; o anterior fica para voltar."""
    atual, anterior, base = _pastas(dados)
    nova = base / "novo"
    if referencias.info_pacote(nova) is None:
        raise AtualizacaoError("nenhum pacote preparado (verifique de novo)")
    try:
        if anterior.exists():
            arquivos.apagar_pasta(anterior)
        if atual.exists():
            arquivos.renomear(atual, anterior)
        try:
            arquivos.renomear(nova, atual)
        except OSError:
            if anterior.exists() and not atual.exists():
                arquivos.renomear(anterior, atual)  # desfaz: o pacote em uso continua o mesmo
            raise
    except OSError as erro:
        raise AtualizacaoError(f"não foi possível trocar as tabelas ({erro}); nada mudou") from erro
    referencias.limpar_caches()
    log.info("tabelas de referência atualizadas: %s", referencias.info_pacote(atual))


def voltar(dados: Path) -> None:
    """Troca o pacote em uso pelo anterior (e vice-versa)."""
    atual, anterior, base = _pastas(dados)
    if not anterior.is_dir():
        raise AtualizacaoError("não há pacote anterior")
    troca = base / "troca"
    try:
        if troca.exists():
            arquivos.apagar_pasta(troca)  # sobra de uma troca interrompida
        if atual.exists():
            arquivos.renomear(atual, troca)
        try:
            arquivos.renomear(anterior, atual)
        except OSError:
            if troca.exists() and not atual.exists():
                arquivos.renomear(troca, atual)  # desfaz
            raise
        if troca.exists():
            arquivos.renomear(troca, anterior)
    except OSError as erro:
        raise AtualizacaoError(f"não foi possível voltar ({erro}); nada mudou") from erro
    referencias.limpar_caches()
