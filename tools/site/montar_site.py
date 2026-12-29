"""Monta o site publicado (coir.com.br) numa pasta, com os mesmos endereços de sempre.

As páginas do site ficam em ``site/`` (index, novidades, fontes, guias, robots, CNAME, 404...).
O manual (``docs/manual``: o .md vai no zip do programa, o .html é gerado ao lado), as imagens
das telas (``docs/site/imagens``, geradas pelas capturas), a imagem social e a página da v2
(``legacy/``) continuam onde estão e entram no site no mesmo caminho do repositório. O workflow
``site.yml`` publica a pasta montada no GitHub Pages.

Com a versão (``v3.3.0``), o manual e as Novidades saem dessa tag, e não da pasta de trabalho: quem
visita o site baixa a versão lançada, e o manual não pode mostrar o que ela ainda não tem. O
workflow passa sempre a última release publicada. Página do manual que precisa de correção antes da
próxima versão entra em ``CORRECOES``; o título e o menu das páginas dele são os de hoje
(``moldura``). Sem a versão, sai tudo da pasta de trabalho (testes e prévia).

O ``sitemap.xml`` é gerado aqui, com toda página publicada que não tem ``noindex``, pelo endereço
da tag canônica dela (que tem de ser o próprio endereço da página, com a pasta no lugar de
``index.html``) e com a data do último commit do arquivo (sem o histórico do git, sai sem data).
Página sem canônica, ou com canônica para outro endereço, para a montagem.

Só biblioteca padrão (roda no CI sem instalar o projeto).
Uso: python tools/site/montar_site.py <pasta de saída> [versão]
"""

import io
import re
import shutil
import subprocess
import sys
import tarfile
import tempfile
from dataclasses import dataclass
from pathlib import Path
from urllib.parse import unquote, urlparse
from xml.sax.saxutils import escape

RAIZ = Path(__file__).resolve().parents[2]
SITE = "https://coir.com.br/"
# (pasta ou arquivo do repositório, padrão dos arquivos): publicados no mesmo caminho
DO_REPOSITORIO = (
    ("docs/manual", "**/*.html"),
    ("docs/manual/imagens", "**/*"),
    ("docs/site/imagens", "*"),
    ("docs", "social-preview*.png"),
    ("legacy", "index.html"),
    ("legacy/docs/imagens", "*"),
)
# O que sai da tag quando a versão é informada (caminhos do repositório)
DA_VERSAO = ("docs/manual", "site/novidades.html")
# Versão -> páginas publicadas que saem da main mesmo assim: correção feita depois do lançamento,
# que vale para a versão publicada (nada de função nova). Expira sozinha quando sai a seguinte.
CORRECOES = {
    "v3.3.0": (
        "docs/manual/index.html",
        "docs/manual/primeiro-uso.html",
        "docs/manual/se-nao-abrir.html",
        "docs/manual/telas/darf.html",
        "novidades.html",  # sai sem a seção "Não lançado" (gerar_paginas.novidades)
    ),
}
RE_VERSAO = re.compile(r"v\d+\.\d+\.\d+")
# Fora do sitemap: o arquivo de verificação do Search Console (não é página do site)
FORA_DO_SITEMAP = re.compile(r"^google[0-9a-f]+\.html$")
RE_CANONICA = re.compile(r'<link rel="canonical" href="([^"]+)"')
RE_NOINDEX = re.compile(r'<meta name="robots" content="[^"]*noindex')


@dataclass(frozen=True)
class Origem:
    """De onde sai uma página: o arquivo em disco, o caminho no repositório e o ponto do git."""

    arquivo: Path
    caminho: str
    ref: str = "HEAD"


def arquivos(raiz: Path | None = None, ref: str = "HEAD") -> dict[str, Origem]:
    """Caminho publicado -> origem, na cópia do repositório em ``raiz`` (ou nesta pasta)."""
    raiz = raiz or RAIZ
    paginas = raiz / "site"
    saida = {
        p.relative_to(paginas).as_posix(): Origem(p, p.relative_to(raiz).as_posix(), ref)
        for p in paginas.rglob("*")
        if p.is_file()
    }
    for pasta, padrao in DO_REPOSITORIO:
        for p in sorted((raiz / pasta).glob(padrao)):
            if p.is_file():
                publicado = p.relative_to(raiz).as_posix()
                if publicado in saida:
                    raise SystemExit(f"{publicado} existe em site/ e em {pasta}")
                saida[publicado] = Origem(p, publicado, ref)
    return saida


def _extrair_da_versao(versao: str, pasta: Path) -> None:
    """Copia DA_VERSAO, como estava na tag, para a pasta."""
    r = subprocess.run(
        ["git", "archive", "--format=tar", f"refs/tags/{versao}", "--", *DA_VERSAO],
        cwd=RAIZ, capture_output=True, timeout=60,
    )  # fmt: skip
    if r.returncode:
        raise SystemExit(f"não li a versão {versao} no git: {r.stderr.decode(errors='replace')}")
    with tarfile.open(fileobj=io.BytesIO(r.stdout)) as tar:
        tar.extractall(pasta, filter="data")


def arquivos_com_versao(versao: str, pasta: Path) -> dict[str, Origem]:
    """O manual e as Novidades da versão lançada (menos as CORRECOES dela) e o resto da main."""
    if not RE_VERSAO.fullmatch(versao):
        raise SystemExit(f"versão fora do formato vX.Y.Z: {versao!r}")
    _extrair_da_versao(versao, pasta)
    da_tag = arquivos(pasta, f"refs/tags/{versao}")
    da_main = arquivos()
    corrigidas = CORRECOES.get(versao, ())
    for publicado in corrigidas:
        if publicado not in da_main:
            raise SystemExit(f"CORRECOES[{versao}]: {publicado} não existe")
    saida = {
        publicado: origem
        for publicado, origem in da_main.items()
        if publicado in corrigidas or not _sai_da_versao(origem.caminho)
    }
    return {**da_tag, **saida}


def _sai_da_versao(caminho: str) -> bool:
    return any(caminho == item or caminho.startswith(f"{item}/") for item in DA_VERSAO)


def moldura(texto: str) -> str:
    """Título e menu de hoje numa página do manual gerada antes deles (tag até a v3.3.0): o título
    diz que é o manual, e o menu tem Baixar. Na página que já os tem, nada muda."""
    texto = re.sub(r"<title>(.+?) · COIR</title>", r"<title>\1 · Manual do COIR</title>", texto)
    return re.sub(
        r'(<nav><a href="([^"]+)">Início</a>.*?>Fontes fiscais</a>)(</nav>)',
        r'\1 · <a href="\2#baixar">Baixar</a>\3',
        texto,
    )


def endereco(publicado: str) -> str:
    """Endereço canônico de um arquivo publicado: a pasta no lugar de index.html."""
    if publicado == "index.html" or publicado.endswith("/index.html"):
        publicado = publicado.removesuffix("index.html")
    return SITE + publicado


def _data_do_commit(origem: Origem) -> str:
    """Data (AAAA-MM-DD) do último commit do arquivo; vazio sem git ou sem histórico."""
    try:
        r = subprocess.run(
            ["git", "log", "-1", "--format=%cs", origem.ref, "--", origem.caminho],
            cwd=RAIZ, capture_output=True, text=True, check=True, timeout=30,
        )  # fmt: skip
    except (OSError, subprocess.SubprocessError):
        return ""
    return r.stdout.strip()


def paginas_do_sitemap(publicados: dict[str, Origem]) -> list[tuple[str, Origem]]:
    """(endereço, origem) de cada página indexável, a inicial primeiro."""
    saida: list[tuple[str, Origem]] = []
    for publicado, origem in publicados.items():
        if not publicado.endswith(".html") or FORA_DO_SITEMAP.match(publicado):
            continue
        texto = origem.arquivo.read_text(encoding="utf-8")
        if RE_NOINDEX.search(texto):
            continue
        canonicas = RE_CANONICA.findall(texto)
        if canonicas != [endereco(publicado)]:
            raise SystemExit(
                f"{publicado}: a tag canônica tem de ser uma só e apontar para "
                f"{endereco(publicado)} (achei {canonicas or 'nenhuma'})"
            )
        saida.append((canonicas[0], origem))
    return sorted(saida, key=lambda par: (par[0] != SITE, par[0]))


def sitemap(publicados: dict[str, Origem]) -> str:
    linhas = ['<?xml version="1.0" encoding="UTF-8"?>',
              '<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">']  # fmt: skip
    for url, origem in paginas_do_sitemap(publicados):
        data = _data_do_commit(origem)
        lastmod = f"<lastmod>{data}</lastmod>" if data else ""
        linhas.append(f"  <url><loc>{escape(url)}</loc>{lastmod}</url>")
    linhas.append("</urlset>")
    return "\n".join(linhas) + "\n"


def _alvos(pagina: Path, raiz: Path) -> list[str]:
    """Caminhos publicados a que a página leva: links, imagens e fundos do próprio site."""
    texto = pagina.read_text(encoding="utf-8", errors="replace")
    saida: list[str] = []
    for ref in re.findall(r'(?:href|src)="([^"]+)"', texto) + re.findall(r"url\(([^)]+)\)", texto):
        u = urlparse(ref.strip("'\""))
        if u.scheme in ("http", "https") and u.netloc.endswith("coir.com.br"):
            alvo = raiz / unquote(u.path.lstrip("/"))
        elif u.scheme or not u.path or ref.startswith(("#", "{")):
            continue
        elif u.path.startswith("/"):
            alvo = raiz / unquote(u.path.lstrip("/"))
        else:
            alvo = pagina.parent / unquote(u.path)
        alvo = alvo.resolve()
        if alvo.is_dir() or u.path.endswith("/"):
            alvo = alvo / "index.html"
        saida.append(alvo.relative_to(raiz.resolve()).as_posix())
    return saida


def links_quebrados(destino: Path) -> list[str]:
    """Lista "página -> alvo" de cada link interno sem arquivo na pasta montada."""
    return sorted(
        {
            f"{pagina.relative_to(destino).as_posix()} -> {alvo}"
            for pagina in destino.rglob("*.html")
            for alvo in _alvos(pagina, destino)
            if not (destino / alvo).is_file()
        }
    )


def montar(destino: Path, versao: str = "") -> int:
    if destino.exists():
        shutil.rmtree(destino)
    with tempfile.TemporaryDirectory() as temporaria:
        publicados = arquivos_com_versao(versao, Path(temporaria)) if versao else arquivos()
        if "sitemap.xml" in publicados:
            raise SystemExit("o sitemap.xml é gerado na montagem: tire-o de site/")
        for publicado, origem in sorted(publicados.items()):
            alvo = destino / publicado
            alvo.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(origem.arquivo, alvo)
            if versao and publicado.startswith("docs/manual/") and alvo.suffix == ".html":
                texto = alvo.read_text(encoding="utf-8")
                alvo.write_text(moldura(texto), encoding="utf-8", newline="\n")
        (destino / "sitemap.xml").write_text(sitemap(publicados), encoding="utf-8", newline="\n")
    if quebrados := links_quebrados(destino):
        raise SystemExit("link interno sem página no site montado:\n" + "\n".join(quebrados))
    return len(list(destino.rglob("*")))


if __name__ == "__main__":
    if len(sys.argv) not in (2, 3):
        raise SystemExit(__doc__)
    da_versao = sys.argv[2] if len(sys.argv) == 3 else ""
    total = montar(Path(sys.argv[1]), da_versao)
    print(
        f"site montado em {sys.argv[1]} ({total} itens; manual: {da_versao or 'pasta de trabalho'})"
    )
