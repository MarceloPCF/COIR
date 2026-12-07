"""Monta o site publicado (coir.com.br) numa pasta, com os mesmos endereços de sempre.

As páginas do site ficam em ``site/`` (index, novidades, fontes, guias, robots, CNAME, 404...).
O manual (``docs/manual``: o .md vai no zip do programa, o .html é gerado ao lado), as imagens
das telas (``docs/site/imagens``, geradas pelas capturas), a imagem social e a página da v2
(``legacy/``) continuam onde estão e entram no site no mesmo caminho do repositório. O workflow
``site.yml`` publica a pasta montada no GitHub Pages.

O ``sitemap.xml`` é gerado aqui, com toda página publicada que não tem ``noindex``, pelo endereço
da tag canônica dela (que tem de ser o próprio endereço da página, com a pasta no lugar de
``index.html``) e com a data do último commit do arquivo (sem o histórico do git, sai sem data).
Página sem canônica, ou com canônica para outro endereço, para a montagem.

Só biblioteca padrão (roda no CI sem instalar o projeto).
Uso: python tools/site/montar_site.py <pasta de saída>
"""

import re
import shutil
import subprocess
import sys
from pathlib import Path
from xml.sax.saxutils import escape

RAIZ = Path(__file__).resolve().parents[2]
PAGINAS = RAIZ / "site"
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
# Fora do sitemap: o arquivo de verificação do Search Console (não é página do site)
FORA_DO_SITEMAP = re.compile(r"^google[0-9a-f]+\.html$")
RE_CANONICA = re.compile(r'<link rel="canonical" href="([^"]+)"')
RE_NOINDEX = re.compile(r'<meta name="robots" content="[^"]*noindex')


def arquivos() -> dict[str, Path]:
    """Caminho publicado -> arquivo do repositório."""
    saida = {p.relative_to(PAGINAS).as_posix(): p for p in PAGINAS.rglob("*") if p.is_file()}
    for pasta, padrao in DO_REPOSITORIO:
        for p in sorted((RAIZ / pasta).glob(padrao)):
            if p.is_file():
                publicado = p.relative_to(RAIZ).as_posix()
                if publicado in saida:
                    raise SystemExit(f"{publicado} existe em site/ e em {pasta}")
                saida[publicado] = p
    return saida


def endereco(publicado: str) -> str:
    """Endereço canônico de um arquivo publicado: a pasta no lugar de index.html."""
    if publicado == "index.html" or publicado.endswith("/index.html"):
        publicado = publicado.removesuffix("index.html")
    return SITE + publicado


def _data_do_commit(origem: Path) -> str:
    """Data (AAAA-MM-DD) do último commit do arquivo; vazio sem git ou sem histórico."""
    try:
        r = subprocess.run(
            ["git", "log", "-1", "--format=%cs", "--", str(origem)],
            cwd=RAIZ, capture_output=True, text=True, check=True, timeout=30,
        )  # fmt: skip
    except (OSError, subprocess.SubprocessError):
        return ""
    return r.stdout.strip()


def paginas_do_sitemap(publicados: dict[str, Path]) -> list[tuple[str, Path]]:
    """(endereço, origem) de cada página indexável, a inicial primeiro."""
    saida: list[tuple[str, Path]] = []
    for publicado, origem in publicados.items():
        if not publicado.endswith(".html") or FORA_DO_SITEMAP.match(publicado):
            continue
        texto = origem.read_text(encoding="utf-8")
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


def sitemap(publicados: dict[str, Path]) -> str:
    linhas = ['<?xml version="1.0" encoding="UTF-8"?>',
              '<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">']  # fmt: skip
    for url, origem in paginas_do_sitemap(publicados):
        data = _data_do_commit(origem)
        lastmod = f"<lastmod>{data}</lastmod>" if data else ""
        linhas.append(f"  <url><loc>{escape(url)}</loc>{lastmod}</url>")
    linhas.append("</urlset>")
    return "\n".join(linhas) + "\n"


def montar(destino: Path) -> int:
    if destino.exists():
        shutil.rmtree(destino)
    publicados = arquivos()
    if "sitemap.xml" in publicados:
        raise SystemExit("o sitemap.xml é gerado na montagem: tire-o de site/")
    for publicado, origem in sorted(publicados.items()):
        alvo = destino / publicado
        alvo.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(origem, alvo)
    (destino / "sitemap.xml").write_text(sitemap(publicados), encoding="utf-8", newline="\n")
    return len(list(destino.rglob("*")))


if __name__ == "__main__":
    if len(sys.argv) != 2:
        raise SystemExit(__doc__)
    total = montar(Path(sys.argv[1]))
    print(f"site montado em {sys.argv[1]} ({total} itens)")
