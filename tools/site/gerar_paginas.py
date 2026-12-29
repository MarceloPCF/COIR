# ruff: noqa: E501  (modelo HTML em linhas longas)
"""Páginas HTML do site a partir do Markdown do repositório, no visual do site (marinho e verde):

- docs/manual/**/*.md -> o .html ao lado (README.md vira index.html), com os links .md trocados;
- tools/site/fontes.md (o resumo para o público; a lista completa, docs/fontes-fiscais.md, fica no
  GitHub) -> site/fontes.html; CHANGELOG.md, com outra abertura e sem a seção "Não lançado",
  -> site/novidades.html; tools/site/privacidade.md -> site/privacidade.html (publicadas na raiz do site: os links são calculados pelo endereço publicado, ver tools/site/montar_site.py), com
  a âncora ``#v3.1.6`` em cada versão.

O site é publicado como está (workflow site.yml, sem Jekyll), por isso o Markdown precisa virar HTML.
Cada página leva a própria tag canônica (o endereço limpo: a pasta, nunca ``.../index.html``), uma
descrição tirada do primeiro parágrafo e a política de segurança (CSP) de página sem script. Os links
para o início e para o índice do manual usam o mesmo endereço da canônica, para o Google não achar a
mesma página por dois endereços (Search Console: "Página alternativa com tag canônica adequada").
Uso: uv run python tools/site/gerar_paginas.py
"""

import html
import re
from pathlib import Path

import markdown2

RAIZ = Path(__file__).resolve().parents[2]
PAGINAS = RAIZ / "site"  # páginas publicadas na raiz do site
SITE = "https://coir.com.br/"
RE_LINK = re.compile(r'href="([^":#]+?)\.md(#[^"]*)?"')
RE_TITULO = re.compile(r"^# (.+)$", re.M)
RE_PARAGRAFO = re.compile(r"<p>(.*?)</p>", re.S)
RE_TAG = re.compile(r"<[^>]+>")
# Título de versão do CHANGELOG ("## [3.1.6] - 2026-12-03"): o id do markdown2 leva a data
RE_VERSAO = re.compile(r'(<h2 id="[^"]+">)\[(\d+\.\d+\.\d+)\]')
# Página sem script. O GitHub Pages não deixa mandar cabeçalhos HTTP, então a política vai no <meta>
# (frame-ancestors só vale em cabeçalho e fica de fora).
# Descrição (Google e prévia de link) das páginas cujo primeiro parágrafo não resume a página
DESCRICOES = {
    "docs/manual/primeiro-uso.html": "Do download ao primeiro resultado: baixar e extrair o COIR, escolher a pasta dos dados, cadastrar o titular e importar as notas de corretagem e as planilhas da B3.",
    "docs/manual/telas/importar.html": "Como importar no COIR as notas de corretagem em PDF (inclusive com senha) e as planilhas da Área do Investidor da B3, com a conferência de cada nota.",
    "fontes.html": "As leis e a instrução da Receita Federal em que o COIR se apoia para calcular o imposto de renda da bolsa, e o que cada uma define no cálculo.",
    "privacidade.html": "O que sai do seu computador quando você usa o COIR, o que acontece com o que você escreve no site e como ver, corrigir ou apagar os seus dados.",
    "novidades.html": "O que mudou em cada versão do COIR, programa gratuito que calcula o imposto de renda da bolsa: novidades, correções e mudanças nos números.",
}
# <title> do índice do manual (as outras páginas dele: "{tela} · Manual do COIR")
TITULO_MANUAL = "Manual do COIR: primeiro uso e passo a passo de cada tela"
# Abertura das Novidades, no lugar da do CHANGELOG (que explica a numeração a quem programa)
ABERTURA_NOVIDADES = """# O que mudou em cada versão

A mais nova vem primeiro. Se uma mudança pode alterar os seus números, o texto diz quais e em que
caso. Para trocar de versão sem perder nada, veja [como atualizar](docs/manual/atualizacao.md).

"""
CSP = (
    "default-src 'self'; script-src 'none'; style-src 'self' 'unsafe-inline'; img-src 'self' data:; "
    "object-src 'none'; base-uri 'none'; form-action 'none'"
)

MODELO = """<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{titulo_aba}</title>
<meta name="description" content="{descricao}">
<link rel="canonical" href="{endereco}">
<meta http-equiv="Content-Security-Policy" content="{csp}">
<meta name="referrer" content="strict-origin-when-cross-origin">
<meta property="og:title" content="{titulo}">
<meta property="og:description" content="{descricao}">
<meta property="og:url" content="{endereco}">
<meta property="og:site_name" content="COIR">
<meta property="og:locale" content="pt_BR">
<meta property="og:type" content="article">
<meta property="og:image" content="{site}docs/social-preview-v3.png">
<meta name="twitter:card" content="summary_large_image">
<meta name="theme-color" content="#102a43">
<link rel="icon" href="{raiz}favicon.svg" type="image/svg+xml">
<style>
:root{{--marinho:#102a43;--verde:#2ea043;--azul-claro:#a8d4ff;--fundo:#f4f7fa;--tinta:#243b53;--linha:#d9e2ec}}
*{{box-sizing:border-box}}
body{{margin:0;font:17px/1.6 "Segoe UI",system-ui,sans-serif;color:var(--tinta);background:var(--fundo)}}
.topo{{background:var(--marinho);border-left:16px solid var(--verde)}}
.topo div{{max-width:980px;margin:0 auto;padding:14px 20px;display:flex;justify-content:space-between;align-items:center;gap:16px;flex-wrap:wrap}}
.topo a{{color:var(--azul-claro);text-decoration:none}}
.topo .marca{{color:#fff;font-weight:800;font-size:22px}}
main{{max-width:980px;margin:0 auto;padding:24px 20px 64px;overflow-wrap:break-word}}
h1{{color:var(--marinho);line-height:1.2}}
h2{{color:var(--marinho);margin-top:2em}}
a{{color:#0b5cad}}
img{{max-width:100%;height:auto;border:1px solid var(--linha);border-radius:6px}}
table{{border-collapse:collapse;width:100%;margin:1em 0;background:#fff;font-size:15px;display:block;overflow-x:auto}}
th,td{{border:1px solid var(--linha);padding:6px 10px;text-align:left;vertical-align:top}}
th{{background:#e9eff5}}
code{{background:#e9eff5;padding:1px 5px;border-radius:4px;font-size:.92em}}
pre{{background:#fff;border:1px solid var(--linha);padding:12px;overflow-x:auto;border-radius:6px}}
pre code{{background:none;padding:0}}
blockquote{{margin:1em 0;padding:8px 16px;border-left:5px solid var(--verde);background:#e8f5ec}}
footer{{max-width:980px;margin:0 auto;padding:0 20px 40px;font-size:14px;color:#627d98}}
</style>
</head>
<body>
<header class="topo"><div><a class="marca" href="{inicio}">COIR</a>
<nav><a href="{inicio}">Início</a> · <a href="{raiz}docs/manual/">Manual</a> · <a href="{raiz}novidades.html">Novidades</a> · <a href="{raiz}fontes.html">Fontes fiscais</a> · <a href="{inicio}#baixar">Baixar</a></nav></div></header>
<main>
{corpo}
</main>
<footer>COIR é gratuito e software livre (AGPL-3.0). Não substitui a orientação de um contador.</footer>
</body>
</html>
"""


def _links(corpo: str, origem: Path) -> str:
    """Links relativos para .md viram .html (README -> a pasta do manual; CHANGELOG e fontes -> raiz)."""

    def trocar(m: re.Match[str]) -> str:
        alvo = (origem.parent / f"{m[1]}.md").resolve()
        ancora = m[2] or ""
        if alvo == RAIZ / "CHANGELOG.md":
            destino = RAIZ / "novidades.html"
        elif alvo == RAIZ / "docs" / "fontes-fiscais.md":
            destino = RAIZ / "fontes.html"
        elif alvo.name == "README.md" and alvo.parent == RAIZ / "docs" / "manual":
            # o índice do manual pelo endereço da pasta (o da canônica), não por .../index.html
            return f'href="{_relativo(alvo.parent, origem.parent)}/{ancora}"'
        elif alvo.is_relative_to(RAIZ / "docs" / "manual"):
            destino = alvo.with_suffix(".html")
        else:  # outro Markdown do repositório: a página dele no GitHub
            rel = alvo.relative_to(RAIZ).as_posix()
            return f'href="https://github.com/MarceloPCF/COIR/blob/main/{rel}{ancora}"'
        return f'href="{Path(_relativo(destino, origem.parent)).as_posix()}{ancora}"'

    return RE_LINK.sub(trocar, corpo)


def _ancoras_de_versao(corpo: str) -> str:
    """Nas novidades, cada versão ganha a âncora ``#v3.1.6``, a mesma de coir.servicos.versao.ancora
    (o aviso de versão nova do programa leva até ela). O id antigo, com a data, continua valendo."""
    return RE_VERSAO.sub(r'\1<span id="v\2"></span>[\2]', corpo)


def _relativo(destino: Path, pasta: Path) -> str:
    import os

    return os.path.relpath(destino, pasta).replace(os.sep, "/")


def _publicado(destino: Path) -> Path:
    """Onde a página fica no site, em caminho do repositório: o que está em site/ é publicado
    na raiz; o manual, no mesmo caminho."""
    return RAIZ / destino.relative_to(PAGINAS) if destino.is_relative_to(PAGINAS) else destino


def _endereco(destino: Path) -> str:
    """Endereço canônico da página: o caminho publicado, com a pasta no lugar de index.html."""
    caminho = _publicado(destino).relative_to(RAIZ).as_posix()
    if caminho == "index.html" or caminho.endswith("/index.html"):
        caminho = caminho.removesuffix("index.html")
    return SITE + caminho


def _descricao(corpo: str, titulo: str, publicado: str) -> str:
    """A de DESCRICOES ou o primeiro parágrafo de texto da página (sem as tags), em até 160 caracteres."""
    if publicado in DESCRICOES:
        return html.escape(DESCRICOES[publicado])
    for m in RE_PARAGRAFO.finditer(corpo):
        texto = " ".join(html.unescape(RE_TAG.sub("", m[1])).split())
        if len(texto) >= 40:
            break
    else:
        texto = (
            f"{titulo}: manual do COIR, o imposto de renda da bolsa calculado no seu computador."
        )
    if len(texto) > 160:
        texto = texto[:157].rsplit(" ", 1)[0].rstrip(",.;:(") + "…"
    return html.escape(texto)


def novidades(changelog: str) -> str:
    """O CHANGELOG para quem usa o programa: a abertura do site e só as versões lançadas."""
    m = re.search(r"^## \[\d+\.\d+\.\d+\]", changelog, re.M)
    if not m:
        raise SystemExit("CHANGELOG.md sem nenhuma versão lançada")
    return ABERTURA_NOVIDADES + changelog[m.start() :]


def titulo_da_aba(titulo: str, publicado: str) -> str:
    """O <title>: na busca, "Notas" sozinho não diz de que programa nem que é o manual."""
    if publicado == "docs/manual/index.html":
        return TITULO_MANUAL
    return f"{titulo} · {'Manual do COIR' if publicado.startswith('docs/manual/') else 'COIR'}"


def texto_da_pagina(origem: Path, destino: Path) -> str:
    """O HTML da página que vai para ``destino`` (o endereço e os links dependem dele)."""
    texto = origem.read_text(encoding="utf-8")
    if origem == RAIZ / "CHANGELOG.md":
        texto = novidades(texto)
    m = RE_TITULO.search(texto)
    titulo = m[1].strip() if m else origem.stem
    corpo = markdown2.markdown(texto, extras=["tables", "fenced-code-blocks", "header-ids"])
    corpo = _links(corpo, origem)
    if origem == RAIZ / "CHANGELOG.md":
        corpo = _ancoras_de_versao(corpo)
    publicado = _publicado(destino).relative_to(RAIZ).as_posix()
    raiz = _relativo(RAIZ, _publicado(destino).parent)
    raiz = "" if raiz == "." else raiz + "/"
    return MODELO.format(
        titulo=html.escape(titulo), raiz=raiz, inicio=raiz or "./", corpo=corpo,
        titulo_aba=html.escape(titulo_da_aba(titulo, publicado)),
        descricao=_descricao(corpo, titulo, publicado),
        endereco=_endereco(destino), csp=CSP, site=SITE,
    )  # fmt: skip


def pagina(origem: Path, destino: Path) -> Path:
    destino.write_text(texto_da_pagina(origem, destino), encoding="utf-8", newline="\n")
    return destino


def main() -> None:
    manual = RAIZ / "docs" / "manual"
    feitas = [pagina(md, md.with_name("index.html") if md.name == "README.md"
                     else md.with_suffix(".html")) for md in sorted(manual.rglob("*.md"))]  # fmt: skip
    feitas.append(pagina(RAIZ / "tools" / "site" / "fontes.md", PAGINAS / "fontes.html"))
    feitas.append(pagina(RAIZ / "tools" / "site" / "privacidade.md", PAGINAS / "privacidade.html"))
    feitas.append(pagina(RAIZ / "CHANGELOG.md", PAGINAS / "novidades.html"))
    for f in feitas:
        print(f.relative_to(RAIZ).as_posix())


if __name__ == "__main__":
    main()
