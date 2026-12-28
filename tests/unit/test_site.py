"""O site publicado (tools/site/montar_site.py): as páginas de site/ e o que elas usam do
repositório, nos endereços de sempre, com todo link interno resolvendo."""

import base64
import hashlib
import json
import re
from html.parser import HTMLParser
from pathlib import Path
from urllib.parse import unquote, urlparse

import pytest

from tools.site import gerar_sites, montar_site

NA_RAIZ = ("index.html", "novidades.html", "fontes.html", "sitemap.xml", "robots.txt", "CNAME",
           "favicon.svg", ".nojekyll", "404.html")  # fmt: skip
SITE = "https://coir.com.br/"


def _links(pagina: Path, raiz: Path) -> list[str]:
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


def test_site_montado_com_os_enderecos_de_sempre_e_sem_link_quebrado(tmp_path: Path) -> None:
    destino = tmp_path / "_site"
    montar_site.montar(destino)
    for nome in NA_RAIZ:
        assert (destino / nome).is_file(), nome
    assert list(destino.glob("google*.html"))
    for loc in re.findall(r"<loc>https://coir\.com\.br/([^<]*)</loc>",
                          (destino / "sitemap.xml").read_text(encoding="utf-8")):  # fmt: skip
        assert (destino / (loc + "index.html" if loc.endswith("/") or not loc else loc)).is_file()
    assert (destino / "docs/manual/index.html").is_file()
    assert (destino / "docs/manual/se-nao-abrir.html").is_file()  # link do zip e do programa
    assert (destino / "legacy/index.html").is_file()
    quebrados = {
        alvo
        for pagina in destino.rglob("*.html")
        for alvo in _links(pagina, destino)
        if not (destino / alvo).is_file()
    }
    assert quebrados == set()


def _paginas(destino: Path) -> dict[str, str]:
    """Caminho publicado -> HTML, sem o arquivo de verificação do Search Console."""
    return {
        p.relative_to(destino).as_posix(): p.read_text(encoding="utf-8")
        for p in destino.rglob("*.html")
        if not p.name.startswith("google")
    }


def test_cada_pagina_tem_um_endereco_so(tmp_path: Path) -> None:
    """Search Console, "Página alternativa com tag canônica adequada" (dez/2026): o Google achou
    https://coir.com.br/index.html pelos links "Início" do manual. Cada página indexável tem uma
    canônica que aponta para ela mesma (a pasta no lugar de index.html), nenhum link interno usa
    .../index.html e o sitemap traz exatamente essas canônicas."""
    destino = tmp_path / "_site"
    montar_site.montar(destino)
    paginas = _paginas(destino)
    indexaveis: set[str] = set()
    for caminho, texto in paginas.items():
        if 'name="robots" content="noindex' in texto:
            assert 'rel="canonical"' not in texto, caminho
            continue
        esperado = SITE + (
            caminho.removesuffix("index.html") if caminho.endswith("index.html") else caminho
        )
        assert re.findall(r'<link rel="canonical" href="([^"]+)"', texto) == [esperado], caminho
        assert re.search(r'<meta name="description" content="[^"]{50,}"', texto), caminho
        indexaveis.add(esperado)
        for ref in re.findall(r'href="([^"#?]*)', texto):
            interno = not urlparse(ref).scheme or ref.startswith(SITE)
            assert not (interno and ref.endswith("index.html")), f"{caminho}: {ref}"
    assert SITE in indexaveis and SITE + "docs/manual/" in indexaveis
    assert SITE + "docs/manual/telas/notas.html" in indexaveis
    sitemap = (destino / "sitemap.xml").read_text(encoding="utf-8")
    locs = re.findall(r"<loc>([^<]+)</loc>", sitemap)
    assert locs[0] == SITE and len(locs) == len(set(locs))
    assert set(locs) == indexaveis
    robots = (destino / "robots.txt").read_text(encoding="utf-8")
    assert f"Sitemap: {SITE}sitemap.xml" in robots


class _Scripts(HTMLParser):
    """Conteúdo de cada <script> executável, lido como o navegador lê (o JSON-LD não roda)."""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=False)
        self.scripts: list[str] = []
        self._partes: list[str] | None = None

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        tipo = (dict(attrs).get("type") or "").lower()
        if tag == "script" and tipo in ("", "text/javascript", "module"):
            self._partes = []

    def handle_data(self, data: str) -> None:
        if self._partes is not None:
            self._partes.append(data)

    def handle_endtag(self, tag: str) -> None:
        if tag == "script" and self._partes is not None:
            self.scripts.append("".join(self._partes))
            self._partes = None


def scripts_da_pagina(pagina: str) -> list[str]:
    leitor = _Scripts()
    leitor.feed(pagina)
    leitor.close()
    return leitor.scripts


def test_toda_pagina_tem_politica_de_seguranca(tmp_path: Path) -> None:
    """O GitHub Pages não manda cabeçalhos: a CSP e a política de referência vão no <meta>.
    Script só com o hash dele na CSP; página sem script não roda nenhum."""
    destino = tmp_path / "_site"
    montar_site.montar(destino)
    for caminho, texto in _paginas(destino).items():
        if caminho == "legacy/index.html":  # página da v2, guardada como estava
            continue
        csp = re.findall(r'<meta http-equiv="Content-Security-Policy" content="([^"]+)"', texto)
        assert len(csp) == 1, caminho
        assert "object-src 'none'" in csp[0] and "base-uri 'none'" in csp[0], caminho
        assert '<meta name="referrer" content="strict-origin-when-cross-origin">' in texto, caminho
        scripts = scripts_da_pagina(texto)
        if not scripts:
            assert "script-src 'none'" in csp[0], caminho
        for s in scripts:
            hash_ = base64.b64encode(hashlib.sha256(s.encode("utf-8")).digest()).decode()
            assert f"'sha256-{hash_}'" in csp[0], caminho
        assert "unsafe-eval" not in csp[0] and "script-src 'unsafe-inline'" not in csp[0], caminho


def test_links_do_aviso_de_versao_existem_no_site(tmp_path: Path) -> None:
    """O aviso de versão nova do programa (coir.servicos.versao) leva às novidades, na âncora da
    versão, e ao manual de como atualizar: as duas páginas existem no site, e cada versão lançada
    do CHANGELOG tem a âncora (tools/site/gerar_paginas.py)."""
    from coir.servicos import versao

    destino = tmp_path / "_site"
    montar_site.montar(destino)
    for link in (versao.NOVIDADES, versao.COMO_ATUALIZAR):
        assert link.startswith(SITE) and (destino / urlparse(link).path.lstrip("/")).is_file()
    novidades = (destino / "novidades.html").read_text(encoding="utf-8")
    changelog = (Path(__file__).parents[2] / "CHANGELOG.md").read_text(encoding="utf-8")
    lancadas = re.findall(r"^## \[(\d+\.\d+\.\d+)\]", changelog, re.M)
    assert "3.1.6" in lancadas
    assert [v for v in lancadas if f'id="{versao.ancora(v)}"' not in novidades] == []


# ------------------------------------------------------------------ página inicial (gerar_sites.py)


def test_gerador_da_exatamente_a_pagina_inicial_publicada() -> None:
    """site/index.html é saída de tools/site/gerar_sites.py: mudança feita só no HTML se perde."""
    publicada = (montar_site.PAGINAS / "index.html").read_text(encoding="utf-8")
    assert gerar_sites.pagina_inicial() == publicada


def test_video_so_carrega_do_youtube_no_clique() -> None:
    """Privacidade: antes do clique a página não busca nada do YouTube (capa guardada no site, sem
    <iframe>); o script cria o quadro do youtube-nocookie, que a CSP libera só como frame."""
    pagina = gerar_sites.pagina_inicial()
    assert "<iframe" not in pagina
    srcs = re.findall(r'\ssrc="([^"]+)"', pagina)
    assert srcs and not [s for s in srcs if urlparse(s).scheme]  # só arquivos do próprio site
    assert f'src="./docs/site/imagens/{gerar_sites.VIDEO_CAPA}"' in pagina
    assert (montar_site.RAIZ / "docs/site/imagens" / gerar_sites.VIDEO_CAPA).is_file()
    assert f'href="https://www.youtube.com/watch?v={gerar_sites.VIDEO_ID}"' in pagina  # sem script
    csp = re.findall(r'<meta http-equiv="Content-Security-Policy" content="([^"]+)"', pagina)[0]
    assert "frame-src https://www.youtube-nocookie.com;" in csp
    assert "youtube.com" not in csp.replace("www.youtube-nocookie.com", "")
    script = scripts_da_pagina(pagina)[0]
    assert "https://www.youtube-nocookie.com/embed/" in script
    assert f'data-video="{gerar_sites.VIDEO_ID}"' in pagina
    clique = script[script.index("addEventListener('click'") :]
    assert clique.index("ev.preventDefault()") < clique.index("replaceChild")


def test_formulario_de_mensagens() -> None:
    pagina = gerar_sites.pagina_inicial()
    inicio = pagina.index('<form id="form-mensagem"')
    form = pagina[inicio : pagina.index("</form>", inicio)]
    nomes = re.findall(r'name="([^"]+)"', form)
    assert nomes == ["assunto", "mensagem", "nome", "email", "autoriza_publicar", "_subject",
                     "_gotcha"]  # fmt: skip
    assert 'value="COIR: mensagem do site"' in form
    assert "Não escreva na mensagem" in form and "CPF" in form
    assert '<a href="#mensagem">' in pagina
    assert "ligar('form-mensagem'" in scripts_da_pagina(pagina)[0]


def test_formularios_dizem_quem_recebe_e_como_sair() -> None:
    """LGPD, arts. 6º, VI, 8º e 9º: quem recebe, para quê, como sair e como apagar."""
    pagina = gerar_sites.pagina_inicial()

    def secao(nome: str) -> str:
        inicio = pagina.index(f'<section id="{nome}">')
        return pagina[inicio : pagina.index("</section>", inicio)]

    for nome in ("mensagem", "corretora"):
        assert gerar_sites.MENSAGEM_LGPD in secao(nome), nome
    for texto in (gerar_sites.MENSAGEM_LGPD, gerar_sites.LGPD):
        assert "Formspree" in texto and "apagar" in texto and gerar_sites.EMAIL_SUPORTE in texto
    assert "inteligência artificial" in secao("mensagem")
    assert "responda SAIR" in secao("contato")
    # As mensagens depois do envio (no script) usam o mesmo endereço do resto da página.
    script = scripts_da_pagina(pagina)[0]
    assert set(re.findall(r"[\w.]+@[\w.]+\w", script)) == {gerar_sites.EMAIL_SUPORTE}


def test_caminhos_do_suporte_usam_os_nomes_das_telas() -> None:
    """Botão ou quadro que mudar de nome no programa derruba o texto do site junto."""
    telas = "".join(
        p.read_text(encoding="utf-8")
        for p in (montar_site.RAIZ / "coir/ui/telas").glob("*.py")
        if p.name.startswith(("importar", "suporte"))
    )
    nomes = re.findall(r"use <strong>([^<]+)</strong>", " ".join(c for _, c in
                       gerar_sites.SUPORTE_CAMINHOS))  # fmt: skip
    assert len(nomes) == 3
    assert [n for n in nomes if n not in telas] == []


def _depoimentos(tmp_path: Path, lista: list[dict[str, object]]) -> Path:
    caminho = tmp_path / "depoimentos.json"
    caminho.write_text(json.dumps({"depoimentos": lista}), encoding="utf-8")
    return caminho


DEPOIMENTO = {
    "texto": "Importei as notas <b>numa tarde</b>.",
    "autor": "A. S.",
    "contexto": "usa desde a 3.0",
    "data": "2026-12-01",
    "autorizacao": {"data": "2026-12-02", "meio": "e-mail"},
}


def test_depoimentos_sem_nenhum_autorizado_a_secao_fica_de_fora(tmp_path: Path) -> None:
    assert gerar_sites.depoimentos(_depoimentos(tmp_path, [])) == []
    assert gerar_sites.secao_depoimentos([]) == ""
    # o arquivo do repositório pode estar vazio ou não, mas tem de passar na conferência
    lista = gerar_sites.depoimentos()
    pagina = gerar_sites.pagina_inicial()
    assert ('id="depoimentos"' in pagina) == bool(lista) == ('href="#depoimentos"' in pagina)


def test_depoimento_autorizado_entra_escapado_e_sem_email(tmp_path: Path) -> None:
    lista = gerar_sites.depoimentos(_depoimentos(tmp_path, [DEPOIMENTO]))
    secao = gerar_sites.secao_depoimentos(lista)
    assert "Importei as notas &lt;b&gt;numa tarde&lt;/b&gt;." in secao
    assert '<p class="autor">A. S., usa desde a 3.0</p>' in secao


@pytest.mark.parametrize(
    "troca",
    [
        {"autorizacao": {}},  # sem autorização expressa
        {"autorizacao": {"data": "2026-12-02", "meio": "telefone"}},
        {"autorizacao": {"data": "2026-11-30", "meio": "formulário"}},  # antes do texto
        {"autor": "ana@exemplo.com"},
        {"texto": "Meu CPF é 111.111.111-11"},
        {"texto": "Me liga: (11) 98765-4321"},
        {"contexto": "conta 12345678"},
        {"autor": ""},
        {"data": "01/12/2026"},
    ],
)
def test_depoimento_fora_da_regra_para_a_geracao(tmp_path: Path, troca: dict[str, object]) -> None:
    with pytest.raises(SystemExit):
        gerar_sites.depoimentos(_depoimentos(tmp_path, [{**DEPOIMENTO, **troca}]))
