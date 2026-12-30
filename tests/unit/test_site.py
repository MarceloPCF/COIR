"""O site publicado (tools/site/montar_site.py): as páginas de site/ e o que elas usam do
repositório, nos endereços de sempre, com todo link interno resolvendo."""

import base64
import hashlib
import json
import re
import subprocess
from html.parser import HTMLParser
from pathlib import Path
from urllib.parse import urlparse

import pytest

from tools.site import gerar_paginas, gerar_sites, montar_site

NA_RAIZ = ("index.html", "novidades.html", "fontes.html", "privacidade.html", "sitemap.xml",
           "robots.txt", "CNAME", "favicon.svg", "favicon.ico", ".nojekyll",
           "404.html")  # fmt: skip
SITE = "https://coir.com.br/"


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
    assert montar_site.links_quebrados(destino) == []


PAGINA = '<link rel="canonical" href="https://coir.com.br/{0}"><p>{1}</p>'


@pytest.fixture
def repositorio(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> Path:
    """Repositório mínimo com a v9.0.0 lançada e a main já adiante dela."""
    raiz = tmp_path / "repo"

    def gravar(texto: str, *caminhos: str) -> None:
        for c in caminhos:
            alvo = raiz / c
            alvo.parent.mkdir(parents=True, exist_ok=True)
            publicado = c.removeprefix("site/").removesuffix("index.html")
            alvo.write_text(PAGINA.format(publicado, texto), encoding="utf-8")

    def git(*args: str) -> None:
        subprocess.run(
            ["git", "-c", "user.name=t", "-c", "user.email=t@exemplo.invalid",
             "-c", "commit.gpgsign=false", "-c", "tag.gpgsign=false",
             "-c", "core.hooksPath=nenhum", *args],
            cwd=raiz, check=True, capture_output=True,
        )  # fmt: skip

    paginas = ("site/index.html", "site/novidades.html", "docs/manual/index.html",
               "docs/manual/telas/darf.html")  # fmt: skip
    gravar("lançado", *paginas)
    git("init", "-q")
    git("add", ".")
    git("commit", "-q", "-m", "a")
    git("tag", "v9.0.0")
    gravar("em preparação", *paginas, "docs/manual/telas/nova.html")
    monkeypatch.setattr(montar_site, "RAIZ", raiz)
    monkeypatch.setattr(montar_site, "CORRECOES", {})
    return raiz


def test_manual_e_novidades_saem_da_versao_lancada(repositorio: Path, tmp_path: Path) -> None:
    """O visitante baixa a versão lançada: o manual e as Novidades são os dela, e a página de uma
    tela que ainda não saiu não é publicada. A página inicial continua saindo da main."""
    destino = tmp_path / "_site"
    montar_site.montar(destino, "v9.0.0")
    paginas = _paginas(destino)
    assert "em preparação" in paginas["index.html"]
    for c in ("novidades.html", "docs/manual/index.html", "docs/manual/telas/darf.html"):
        assert "lançado" in paginas[c], c
    assert "docs/manual/telas/nova.html" not in paginas
    assert "nova.html" not in (destino / "sitemap.xml").read_text(encoding="utf-8")


def test_correcao_do_manual_vale_so_para_a_versao_dela(
    repositorio: Path, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    darf = "docs/manual/telas/darf.html"
    destino = tmp_path / "_site"
    monkeypatch.setattr(montar_site, "CORRECOES", {"v9.0.0": (darf,)})
    montar_site.montar(destino, "v9.0.0")
    paginas = _paginas(destino)
    assert "em preparação" in paginas[darf] and "lançado" in paginas["docs/manual/index.html"]
    monkeypatch.setattr(montar_site, "CORRECOES", {"v8.0.0": (darf,)})
    montar_site.montar(destino, "v9.0.0")
    assert "lançado" in _paginas(destino)[darf]


def test_montagem_falha_alto(repositorio: Path, tmp_path: Path) -> None:
    destino = tmp_path / "_site"
    for errada in ("v1.2.3", "main", "--output=x"):  # sem a tag; fora do formato
        with pytest.raises(SystemExit, match="versão"):
            montar_site.montar(destino, errada)
    inicial = repositorio / "site/index.html"
    inicial.write_text(
        PAGINA.format("", '<a href="docs/manual/telas/nova.html">nova</a>'), encoding="utf-8"
    )
    with pytest.raises(SystemExit, match=r"nova\.html"):  # a página só existe na main
        montar_site.montar(destino, "v9.0.0")


def test_correcoes_apontam_para_paginas_que_existem() -> None:
    publicadas = montar_site.arquivos()
    for versao, paginas in montar_site.CORRECOES.items():
        assert montar_site.RE_VERSAO.fullmatch(versao)
        assert [p for p in paginas if p not in publicadas] == []


def test_site_publicado_usa_a_ultima_release() -> None:
    pasta = Path(__file__).parents[2] / ".github/workflows"
    site = (pasta / "site.yml").read_text("utf-8")
    assert "releases/latest" in site and 'montar_site.py _site "$versao"' in site
    assert "gh workflow run site.yml --ref main" in (pasta / "site-apos-release.yml").read_text(
        "utf-8"
    )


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


def test_dados_estruturados_validos_e_iguais_aos_da_pagina(tmp_path: Path) -> None:
    destino = tmp_path / "_site"
    montar_site.montar(destino)
    achados = 0
    for caminho, texto in _paginas(destino).items():
        for bloco in re.findall(r'<script type="application/ld\+json">(.*?)</script>', texto, re.S):
            dados = json.loads(bloco)
            assert dados["@context"] == "https://schema.org" and dados["@type"], caminho
            achados += 1
            if caminho.startswith("guias/"):
                canonica = SITE + caminho.removesuffix("index.html")
                assert dados.get("mainEntityOfPage", canonica) == canonica, caminho
    assert achados >= 1 + len(gerar_sites.GUIAS)
    inicial = json.loads(
        re.findall(r'ld\+json">(.*?)</script>', gerar_sites.pagina_inicial(), re.S)[0]
    )
    assert inicial["downloadUrl"] == gerar_sites.BAIXAR
    assert "aggregateRating" not in inicial and "review" not in inicial  # nada inventado


def test_cada_guia_esta_na_pagina_inicial_e_no_sitemap(tmp_path: Path) -> None:
    destino = tmp_path / "_site"
    montar_site.montar(destino)
    pastas = {p.parent.name for p in (destino / "guias").glob("*/index.html")}
    assert pastas == {pasta for pasta, _ in gerar_sites.GUIAS}
    inicial = (destino / "index.html").read_text(encoding="utf-8")
    mapa = (destino / "sitemap.xml").read_text(encoding="utf-8")
    for pasta in pastas:
        assert f'<li><a href="./guias/{pasta}/">' in inicial, pasta
        assert f"<loc>{SITE}guias/{pasta}/</loc>" in mapa


def test_ancoras_dos_links_internos_existem(tmp_path: Path) -> None:
    """Link com #seção: a seção existe na página de destino (com a versão nova ou a antiga)."""
    destino = tmp_path / "_site"
    montar_site.montar(destino)
    paginas = _paginas(destino)
    quebrados = []
    for caminho, texto in paginas.items():
        for ref in re.findall(r'href="([^"]+#[^"]+)"', texto):
            u = urlparse(ref)
            if u.scheme and not ref.startswith(SITE):
                continue
            base = destino if u.scheme else (destino / caminho).parent
            alvo = (base / u.path.lstrip("/")) if u.path else destino / caminho
            if alvo.is_dir():
                alvo /= "index.html"
            nome = alvo.resolve().relative_to(destino.resolve()).as_posix()
            if f'id="{u.fragment}"' not in paginas[nome]:
                quebrados.append(f"{caminho} -> {ref}")
    assert quebrados == []


def test_novidades_so_com_o_que_foi_lancado() -> None:
    """A abertura do site no lugar da do CHANGELOG, e nada da seção "Não lançado"."""
    exemplo = (
        "# Histórico\n\nSemVer\n\n## [Não lançado]\n- segredo\n\n## [1.0.0] - 2026-01-01\n- a\n"
    )
    texto = gerar_paginas.novidades(exemplo)
    assert texto.startswith("# O que mudou em cada versão\n")
    assert "segredo" not in texto and "SemVer" not in texto and "## [1.0.0] - 2026-01-01" in texto
    publicada = (montar_site.RAIZ / "site/novidades.html").read_text(encoding="utf-8")
    assert "Não lançado" not in publicada and "Versionamento" not in publicada


def test_fontes_e_o_resumo_e_a_lista_completa_fica_no_github() -> None:
    pagina = (montar_site.RAIZ / "site/fontes.html").read_text(encoding="utf-8")
    assert "https://github.com/MarceloPCF/COIR/blob/main/docs/fontes-fiscais.md" in pagina
    assert "uv run" not in pagina and "tests/" not in pagina and len(pagina) < 10_000


def test_moldura_do_manual_vale_para_a_pagina_da_tag() -> None:
    """Página do manual gerada antes do título e do menu de hoje; a de hoje não muda."""
    antiga = (
        '<title>DARF · COIR</title><nav><a href="../../../">Início</a> · '
        '<a href="../../../fontes.html">Fontes fiscais</a></nav>'
    )
    nova = montar_site.moldura(antiga)
    assert "<title>DARF · Manual do COIR</title>" in nova
    assert '<a href="../../../#baixar">Baixar</a></nav>' in nova
    assert montar_site.moldura(nova) == nova
    for pagina in (montar_site.RAIZ / "docs/manual").rglob("*.html"):
        texto = pagina.read_text(encoding="utf-8")
        assert montar_site.moldura(texto) == texto and '#baixar">Baixar</a></nav>' in texto, pagina
        assert re.search(r"<title>[^<]*Manual do COIR[^<]*</title>", texto), pagina


# ------------------------------------------------------------------ página inicial (gerar_sites.py)


def test_gerador_da_exatamente_a_pagina_inicial_publicada() -> None:
    """site/index.html é saída de tools/site/gerar_sites.py: mudança feita só no HTML se perde."""
    publicada = (montar_site.RAIZ / "site/index.html").read_text(encoding="utf-8")
    assert gerar_sites.pagina_inicial() == publicada


def test_icone_no_formato_que_o_google_aceita() -> None:
    """A busca não lista SVG: a inicial aponta também para um .ico quadrado, com mais de 48x48."""
    assert '<link rel="icon" href="./favicon.ico" sizes="96x96">' in gerar_sites.pagina_inicial()
    dados = (montar_site.RAIZ / "site/favicon.ico").read_bytes()
    assert dados[:4] == b"\x00\x00\x01\x00"
    lados = [(dados[6 + 16 * i], dados[7 + 16 * i]) for i in range(dados[4])]
    assert sorted(lados) == [(16, 16), (32, 32), (48, 48), (96, 96)]


# Endereços com #seção já divulgados: site, manual, guias, legacy/, issues e e-mails do suporte
ANCORAS = ("baixar", "versao", "como-usar", "controle", "telas-lista", "telas", "duvidas",
           "mensagem", "contato", "corretora")  # fmt: skip


def test_ancoras_antigas_continuam_na_pagina_inicial() -> None:
    pagina = gerar_sites.pagina_inicial()
    ids = re.findall(r'\sid="([^"]+)"', pagina)
    assert [a for a in ANCORAS if ids.count(a) != 1] == []
    assert len(ids) == len(set(ids))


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


GOOGLE = gerar_sites.google("https://script.google.com/macros/s/AKfy-exemplo_1/exec")
SERVICOS = {"Formspree": gerar_sites.FORMSPREE, "Google": GOOGLE}


def test_formularios_levam_a_pagina_privacidade() -> None:
    """LGPD, arts. 6º, VI, 8º e 9º: ao lado do formulário, para que serve e como sair; quem recebe,
    o que fica guardado, quem lê e como apagar, na página Privacidade, a um clique."""
    pagina = gerar_sites.pagina_inicial()

    def secao(nome: str) -> str:
        inicio = pagina.index(f'<section id="{nome}">')
        return pagina[inicio : pagina.index("</section>", inicio)]

    for nome in ("mensagem", "corretora", "contato"):
        assert '<a href="./privacidade.html">Privacidade</a>' in secao(nome), nome
    for nome in ("mensagem", "corretora"):
        assert "só para a resposta" in secao(nome), nome
    assert "Só avisos de versão nova" in secao("contato") and "responda SAIR" in secao("contato")
    assert '<a href="./privacidade.html">' in pagina[pagina.index("<footer>") :]
    # As mensagens depois do envio (no script) usam o mesmo endereço do resto da página.
    script = scripts_da_pagina(pagina)[0]
    assert set(re.findall(r"[\w.]+@[\w.]+\w", script)) == {gerar_sites.EMAIL_SUPORTE}


def test_privacidade_diz_quem_recebe_quem_le_e_como_apagar() -> None:
    """Trocou o serviço dos formulários (gerar_sites.SERVICO)? A página Privacidade muda junto."""
    texto = (montar_site.RAIZ / "site/privacidade.html").read_text(encoding="utf-8")
    assert [n for n in SERVICOS if n in texto] == [gerar_sites.SERVICO.nome]
    for trecho in ("fora do Brasil", "inteligência artificial", "planilha do suporte", "cadastro",
                   "até você pedir para apagar", "responda SAIR", "Marcelo Silva",
                   f"mailto:{gerar_sites.EMAIL_SUPORTE}"):  # fmt: skip
        assert trecho in texto, trecho
    assert set(re.findall(r"[\w.]+@[\w.]+\w", texto)) == {gerar_sites.EMAIL_SUPORTE}


def test_paginas_geradas_do_markdown_sao_as_publicadas() -> None:
    """Mudança feita só no .html (ou só no .md) se perde: os dois andam juntos."""
    for nome in ("privacidade", "fontes"):
        publicada = montar_site.RAIZ / f"site/{nome}.html"
        origem = montar_site.RAIZ / f"tools/site/{nome}.md"
        esperado = gerar_paginas.texto_da_pagina(origem, publicada)
        assert publicada.read_text(encoding="utf-8") == esperado, nome


def test_duvidas_abrem_no_clique() -> None:
    pagina = gerar_sites.pagina_inicial()
    inicio = pagina.index('<section id="duvidas">')
    secao = pagina[inicio : pagina.index("</section>", inicio)]
    assert secao.count("<details>") == secao.count("<summary><h3>") == len(gerar_sites.DUVIDAS)
    assert "<details open" not in secao


def test_troca_do_servico_dos_formularios() -> None:
    """Um serviço de cada vez: a página não fala nem libera conexão com o que não está em uso."""
    formspree, google = (gerar_sites.pagina_inicial(s) for s in SERVICOS.values())
    assert "script.google" not in formspree and gerar_sites.FORMSPREE.endereco not in google
    for pagina in (formspree, google):
        assert not re.search(r"@@|\{[A-Z]+\}", pagina)
    csp = re.findall(r'Content-Security-Policy" content="([^"]+)"', google)[0]
    # A resposta do Apps Script vem de um segundo domínio (redirecionamento).
    origens = "https://script.google.com https://script.googleusercontent.com;"
    assert "formspree" not in csp
    assert f"connect-src https://api.github.com {origens}" in csp
    assert f"form-action 'self' {origens}" in csp


@pytest.mark.parametrize(
    "endereco",
    [
        "http://script.google.com/macros/s/abc/exec",
        "https://script.google.com/macros/s/abc/dev",  # só abre para o dono
        "https://exemplo.com/macros/s/abc/exec",
        "https://script.google.com/macros/s/abc/exec'; alert(1)//",
    ],
)
def test_endereco_do_google_fora_do_formato_para_a_geracao(endereco: str) -> None:
    with pytest.raises(SystemExit, match="fora do formato"):
        gerar_sites.google(endereco)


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
