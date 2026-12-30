"""Capturas de tela do manual e do site, com o banco de demonstração (notas fictícias do roteiro).

Cria o banco numa pasta própria e descartável na raiz do disco (``COIR-demonstracao``, com a
configuração, ``COIR_CONFIG``, lá dentro, nunca a pasta do usuário; o caminho aparece nas telas,
por isso não fica na pasta temporária, que traz o nome do usuário do Windows; sem ``COIR_DADOS``,
que faria as telas mostrarem o aviso da variável), com uma coleta fictícia da B3 em dia (nada é
consultado), abre o COIR em modo navegador num processo à parte e fotografa cada tela com o
Playwright, no tema claro, em 1440x900.
Usa o Edge (ou o Chrome) instalado no Windows: não baixa navegador. As PNG vão para
docs/manual/imagens/; as telas do carrossel do site saem também em JPEG em docs/site/imagens/.

Uso: uv run python -m tools.capturas [tela ... | passeio]   (sem argumentos, todas e a animação)
"""

import json
import os
import shutil
import socket
import subprocess
import sys
import time
from collections.abc import Callable, Iterator
from contextlib import contextmanager
from datetime import datetime
from pathlib import Path

RAIZ = Path(__file__).resolve().parents[1]
MANUAL = RAIZ / "docs" / "manual" / "imagens"
SITE = RAIZ / "docs" / "site" / "imagens"
LARGURA, ALTURA = 1440, 900
PASTA = Path(os.environ.get("SYSTEMDRIVE", "C:") + os.sep) / "COIR-demonstracao"
MARCA = ".capturas-coir"  # só apaga a pasta que ele mesmo criou
ANO = 2025  # o ano do roteiro de demonstração
AGORA = datetime(2026, 10, 16, 12, 0, 0)  # o mesmo relógio do banco de demonstração
# as tabelas sintéticas da bolsa que os testes usam: a demonstração mostra o COIR em dia, como o de
# quem já autorizou e coletou
TABELAS_B3 = RAIZ / "tests" / "fixtures" / "b3_local"
DIA_COLETA = "2026-10-15"
# o JCP do roteiro, com aprovação e data com inventadas: a tela Proventos mostra o dia do crédito
JCP = "BBAS,ON,JRS CAP PROPRIO,0.3426,2025-03-11,2025-03-14\n"
# telas do carrossel do site: captura -> arquivo JPEG
SITE_TELAS = {"painel": "tela-painel.jpg", "apuracao": "tela-apuracao.jpg",
              "carteira": "tela-carteira.jpg", "darf": "tela-darf.jpg",
              "declaracao": "tela-declaracao.jpg", "notas": "tela-notas.jpg",
              "resultados": "tela-resultados.jpg", "suporte": "tela-suporte.jpg"}  # fmt: skip


# telas com painel de detalhe: a linha da tabela que a captura abre (texto da linha)
DETALHE = {"notas": "41004", "darf": "10/2025", "carteira": "PETR4", "opcoes": "VALEQ550"}
# telas cujo detalhe mostra a folha do PDF, montada só depois do clique
COM_FOLHA = {"notas"}
# telas com gráfico de agrupamento escolhido: o botão que a captura aperta antes da foto
AGRUPAR = {"carteira": "Setor"}
# o girador é um SVG (sem offsetParent), e o da cortina "Processando" fica escondido na página:
# só conta o que ocupa lugar na tela
ESPERA = """() => ![...document.querySelectorAll('.q-spinner, .q-linear-progress--indeterminate')]
    .some(e => e.getClientRects().length > 0)"""
# a folha do PDF (Notas) entra com uma transição: antes do fim, sai em branco ou desbotada
FOLHAS = """() => [...document.querySelectorAll('.q-img')].every(q => {
    const i = [...q.querySelectorAll('img')];
    return i.length > 0 && i.every(e => e.complete && e.naturalWidth > 0
        && getComputedStyle(e).opacity === '1')
        && ![...q.querySelectorAll('*')].some(e => /q-transition--.*-active/.test(e.className))})"""


def nome(rota: str) -> str:
    """'/' -> 'painel'; '/outros-custos' -> 'outros-custos'."""
    return rota.strip("/") or "painel"


def _porta_livre() -> int:
    with socket.socket() as s:
        s.bind(("127.0.0.1", 0))
        return s.getsockname()[1]


def coleta_ficticia(dados: Path) -> None:
    """As tabelas da bolsa da demonstração, em ``<dados>/b3_local/atual``, como se coletadas em
    DIA_COLETA."""
    from coir import referencias
    from coir.coleta.local import ARQUIVOS

    atual = referencias.pasta_b3_local(dados)
    atual.mkdir(parents=True)
    for arquivo in ARQUIVOS:
        shutil.copyfile(TABELAS_B3 / arquivo, atual / arquivo)
    with (atual / "proventos_historico_b3.csv").open("a", encoding="utf-8", newline="") as f:
        f.write(JCP)
    ativos = ("BBAS", "HGLG", "ITSA", "MXRF", "PETR", "VALE", "WEGE")
    (atual / "coleta.json").write_text(json.dumps({
        "formato": 1, "data": DIA_COLETA, "emissores": dict.fromkeys(ativos, DIA_COLETA),
        "falhas": [], "fontes": {}, "semente": "",
    }), encoding="utf-8")  # fmt: skip


def _sem_rede(url: str, *_: object, **__: object) -> bytes:
    raise OSError(f"a demonstração não consulta a internet: {url}")


def _servidor(dados: Path, porta: int) -> None:
    """Processo do app: titular 1, ano do roteiro, relógio fixo, tema claro."""
    from coir.coleta import b3 as consultas
    from coir.config import (
        CHAVE_SEM_VERSAO_ANTERIOR,
        salvar_autorizacao_b3,
        salvar_dados_dir,
        salvar_preferencia,
    )
    from coir.servicos.estado import Estado
    from coir.ui.janela import iniciar

    if not os.environ.get("COIR_CONFIG", "").strip():
        raise SystemExit("defina COIR_CONFIG: sem ela, a configuração do usuário seria alterada")
    salvar_dados_dir(dados)
    salvar_preferencia("tema", "claro")
    salvar_preferencia(CHAVE_SEM_VERSAO_ANTERIOR, "sim")  # usuário novo, sem histórico a trazer
    salvar_autorizacao_b3(True)  # a pergunta não cobre as telas; e nenhum pedido sai daqui
    consultas.baixar = _sem_rede
    estado = Estado(dados / "coir.db")
    estado.agora = lambda: AGORA
    estado.titular, estado.ano = 1, ANO
    iniciar(estado, navegador=True, porta=porta, abrir=False, exigir_senha=False)


def _esperar(porta: int, segundos: float = 60) -> None:
    fim = time.monotonic() + segundos
    while time.monotonic() < fim:
        try:
            with socket.create_connection(("127.0.0.1", porta), timeout=1):
                return
        except OSError:
            time.sleep(0.5)
    raise RuntimeError("o COIR não abriu a porta a tempo")


# o Playwright esconde as barras de rolagem; sem elas, a barra lateral das tabelas flutua sobre a
# última linha e a corta na imagem, o que não acontece na janela do programa
SEM_ESCONDER = ["--hide-scrollbars"]


def _navegador(p: object) -> object:
    from playwright.sync_api import Playwright

    assert isinstance(p, Playwright)
    falhas: list[str] = []
    for canal in ("msedge", "chrome", None):  # None: o do Playwright, se instalado
        try:
            return p.chromium.launch(channel=canal, ignore_default_args=SEM_ESCONDER)
        except Exception as erro:  # noqa: BLE001 - tenta o próximo navegador instalado
            falhas.append(f"{canal or 'playwright'}: {str(erro).splitlines()[0]}")
    raise SystemExit("nenhum navegador abriu (instale o Edge ou o Chrome): " + "; ".join(falhas))


def fotografar(porta: int, rotas: list[str]) -> list[Path]:
    from playwright.sync_api import Browser, sync_playwright

    MANUAL.mkdir(parents=True, exist_ok=True)
    SITE.mkdir(parents=True, exist_ok=True)
    feitas: list[Path] = []
    with sync_playwright() as p:
        navegador = _navegador(p)
        assert isinstance(navegador, Browser)
        pagina = navegador.new_page(viewport={"width": LARGURA, "height": ALTURA},
                                    locale="pt-BR", color_scheme="light")  # fmt: skip
        try:
            for rota in rotas:
                _fotografar(pagina, porta, rota, feitas)
        finally:
            navegador.close()
    return feitas


def _fotografar(pagina: object, porta: int, rota: str, feitas: list[Path]) -> None:
    from PIL import Image
    from playwright.sync_api import Page
    from playwright.sync_api import TimeoutError as PlaywrightTimeout

    assert isinstance(pagina, Page)
    pagina.goto(f"http://127.0.0.1:{porta}{rota}", wait_until="networkidle")
    # telas que calculam em segundo plano mostram um indicador visível até terminar
    try:
        pagina.wait_for_function(ESPERA, timeout=90_000)
    except PlaywrightTimeout:
        print(f"  aviso: {rota} ainda mostrava um indicador de carregamento")
    if nome(rota) in DETALHE:
        # .ag-row pega também a linha de total; o filtro pelo texto acha a linha de dados
        linhas = pagina.locator(".ag-row")
        linhas.filter(has_text=DETALHE[nome(rota)]).first.click()
        pagina.wait_for_load_state("networkidle")
    if nome(rota) in AGRUPAR:
        pagina.locator(".q-btn-toggle .q-btn").filter(has_text=AGRUPAR[nome(rota)]).first.click()
        pagina.wait_for_load_state("networkidle")
        pagina.wait_for_timeout(3000)  # a rosca do novo agrupamento
    try:
        if nome(rota) in COM_FOLHA:  # sem o quadro na página, a espera abaixo passaria direto
            pagina.locator(".q-img").first.wait_for(state="attached", timeout=20_000)
        pagina.wait_for_function(FOLHAS, timeout=20_000)
    except PlaywrightTimeout:
        print(f"  aviso: {rota} ainda carregava uma imagem")
    pagina.wait_for_timeout(800)  # gráficos (ECharts) terminam a animação
    destino = MANUAL / f"{nome(rota)}.png"
    pagina.screenshot(path=destino)
    feitas.append(destino)
    if nome(rota) in SITE_TELAS:
        with Image.open(destino) as imagem:
            imagem.convert("RGB").save(SITE / SITE_TELAS[nome(rota)], quality=85,
                                       optimize=True)  # fmt: skip
    print(f"  {destino.relative_to(RAIZ)}")


# o passeio animado do topo do site: capturas mostradas em sequência (WebP animado, sem vídeo)
PASSEIO = ("painel", "notas", "apuracao", "darf", "carteira", "declaracao")
SEGUNDOS = 3
ANIMACAO = SITE / "tela-passeio.webp"


def montar_passeio() -> Path:
    """O WebP animado a partir das PNG já capturadas (1280 px de largura, 3 s por tela)."""
    from PIL import Image

    quadros = []
    for tela in PASSEIO:
        with Image.open(MANUAL / f"{tela}.png") as imagem:
            largura = 1280
            altura = round(imagem.height * largura / imagem.width)
            quadro = imagem.convert("RGB").resize((largura, altura), Image.Resampling.LANCZOS)
            quadros.append(quadro)
    quadros[0].save(ANIMACAO, save_all=True, append_images=quadros[1:], duration=SEGUNDOS * 1000,
                    loop=0, quality=80, method=6)  # fmt: skip
    print(f"  {ANIMACAO.relative_to(RAIZ)}")
    return ANIMACAO


def main(pedidas: list[str]) -> None:
    from coir.ui.app import INICIO, TELAS

    rotas = [t.rota for t in (*TELAS, INICIO)]
    if pedidas == ["passeio"]:  # só refaz a animação com as PNG que já existem
        montar_passeio()
        return
    if pedidas:
        rotas = [r for r in rotas if nome(r) in pedidas]
    with app_demonstracao() as porta:
        fotografar(porta, rotas)
        if not pedidas:
            montar_passeio()


@contextmanager
def app_demonstracao(preparar: Callable[[Path], None] | None = None) -> Iterator[int]:
    """Cria o banco de demonstração em PASTA, abre o COIR em modo navegador e devolve a porta.

    ``preparar`` recebe a pasta com o banco pronto, antes de o COIR abrir (dados só de um vídeo).

    Ao sair, encerra o servidor e apaga a pasta (só a que ele mesmo criou). Usado também pelo
    estúdio de vídeos (tools/videos).
    """
    from tools import banco_demo, notas_ficticias

    if PASTA.exists():
        if not (PASTA / MARCA).exists():
            raise SystemExit(
                f"{PASTA} existe e não foi criada pelas capturas: apague-a ou mude PASTA"
            )
        shutil.rmtree(PASTA)
    PASTA.mkdir()
    (PASTA / MARCA).touch()
    try:
        dados = PASTA
        coleta_ficticia(dados)
        banco_demo.criar(dados, roteiro=notas_ficticias.ROTEIRO_DEMONSTRACAO)
        if preparar is not None:
            preparar(dados)
        porta = _porta_livre()
        ambiente = {**os.environ, "COIR_CONFIG": str(PASTA / "config.json")}
        ambiente.pop("COIR_DADOS", None)
        processo = subprocess.Popen(
            [sys.executable, "-m", "tools.capturas", "--servidor", str(dados), str(porta)],
            cwd=RAIZ, env=ambiente,
        )  # fmt: skip
        try:
            _esperar(porta)
            yield porta
        finally:  # a árvore inteira: o servidor pode ter filhos que seguram o banco
            subprocess.run(["taskkill", "/T", "/F", "/PID", str(processo.pid)], capture_output=True)
            try:
                processo.wait(timeout=30)
            except subprocess.TimeoutExpired:
                processo.kill()
    finally:
        shutil.rmtree(PASTA, onexc=lambda _f, caminho, _e: print(f"  aviso: não apagou {caminho}"))


if __name__ in {"__main__", "__mp_main__"}:
    if len(sys.argv) > 1 and sys.argv[1] == "--servidor":
        _servidor(Path(sys.argv[2]), int(sys.argv[3]))
    elif __name__ == "__main__":
        main(sys.argv[1:])
