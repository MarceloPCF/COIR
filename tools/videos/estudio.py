# pyright: reportMissingImports=false
# o grupo videos (numpy, imageio-ffmpeg) é opcional: sem ele, o pyright não acusa a falta
"""Estúdio de vídeos de divulgação do COIR: Reels/Shorts verticais e tutoriais horizontais.

Sem voz e sem rosto: legendas animadas sobre capturas do COIR com o banco de demonstração fictício
(o mesmo das capturas do manual; nunca a pasta de dados do usuário). A trilha sonora
é original, composta por trilha.py, e já sai no MP4.

Etapas:
1. captura: abre o COIR de demonstração (tools.capturas.app_demonstracao) e fotografa as telas do
   roteiro em 2x, guardando a caixa de cada elemento citado nas cenas (foco, cursor, destaque);
2. montagem: palco.html desenha o quadro de qualquer instante t (sem animação CSS, determinístico);
   o Playwright fotografa quadro a quadro e o ffmpeg (imageio-ffmpeg) junta em MP4 H.264.

Uso:
    uv run --group videos python -m tools.videos.estudio semana-01
    uv run --group videos python -m tools.videos.estudio semana-01 --formato reel --sem-captura
Saída: pasta COIR_VIDEOS (padrão: COIR-videos ao lado do repositório)/semana-01/.
"""

import argparse
import base64
import json
import os
import re
import subprocess
import sys
import time
from contextlib import nullcontext
from functools import partial
from pathlib import Path
from typing import Any

import yaml

from tools import capturas

RAIZ = Path(__file__).resolve().parents[2]
AQUI = Path(__file__).resolve().parent
ROTEIROS = AQUI / "roteiros"
PALCO = AQUI / "palco.html"
SIMBOLO = RAIZ / "coir" / "ui" / "estaticos" / "coir-simbolo.svg"
SAIDA = Path(os.environ.get("COIR_VIDEOS") or RAIZ.parent / "COIR-videos")
LARGURA_APP = 1440
FPS = 30
FORMATOS = {"reel": (1080, 1920), "tutorial": (1920, 1080)}
ALVOS = ("de", "foco", "cursor", "destaque")  # campos das cenas que apontam um elemento da captura


class ErroRoteiro(Exception):
    """Roteiro inválido ou elemento citado que não aparece na tela capturada."""


def carregar(nome: str) -> dict[str, Any]:
    caminho = ROTEIROS / f"{nome}.yaml"
    if not caminho.exists():
        raise ErroRoteiro(f"roteiro não encontrado: {caminho}")
    roteiro: dict[str, Any] = yaml.safe_load(caminho.read_text(encoding="utf-8"))
    for formato in FORMATOS:
        for cena in roteiro.get(formato, []):
            if cena.get("tipo") == "tela" and cena.get("captura") not in roteiro["capturas"]:
                raise ErroRoteiro(f"{formato}: captura desconhecida {cena.get('captura')!r}")
    return roteiro


def _lista(valor: Any) -> list[str]:
    if valor is None:
        return []
    return [valor] if isinstance(valor, str) else list(valor)


def alvos_por_captura(roteiro: dict[str, Any]) -> dict[str, set[str]]:
    alvos: dict[str, set[str]] = {nome: set() for nome in roteiro["capturas"]}
    for formato in FORMATOS:
        for cena in roteiro.get(formato, []):
            if cena.get("tipo") == "tela":
                for campo in ALVOS:
                    citados = set(_lista(cena.get(campo))) - {"inteira", "conteudo"}
                    alvos[cena["captura"]].update(citados)
    return alvos


# ---------------------------------------------------------------- captura


def importar_consolidados(consolidados: dict[str, list[dict[str, Any]]], pasta: Path) -> None:
    """Importa no banco de demonstração os relatórios consolidados fictícios do roteiro
    (``consolidados``: nome do arquivo, como o da B3, -> posições)."""
    from coir.servicos.b3 import importar_planilhas
    from tools import banco_demo, notas_ficticias

    if not consolidados:
        return
    destino = pasta / "planilhas-b3"
    destino.mkdir(exist_ok=True)
    arquivos = [notas_ficticias.consolidado(posicoes, destino / f"{nome}.xlsx")
                for nome, posicoes in consolidados.items()]  # fmt: skip
    importar_planilhas(pasta / "coir.db", arquivos, 1, banco_demo.AGORA)


def etiquetar(etiquetas: dict[str, list[str]], pasta: Path) -> None:
    """Cria no banco de demonstração as etiquetas do roteiro (``etiquetas``: nome -> operações) e as
    põe nas operações: "C PETR4" (compra comum), "C VALE3 D" (day trade), "V PETRC380" (venda)."""
    from coir.servicos import etiquetas as servico
    from coir.servicos.operacoes import livro

    banco = pasta / "coir.db"
    operacoes = livro(banco, 1, None)
    for nome, escolhas in etiquetas.items():
        etiqueta = servico.criar(banco, 1, nome)
        for escolha in escolhas:
            ids = [o.id for o in operacoes
                   if f"{o.cv} {o.ativo}{' D' if o.day_trade else ''}" == escolha]  # fmt: skip
            if not ids:
                raise ErroRoteiro(f"etiqueta '{nome}': nenhuma operação '{escolha}'")
            servico.marcar(banco, 1, ids, etiqueta)


def _preparar(roteiro: dict[str, Any], pasta: Path) -> None:
    """Os dados só deste vídeo, no banco de demonstração recém-criado."""
    importar_consolidados(roteiro.get("consolidados", {}), pasta)
    etiquetar(roteiro.get("etiquetas", {}), pasta)


def capturar(roteiro: dict[str, Any], pasta: Path) -> None:
    """Fotografa cada captura do roteiro (1440 px de largura, escala 2) e grava caixas.json."""
    from playwright.sync_api import Browser, sync_playwright

    pasta.mkdir(parents=True, exist_ok=True)
    alvos = alvos_por_captura(roteiro)
    precisa_app = any("rota" in c for c in roteiro["capturas"].values())
    caixas: dict[str, dict[str, Any]] = {}
    app = (capturas.app_demonstracao(partial(_preparar, roteiro)) if precisa_app
           else nullcontext(0))  # fmt: skip
    with app as porta, sync_playwright() as p:
        navegador = capturas._navegador(p)  # o mesmo navegador das capturas do manual
        assert isinstance(navegador, Browser)
        try:
            for nome, cfg in roteiro["capturas"].items():
                caixas[nome] = _capturar_uma(navegador, porta, nome, cfg, alvos[nome], pasta)
        finally:
            navegador.close()
    (pasta / "caixas.json").write_text(json.dumps(caixas, indent=1), encoding="utf-8")


def _capturar_uma(navegador: Any, porta: int, nome: str, cfg: dict[str, Any], alvos: set[str],
                  pasta: Path) -> dict[str, Any]:  # fmt: skip
    from playwright.sync_api import TimeoutError as PlaywrightTimeout

    altura = int(cfg.get("altura", 900))
    largura = int(cfg.get("largura", LARGURA_APP))  # janela estreita: letras maiores no Reel
    contexto = navegador.new_context(viewport={"width": largura, "height": altura},
                                     device_scale_factor=2, locale="pt-BR",
                                     color_scheme=cfg.get("tema", "light"))  # fmt: skip
    try:
        pagina = contexto.new_page()
        if "rota" in cfg:
            pagina.goto(f"http://127.0.0.1:{porta}{cfg['rota']}", wait_until="networkidle")
            try:
                pagina.wait_for_function(capturas.ESPERA, timeout=90_000)
            except PlaywrightTimeout:
                print(f"  aviso: {nome} ainda mostrava um indicador de carregamento")
        else:
            endereco = str(cfg["pagina"])  # página publicada (https) ou arquivo do repositório
            if not endereco.startswith("https://"):
                endereco = (RAIZ / endereco).as_uri()
            pagina.goto(endereco, wait_until="load")
        for acao in [*cfg.get("acoes", []), *cfg.get("depois", [])]:
            _executar(pagina, acao)
        pagina.wait_for_timeout(int(cfg.get("esperar", 900)))  # gráficos terminam a animação
        pagina.screenshot(path=pasta / f"{nome}.png", caret="hide")
        caixas = {alvo: _caixa(pagina, alvo, nome) for alvo in sorted(alvos)}
    finally:
        contexto.close()
    print(f"  captura {nome}")
    return {"largura": largura, "altura": altura, "caixas": caixas}


def _executar(pagina: Any, acao: dict[str, Any]) -> None:
    if "linha" in acao:  # linha de uma tabela AG Grid pelo texto
        linhas = pagina.locator(".ag-row")
        linhas.filter(has_text=str(acao["linha"])).first.click()
    elif "clicar" in acao:
        _localizar(pagina, str(acao["clicar"]), "ação").click()
    elif "preencher" in acao:
        _localizar(pagina, str(acao["preencher"]), "ação").fill(str(acao["valor"]))
    elif "rolar" in acao:
        pagina.mouse.move(LARGURA_APP * 0.6, 450)
        pagina.mouse.wheel(0, int(acao["rolar"]))
    elif "esperar" in acao:
        pagina.wait_for_timeout(int(acao["esperar"]))
    else:
        raise ErroRoteiro(f"ação desconhecida: {acao}")
    pagina.wait_for_load_state("networkidle")
    pagina.wait_for_timeout(400)


def _localizar(pagina: Any, alvo: str, onde: str) -> Any:
    """'css:seletor', '=texto exato' ou texto contido; o primeiro visível."""
    if alvo.startswith("css:"):
        locs = pagina.locator(alvo[4:])
    elif alvo.startswith("="):
        locs = pagina.get_by_text(alvo[1:], exact=True)
    else:
        locs = pagina.get_by_text(alvo)
    for i in range(locs.count()):
        if locs.nth(i).is_visible():
            return locs.nth(i)
    raise ErroRoteiro(f"{onde}: '{alvo}' não aparece na tela")


def _caixa(pagina: Any, alvo: str, nome: str) -> dict[str, float]:
    alvo, _, parte = alvo.partition(" @ ")  # "alvo @ x,y,l,a": só uma parte dele, em frações
    caixa = _localizar(pagina, alvo, f"captura {nome}").bounding_box()
    if not caixa:
        raise ErroRoteiro(f"captura {nome}: '{alvo}' sem posição na tela")
    if parte:
        x, y, largura, altura = (float(v) for v in parte.split(","))
        caixa = {
            "x": caixa["x"] + x * caixa["width"],
            "y": caixa["y"] + y * caixa["height"],
            "width": largura * caixa["width"],
            "height": altura * caixa["height"],
        }
    return {k: round(caixa[k], 1) for k in ("x", "y", "width", "height")}


# ---------------------------------------------------------------- montagem


def _segundos_leitura(texto: str) -> float:
    return len(re.sub(r"[*\s]+", " ", texto)) / 15  # ~15 caracteres por segundo


def duracao(cena: dict[str, Any]) -> float:
    if "dur" in cena:
        return float(cena["dur"])
    tipo = cena["tipo"]
    if tipo == "abertura":
        return 3.2
    if tipo == "final":
        return 4.5
    if tipo == "texto":
        itens = _lista(cena.get("itens"))
        texto = cena.get("titulo", "") + " ".join(itens)
        return 1.6 + 1.0 * len(itens) + _segundos_leitura(texto) * 0.6
    base = max(3.2, 1.4 + _segundos_leitura(cena.get("legenda", "") + cena.get("sub", "")))
    return base + (1.6 if cena.get("cursor") else 0) + (1.0 if cena.get("foco") else 0)


def linha_do_tempo(roteiro: dict[str, Any], formato: str, pasta: Path) -> dict[str, Any]:
    largura, altura = FORMATOS[formato]
    caixas = json.loads((pasta / "caixas.json").read_text(encoding="utf-8"))
    cenas: list[dict[str, Any]] = []
    t = 0.0
    for cena in roteiro[formato]:
        dur = duracao(cena)
        item = {**cena, "ini": round(t, 3), "dur": round(dur, 3)}
        if cena["tipo"] == "tela":
            dados = caixas[cena["captura"]]
            item["img"] = (pasta / f"{cena['captura']}.png").as_uri()
            item["img_l"], item["img_a"] = dados["largura"], dados["altura"]
            item["caixas"] = dados["caixas"]
        cenas.append(item)
        t += dur
    return {"largura": largura, "altura": altura, "fps": FPS, "total": round(t, 3),
            "simbolo": SIMBOLO.read_text(encoding="utf-8"), "cenas": cenas,
            "site": roteiro.get("site", "coir.com.br")}  # fmt: skip


def estilo_da_trilha(roteiro: dict[str, Any], nome: str, formato: str) -> int:
    """O estilo da trilha: o do roteiro ('trilha: {reel: lofi}') ou um por semana, alternando
    entre os de trilha.ROTACAO."""
    from tools.videos import trilha  # numpy só no grupo videos

    pedido = roteiro.get("trilha", {}).get(formato)
    if pedido is not None:
        return trilha.indice(str(pedido))
    numero = int(re.sub(r"\D", "", nome) or 0)
    vez = numero - 1 + (1 if formato == "tutorial" else 0)
    return trilha.indice(trilha.ROTACAO[vez % len(trilha.ROTACAO)])


def renderizar(tempo: dict[str, Any], destino: Path, trilha: Path,
               capa: Path | None = None) -> None:  # fmt: skip
    """Fotografa cada quadro do palco e envia ao ffmpeg (MP4 H.264 + trilha em AAC)."""
    import imageio_ffmpeg
    from playwright.sync_api import Browser, sync_playwright

    largura, altura, fps = tempo["largura"], tempo["altura"], tempo["fps"]
    quadros = round(tempo["total"] * fps)
    comando = [imageio_ffmpeg.get_ffmpeg_exe(), "-y", "-loglevel", "error",
               "-f", "image2pipe", "-framerate", str(fps), "-c:v", "mjpeg", "-i", "-",
               "-i", str(trilha), "-map", "0:v", "-map", "1:a", "-shortest",
               "-c:v", "libx264", "-preset", "slow", "-crf", "18", "-pix_fmt", "yuv420p",
               "-r", str(fps), "-c:a", "aac", "-b:a", "192k", "-movflags", "+faststart",
               str(destino)]  # fmt: skip
    inicio = time.monotonic()
    with sync_playwright() as p:
        navegador = capturas._navegador(p)
        assert isinstance(navegador, Browser)
        try:
            pagina = navegador.new_page(viewport={"width": largura, "height": altura},
                                        device_scale_factor=1)  # fmt: skip
            pagina.goto(PALCO.as_uri())
            pagina.evaluate("d => iniciar(d)", tempo)
            pagina.wait_for_function("window.pronto === true", timeout=60_000)
            if capa is not None:
                pagina.evaluate("t => quadro(t)", _instante_capa(tempo))
                barra = "v => document.getElementById('progresso').style.visibility = v"
                pagina.evaluate(barra, "hidden")  # a capa sai sem a barra de progresso
                if altura > largura:  # a capa do Reel leva só o título: o subtítulo some na grade
                    pagina.add_style_tag(content=".capa .sub-aber { visibility: hidden }")
                pagina.evaluate("document.body.classList.add('capa')")
                pagina.screenshot(path=capa, type="jpeg", quality=90)
                pagina.evaluate(barra, "visible")
                pagina.evaluate("document.body.classList.remove('capa')")
            cdp = pagina.context.new_cdp_session(pagina)  # captura direta: bem mais rápida
            foto = {"format": "jpeg", "quality": 94, "optimizeForSpeed": True}
            ffmpeg = subprocess.Popen(comando, stdin=subprocess.PIPE)
            assert ffmpeg.stdin is not None
            try:
                for i in range(quadros):
                    pagina.evaluate("t => quadro(t)", i / fps)
                    jpeg = cdp.send("Page.captureScreenshot", foto)["data"]
                    ffmpeg.stdin.write(base64.b64decode(jpeg))
                    if i and i % (fps * 10) == 0:
                        print(f"    {i / fps:.0f}s de {tempo['total']:.0f}s")
            finally:
                ffmpeg.stdin.close()
                if ffmpeg.wait() != 0:
                    raise RuntimeError(f"o ffmpeg falhou ao gerar {destino}")
        finally:
            navegador.close()
    print(f"  {destino.name}: {tempo['total']:.1f}s, {quadros} quadros, "
          f"{time.monotonic() - inicio:.0f}s para montar")  # fmt: skip


def _instante_capa(tempo: dict[str, Any]) -> float:
    """O quadro da capa: a abertura já montada (ou 2 s, sem abertura)."""
    for cena in tempo["cenas"]:
        if cena["tipo"] == "abertura":
            return cena["ini"] + cena["dur"] - 0.3
    return 2.0


def capitulos(tempo: dict[str, Any]) -> list[str]:
    """Capítulos do YouTube a partir das cenas com 'capitulo' (o primeiro tem de ser 0:00)."""
    linhas = []
    for cena in tempo["cenas"]:
        if cena.get("capitulo"):
            s = 0 if not linhas else int(cena["ini"])
            linhas.append(f"{s // 60}:{s % 60:02d} {cena['capitulo']}")
    return linhas


def _paragrafos(texto: str) -> str:
    """Junta as linhas de cada parágrafo: as redes mostram a quebra do YAML como quebra de linha."""
    return re.sub(r"(?<=\S)\n(?=\S)", " ", texto.strip())


def escrever_post(roteiro: dict[str, Any], pasta: Path, caps: list[str] | None = None) -> None:
    post = roteiro.get("post", {})
    partes = [f"# {roteiro['titulo']}", ""]
    if "instagram" in post:
        partes += ["## Instagram (Reels) — legenda", "", _paragrafos(post["instagram"]), "",
                   " ".join(post.get("hashtags", [])), ""]  # fmt: skip
    if "shorts" in post:
        partes += [
            "## YouTube Shorts (mesmo vídeo vertical)",
            "",
            f"**Título:** {post['shorts']}",
            "",
        ]
        if "shorts_descricao" in post:
            partes += ["**Descrição:**", "", _paragrafos(post["shorts_descricao"]), ""]
        partes += [" ".join(post.get("hashtags", [])[:3]), ""]  # fmt: skip
    if "youtube" in post:
        yt = post["youtube"]
        partes += ["## YouTube (tutorial horizontal)", "", f"**Título:** {yt['titulo']}", "",
                   "**Descrição:**", "", yt["descricao"].strip(), ""]  # fmt: skip
        if caps:
            partes += ["Capítulos:", "", *caps, ""]
    partes += ["## Ao postar", "",
               "- Trilha: original, composta pelo estúdio (já está no MP4; não precisa"
               " escolher música na plataforma).",
               "- Capas: capa-reel.jpg (Reels) e capa-tutorial.jpg (miniatura do YouTube).",
               ""]  # fmt: skip
    (pasta / "post.md").write_text("\n".join(partes), encoding="utf-8")


def main(argv: list[str]) -> None:
    args = argparse.ArgumentParser(description="Estúdio de vídeos de divulgação do COIR")
    args.add_argument("roteiro", help="nome do roteiro em tools/videos/roteiros (ex.: semana-01)")
    args.add_argument("--formato", choices=[*FORMATOS, "todos"], default="todos")
    args.add_argument("--sem-captura", action="store_true",
                      help="reaproveita as capturas já feitas")  # fmt: skip
    args.add_argument("--so-captura", action="store_true",
                      help="só fotografa as telas (para conferir os alvos)")  # fmt: skip
    opcoes = args.parse_args(argv)
    roteiro = carregar(opcoes.roteiro)
    pasta = SAIDA / opcoes.roteiro
    fotos = pasta / "capturas"
    if not (opcoes.sem_captura and (fotos / "caixas.json").exists()):
        capturar(roteiro, fotos)
    if opcoes.so_captura:
        print(f"capturas: {fotos}")
        return
    formatos = list(FORMATOS) if opcoes.formato == "todos" else [opcoes.formato]
    for formato in formatos:
        if roteiro.get(formato):
            from tools.videos import trilha

            tempo = linha_do_tempo(roteiro, formato, fotos)
            musica = pasta / f"trilha-{formato}.wav"
            estilo = estilo_da_trilha(roteiro, opcoes.roteiro, formato)
            trilha.gravar_wav(musica, trilha.compor(tempo["total"], estilo))
            print(f"  trilha {formato}: estilo {trilha.ESTILOS[estilo].nome}")
            renderizar(tempo, pasta / f"{formato}.mp4", musica, capa=pasta / f"capa-{formato}.jpg")
    caps = capitulos(linha_do_tempo(roteiro, "tutorial", fotos)) if roteiro.get("tutorial") else []
    escrever_post(roteiro, pasta, caps)
    print(f"pronto: {pasta}")


if __name__ == "__main__":
    try:
        main(sys.argv[1:])
    except ErroRoteiro as erro:
        raise SystemExit(f"erro no roteiro: {erro}") from None
