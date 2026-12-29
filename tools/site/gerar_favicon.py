"""site/favicon.ico a partir do site/favicon.svg, com os cantos transparentes. O Google não lista
SVG entre os formatos de ícone da busca e pede mais de 48x48 pixels
(https://developers.google.com/search/docs/appearance/favicon-in-search).
Cada tamanho é desenhado do SVG, e não reduzido do maior.
Uso: uv run python tools/site/gerar_favicon.py
"""

import io
from pathlib import Path

from PIL import Image
from playwright.sync_api import sync_playwright

SITE = Path(__file__).resolve().parents[2] / "site"
TAMANHOS = (96, 48, 32, 16)


def main() -> None:
    svg = (SITE / "favicon.svg").read_text(encoding="utf-8")
    imagens: list[Image.Image] = []
    with sync_playwright() as p:
        navegador = p.chromium.launch(channel="msedge")
        for lado in TAMANHOS:
            pagina = navegador.new_page(viewport={"width": lado, "height": lado})
            pagina.set_content(
                f"<style>body{{margin:0}}svg{{display:block;width:{lado}px;height:{lado}px}}</style>{svg}"
            )
            imagens.append(Image.open(io.BytesIO(pagina.screenshot(omit_background=True))))
        navegador.close()
    maior, *menores = imagens
    maior.save(
        SITE / "favicon.ico", sizes=[(lado, lado) for lado in TAMANHOS], append_images=menores
    )
    print("site/favicon.ico", (SITE / "favicon.ico").stat().st_size, "bytes")


if __name__ == "__main__":
    main()
