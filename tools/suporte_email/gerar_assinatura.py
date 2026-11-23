"""Gera o logo da assinatura de e-mail do suporte (``assinatura-logo.png``, nesta pasta).

Uso: ``uv run python tools/suporte_email/gerar_assinatura.py``

Selo azul-marinho com o símbolo do COIR, o nome e o subtítulo, no estilo das imagens dos perfis
(``docs/divulgacao/contas/gerar_imagens.py``). Renderizado em 3x (630 x 180) para ficar nítido;
o e-mail o mostra com 210 x 60. Fundo opaco: legível no tema claro e no escuro do Gmail.
"""

from __future__ import annotations

from pathlib import Path

from playwright.sync_api import sync_playwright

AQUI = Path(__file__).resolve().parent
RAIZ = AQUI.parents[1]
SIMBOLO = (RAIZ / "coir/ui/estaticos/coir-simbolo.svg").read_text(encoding="utf-8")
SAIDA = AQUI / "assinatura-logo.png"
LARGURA, ALTURA, ESCALA = 210, 60, 3

FONTE_TITULO = "Bahnschrift, 'Segoe UI Variable Display', 'Segoe UI', sans-serif"

HTML = f"""<!doctype html><html><head><meta charset="utf-8"><style>
html,body{{margin:0;padding:0;background:transparent}}
.selo{{width:{LARGURA}px;height:{ALTURA}px;box-sizing:border-box;border-radius:10px;
  display:flex;align-items:center;gap:9px;padding:0 12px 0 8px;color:#fff;
  background:linear-gradient(100deg,#0b1d36 0%,#10284a 55%,#173a66 100%)}}
.selo svg{{flex:none}}
.nome{{font-family:{FONTE_TITULO};font-weight:700;font-size:26px;line-height:1;
  letter-spacing:1px}}
.sub{{font-family:{FONTE_TITULO};font-weight:600;font-size:8.6px;color:#9cc7f3;
  margin-top:4px;letter-spacing:.2px}}
</style></head><body><div class="selo">
{SIMBOLO.replace('width="200" height="200"', 'width="46" height="46"', 1)}
<div><div class="nome">COIR</div>
<div class="sub">Controle de Operações e<br>Imposto de Renda</div></div>
</div></body></html>"""


def main() -> None:
    with sync_playwright() as p:
        navegador = p.chromium.launch(channel="msedge")
        pagina = navegador.new_page(
            viewport={"width": LARGURA, "height": ALTURA}, device_scale_factor=ESCALA
        )
        pagina.set_content(HTML)
        pagina.locator(".selo").screenshot(path=str(SAIDA), omit_background=True)
        navegador.close()


if __name__ == "__main__":
    main()
