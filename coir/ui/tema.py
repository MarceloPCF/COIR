"""Tema do COIR: o único lugar com cores, fontes e medidas da interface.

Direção: a identidade do site e da logomarca do COIR — marinho com o azul do símbolo e o verde do
botão de download — sobre papel claro. Fontes do próprio Windows (o app é offline): Bahnschrift,
de desenho DIN, em títulos, números de destaque e rótulos de campo; Segoe UI no texto e nas
tabelas, sempre com algarismos tabulares.
"""

from dataclasses import dataclass
from functools import cache
from pathlib import Path

from nicegui import ui

ESTATICOS = Path(__file__).parent / "estaticos"
SIMBOLO = ESTATICOS / "coir-simbolo.svg"  # logomarca: o "C" com o arco azul
ICONE = ESTATICOS / "coir-icone-256.png"
ICONE_JANELA = ESTATICOS / "coir.ico"  # barra de título e barra de tarefas (Windows)


@dataclass(frozen=True)
class Paleta:
    fundo: str  # papel
    superficie: str  # folhas, painéis e tabelas
    linha: str  # bordas finas e divisões
    tinta: str  # texto principal
    tinta_suave: str  # texto secundário
    caneta: str  # cor de ação e de seleção (primária)
    caneta_fundo: str  # seleção suave
    carimbo: str  # atenção: vencimento próximo, acumulado
    positivo: str
    negativo: str
    lateral: str  # barra lateral
    lateral_tinta: str
    topo: str  # faixa do topo (marca, titular e ano)
    topo_tinta: str
    destaque: str  # o verde do site: item ativo e ação principal de cada tela
    eixo: str  # rótulos e eixos dos gráficos


CLARO = Paleta(
    fundo="#F4F7FA",
    superficie="#FFFFFF",
    linha="#D9E2EC",
    tinta="#243B53",
    tinta_suave="#52606D",
    caneta="#1B5DA8",
    caneta_fundo="#E3EEFA",
    carimbo="#A86B00",
    positivo="#1A7F37",
    negativo="#B42318",
    lateral="#102A43",
    lateral_tinta="#C9D8E6",
    topo="#102A43",
    topo_tinta="#FFFFFF",
    destaque="#2EA043",
    eixo="#627D98",
)
ESCURO = Paleta(
    fundo="#0B1A2B",
    superficie="#102A43",
    linha="#243B53",
    tinta="#E6EDF4",
    tinta_suave="#9FB3C8",
    caneta="#8FBBEA",
    caneta_fundo="#1B3D5C",
    carimbo="#F0B429",
    positivo="#4AC26B",
    negativo="#FF8A80",
    lateral="#081525",
    lateral_tinta="#BCCCDC",
    topo="#081525",
    topo_tinta="#FFFFFF",
    destaque="#2EA043",
    eixo="#829AB1",
)

# fatias e séries de gráfico, legíveis no claro e no escuro: o azul, o verde e o âmbar do tema
# primeiro; o cinza por último, para "Outros"
CORES_GRAFICO = (
    "#1B5DA8", "#2EA043", "#A86B00", "#0E7C86", "#7B4FB8", "#C2410C",
    "#5B8DC9", "#8A9A2B", "#B83280", "#486581", "#9AA5B1",
)  # fmt: skip

# Os gráficos (ECharts) desenham em canvas e não leem as variáveis CSS do tema: a cor vai como
# expressão, avaliada no navegador a cada desenho (chave com ":" nas opções do ui.echart), e
# preferencias.escolher_tema redesenha os gráficos da janela quando o tema muda.
_ESCURO_ATIVO = "document.body.classList.contains('body--dark')"


def cor_js(nome: str) -> str:
    """A cor ``nome`` da paleta (``"eixo"``, ``"caneta"``...) no tema que a janela mostra, como
    expressão JavaScript para uma chave ``":color"`` do gráfico."""
    return f"{_ESCURO_ATIVO} ? '{getattr(ESCURO, nome)}' : '{getattr(CLARO, nome)}'"


def numero_js(claro: float, escuro: float) -> str:
    """Um número que muda com o tema (a transparência de uma série), como expressão."""
    return f"{_ESCURO_ATIVO} ? {escuro} : {claro}"


def texto_grafico() -> dict[str, str]:
    """Rótulos de eixo, legenda e notas do gráfico: a cor de eixo do tema."""
    return {":color": cor_js("eixo")}


def dica_grafico() -> dict[str, object]:
    """A caixa da dica (tooltip) com o fundo, a borda e o texto do tema."""
    return {":backgroundColor": cor_js("superficie"), ":borderColor": cor_js("linha"),
            "textStyle": {":color": cor_js("tinta")}}  # fmt: skip


FONTE_TITULO = "Bahnschrift, 'DIN Alternate', 'Segoe UI Variable Display', 'Segoe UI', sans-serif"
FONTE_TEXTO = "'Segoe UI Variable Text', 'Segoe UI', system-ui, sans-serif"


def _variaveis(p: Paleta) -> str:
    return "".join(f"--coir-{nome.replace('_', '-')}: {valor};" for nome, valor in vars(p).items())


CSS = f"""
:root {{ {_variaveis(CLARO)} }}
body.body--dark {{ {_variaveis(ESCURO)} }}
body {{
  background: var(--coir-fundo); color: var(--coir-tinta);
  font-family: {FONTE_TEXTO}; font-size: 14px; font-variant-numeric: tabular-nums;
}}
h1, h2, h3, .coir-titulo {{ font-family: {FONTE_TITULO}; font-weight: 600; letter-spacing: 0; }}
.coir-titulo-pagina {{ font-family: {FONTE_TITULO}; font-size: 26px; font-weight: 600;
  line-height: 1.15; margin: 0; }}
.coir-subtitulo {{ color: var(--coir-tinta-suave); max-width: 72ch; }}
body.body--dark {{ --q-primary: #2E6FB8; }}
.coir-topo {{ background: var(--coir-topo); color: var(--coir-topo-tinta);
  border-bottom: 1px solid rgba(255,255,255,.08); box-shadow: none; }}
.coir-topo::before {{ content: ""; position: absolute; left: 0; top: 0; bottom: 0; width: 6px;
  background: var(--coir-destaque); }}
.coir-topo .q-field__label, .coir-topo .q-field__native, .coir-topo .q-field__append,
.coir-topo .q-field__control {{ color: var(--coir-topo-tinta) !important; }}
.coir-topo .q-field--outlined .q-field__control:before {{ border-color: rgba(255,255,255,.28); }}
.coir-simbolo svg {{ width: 34px; height: 34px; display: block; }}
.coir-marca {{ font-family: {FONTE_TITULO}; font-size: 28px; font-weight: 700; line-height: 1;
  letter-spacing: .03em; color: var(--coir-topo-tinta); }}
.coir-marca-nome {{ font-size: 12px; line-height: 1.2; color: #A8D4FF; max-width: 150px; }}
.coir-lateral {{ background: var(--coir-lateral); color: var(--coir-lateral-tinta); }}
.coir-lateral.nicegui-drawer {{ gap: 0; }}
.coir-lateral .nicegui-expansion-content {{ gap: 0; padding: 4px 0; }}
.coir-lateral, .coir-lateral * {{ scrollbar-color: rgba(255,255,255,.22) transparent; }}
.coir-lateral .q-item {{ color: var(--coir-lateral-tinta); border-radius: 4px; min-height: 36px;
  margin: 1px 8px; }}
.coir-lateral .q-item--active, .coir-lateral .coir-ativo {{ background: rgba(168,212,255,.14);
  color: #FFFFFF; box-shadow: inset 4px 0 0 var(--coir-destaque); }}
.coir-grupo {{ font-family: {FONTE_TITULO}; font-size: 14px; font-weight: 600;
  letter-spacing: .04em; text-transform: uppercase; color: var(--coir-tinta-suave); }}
.coir-lateral .coir-grupo {{ color: #A8D4FF; min-height: 40px; margin: 8px 8px 0;
  padding: 0 12px; border-top: 1px solid rgba(255,255,255,.08); }}
.coir-lateral .q-expansion-item__toggle-icon {{ color: #A8D4FF; }}
.coir-folha {{ background: var(--coir-superficie); border: 1px solid var(--coir-linha);
  border-radius: 6px; padding: 16px 20px; }}
.coir-campo-rotulo {{ font-family: {FONTE_TITULO}; font-size: 12px;
  color: var(--coir-tinta-suave); }}
.coir-numero {{ font-family: {FONTE_TITULO}; font-variant-numeric: tabular-nums; }}
.coir-positivo {{ color: var(--coir-positivo); }}
.coir-negativo {{ color: var(--coir-negativo); }}
.coir-carimbo {{ color: var(--coir-carimbo); }}
/* olho do topo fechado: campo com valor em R$ mostra pontos até receber o foco (mascara.campo) */
.coir-campo-oculto input:not(:focus) {{ -webkit-text-security: disc; }}
@supports not (-webkit-text-security: disc) {{
  .coir-campo-oculto input:not(:focus) {{ color: transparent;
    text-shadow: 0 0 8px var(--coir-tinta); }} }}
.coir-cortina {{ position: fixed; inset: 0; z-index: 9000; align-items: center;
  justify-content: center; background: rgba(10, 22, 40, .45); cursor: progress; }}
/* o display só vale sem a classe hidden: esta folha vence a camada do Tailwind, e um display
   fixo aqui deixaria a cortina sempre na frente */
.coir-cortina:not(.hidden) {{ display: flex; }}
.coir-cortina.hidden {{ display: none; }}
.coir-cortina-cartao {{ background: var(--coir-superficie); border: 1px solid var(--coir-linha);
  border-radius: 8px; padding: 24px 32px; min-width: 320px; max-width: 520px;
  box-shadow: 0 12px 40px rgba(0, 0, 0, .28); }}
.coir-cortina-texto {{ font-family: {FONTE_TITULO}; font-size: 18px; font-weight: 600;
  text-align: center; }}
.coir-ajuda {{ position: absolute; top: 0; right: 0; color: var(--coir-caneta); z-index: 1; }}
.coir-manual {{ background: var(--coir-superficie); border-right: 1px solid var(--coir-linha);
  border-radius: 0; padding: 16px 20px; }}
.coir-manual .nicegui-markdown {{ line-height: 1.5; }}
.coir-manual h2 {{ font-size: 15px; margin: 16px 0 4px; }}
.coir-manual p, .coir-manual ul, .coir-manual ol {{ margin: 0 0 8px; }}
.coir-vazio {{ border: 1px dashed var(--coir-linha); border-radius: 6px; padding: 32px;
  color: var(--coir-tinta-suave); text-align: left; }}
/* AG Grid 36: o tema lê as cores do elemento acima dele (--ag-inherited-*), e as derivadas
   (fundo das linhas, moldura, texto da célula) saem dessas: por isso no .coir-grade */
.coir-grade {{ --ag-font-family: {FONTE_TEXTO}; --ag-font-size: 13px;
  --ag-background-color: var(--coir-superficie); --ag-header-background-color: var(--coir-fundo);
  --ag-border-color: var(--coir-linha); --ag-foreground-color: var(--coir-tinta);
  --ag-text-color: var(--coir-tinta); --ag-header-text-color: var(--coir-tinta-suave);
  --ag-row-border-color: var(--coir-linha); --ag-odd-row-background-color: var(--coir-superficie);
  --ag-row-hover-color: var(--coir-caneta-fundo); --ag-selected-row-background-color:
  var(--coir-caneta-fundo); --ag-pinned-row-border: 2px solid var(--coir-linha);
  --ag-auto-height-min-body-height: 0px; }}
.coir-grade .ag-row-pinned {{ font-weight: 600; background: var(--coir-fundo); }}
.ag-right-aligned-cell {{ font-variant-numeric: tabular-nums; }}
.coir-item-ativo {{ background: var(--coir-caneta-fundo); color: var(--coir-caneta);
  font-weight: 600; }}
.coir-item-lista {{ border-bottom: 1px solid var(--coir-linha); }}
.coir-item-lista:last-child {{ border-bottom: none; }}
.coir-envio {{ box-shadow: none; border: 1px dashed var(--coir-caneta);
  background: var(--coir-caneta-fundo); }}
.coir-envio .q-uploader__header {{ background: transparent; color: var(--coir-caneta); }}
.coir-envio .q-uploader__subtitle {{ display: none; }}
.coir-envio .q-uploader__list {{ min-height: 0; padding: 0 8px; }}
:focus-visible {{ outline: 2px solid var(--coir-caneta); outline-offset: 2px; }}
@media (prefers-reduced-motion: reduce) {{ * {{ transition: none !important;
  animation: none !important; }} }}
"""


def aplicar() -> None:
    """Cores do Quasar e CSS do tema na página atual."""
    ui.colors(primary=CLARO.caneta, secondary=CLARO.tinta_suave, accent=CLARO.carimbo,
              positive=CLARO.positivo, negative=CLARO.negativo, warning=CLARO.carimbo,
              dark=ESCURO.fundo, dark_page=ESCURO.fundo)  # fmt: skip
    ui.add_css(CSS)
    ui.button.default_props("no-caps unelevated")


@cache
def simbolo_svg() -> str:
    """O símbolo da logomarca, para pôr no topo (inline: não depende de rota de arquivos)."""
    return SIMBOLO.read_text(encoding="utf-8")
