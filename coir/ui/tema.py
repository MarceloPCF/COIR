"""Tema do COIR: o único lugar com cores, fontes e medidas da interface.

Direção: sóbria, com a identidade do site e da logomarca do COIR — marinho e o verde do botão de
download — sobre papel gelo, sem branco puro; no escuro, um azul quase preto (paleta "gelo e
marinho", escolhida em 26/12/2026). Fontes do próprio Windows (o app é offline): Bahnschrift,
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
    superficie: str  # folhas, painéis, tabelas e janelas
    linha: str  # bordas finas e divisões
    contorno: str  # borda dos campos: 3:1 ou mais sobre o fundo e a superfície
    tinta: str  # texto principal
    tinta_suave: str  # texto secundário
    caneta: str  # cor de ação e de seleção (primária), como texto, traço e ícone
    caneta_fundo: str  # seleção suave
    carimbo: str  # atenção: vencimento próximo, acumulado
    positivo: str
    negativo: str
    lateral: str  # barra lateral
    lateral_tinta: str
    lateral_grupo: str  # títulos dos grupos do menu e nome por extenso no topo
    topo: str  # faixa do topo (marca, titular e ano)
    topo_tinta: str
    destaque: str  # o verde do site: item ativo e ação principal de cada tela
    eixo: str  # rótulos e eixos dos gráficos
    # fundo de botão cheio e de notificação, sempre sob texto branco (4,5:1 ou mais)
    cheio_caneta: str
    cheio_positivo: str
    cheio_negativo: str
    cheio_carimbo: str


CLARO = Paleta(
    fundo="#E8EDF2",
    superficie="#F7F9FB",
    linha="#CBD5DF",
    contorno="#6F7E8D",
    tinta="#1D3145",
    tinta_suave="#4A5A6A",
    caneta="#1F5890",
    caneta_fundo="#D8E4F0",
    carimbo="#855400",
    positivo="#1A7237",
    negativo="#A8261B",
    lateral="#12263A",
    lateral_tinta="#C3D0DC",
    lateral_grupo="#A9BFD3",
    topo="#12263A",
    topo_tinta="#FFFFFF",
    destaque="#2EA043",
    eixo="#506679",
    cheio_caneta="#1F5890",
    cheio_positivo="#1A7237",
    cheio_negativo="#A8261B",
    cheio_carimbo="#855400",
)
ESCURO = Paleta(
    fundo="#0F1822",
    superficie="#18242F",
    linha="#2B3A48",
    contorno="#7D90A3",
    tinta="#DDE5EC",
    tinta_suave="#A0B0BF",
    caneta="#8FB6DE",
    caneta_fundo="#263B50",
    carimbo="#DDAE4A",
    positivo="#5DBB7A",
    negativo="#F0918A",
    lateral="#0B121A",
    lateral_tinta="#B7C4D0",
    lateral_grupo="#A9BFD3",
    topo="#0B121A",
    topo_tinta="#FFFFFF",
    destaque="#2EA043",
    eixo="#8B9DAF",
    cheio_caneta="#2F679F",
    cheio_positivo="#1F7A3C",
    cheio_negativo="#CC3B30",
    cheio_carimbo="#8F5C00",
)

# fatias e séries de gráfico, um par (claro, escuro) por posição: 3:1 ou mais sobre a superfície de
# cada tema, e a ordem separa as vizinhas também para quem não distingue verde de vermelho (por isso
# o âmbar não fica ao lado do verde). O cinza por último, para "Outros"
CORES_GRAFICO = (
    ("#1B5DA8", "#5B9BE3"), ("#2EA043", "#2EA043"), ("#0E7C86", "#1F9FAB"), ("#A86B00", "#C98500"),
    ("#7B4FB8", "#A07BDB"), ("#C2410C", "#E0683A"), ("#5B8DC9", "#8FBBEA"), ("#7F8E22", "#9DAE3A"),
    ("#B83280", "#DB5FA8"), ("#243B53", "#D9E2EC"), ("#7B8794", "#829AB1"),
)  # fmt: skip

# Os gráficos (ECharts) desenham em canvas e não leem as variáveis CSS do tema: a cor vai como
# expressão, avaliada no navegador a cada desenho (chave com ":" nas opções do ui.echart), e
# preferencias.escolher_tema redesenha os gráficos da janela quando o tema muda.
_ESCURO_ATIVO = "document.body.classList.contains('body--dark')"


def cor_js(nome: str) -> str:
    """A cor ``nome`` da paleta (``"eixo"``, ``"caneta"``...) no tema que a janela mostra, como
    expressão JavaScript para uma chave ``":color"`` do gráfico."""
    return f"{_ESCURO_ATIVO} ? '{getattr(ESCURO, nome)}' : '{getattr(CLARO, nome)}'"


def serie_js(posicao: int) -> str:
    """A cor de `CORES_GRAFICO` nessa posição, no tema que a janela mostra."""
    claro, escuro = CORES_GRAFICO[posicao]
    return f"{_ESCURO_ATIVO} ? '{escuro}' : '{claro}'"


def series_js() -> str:
    """Todas as `CORES_GRAFICO`, para a chave ``":color"`` do gráfico inteiro."""
    claro, escuro = (list(cores) for cores in zip(*CORES_GRAFICO, strict=True))
    return f"{_ESCURO_ATIVO} ? {escuro} : {claro}"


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
LINHAS_DO_MENU = 25  # telas e grupos da barra lateral (app.GRUPOS): a altura delas sai daqui
FONTE_TEXTO = "'Segoe UI Variable Text', 'Segoe UI', system-ui, sans-serif"


def _variaveis(p: Paleta) -> str:
    return "".join(f"--coir-{nome.replace('_', '-')}: {valor};" for nome, valor in vars(p).items())


# cor do Quasar -> nome na paleta. O Quasar usa a mesma cor como texto (botão flat e outline, caixa
# marcada, campo com erro) e como fundo sob texto branco (botão cheio, notificação), e no escuro
# nenhuma cor serve aos dois: a página recebe a de texto, e .bg-* troca pela de preenchimento.
# A troca vale também para o que está dentro do .bg-*: ali, texto só em branco ou herdado
CORES_QUASAR = {"primary": "caneta", "positive": "positivo", "negative": "negativo",
                "warning": "carimbo", "info": "caneta", "accent": "carimbo"}  # fmt: skip
_PREENCHIMENTOS = "\n".join(
    f".bg-{cor} {{ --q-{cor}: var(--coir-cheio-{nome}); }}" for cor, nome in CORES_QUASAR.items()
)


CSS = f"""
:root {{ {_variaveis(CLARO)} }}
body.body--dark {{ {_variaveis(ESCURO)} }}
/* a barra de rolagem da página é do html, que não vê as variáveis do body */
html {{ scrollbar-color: {CLARO.contorno} transparent; }}
html:has(body.body--dark) {{ scrollbar-color: {ESCURO.contorno} transparent; }}
body {{
  background: var(--coir-fundo); color: var(--coir-tinta);
  font-family: {FONTE_TEXTO}; font-size: 14px; font-variant-numeric: tabular-nums;
}}
h1, h2, h3, .coir-titulo {{ font-family: {FONTE_TITULO}; font-weight: 600; letter-spacing: 0; }}
.coir-titulo-pagina {{ font-family: {FONTE_TITULO}; font-size: 26px; font-weight: 600;
  line-height: 1.15; margin: 0; }}
.coir-subtitulo {{ color: var(--coir-tinta-suave); max-width: 72ch; }}
{_PREENCHIMENTOS}
/* a notificação de atenção vem do Quasar com texto escuro (--q-dark), e o botão dela, na cor
   primária, some sobre o fundo colorido: os dois ficam brancos, como nas outras */
.q-notification.bg-warning {{ --q-dark: #FFFFFF; }}
.q-notification__actions {{ color: inherit; }}
/* os erros do programa começam em minúscula (na linha de comando vêm depois de "erro:"), e um
   endereço comprido não pode sair da caixa */
.q-notification__message {{ overflow-wrap: anywhere; }}
.q-notification:is(.bg-negative, .bg-warning) .q-notification__message::first-letter {{
  text-transform: uppercase; }}
/* campos e interruptor desligado: o contorno do Quasar some no tema claro */
.q-field--outlined .q-field__control:before {{ border-color: var(--coir-contorno); }}
.q-field--outlined .q-field__control:hover:before {{ border-color: var(--coir-tinta); }}
.q-toggle__inner--falsy .q-toggle__track {{ opacity: .62; }}
.q-btn-toggle .q-btn {{ padding: 4px 12px; }}
.nicegui-link, .nicegui-markdown a {{ color: var(--coir-caneta); }}
.q-stepper__tab:not(.q-stepper__tab--active, .q-stepper__tab--done, .q-stepper__tab--error) {{
  color: var(--coir-eixo); }}
.q-expansion-item__toggle-icon {{ color: var(--coir-tinta-suave); }}
.q-tooltip--style {{ background: #616161; }}
.q-field__focusable-action:not(:hover, :focus) {{ opacity: .85; }}
/* o topo é escuro nos dois temas: o contador do sino usa o vermelho cheio do escuro */
.coir-topo {{ --coir-cheio-negativo: {ESCURO.cheio_negativo};
  background: var(--coir-topo); color: var(--coir-topo-tinta);
  border-bottom: 1px solid rgba(255,255,255,.08); box-shadow: none; }}
.coir-topo::before {{ content: ""; position: absolute; left: 0; top: 0; bottom: 0; width: 6px;
  background: var(--coir-destaque); }}
.coir-topo .q-field__label, .coir-topo .q-field__native, .coir-topo .q-field__append,
.coir-topo .q-field__control {{ color: var(--coir-topo-tinta) !important; }}
.coir-topo .q-field--outlined .q-field__control:before {{ border-color: rgba(255,255,255,.42); }}
.coir-topo .q-field--outlined .q-field__control:hover:before {{ border-color: #FFFFFF; }}
/* atualização em segundo plano: texto no topo e barra fina na borda de baixo dele */
.coir-andamento {{ min-width: 0; color: var(--coir-topo-tinta); }}
.coir-andamento-texto {{ max-width: 380px; white-space: nowrap; overflow: hidden;
  text-overflow: ellipsis; font-variant-numeric: tabular-nums; }}
.coir-topo .coir-andamento-barra {{ position: absolute; left: 0; right: 0; bottom: 0;
  color: var(--coir-destaque); }}
@media (max-width: 1100px) {{ .coir-andamento-texto {{ display: none; }} }}
/* tela de senha: o cartão no centro da janela; mais alto que ela, a página rola */
.coir-entrada {{ width: 100%; min-height: calc(100vh - 32px); padding: 24px 8px;
  align-items: center; justify-content: center; }}
.coir-simbolo svg {{ width: 64px; height: 64px; display: block; }}
.coir-erro:empty {{ position: absolute; }}  /* sem vão no cartão, e o leitor de tela a acompanha */
.coir-marca {{ font-family: {FONTE_TITULO}; font-size: 28px; font-weight: 700; line-height: 1;
  letter-spacing: .03em; color: var(--coir-topo-tinta); }}
.coir-marca-nome {{ font-size: 12px; line-height: 1.2; max-width: 150px;
  color: var(--coir-lateral-grupo); }}
/* menu: a altura de cada linha acompanha a da janela, para todas (telas e grupos) caberem sem
   rolar; menos que 24px seria ruim de clicar, e aí a barra rola */
.coir-lateral {{ background: var(--coir-lateral); color: var(--coir-lateral-tinta);
  --coir-linha-menu: clamp(24px, calc((100vh - 108px) / {LINHAS_DO_MENU}), 32px); }}
.coir-lateral.nicegui-drawer {{ gap: 0; align-items: stretch; }}
.coir-lateral .nicegui-expansion-content {{ gap: 0; padding: 0; align-items: stretch; }}
.coir-lateral, .coir-lateral * {{ scrollbar-color: rgba(255,255,255,.22) transparent; }}
.coir-lateral .q-item {{ color: var(--coir-lateral-tinta); border-radius: 4px;
  min-height: var(--coir-linha-menu); margin: 0 8px; padding: 0 12px; line-height: 1.3;
  white-space: nowrap; }}
.coir-lateral .q-item--active, .coir-lateral .coir-ativo {{ background: rgba(195,208,220,.14);
  color: #FFFFFF; box-shadow: inset 4px 0 0 var(--coir-destaque); }}
.coir-novo {{ font-size: 11px; font-weight: 600; line-height: 1; color: {ESCURO.positivo}; }}
.coir-grupo {{ font-family: {FONTE_TITULO}; font-size: 14px; font-weight: 600;
  letter-spacing: .04em; text-transform: uppercase; color: var(--coir-tinta-suave); }}
.coir-lateral .coir-grupo {{ color: var(--coir-lateral-grupo); font-size: 13px; margin-top: 4px;
  border-top: 1px solid rgba(255,255,255,.08); }}
.coir-lateral .q-expansion-item__toggle-icon {{ color: var(--coir-lateral-grupo); }}
/* janelas, listas e calendário: o Quasar usa branco puro no claro e o fundo da página no escuro */
.q-dialog .q-card, .q-menu, .q-date {{ background: var(--coir-superficie);
  color: var(--coir-tinta); }}
.coir-folha {{ background: var(--coir-superficie); border: 1px solid var(--coir-linha);
  border-radius: 6px; padding: 16px 20px; }}
.coir-campo-rotulo {{ font-family: {FONTE_TITULO}; font-size: 12px;
  color: var(--coir-tinta-suave); }}
/* aviso longo: uma linha até "Ler tudo" (aviso.aviso) */
.coir-recolhido {{ display: -webkit-box; -webkit-box-orient: vertical; -webkit-line-clamp: 1;
  overflow: hidden; }}
.coir-numero {{ font-family: {FONTE_TITULO}; font-variant-numeric: tabular-nums; }}
.coir-positivo {{ color: var(--coir-positivo); }}
.coir-negativo {{ color: var(--coir-negativo); }}
.coir-carimbo {{ color: var(--coir-carimbo); }}
.coir-selo {{ font-family: {FONTE_TITULO}; font-size: 12px; font-weight: 600; white-space: nowrap;
  border: 1px solid currentColor; border-radius: 4px; padding: 1px 8px; }}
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
.coir-grade .ag-header-cell-text {{ line-height: 1.2; overflow-wrap: normal; word-break: normal; }}
.coir-grade .ag-row-pinned {{ font-weight: 600; background: var(--coir-fundo); }}
.ag-right-aligned-cell {{ font-variant-numeric: tabular-nums; }}
/* matriz da tela Resultados: folga menor, para os 12 meses caberem sem rolar para o lado */
.coir-matriz {{ --ag-cell-horizontal-padding: 5px; }}
.coir-matriz .ag-header-cell, .coir-matriz .ag-cell {{ padding-left: 5px; padding-right: 5px; }}
.coir-matriz .ag-cell {{ cursor: pointer; }}
.coir-selo-mini {{ font-family: {FONTE_TITULO}; font-size: 11px; font-weight: 600;
  color: var(--coir-tinta-suave); border: 1px solid var(--coir-contorno); border-radius: 3px;
  padding: 0 4px; }}
.coir-barra {{ height: 9px; border-radius: 0 3px 3px 0; background: var(--coir-caneta); }}
.coir-total {{ border-top: 1px solid var(--coir-linha); padding-top: 4px; }}
.coir-abas {{ border-bottom: 1px solid var(--coir-linha); }}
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
    """Cores do Quasar e CSS do tema na página atual.

    ``ui.colors`` grava as cores no atributo ``style`` do ``body``, que vence qualquer regra
    ``body.body--dark`` da folha: por isso vão como variáveis do COIR, que mudam com o tema."""
    ui.colors(secondary="var(--coir-tinta-suave)", dark=ESCURO.fundo, dark_page=ESCURO.fundo,
              **{cor: f"var(--coir-{nome})" for cor, nome in CORES_QUASAR.items()})  # fmt: skip
    ui.add_css(CSS)
    ui.button.default_props("no-caps unelevated")


@cache
def simbolo_svg() -> str:
    """O símbolo da logomarca, na tela de senha (inline: não depende de rota de arquivos)."""
    return SIMBOLO.read_text(encoding="utf-8")
