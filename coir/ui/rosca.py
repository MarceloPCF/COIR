"""Rosca da carteira (pelo custo ou pelo valor de mercado), com o total no centro e o percentual de
cada fatia na legenda (percentual fica à mostra com o olho; o R$ do centro e da dica, não)."""

from nicegui import ui

from coir.reports.modelo import TipoColuna, formatar
from coir.servicos.carteira import Distribuicao
from coir.ui import mascara, tema


def desenhar(d: Distribuicao, nome: str, centro: str) -> ui.echart:
    """``nome``: o que a dica diz ("Custo"); ``centro``: o texto debaixo do total."""
    return ui.echart(mascara.grafico({
        "animation": False,
        ":color": tema.series_js(),
        # cores do tema que a janela mostra (tema.cor_js): o total com a tinta do texto
        "title": {"text": mascara.dinheiro(d.total), "subtext": centro,
                  "left": "24%", "top": "middle", "textAlign": "center",
                  "textStyle": {":color": tema.cor_js("tinta"), "fontSize": 15},
                  "subtextStyle": {**tema.texto_grafico(), "fontSize": 11}},
        "tooltip": {**tema.dica_grafico(), "trigger": "item", ":valueFormatter":
                    "v => 'R$ ' + v.toLocaleString('pt-BR', {minimumFractionDigits: 2, "
                    "maximumFractionDigits: 2})"},
        "legend": {"type": "scroll", "orient": "vertical", "left": "50%", "top": "middle",
                   "textStyle": tema.texto_grafico(), "pageTextStyle": tema.texto_grafico(),
                   ":pageIconColor": tema.cor_js("caneta"),
                   ":pageIconInactiveColor": tema.cor_js("linha")},
        "series": [{"name": nome, "type": "pie", "radius": ["50%", "78%"],
                    "center": ["25%", "50%"], "label": {"show": False},
                    # a borda da cor do fundo separa as fatias vizinhas nos dois temas
                    "itemStyle": {":borderColor": tema.cor_js("superficie"), "borderWidth": 1},
                    "data": [{"name": f"{f.nome}  {formatar(f.fracao, TipoColuna.PERCENTUAL)}",
                              "value": float(f.valor)}  # só para desenhar
                             for f in d.fatias]}],
    })).classes("w-full h-[280px] coir-folha")  # fmt: skip
