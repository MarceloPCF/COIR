"""Aviso em uma linha, com "Ler tudo" quando é longo.

Os avisos do cálculo explicam a regra e a fonte, e alguns passam de 600 caracteres: vários juntos
empurravam as tabelas para fora da tela. O texto inteiro continua na página (a busca e o leitor de
tela o acham); só a altura é que fica em uma linha até a pessoa abrir.
"""

from nicegui import ui

LONGO = 200  # caracteres: até aqui, cabe em cerca de uma linha na janela maximizada


def aviso(texto: str, classes: str = "coir-carimbo text-sm") -> ui.label:
    """O aviso na cor de atenção; o longo começa recolhido."""
    if len(texto) <= LONGO:
        return ui.label(texto).classes(classes)
    with ui.row().classes("w-full items-start gap-2 no-wrap"):
        rotulo = ui.label(texto).classes(f"{classes} coir-recolhido grow min-w-0")
        botao = ui.button("Ler tudo").props("flat dense size=12px aria-expanded=false")
        botao.classes("shrink-0 min-h-0 py-0")  # na altura da linha do aviso

    def alternar() -> None:
        aberto = "coir-recolhido" not in rotulo.classes
        rotulo.classes(add="coir-recolhido" if aberto else "",
                       remove="" if aberto else "coir-recolhido")  # fmt: skip
        botao.set_text("Ler tudo" if aberto else "Recolher")
        botao.props(f"aria-expanded={'false' if aberto else 'true'}")

    botao.on_click(alternar)
    return rotulo
