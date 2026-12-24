"""Andamento, na barra do topo, do que o COIR atualiza em segundo plano (servicos.segundo_plano).

Aparece em qualquer tela enquanto a tarefa roda: o que está sendo atualizado, quanto falta e uma
barra fina na borda do topo. Some quando termina, e um aviso diz como terminou. Não cobre nada: para
o que não deixa usar o programa, a cortina (coir.ui.ocupado)."""

from collections.abc import Callable

from nicegui import ui

from coir.servicos.segundo_plano import SegundoPlano

INTERVALO = 0.5  # segundos entre as leituras


def montar(plano: SegundoPlano, ao_terminar: Callable[[], object]) -> None:
    """Dentro do cabeçalho. ``ao_terminar`` roda uma vez a cada tarefa que terminou com aviso."""
    with ui.row().classes("coir-andamento items-center gap-2 no-wrap").mark("andamento") as linha:
        ui.spinner(size="18px", color="white")
        texto = ui.label("").classes("coir-andamento-texto text-sm").mark("andamento-texto")
        dica = ui.tooltip("")
    barra = (
        ui.linear_progress(0, show_value=False, size="4px", color=None)
        .classes("coir-andamento-barra")
        .props('aria-label="Andamento da atualização"')
        .mark("andamento-barra")
    )
    linha.set_visibility(False)
    barra.set_visibility(False)
    vistas = len(plano.terminadas)  # as de antes de a janela abrir não viram aviso
    sem_tamanho: bool | None = None

    def atualizar() -> None:
        nonlocal vistas, sem_tamanho
        atual = plano.atual
        linha.set_visibility(atual is not None)
        barra.set_visibility(atual is not None)
        if atual is not None:
            feito, total = atual.feito, atual.total
            quanto = f" · {feito} de {total}" if total else ""
            texto.set_text(f"{atual.texto}{quanto}")
            dica.set_text(f"{atual.texto}{quanto}. Pode continuar usando o COIR.")
            barra.set_value(feito / total if total else 0)
            if sem_tamanho is not (total == 0):
                sem_tamanho = total == 0
                barra.props(add="indeterminate" if sem_tamanho else "",
                            remove="" if sem_tamanho else "indeterminate")  # fmt: skip
        novas = plano.terminadas[vistas:]
        vistas += len(novas)
        for t in novas:
            ui.notify(t.fim, type="positive" if t.deu_certo else "warning", multi_line=True)
        if novas:
            ao_terminar()

    ui.timer(INTERVALO, atualizar)
