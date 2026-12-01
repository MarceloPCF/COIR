"""O clique que espera (``await``) e a tela refeita no meio dele.

O NiceGUI roda cada clique no lugar (slot) do elemento clicado, e ``ui.notify``, ``ui.navigate``
e os elementos criados sem ``with`` acham a janela por esse lugar. Desde o NiceGUI 4, um elemento
apagado sai da memória na hora: se o usuário troca de tela, de titular ou de ano enquanto o
clique espera uma gravação, o lugar some e o aviso do fim ("Pagamento registrado") vira o erro
"The parent element this slot belongs to has been deleted".

``longo`` segura o lugar do clique até a função terminar. O aviso chega à janela, e o que a função
ainda desenhar vai para a tela apagada, que não aparece (as telas já conferem ``is_deleted`` antes
de redesenhar). O cálculo de um temporizador não precisa disso: apagar a tela cancela o
temporizador, e o ``run.io_bound`` levanta ``CancelledError`` em vez de seguir.

Toda função assíncrona da interface que, depois de um ``await``, chama ``ui.*`` fora de um
``with elemento:`` leva ``@clique.longo`` (tests/unit/ui/test_clique.py confere).
"""

import functools
from collections.abc import Awaitable, Callable, Coroutine
from typing import Any

from nicegui import ui
from nicegui.element import Element


def longo[**P, R](funcao: Callable[P, Awaitable[R]]) -> Callable[P, Coroutine[Any, Any, R]]:
    """A função assíncrona com o lugar de onde foi chamada seguro até ela terminar.

    Chamada sempre de dentro da interface (clique, temporizador ou outra função assim): fora de
    um lugar, ``ui.context.slot`` levanta RuntimeError, como qualquer ``ui.*`` levantaria."""

    @functools.wraps(funcao)
    def chamar(*args: P.args, **kwargs: P.kwargs) -> Coroutine[Any, Any, R]:
        # agora, no início do clique, o elemento ainda existe
        return _segurando(ui.context.slot.parent, funcao(*args, **kwargs))

    return chamar


async def _segurando[R](lugar: Element, tarefa: Awaitable[R]) -> R:
    """Espera ``tarefa``. O parâmetro ``lugar`` basta: ele fica vivo enquanto esta corrotina não
    termina, e o NiceGUI só guarda uma referência fraca ao elemento."""
    return await tarefa
