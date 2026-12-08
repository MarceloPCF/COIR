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

``unico`` é o ``longo`` dos botões que gravam: o clique repetido enquanto a gravação anterior não
terminou (clique duplo, impaciência com o motor) é ignorado em silêncio. Sem isso, a segunda
gravação do mesmo evento chegava ao banco e voltava como erro (07/12/2026), e o usuário achava
que algo tinha dado errado quando a primeira já tinha gravado.
"""

import functools
from collections.abc import Awaitable, Callable, Coroutine, Iterable, Sequence
from typing import Any, cast

from nicegui import ui
from nicegui.element import Element
from nicegui.events import EventArguments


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


def unico[**P](funcao: Callable[P, Awaitable[None]]) -> Callable[P, Coroutine[Any, Any, None]]:
    """``longo`` que não roda duas vezes ao mesmo tempo com os mesmos argumentos (o mesmo botão):
    a chamada que chega com a anterior em andamento termina sem fazer nada. Argumentos diferentes
    (gravar a linha A e depois a B, o painel de outra aba) seguem normalmente."""
    rodando: set[tuple[object, ...]] = set()

    @functools.wraps(funcao)
    def chamar(*args: P.args, **kwargs: P.kwargs) -> Coroutine[Any, Any, None]:
        chave = (*(_marca(a) for a in args if not isinstance(a, EventArguments)),
                 *((k, _marca(v)) for k, v in sorted(kwargs.items())))  # fmt: skip
        return _segurando(ui.context.slot.parent,
                          _sozinha(rodando, chave, lambda: funcao(*args, **kwargs)))  # fmt: skip

    return chamar


def _marca(valor: object) -> object:
    """O valor, se comparável por igualdade (texto digitado de novo é outro objeto); a lista pelos
    itens (a mesma pasta lida de novo é outra lista); o resto pelo id."""
    if isinstance(valor, list | tuple):
        return tuple(_marca(v) for v in cast(Sequence[object], valor))
    if isinstance(valor, set | frozenset):
        return frozenset(_marca(v) for v in cast(Iterable[object], valor))
    if isinstance(valor, dict):
        itens = cast(dict[object, object], valor).items()
        return frozenset((_marca(k), _marca(v)) for k, v in itens)
    try:
        hash(valor)
    except TypeError:
        return id(valor)
    return valor


async def _sozinha(
    rodando: set[tuple[object, ...]], chave: tuple[object, ...],
    fazer: Callable[[], Awaitable[None]],
) -> None:  # fmt: skip
    # as tarefas dos cliques começam na ordem em que chegaram: a primeira marca antes do 1º await
    if chave in rodando:
        return
    rodando.add(chave)
    try:
        await fazer()
    finally:
        rodando.discard(chave)
