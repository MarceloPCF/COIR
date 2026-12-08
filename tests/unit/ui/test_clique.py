"""Clique que espera (``await``) com a tela refeita no meio: o aviso do fim chega à janela.

Desde o NiceGUI 4 o elemento apagado sai da memória na hora, e o clique perde o lugar de onde
``ui.notify`` acha a janela (coir/ui/clique.py).
"""

import ast
import asyncio
import gc
from pathlib import Path

import pytest
from nicegui import app, ui
from nicegui.testing.user_simulation import user_simulation

from coir.ui import clique

RAIZ = Path(__file__).resolve().parents[3] / "coir" / "ui"


def _nome(no: ast.expr) -> str:
    if isinstance(no, ast.Attribute):
        return f"{_nome(no.value)}.{no.attr}"
    return no.id if isinstance(no, ast.Name) else ""


def _soltas(no: ast.AST, dentro_de_with: bool = False) -> list[ast.Call]:
    """As chamadas fora de ``with``, sem descer em funções e lambdas aninhadas (rodam depois,
    cada uma no próprio contexto)."""
    achadas: list[ast.Call] = []
    for filho in ast.iter_child_nodes(no):
        if isinstance(filho, ast.FunctionDef | ast.AsyncFunctionDef | ast.Lambda | ast.ClassDef):
            continue
        if isinstance(filho, ast.With | ast.AsyncWith):
            for item in filho.items:
                achadas += _soltas(item.context_expr, dentro_de_with)
            for corpo in filho.body:
                achadas += _soltas(corpo, True)
            continue
        if isinstance(filho, ast.Call) and not dentro_de_with:
            achadas.append(filho)
        achadas += _soltas(filho, dentro_de_with)
    return achadas


def _awaits(no: ast.AST) -> list[ast.Await]:
    achados: list[ast.Await] = []
    for filho in ast.iter_child_nodes(no):
        if isinstance(filho, ast.FunctionDef | ast.AsyncFunctionDef | ast.Lambda | ast.ClassDef):
            continue
        if isinstance(filho, ast.Await):
            achados.append(filho)
        achados += _awaits(filho)
    return achados


Funcao = ast.FunctionDef | ast.AsyncFunctionDef


def _decorada(f: Funcao) -> bool:
    return any(_nome(d) in {"clique.longo", "clique.unico"} for d in f.decorator_list)


def _precisa_do_lugar(chamada: ast.Call, locais: dict[str, list[Funcao]], vistas: set[int]) -> bool:
    """``ui.*``, ou uma função do mesmo arquivo (``nome()`` ou ``self.nome()``) que chama
    ``ui.*`` fora de ``with`` ou já segura o lugar (``clique.longo`` lê o lugar ao ser chamada)."""
    nome = _nome(chamada.func)
    if nome.startswith("ui."):
        return True
    alvo = nome.removeprefix("self.")
    for f in locais.get(alvo, []) if "." not in alvo else []:
        if _decorada(f):
            return True
        if id(f) not in vistas:
            vistas.add(id(f))
            if any(_precisa_do_lugar(c, locais, vistas) for c in _soltas(f)):
                return True
    return False


def _sem_longo() -> list[str]:
    faltam: list[str] = []
    for arquivo in sorted(RAIZ.rglob("*.py")):
        arvore = ast.parse(arquivo.read_text(encoding="utf-8"))
        locais: dict[str, list[Funcao]] = {}
        for f in ast.walk(arvore):
            if isinstance(f, ast.FunctionDef | ast.AsyncFunctionDef):
                locais.setdefault(f.name, []).append(f)
        for f in ast.walk(arvore):
            if not isinstance(f, ast.AsyncFunctionDef) or _decorada(f):
                continue
            awaits = _awaits(f)
            if not awaits:
                continue
            primeiro = min(a.lineno for a in awaits)
            depois = [c for c in _soltas(f)
                      if c.lineno > primeiro and _precisa_do_lugar(c, locais, {id(f)})]  # fmt: skip
            if depois:
                linhas = ", ".join(str(c.lineno) for c in depois)
                faltam.append(f"{arquivo.relative_to(RAIZ)}: {f.name} (linhas {linhas})")
    return faltam


def test_toda_funcao_que_chama_ui_depois_de_await_segura_o_lugar() -> None:
    """``ui.*`` depois de um ``await``, fora de ``with elemento:``, precisa do lugar do clique,
    direto ou numa função do mesmo arquivo chamada dali."""
    assert _sem_longo() == []


def _pagina(decorar: bool, liberar: asyncio.Event, caixa: list[ui.column]) -> None:
    async def salvar() -> None:
        await liberar.wait()
        ui.notify("Gravado.")

    with ui.column() as coluna:
        ui.button("Salvar", on_click=clique.longo(salvar) if decorar else salvar).mark("salvar")
    caixa.append(coluna)


@pytest.mark.asyncio
@pytest.mark.parametrize("decorar", [True, False])
async def test_aviso_chega_mesmo_com_a_tela_apagada_durante_o_clique(
    decorar: bool, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Sem ``clique.longo``, o NiceGUI 4 perde a janela (o motivo do decorador)."""
    erros: list[Exception] = []
    tratar = app.handle_exception
    monkeypatch.setattr(app, "handle_exception", lambda e: (erros.append(e), tratar(e)))
    liberar, caixa = asyncio.Event(), list[ui.column]()
    async with user_simulation(lambda: _pagina(decorar, liberar, caixa)) as user:
        await user.open("/")
        user.find(marker="salvar").click()
        await asyncio.sleep(0.05)
        caixa.pop().delete()  # a tela refeita enquanto o clique espera
        gc.collect()
        liberar.set()
        await asyncio.sleep(0.1)
        if decorar:
            await user.should_see("Gravado.")
            assert erros == []
        else:
            assert [str(e) for e in erros] == [
                "The parent element this slot belongs to has been deleted."
            ]


@pytest.mark.asyncio
async def test_clique_repetido_durante_a_gravacao_e_ignorado_em_silencio() -> None:
    """Erro de 07/12/2026: o clique duplo em Gravar mandava o mesmo evento duas vezes ao banco.
    Com ``clique.unico`` o segundo clique, com o primeiro em andamento, não faz nada (nem aviso);
    o mesmo botão volta a gravar depois, e outra linha (outro argumento) grava ao mesmo tempo."""
    liberar = asyncio.Event()
    gravados: list[str] = []

    @clique.unico
    async def gravar(linha: str) -> None:
        await liberar.wait()
        gravados.append(linha)

    def pagina() -> None:
        ui.button("A", on_click=lambda: gravar("A")).mark("a")
        ui.button("B", on_click=lambda: gravar("B")).mark("b")

    async with user_simulation(pagina) as user:
        await user.open("/")
        for marca in ("a", "a", "a", "b"):
            user.find(marker=marca).click()
        await asyncio.sleep(0.05)
        liberar.set()
        await asyncio.sleep(0.05)
        assert sorted(gravados) == ["A", "B"]
        user.find(marker="a").click()  # terminada a gravação, o botão grava de novo
        await asyncio.sleep(0.05)
        assert sorted(gravados) == ["A", "A", "B"]
