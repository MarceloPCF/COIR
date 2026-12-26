"""Contraste das cores do tema pela fórmula da WCAG 2.1, nos dois temas.

Texto precisa de 4,5:1 (critério 1.4.3) e contorno de componente e ícone, de 3:1 (1.4.11). As cores
do Quasar são as que a página recebe de fato (``ui.colors`` grava cada uma no próprio ``body`` e
vence a folha de estilo), resolvidas na paleta de cada tema.
"""

import re
from pathlib import Path

import pytest
from nicegui import ui
from nicegui.testing.user_simulation import user_simulation

from coir.ui import tema
from coir.ui.tema import CLARO, ESCURO, Paleta

TEXTO, CONTORNO = 4.5, 3.0
BRANCO = "#FFFFFF"
TEMAS = pytest.mark.parametrize("paleta", [CLARO, ESCURO], ids=["claro", "escuro"])
TELAS = Path(tema.__file__).parent
# cores do Quasar: texto e traço dos botões flat e outline, fundo dos cheios e das notificações
DO_QUASAR = tuple(tema.CORES_QUASAR)


def _luminancia(cor: str) -> float:
    canais = [int(cor[i : i + 2], 16) / 255 for i in (1, 3, 5)]
    r, g, b = (c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4 for c in canais)
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def contraste(a: str, b: str) -> float:
    claro, escuro = sorted((_luminancia(a), _luminancia(b)), reverse=True)
    return (claro + 0.05) / (escuro + 0.05)


def _fundos(p: Paleta) -> dict[str, str]:
    """Onde os textos aparecem: a página, as folhas e os diálogos e menus, que
    também usam a superfície."""
    return {"fundo": p.fundo, "superficie": p.superficie}


def _conferir(pares: dict[str, tuple[str, str]], minimo: float) -> None:
    baixos = {n: f"{contraste(a, b):.2f} ({a} em {b})" for n, (a, b) in pares.items()
              if contraste(a, b) < minimo}  # fmt: skip
    assert not baixos, f"contraste abaixo de {minimo}"


def _resolver(valor: str, p: Paleta) -> str:
    """``var(--coir-caneta)`` na paleta do tema; cor fixa vale para os dois temas."""
    achado = re.fullmatch(r"var\(--coir-([a-z-]+)\)", valor)
    return getattr(p, achado[1].replace("-", "_")) if achado else valor


async def _cores_da_pagina() -> dict[str, str]:
    recebidas: dict[str, str] = {}

    def pagina() -> None:
        tema.aplicar()
        cores = next(e for e in ui.context.client.elements.values() if isinstance(e, ui.colors))
        recebidas.update({c: str(cores.props[c]) for c in DO_QUASAR})

    async with user_simulation(pagina) as user:
        await user.open("/")
    return recebidas


def _preenchimento(cor: str, p: Paleta) -> str:
    """Fundo do componente cheio: a regra ``.bg-<cor>`` do tema."""
    regra = re.search(rf"\.bg-{cor} \{{ --q-{cor}: ([^;]+); \}}", tema.CSS)
    assert regra, f"o tema não define o preenchimento de {cor}"
    return _resolver(regra[1], p)


def test_formula_da_wcag() -> None:
    """Valores de referência: preto no branco é 21:1, e #767676 é o cinza-limite do 4,5:1."""
    assert contraste("#000000", BRANCO) == pytest.approx(21)
    assert contraste("#767676", BRANCO) == pytest.approx(4.54, abs=0.01)


@TEMAS
@pytest.mark.asyncio
async def test_botoes_flat_e_outline_legiveis(paleta: Paleta) -> None:
    """O texto, o ícone e o contorno usam a cor do Quasar direto sobre a página ou a folha; também
    a caixa marcada, o rádio, a barra de progresso e o campo com erro."""
    cores = await _cores_da_pagina()
    _conferir({f"{cor} em {onde}": (_resolver(valor, paleta), fundo)
               for cor, valor in cores.items()
               for onde, fundo in _fundos(paleta).items()}, TEXTO)  # fmt: skip


@TEMAS
def test_botao_cheio_e_aviso_com_texto_branco(paleta: Paleta) -> None:
    pares = {cor: (BRANCO, _preenchimento(cor, paleta)) for cor in DO_QUASAR}
    dica = re.search(r"\.q-tooltip--style \{ background: (#\w{6}); \}", tema.CSS)
    assert dica, "o tema não define o fundo da dica flutuante"
    pares["dica flutuante"] = ("#FAFAFA", dica[1])  # o texto da dica, no Quasar
    _conferir(pares, TEXTO)


@TEMAS
def test_textos_do_tema(paleta: Paleta) -> None:
    nomes = ("tinta", "tinta_suave", "caneta", "carimbo", "positivo", "negativo", "eixo")
    pares = {f"{nome} em {onde}": (getattr(paleta, nome), fundo)
             for nome in nomes for onde, fundo in _fundos(paleta).items()}  # fmt: skip
    pares["item ativo da lista"] = (paleta.caneta, paleta.caneta_fundo)
    pares["barra lateral"] = (paleta.lateral_tinta, paleta.lateral)
    pares["grupo do menu"] = (paleta.lateral_grupo, paleta.lateral)
    pares["topo"] = (paleta.topo_tinta, paleta.topo)
    pares["nome por extenso no topo"] = (paleta.lateral_grupo, paleta.topo)
    _conferir(pares, TEXTO)


@TEMAS
def test_contornos_e_icones_do_tema(paleta: Paleta) -> None:
    """O foco do teclado, a área de envio de arquivos e o contador do sino sobre o topo."""
    fundos = _fundos(paleta)
    pares = {f"foco em {onde}": (paleta.caneta, fundo) for onde, fundo in fundos.items()}
    pares |= {f"borda do campo em {onde}": (paleta.contorno, fundo)
              for onde, fundo in fundos.items()}  # fmt: skip
    assert re.search(r"q-field__control:before \{ border-color: var\(--coir-contorno\)", tema.CSS)
    pares["contorno do envio"] = (paleta.caneta, paleta.caneta_fundo)
    # o topo é escuro nos dois temas: o contador usa o vermelho cheio do tema escuro
    pares["contador do sino"] = (ESCURO.cheio_negativo, paleta.topo)
    pares["andamento no topo"] = (paleta.destaque, paleta.topo)
    assert re.search(r"coir-andamento-barra \{[^}]*color: var\(--coir-destaque\)", tema.CSS)
    _conferir(pares, CONTORNO)


@pytest.mark.parametrize("posicao", [0, 1], ids=["claro", "escuro"])
def test_cores_dos_graficos(posicao: int) -> None:
    """Toda fatia se destaca da folha no tema em que é desenhada, e cada cor é uma só."""
    cores = [par[posicao] for par in tema.CORES_GRAFICO]
    assert len(set(cores)) == len(cores)
    folha = (CLARO, ESCURO)[posicao].superficie
    _conferir({cor: (cor, folha) for cor in cores}, CONTORNO)
    assert all(cor in tema.series_js() for cor in cores)
    assert all(cor in tema.serie_js(i) for i, cor in enumerate(cores))


def test_link_e_botao_do_aviso_seguem_o_tema() -> None:
    """Sem estas regras valem as cores de fábrica: o azul fixo dos links do NiceGUI e o botão
    "Fechar" da notificação na cor primária, quase invisível sobre o vermelho do aviso."""
    assert ".nicegui-link, .nicegui-markdown a { color: var(--coir-caneta); }" in tema.CSS
    assert ".q-notification__actions { color: inherit; }" in tema.CSS


def test_telas_so_usam_cores_conferidas() -> None:
    """Cor nova num componente (``color=red``, por exemplo) entra primeiro no tema e aqui."""
    usadas = {
        cor
        for arquivo in TELAS.rglob("*.py") if arquivo.name != "tema.py"
        for grupo in re.findall(r"\bcolor=(?:\"|')?(\{[^}]*\}|[\w#-]+)",
                                arquivo.read_text(encoding="utf-8"))
        for cor in (re.findall(r"'([\w#-]+)'", grupo) if grupo.startswith("{") else [grupo])
    }  # fmt: skip
    assert {"negative", "warning", "positive"} <= usadas  # o padrão de busca ainda acha os usos
    # branco: os ícones do topo, sempre escuro; None: a cor vem do tema (o andamento, acima)
    assert usadas <= {*DO_QUASAR, "white", "None"}
