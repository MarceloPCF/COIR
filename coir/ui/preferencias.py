"""Tema da janela (sistema, claro ou escuro), gravado na configuração e aplicado em cada página."""

from enum import StrEnum
from weakref import WeakKeyDictionary

from nicegui import Client, ui

from coir.config import CHAVE_COLETA_AO_ABRIR, coletar_ao_abrir, ler_preferencia, salvar_preferencia
from coir.erros import ConfiguracaoError

TEMAS = {"sistema": None, "claro": False, "escuro": True}
_ESCUROS: WeakKeyDictionary[Client, ui.dark_mode] = WeakKeyDictionary()


def tema() -> str:
    try:
        valor = ler_preferencia("tema")
    except ConfiguracaoError:
        return "sistema"
    return valor if valor in TEMAS else "sistema"


def aplicar_tema() -> ui.dark_mode:
    """Cria o controle de tema da página com a preferência gravada."""
    escuro = ui.dark_mode(value=TEMAS[tema()])
    _ESCUROS[ui.context.client] = escuro
    return escuro


def escolher_tema(nome: str) -> None:
    escuro = _ESCUROS.get(ui.context.client)
    if escuro is not None:
        escuro.set_value(TEMAS[nome])
        _redesenhar_graficos()
    try:
        salvar_preferencia("tema", nome)
    except ConfiguracaoError as erro:
        ui.notify(f"O tema vale só nesta janela: {erro}", type="warning")


def _redesenhar_graficos() -> None:
    """Os gráficos da janela tomam as cores do tema novo (tema.cor_js): reenviados junto com a
    troca de tema, o navegador os redesenha depois de trocar a classe do tema. No tema "como o
    sistema", uma troca feita no Windows com a tela aberta só aparece na próxima tela."""
    for elemento in list(ui.context.client.elements.values()):
        if isinstance(elemento, ui.echart):
            elemento.update()


def coletar_b3_ao_abrir() -> bool:
    """Opção "coletar as tabelas da B3 ao abrir" (ligada por padrão; ADR 0006)."""
    try:
        return coletar_ao_abrir()
    except ConfiguracaoError:
        return True


def escolher_coletar_b3_ao_abrir(sim: bool) -> None:
    try:
        salvar_preferencia(CHAVE_COLETA_AO_ABRIR, "sim" if sim else "nao")
    except ConfiguracaoError as erro:
        ui.notify(f"A opção vale só nesta janela: {erro}", type="warning")


class AoAbrir(StrEnum):
    """O que o COIR faz ao abrir com a versão do programa e as tabelas da CVM e do Banco Central
    (o programa nunca é trocado sozinho)."""

    NADA = "nao"
    AVISAR = "sim"  # só consulta: o texto gravado é o da opção "verificar ao abrir" de antes
    ATUALIZAR = "aplicar"


def ao_abrir() -> AoAbrir:
    try:
        return AoAbrir(ler_preferencia("verificar_tabelas") or AoAbrir.NADA)
    except (ConfiguracaoError, ValueError):  # ValueError: escrito à mão no config.json
        return AoAbrir.NADA


def escolher_ao_abrir(modo: AoAbrir) -> None:
    try:
        salvar_preferencia("verificar_tabelas", modo.value)
    except ConfiguracaoError as erro:
        ui.notify(f"A opção vale só nesta janela: {erro}", type="warning")


def alternar_tema() -> None:
    """Botão do topo: claro <-> escuro (sai do "sistema")."""
    escuro = _ESCUROS.get(ui.context.client)
    escolher_tema("claro" if escuro is not None and escuro.value else "escuro")
