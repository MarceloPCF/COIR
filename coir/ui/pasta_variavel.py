"""Aviso de que a variável de ambiente ``COIR_DADOS`` vale mais que a pasta escolhida no programa
(assistente e Configurações). O COIR só avisa: nunca altera nem apaga a variável."""

from nicegui import ui

from coir.config import VAR_DADOS, dados_da_variavel, mesma_pasta
from coir.servicos.estado import Estado


def avisar(estado: Estado, *, discreto: str = "coir-subtitulo") -> None:
    """Sem a variável, nada. Com ela igual à pasta em uso, uma linha (na classe ``discreto``). Com
    ela em outra pasta, as duas pastas, o que acontece na próxima abertura e como resolver.

    Com a faixa das duas pastas no topo (``pasta_dados.faixa``), que já fala da variável, a linha
    fica escondida."""
    pasta = dados_da_variavel()
    if pasta is None:
        return
    if mesma_pasta(pasta, estado.dados):
        ui.label(
            f"Esta pasta vem da variável {VAR_DADOS} do Windows: trocá-la aqui só vale até fechar "
            "o programa."
        ).classes(f"{discreto} text-sm").style("max-width: none").mark(
            "variavel-igual"
        ).bind_visibility_from(estado, "outra_pasta", lambda outra: outra is None)
        return
    with ui.column().classes("w-full gap-1").mark("variavel-diferente"):
        ui.label(
            f"Atenção: na próxima abertura, o COIR vai usar outra pasta. A variável {VAR_DADOS} do "
            "Windows vale mais que a pasta escolhida aqui, e o que você gravar na pasta em uso não "
            "vai estar na outra."
        ).classes("coir-carimbo text-sm")
        for rotulo, caminho in (("Em uso agora", estado.dados), ("Na próxima abertura", pasta)):
            ui.label(f"{rotulo}: {caminho}").classes("coir-numero text-sm break-all")
        ui.label(
            "Para continuar na pasta em uso: no menu Iniciar do Windows, procure por “variáveis de "
            f"ambiente”, abra a lista e mude o valor de {VAR_DADOS} para o caminho dela. Se você "
            "escolheu essa pasta aqui no COIR, também pode apagar a variável. Depois, feche e abra "
            "o COIR."
        ).classes("coir-subtitulo text-sm")
