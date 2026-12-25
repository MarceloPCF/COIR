"""As janelas abertas do COIR (a do programa e, no modo navegador, as abas)."""

from nicegui import Client, ui


def recarregar_todas() -> None:
    """Todas voltam a passar pela porta de entrada (``app.pagina_raiz``): com o COIR bloqueado,
    nenhuma pode continuar mostrando os dados; desbloqueado, todas voltam para onde estavam."""
    for cliente in list(Client.instances.values()):
        # também a que perdeu a conexão por instantes (o computador voltando da suspensão): o
        # pedido espera na fila, e ela recarrega ao reconectar
        if not cliente.is_deleted:
            with cliente:
                ui.navigate.reload()
