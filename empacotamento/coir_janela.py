r"""Ponto de entrada do COIR.exe (janela, sem console): abre a interface na pasta de dados
escolhida (variável COIR_DADOS ou a configuração em %APPDATA%\COIR); sem nenhuma, o assistente
pede a pasta."""

import multiprocessing

import verificar_pacote  # antes de qualquer import do COIR: confere os arquivos do pacote

if __name__ == "__main__":
    multiprocessing.freeze_support()  # a janela nativa (pywebview) roda num processo à parte
    # depois do freeze_support: os processos filhos saem nele e não refazem a conferência
    verificar_pacote.verificar_e_avisar(janela=True)

    from coir.config import dados_dir
    from coir.db.sessao import NOME_BANCO
    from coir.erros import CoirError
    from coir.servicos.estado import Estado
    from coir.ui.janela import iniciar

    try:
        estado = Estado(dados_dir() / NOME_BANCO)
    except CoirError as erro:  # sem console, o erro precisa de uma caixa de mensagem
        verificar_pacote.avisar(f"O COIR não pode abrir: {erro}", janela=True)
        raise SystemExit(verificar_pacote.CODIGO_DE_SAIDA) from erro
    iniciar(estado)
