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
    from coir.servicos.estado import Estado
    from coir.ui.janela import iniciar

    iniciar(Estado(dados_dir() / NOME_BANCO))
