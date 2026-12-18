"""Ponto de entrada do coir-cli.exe (console): a mesma linha de comando de `uv run coir`."""

import multiprocessing

import verificar_pacote  # antes de qualquer import do COIR: confere os arquivos do pacote

if __name__ == "__main__":
    verificar_pacote.verificar_e_avisar(janela=False)
    multiprocessing.freeze_support()

    from coir.cli import main

    main()
