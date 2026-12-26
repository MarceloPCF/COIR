"""Abre o COIR numa janela própria (WebView2) ou, sem ele, no navegador padrão.

Só escuta em 127.0.0.1: outro computador não alcança a janela.
"""

import logging
import os
import sys
from datetime import datetime
from pathlib import Path

from nicegui import app, native, ui
from starlette.middleware.trustedhost import TrustedHostMiddleware

from coir import memoria
from coir.config import VERSAO, configurar_registro
from coir.erros import CoirError
from coir.servicos import acesso
from coir.servicos.estado import Estado
from coir.ui import conexao, inatividade, tema
from coir.ui.app import pagina_raiz

log = logging.getLogger(__name__)
ENDERECOS = ("127.0.0.1", "localhost")  # os únicos nomes pelos quais a janela responde
WEBVIEW2 = (
    r"SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients"
    r"\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}"
)


def tem_webview2() -> bool:
    """WebView2 instalado (máquina ou usuário). Fora do Windows, sempre o navegador."""
    if sys.platform != "win32":
        return False
    import winreg

    chaves = ((winreg.HKEY_LOCAL_MACHINE, WEBVIEW2),
              (winreg.HKEY_CURRENT_USER, WEBVIEW2.replace("WOW6432Node\\", "")))  # fmt: skip
    for raiz, caminho in chaves:
        try:
            with winreg.OpenKey(raiz, caminho) as chave:
                versao, _ = winreg.QueryValueEx(chave, "pv")
                if versao and versao != "0.0.0.0":
                    return True
        except OSError:
            continue
    return False


def desbloquear_dlls(pasta: Path) -> int:
    """Tira a marca "baixado da internet" (Zone.Identifier) das DLLs do programa. O Windows a
    copia do .zip para cada arquivo extraído, e com ela o .NET recusa carregar Python.Runtime.dll:
    a janela (pywebview) morre sem aviso e só o servidor fica rodando. Devolve quantas tirou."""
    tiradas = 0
    for dll in pasta.rglob("*.dll"):
        try:
            os.remove(f"{dll}:Zone.Identifier")
            tiradas += 1
        except OSError:  # sem a marca, ou pasta sem permissão de escrita
            continue
    return tiradas


def so_este_computador() -> None:
    """Recusa pedido que chegue com outro nome de servidor. Escutar só em 127.0.0.1 não basta: um
    site aberto no navegador pode fazer o próprio nome apontar para cá (DNS rebinding) e ler as
    telas como se fossem páginas dele; o cabeçalho Host continua com o nome do site."""
    app.add_middleware(TrustedHostMiddleware, allowed_hosts=list(ENDERECOS))


def iniciar(estado: Estado, *, navegador: bool = False, porta: int | None = None,
            abrir: bool = True, exigir_senha: bool = True) -> None:  # fmt: skip
    """``exigir_senha``: falso só nas ferramentas que abrem o banco fictício (capturas)."""
    memoria.ajustar()
    estado.exige_senha = exigir_senha
    conexao.instalar_filtro()
    erro = estado.falha_ao_abrir()
    if erro is None or estado.dados.is_dir():
        # a pasta que sumiu não é criada de novo: na próxima abertura pareceria o primeiro uso
        try:
            configurar_registro(estado.dados)
        except OSError as falha:  # sem permissão, ou a unidade saiu do ar: a janela abre e explica
            erro = erro or f"A pasta de dados {estado.dados} não pode ser usada: {falha}"
    log.info("COIR %s aberto (pasta de dados: %s)", VERSAO, estado.dados)
    if sys.platform == "win32" and getattr(sys, "frozen", False):
        if tiradas := desbloquear_dlls(Path(sys.executable).parent):
            log.info("marca de arquivo baixado tirada de %d DLL(s) do programa", tiradas)
    acesso.limpar_sobras(estado.banco)  # antes da senha: a cópia que sobrou se lê sem ela
    # banco de versão anterior: migra (com backup) antes de abrir as telas. Com senha, a janela abre
    # primeiro e pede a senha; o resto vem depois dela (Estado.desbloquear)
    if erro is None and estado.existe and not estado.bloqueado:
        try:
            estado.preparar(datetime.now())
        except (CoirError, OSError) as falha:  # a janela abre e explica (banco mais novo, estrago)
            log.exception("o banco não abriu")
            erro = str(falha)
        else:  # tabelas da bolsa em segundo plano, se a última coleta tem alguns dias (ADR 0006)
            if not estado.falta_senha:  # senão, depois de criada: a conversão quer o banco parado
                estado.coletar_b3_ao_abrir()
    estado.erro_abertura = erro
    nativo = not navegador and tem_webview2()
    if not navegador and not nativo:
        log.warning("WebView2 não encontrado: o COIR abre no navegador padrão")
    # o símbolo do COIR na barra de título e na barra de tarefas; sem isso a janela usa o ícone
    # do executável, que rodando pelo Python é o do Python
    app.native.start_args["icon"] = str(tema.ICONE_JANELA)
    # abre ocupando a tela: o tamanho fixo não cabia nas telas menores; 1440 x 900 fica como o
    # tamanho ao restaurar a janela
    app.native.window_args["maximized"] = True
    so_este_computador()
    inatividade.vigiar(estado)
    ui.run(
        lambda: pagina_raiz(estado),
        title=f"COIR {VERSAO}", favicon=tema.ICONE, host="127.0.0.1",
        port=porta or native.find_open_port(),
        native=nativo, window_size=(1440, 900) if nativo else None, reload=False,
        show=abrir and not nativo, language="pt-BR", dark=None, show_welcome_message=False,
        uvicorn_logging_level="warning",
        # cálculo pesado (apuração do histórico inteiro) pode segurar o servidor alguns segundos:
        # a janela espera reconectar em vez de perder a página ("conexão perdida")
        reconnect_timeout=30,
        # no Windows, a conexão que o navegador abandona não derruba mais o servidor
        loop=conexao.FABRICA_DO_LACO,
    )  # fmt: skip
