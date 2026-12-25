"""O bloqueio do COIR: pelo cadeado do topo ou sozinho, depois de um tempo sem uso.

A janela avisa que alguém mexeu no mouse ou no teclado (no máximo um aviso a cada 20 segundos), e um
temporizador do programa confere há quanto tempo foi o último. Usa a hora do computador, e não um
cronômetro: quem fecha a tampa do notebook e volta no dia seguinte encontra o COIR bloqueado.
"""

from datetime import timedelta

from nicegui import app, ui

from coir.config import ler_preferencia, salvar_preferencia
from coir.erros import ConfiguracaoError
from coir.servicos import acesso
from coir.servicos.estado import Estado
from coir.ui import janelas, ocupado

CHAVE = "bloquear_apos_minutos"
OPCOES = {5: "5 minutos", 15: "15 minutos", 30: "30 minutos", 60: "1 hora", 0: "Nunca"}
PADRAO = 15
CONFERIR = 15.0  # segundos entre as conferências
EVENTO = "coir_atividade"  # o mesmo nome no texto abaixo
# o navegador inventa um movimento do mouse parado quando a página muda embaixo dele: só vale o
# que muda de posição na tela
AVISAR = """
(() => {
  let ultimo = 0, x = null, y = null;
  const avisar = (e) => {
    if (e.type === 'pointermove') {
      const parado = e.screenX === x && e.screenY === y;
      x = e.screenX; y = e.screenY;
      if (parado) return;
    }
    const agora = Date.now();
    if (agora - ultimo < 20000) return;
    ultimo = agora;
    emitEvent('coir_atividade');
  };
  for (const nome of ['pointermove', 'pointerdown', 'keydown', 'wheel', 'touchstart'])
    window.addEventListener(nome, avisar, {capture: true, passive: true});
})();
"""


def minutos() -> int:
    try:
        texto = ler_preferencia(CHAVE) or ""
    except ConfiguracaoError:
        return PADRAO
    # escrito à mão no config.json: o que não é uma das opções vale o padrão, e nunca "Nunca"
    return int(texto) if texto.isascii() and texto.isdigit() and int(texto) in OPCOES else PADRAO


def escolher_minutos(valor: int) -> None:
    try:
        salvar_preferencia(CHAVE, str(valor))
    except ConfiguracaoError as erro:
        ui.notify(f"A opção não foi gravada: {erro}", type="warning")


def montar(estado: Estado) -> None:
    """Na página: abrir uma tela também é uso."""
    estado.usado()
    ui.on(EVENTO, lambda _: estado.usado())
    ui.run_javascript(AVISAR)


def bloquear(estado: Estado) -> None:
    estado.bloquear()
    janelas.recarregar_todas()


def conferir(estado: Estado) -> None:
    limite = minutos()
    if ocupado.SITUACAO.ativo or estado.segundo_plano.tarefas:
        estado.usado()  # o COIR trabalhando (importação longa) não é falta de uso
    elif (
        limite
        and estado.sem_uso() >= timedelta(minutes=limite)
        and acesso.situacao(estado.banco) is acesso.Situacao.ABERTO
    ):
        bloquear(estado)


def vigiar(estado: Estado) -> None:
    """Um temporizador do programa, e não da página: bloqueia também sem janela aberta."""
    app.timer(CONFERIR, lambda: conferir(estado))
