"""A porta de entrada do COIR (ADR 0007): sem a senha, nenhuma tela é montada nem o banco é lido.

- ``desbloquear``: pede a senha, ou a chave de recuperação de quem a esqueceu;
- ``criar_senha``: no primeiro uso, e na primeira abertura com um banco de antes da senha. É
  opcional: quem escolhe usar sem senha entra direto, e pode criá-la depois em Configurações. A
  chave de recuperação aparece antes da conversão, que só começa quando o usuário confirma que a
  guardou.
"""

from pathlib import Path

from nicegui import run, ui

from coir.erros import BancoCorrompidoError, CoirError, SenhaError
from coir.servicos import acesso
from coir.servicos.estado import Estado
from coir.ui import cabecalho, clique, dialogos, janelas, ocupado, pasta_dados, recuperacao

QUEM_LE = (
    "quem abrir este computador, ou copiar o arquivo do banco (de um backup, do Dropbox "
    "ou de outra nuvem), lê as suas notas e o seu CPF."
)
TINHA_SENHA = (
    "Nesta pasta há a chave de um banco com senha, mas o banco que está aqui não tem senha. Pode "
    "ser uma versão antiga que a nuvem trouxe de volta (confira se não falta nada) ou uma retirada "
    "da senha que não terminou. A chave e os backups que só ela abre vão para a pasta "
    "backups\\anteriores-(data), sem apagar nada."
)
LARGURA = "w-full max-w-[560px] mx-auto px-6 py-10 gap-4"


def campo_senha(rotulo: str, marca: str, *, nova: bool = False) -> ui.input:
    """Campo com os pontos e o olho; o navegador não oferece guardar a senha."""
    return (
        ui.input(rotulo, password=True, password_toggle_button=True)
        .props(f'outlined dense autocomplete="{"new-password" if nova else "off"}"')
        .classes("w-full")
        .mark(marca)
    )


class SenhaNova:
    """Os dois campos da senha nova. ``valor``: a senha, ou SenhaError dizendo o que falta."""

    def __init__(self) -> None:
        self.senha = campo_senha("Senha nova", "senha-nova", nova=True)
        self.repetida = campo_senha("Repita a senha nova", "senha-repetida", nova=True)
        ui.label(
            f"No mínimo {acesso.MINIMO_SENHA} caracteres. Uma frase que só você conhece é fácil de "
            "lembrar e difícil de adivinhar."
        ).classes("coir-subtitulo text-sm")

    def valor(self) -> str:
        senha = self.senha.value or ""
        acesso.conferir_senha_nova(senha)
        if senha != (self.repetida.value or ""):
            raise SenhaError("As duas senhas não são iguais.")
        return senha

    def limpar(self) -> None:
        self.senha.set_value("")
        self.repetida.set_value("")


def _entrar(estado: Estado) -> None:
    """Com o banco aberto e protegido: o que a abertura deixou para depois da senha."""
    if estado.erro_abertura is None and estado.existe:
        estado.coletar_b3_ao_abrir()
    janelas.recarregar_todas()


# --------------------------------------------------------------------------------- desbloquear
def desbloquear(estado: Estado) -> None:
    cabecalho.pagina_simples()
    with ui.column().classes(LARGURA):
        ui.label("O COIR está bloqueado").classes("coir-titulo-pagina")
        with ui.column().classes("coir-folha w-full gap-3") as pela_senha:
            campo = campo_senha("Senha", "senha").props("autofocus")
            erro = ui.label("").classes("coir-negativo text-sm").mark("erro-senha")
            with ui.row().classes("w-full items-center justify-between"):
                ui.button("Esqueci a senha", on_click=lambda: alternar(True)).props("flat").mark(
                    "esqueci-senha"
                )
                ui.button("Desbloquear", icon="lock_open", on_click=lambda: abrir()).mark(
                    "desbloquear"
                )
        with ui.column().classes("coir-folha w-full gap-3") as pela_chave:
            ui.label("Criar uma senha nova com a chave de recuperação").classes(
                "coir-titulo text-base"
            )
            formulario_recuperacao(estado)
            ui.button("Voltar à senha", on_click=lambda: alternar(False)).props("flat")
        pela_chave.set_visibility(False)
        with ui.row().classes("w-full items-center justify-between"):
            ui.label(f"Pasta de dados: {estado.dados}").classes("coir-subtitulo text-sm break-all")
            # sem o banco e sem nenhum backup, nem a chave de recuperação tem o que abrir
            recuperacao.botao_do_zero(estado, janelas.recarregar_todas)
            ui.button("Usar outra pasta", icon="folder_open", on_click=lambda: outra_pasta()).props(
                "flat dense").mark("bloqueado-outra-pasta")  # fmt: skip
    ocupado.montar()

    def alternar(chave: bool) -> None:
        pela_senha.set_visibility(not chave)
        pela_chave.set_visibility(chave)

    @clique.unico
    async def abrir() -> None:
        senha = campo.value or ""
        erro.set_text("")
        try:
            with ocupado.processando("Abrindo o banco"):
                await run.io_bound(estado.desbloquear, senha)
        except (CoirError, OSError) as falha:
            erro.set_text(str(falha))
            campo.set_value("")
            campo.run_method("focus")
            return
        campo.set_value("")
        _entrar(estado)

    @clique.unico
    async def outra_pasta() -> None:
        pasta = await dialogos.escolher_pasta(estado.dados.parent)
        if pasta is not None and await pasta_dados.trocar(estado, pasta):
            _entrar(estado)

    campo.on("keydown.enter", abrir)


def formulario_recuperacao(estado: Estado) -> None:
    """A chave de recuperação e a senha nova; também na tela do banco que não abriu."""
    chave = (
        ui.input("Chave de recuperação", placeholder="XXXX-XXXX-XXXX-XXXX-XXXX-XXXX-XXXX")
        .props('outlined dense autocomplete="off"')
        .classes("w-full")
        .mark("chave-recuperacao")
    )
    nova = SenhaNova()
    erro = ui.label("").classes("coir-negativo text-sm").mark("erro-recuperacao")

    @clique.unico
    async def recuperar() -> None:
        erro.set_text("")
        try:
            senha = nova.valor()
            with ocupado.processando("Conferindo a chave de recuperação"):
                await run.io_bound(estado.recuperar_acesso, chave.value or "", senha)
        except (CoirError, OSError) as falha:
            erro.set_text(str(falha))
            return
        chave.set_value("")
        nova.limpar()
        _entrar(estado)

    ui.button("Criar a senha e abrir", icon="key", on_click=recuperar).mark("recuperar-acesso")


# --------------------------------------------------------------------------------- criar a senha
def criar_senha(estado: Estado) -> None:
    cabecalho.pagina_simples()
    chave = acesso.ChaveNova()
    escolhida = [""]
    with ui.column().classes(LARGURA):
        ui.label("Quer proteger o COIR com uma senha?").classes("coir-titulo-pagina")
        ui.label(
            "Recomendado. O banco com as suas notas e o seu CPF passa a ser guardado com "
            "criptografia e só abre com esta senha, pedida toda vez que você abrir o programa."
        ).classes("coir-subtitulo")
        if acesso.tinha_senha(estado.banco):
            ui.label(TINHA_SENHA).classes("coir-carimbo text-sm").mark("tinha-senha")
        with ui.column().classes("coir-folha w-full gap-3") as passo_senha:
            ui.label("1 de 2: a senha").classes("coir-titulo text-base")
            nova = SenhaNova()
            erro_senha = ui.label("").classes("coir-negativo text-sm").mark("erro-senha-nova")
            with ui.row().classes("w-full items-center justify-between"):
                if estado.quer_senha:  # veio de Configurações: o COIR já está em uso sem senha
                    ui.button("Cancelar", on_click=lambda: _desistir(estado)).props("flat").mark(
                        "cancelar-senha")  # fmt: skip
                else:
                    ui.button("Usar sem senha", on_click=lambda: _confirmar_sem_senha(estado)
                              ).props("flat").mark("usar-sem-senha")  # fmt: skip
                ui.button("Criar senha", icon="lock", on_click=lambda: mostrar_chave()).mark(
                    "continuar-senha"
                )
        with ui.column().classes("coir-folha w-full gap-3") as passo_chave:
            ui.label("2 de 2: a chave de recuperação").classes("coir-titulo text-base")
            ui.label(
                "Se você esquecer a senha, só esta chave abre o banco. O COIR não tem como "
                "recuperá-la por você. Guarde-a fora deste computador: no papel, por exemplo."
            ).classes("text-sm")
            mostrar(chave.texto)
            fim = (
                ui.input("Para confirmar que guardou, digite os 4 últimos caracteres da chave")
                .props('outlined dense maxlength=4 autocomplete="off"')
                .classes("w-full")
                .mark("fim-da-chave")
            )
            erro = ui.label("").classes("coir-negativo text-sm").mark("erro-proteger")
            with ui.row().classes("w-full items-center justify-between"):
                ui.button("Voltar", on_click=lambda: passo(1)).props("flat")
                ui.button("Proteger o banco", icon="lock", on_click=lambda: proteger()).mark(
                    "proteger"
                )
            falhou = ui.column().classes("w-full gap-3")
        with ui.column().classes("coir-folha w-full gap-3") as passo_fim:
            feito = ui.column().classes("w-full gap-2")
            ui.button("Abrir o COIR", on_click=lambda: _entrar(estado)).mark("abrir-coir")
        ui.label(acesso.NAO_COBERTO).classes("coir-subtitulo text-sm").mark("nao-coberto")
    ocupado.montar()

    def passo(n: int) -> None:
        for numero, coluna in enumerate((passo_senha, passo_chave, passo_fim), start=1):
            coluna.set_visibility(numero == n)

    passo(1)

    def mostrar_chave() -> None:
        try:
            escolhida[0] = nova.valor()
        except SenhaError as falha:
            erro_senha.set_text(str(falha))
            return
        erro_senha.set_text("")
        passo(2)

    @clique.unico
    async def proteger() -> None:
        if (fim.value or "").strip().upper() != chave.texto[-4:]:
            erro.set_text("Não confere com o fim da chave acima.")
            return
        erro.set_text("")
        falhou.clear()
        try:
            with ocupado.processando("Protegendo o banco e os backups"):
                abertos = await run.io_bound(estado.proteger, escolhida[0], chave)
        except (CoirError, OSError) as falha:
            erro.set_text(str(falha))
            with falhou:
                _depois_da_falha(estado, isinstance(falha, BancoCorrompidoError))
            return
        escolhida[0] = ""
        nova.limpar()
        if not abertos:
            _entrar(estado)
            return
        with feito:
            ui.label("O banco está protegido.").classes("coir-titulo text-base")
            lista_sem_protecao(abertos)
        passo(3)


def _desistir(estado: Estado) -> None:
    estado.quer_senha = False
    janelas.recarregar_todas()


def _confirmar_sem_senha(estado: Estado) -> None:
    with ui.dialog() as janela, ui.card().classes("w-[480px] max-w-full gap-3"):
        ui.label("Usar o COIR sem senha").classes("coir-titulo text-base")
        ui.label(f"Sem senha, {QUEM_LE}").classes("text-sm")
        ui.label(
            "O COIR não pergunta de novo. Para criar a senha depois: Configurações > Senha e "
            "proteção."
        ).classes("coir-subtitulo text-sm")
        erro = ui.label("").classes("coir-negativo text-sm").mark("erro-sem-senha")

        @clique.unico
        async def usar() -> None:
            try:
                await run.io_bound(estado.usar_sem_senha)
            except (CoirError, OSError) as falha:
                erro.set_text(str(falha))
                return
            janela.close()
            _entrar(estado)

        with ui.row().classes("w-full justify-end gap-2"):
            ui.button("Voltar", on_click=janela.close).props("flat")
            ui.button("Usar sem senha", on_click=usar).mark("usar-sem-senha-sim")
    janela.on_value_change(lambda e: None if e.value else janela.delete())
    janela.open()


def _depois_da_falha(estado: Estado, danificado: bool) -> None:
    """A senha não pode deixar o usuário sem o programa: ele segue sem ela nesta abertura."""

    def seguir() -> None:
        estado.exige_senha = estado.quer_senha = False
        _entrar(estado)

    if danificado:
        recuperacao.opcoes(estado, lambda: _entrar(estado))
    ui.button("Continuar sem senha desta vez", on_click=seguir).props("flat").mark("sem-senha")


def mostrar(texto: str) -> None:
    """A chave de recuperação para copiar à mão, e o botão que a copia."""

    def copiar() -> None:
        ui.clipboard.write(texto)
        ui.notify("Chave copiada. Cole num lugar seguro e depois copie outra coisa por cima.")

    with ui.row().classes("w-full items-center gap-2 no-wrap"):
        ui.label(texto).classes("coir-numero text-lg break-words").mark("chave-nova")
        ui.button(icon="content_copy", on_click=copiar).props(
            'flat round dense aria-label="Copiar a chave"').tooltip("Copiar a chave")  # fmt: skip


def lista_sem_protecao(arquivos: list[Path]) -> None:
    ui.label(
        "Estes arquivos têm os seus dados e continuam abrindo sem senha. O COIR não os apaga: "
        "confira e apague você os que não precisar mais."
    ).classes("coir-carimbo text-sm").mark("sem-protecao")
    for arquivo in arquivos:
        ui.label(str(arquivo)).classes("coir-numero text-sm break-all")
