"""As telas da senha (ADR 0007): nada do banco aparece antes dela, no desbloqueio, na criação, na
recuperação e depois do bloqueio pelo cadeado ou por falta de uso."""

import asyncio
import re
from datetime import datetime, timedelta
from pathlib import Path
from typing import cast

import pytest
from nicegui import ui
from nicegui.testing.user import User
from nicegui.testing.user_simulation import user_simulation

from coir.config import salvar_preferencia
from coir.db import cofre
from coir.erros import BancoBloqueadoError, BancoError, ConfiguracaoError, SenhaError
from coir.servicos import acesso, manutencao
from coir.servicos.cadastros import adicionar_titular
from coir.servicos.estado import Estado
from coir.ui import inatividade, janelas, ocupado, pasta_dados, senha
from coir.ui.app import pagina_raiz
from tests.apoio import cpf_de_teste

AGORA = datetime(2026, 12, 25, 10, 0, 0)
SENHA, OUTRA = "frase fictícia de teste", "outra frase fictícia"
NOME = "Titular Fictício"
ESPERA = 80


@pytest.fixture(autouse=True)
def leve(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(cofre, "MEMORIA_KIB", 8 * 1024)
    monkeypatch.setattr(cofre, "ITERACOES", 1)
    monkeypatch.setattr(Estado, "coletar_b3_ao_abrir", lambda _: None)


def _estado(pasta: Path, *, titular: bool = True) -> Estado:
    estado = Estado(pasta / "coir.db")
    estado.agora = lambda: AGORA
    estado.exige_senha = True
    if titular:
        estado.preparar(AGORA)
        adicionar_titular(estado.banco, cpf_de_teste(), NOME)
    return estado


def _protegido(pasta: Path) -> tuple[Estado, str]:
    estado, chave = _estado(pasta), acesso.ChaveNova()
    estado.proteger(SENHA, chave)
    estado.bloquear()
    return estado, chave.texto


async def _clicar(user: User, marca: str) -> None:
    """Clica e espera a gravação, que roda numa thread com a cortina."""
    user.find(marker=marca).click()
    await asyncio.sleep(0.1)
    for _ in range(ESPERA):
        if not ocupado.SITUACAO.ativo:
            break
        await asyncio.sleep(0.1)
    await asyncio.sleep(0.1)


def _texto(user: User, marca: str) -> str:
    [rotulo] = user.find(marker=marca).elements
    return cast(ui.label, rotulo).text


async def _criar_senha(user: User) -> str:
    user.find(marker="senha-nova").type(SENHA)
    user.find(marker="senha-repetida").type(SENHA)
    user.find(marker="continuar-senha").click()
    await user.should_see(marker="chave-nova")
    chave = _texto(user, "chave-nova")
    user.find(marker="fim-da-chave").type(chave[-4:].lower())
    await _clicar(user, "proteger")
    return chave


@pytest.mark.asyncio
async def test_bloqueado_so_mostra_a_senha_em_qualquer_endereco(tmp_path: Path) -> None:
    estado, _ = _protegido(tmp_path)
    async with user_simulation(lambda: pagina_raiz(estado)) as user:
        for rota in ("/", "/carteira", "/notas/1", "/configuracoes", "/inicio"):
            await user.open(rota)
            await user.should_see("O COIR está bloqueado")
            await user.should_not_see(NOME)
            await user.should_not_see("Painel")
        user.find(marker="senha").type("errada")
        await _clicar(user, "desbloquear")
        assert _texto(user, "erro-senha") == "Senha incorreta." and estado.bloqueado
        user.find(marker="senha").type(SENHA)
        await _clicar(user, "desbloquear")
        assert not estado.bloqueado and estado.erro_abertura is None
        await user.open("/")
        await user.should_see(NOME)
        user.find(marker="bloquear").click()
        await user.open("/")
        await user.should_see("O COIR está bloqueado")
        await user.should_not_see(NOME)


@pytest.mark.asyncio
async def test_banco_de_antes_da_senha_pede_para_criar_uma(tmp_path: Path) -> None:
    estado = _estado(tmp_path)
    async with user_simulation(lambda: pagina_raiz(estado)) as user:
        await user.open("/carteira")
        await user.should_see("Quer proteger o COIR com uma senha?")
        await user.should_not_see(NOME)
        user.find(marker="senha-nova").type(SENHA)
        user.find(marker="senha-repetida").type("diferente")
        user.find(marker="continuar-senha").click()
        assert "não são iguais" in _texto(user, "erro-senha-nova")
        user.find(marker="senha-repetida").clear().type(SENHA)
        user.find(marker="continuar-senha").click()
        user.find(marker="fim-da-chave").type("0000")
        await _clicar(user, "proteger")
        assert "Não confere" in _texto(user, "erro-proteger")
        assert cofre.em_claro(estado.banco)  # nada mudou antes de confirmar a chave
        user.find(marker="fim-da-chave").clear().type(_texto(user, "chave-nova")[-4:])
        await _clicar(user, "proteger")
        assert acesso.situacao(estado.banco) is acesso.Situacao.ABERTO
        await user.open("/")
        await user.should_see(NOME)


# ------------------------------------------------------------------------------ a senha é opcional
@pytest.mark.asyncio
async def test_usar_sem_senha_entra_direto_e_nao_pergunta_de_novo(tmp_path: Path) -> None:
    estado = _estado(tmp_path / "a")
    antes = estado.banco.read_bytes()
    async with user_simulation(lambda: pagina_raiz(estado)) as user:
        await user.open("/")
        user.find(marker="usar-sem-senha").click()
        await user.should_see("lê as suas notas e o seu CPF")
        assert estado.falta_senha  # só depois de confirmar
        await _clicar(user, "usar-sem-senha-sim")
        await user.open("/")
        await user.should_see(NOME)
        await user.should_not_see(marker="bloquear")
    assert estado.banco.read_bytes() == antes and not cofre.tem_cofre(estado.banco)
    de_novo = Estado(estado.banco)  # outra abertura do programa
    de_novo.exige_senha = True
    assert not de_novo.falta_senha
    assert _estado(tmp_path / "b").falta_senha  # outra pasta, outro banco: pergunta
    assert not de_novo.falta_senha


@pytest.mark.asyncio
async def test_quem_usa_sem_senha_cria_depois_em_configuracoes(tmp_path: Path) -> None:
    estado = _estado(tmp_path)
    estado.usar_sem_senha()
    async with user_simulation(lambda: pagina_raiz(estado)) as user:
        await user.open("/configuracoes")
        await user.should_see(marker="banco-sem-senha")
        user.find(marker="criar-senha").click()
        await user.open("/configuracoes")
        await user.should_not_see(marker="usar-sem-senha")
        user.find(marker="cancelar-senha").click()
        await user.open("/configuracoes")
        user.find(marker="criar-senha").click()
        await user.open("/configuracoes")
        await _criar_senha(user)
        assert acesso.situacao(estado.banco) is acesso.Situacao.ABERTO and not estado.quer_senha
        await user.open("/")
        await user.should_see(marker="bloquear")
    assert not acesso.sem_senha_por_escolha(estado.banco)


@pytest.mark.asyncio
async def test_telas_de_senha_no_cartao_central_sem_o_topo(tmp_path: Path) -> None:
    """O símbolo no lugar da faixa do topo, para desbloquear e para criar a senha."""
    bloqueado, _ = _protegido(tmp_path)
    for pagina, titulo in ((senha.desbloquear, "O COIR está bloqueado"),
                           (senha.criar_senha, "Quer proteger o COIR com uma senha?")):  # fmt: skip
        async with user_simulation(lambda pagina=pagina: pagina(bloqueado)) as user:
            await user.open("/")
            await user.should_see(titulo)
            await user.should_see(marker="simbolo")
            await user.should_not_see(marker="marca")


@pytest.mark.asyncio
async def test_tirar_a_senha_em_configuracoes(tmp_path: Path) -> None:
    estado, _ = _protegido(tmp_path)
    estado.desbloquear(SENHA)
    async with user_simulation(lambda: pagina_raiz(estado)) as user:
        await user.open("/configuracoes")
        user.find(marker="tirar-senha").click()
        for errada, motivo in (("", "Informe a senha."), ("errada", "Senha incorreta.")):
            user.find(marker="senha-para-tirar").clear().type(errada)
            await _clicar(user, "tirar-senha-sim")
            assert _texto(user, "erro-tirar") == motivo and not cofre.em_claro(estado.banco)
        user.find(marker="senha-para-tirar").clear().type(SENHA)
        await _clicar(user, "tirar-senha-sim")
        assert cofre.em_claro(estado.banco) and not estado.falta_senha
        await user.open("/configuracoes")
        await user.should_see(marker="banco-sem-senha")
        await user.open("/")
        await user.should_see(NOME)
    assert all(cofre.em_claro(b.caminho) for b in manutencao.backups(estado.banco))


def test_senha_tirada_com_a_tela_de_desbloqueio_aberta(tmp_path: Path) -> None:
    estado, chave = _protegido(tmp_path)
    acesso.tirar_senha(estado.banco, SENHA, AGORA)  # pela linha de comando, por exemplo
    estado.desbloquear("qualquer coisa")
    assert estado.erro_abertura is None and not estado.falta_senha
    assert [t.nome for t in estado.titulares()] == [NOME] and chave


@pytest.mark.asyncio
async def test_backup_que_ficou_com_a_senha_e_mostrado(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    estado, _ = _protegido(tmp_path)
    estado.desbloquear(SENHA)
    resta = tmp_path / "backups" / "coir-20200101-000000.db"
    monkeypatch.setattr(estado, "tirar_senha", lambda _: [resta])
    async with user_simulation(lambda: pagina_raiz(estado)) as user:
        await user.open("/configuracoes")
        user.find(marker="tirar-senha").click()
        user.find(marker="senha-para-tirar").type(SENHA)
        await _clicar(user, "tirar-senha-sim")
        await user.should_see(marker="ainda-com-senha")
        await user.should_see(str(resta))


@pytest.mark.asyncio
async def test_versao_antiga_sem_senha_no_lugar_da_protegida_pergunta_de_novo(
    tmp_path: Path,
) -> None:
    """O usuário usava sem senha, criou uma, e a nuvem trouxe de volta o arquivo de antes."""
    estado = _estado(tmp_path)
    estado.usar_sem_senha()
    antigo = estado.banco.read_bytes()
    estado.proteger(SENHA, acesso.ChaveNova())
    estado.bloquear()
    estado.banco.write_bytes(antigo)
    acesso.salvar_preferencia(acesso.CHAVE_SEM_SENHA, str(tmp_path))  # nem com a escolha antiga
    async with user_simulation(lambda: pagina_raiz(estado)) as user:
        await user.open("/")
        await user.should_see(marker="tinha-senha")
        user.find(marker="usar-sem-senha").click()
        await _clicar(user, "usar-sem-senha-sim")
        await user.open("/")
        await user.should_see(NOME)
    assert not cofre.tem_cofre(estado.banco)
    assert len(list(tmp_path.rglob("*.chave.anterior"))) == 2  # nada foi apagado


def test_escolha_que_nao_pode_ser_gravada_vale_ate_fechar(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    def falhar(*_: object) -> None:
        raise ConfiguracaoError("sem permissão")

    estado = _estado(tmp_path)
    monkeypatch.setattr(acesso, "salvar_preferencia", falhar)
    estado.usar_sem_senha()
    assert not estado.falta_senha
    assert _estado(tmp_path, titular=False).falta_senha


def test_nao_converte_com_uma_coleta_em_andamento(tmp_path: Path) -> None:
    estado = _estado(tmp_path)
    with estado.segundo_plano.tarefa("Coletando"), pytest.raises(BancoError, match="Coletando"):
        estado.proteger(SENHA, acesso.ChaveNova())
    estado.proteger(SENHA, acesso.ChaveNova())
    with estado.segundo_plano.tarefa("Coletando"), pytest.raises(BancoError, match="Coletando"):
        estado.tirar_senha(SENHA)
    assert not cofre.em_claro(estado.banco)


@pytest.mark.asyncio
async def test_primeiro_uso_cria_a_senha_logo_depois_da_pasta(tmp_path: Path) -> None:
    estado = _estado(tmp_path / "dados", titular=False)
    async with user_simulation(lambda: pagina_raiz(estado)) as user:
        await user.open("/")
        await user.should_see("Bem-vindo ao COIR")
        await _clicar(user, "continuar-pasta")
        assert estado.existe
        await user.open("/")
        await _criar_senha(user)
        await user.open("/")
        [passos] = user.find(ui.stepper).elements
        assert passos.value == "Titular"
        await user.should_see("Quem é o titular das notas?")


@pytest.mark.asyncio
async def test_esqueci_a_senha(tmp_path: Path) -> None:
    estado, chave = _protegido(tmp_path)
    async with user_simulation(lambda: pagina_raiz(estado)) as user:
        await user.open("/")
        user.find(marker="esqueci-senha").click()
        user.find(marker="chave-recuperacao").type(chave)
        user.find(marker="senha-nova").type(OUTRA)
        user.find(marker="senha-repetida").type(OUTRA)
        await _clicar(user, "recuperar-acesso")
        assert not estado.bloqueado
        estado.bloquear()
        with pytest.raises(SenhaError):
            estado.desbloquear(SENHA)
        estado.desbloquear(OUTRA)


@pytest.mark.asyncio
async def test_arquivo_da_chave_sumiu_a_tela_de_erro_aceita_a_chave(tmp_path: Path) -> None:
    estado, chave = _protegido(tmp_path)
    for arquivo in tmp_path.rglob("*.chave"):
        arquivo.unlink()
    with pytest.raises(BancoError) as erro:
        estado.preparar(AGORA)
    estado.erro_abertura = str(erro.value)
    async with user_simulation(lambda: pagina_raiz(estado)) as user:
        await user.open("/")
        await user.should_see(marker="tenho-chave")
        user.find(marker="chave-recuperacao").type(chave)
        user.find(marker="senha-nova").type(OUTRA)
        user.find(marker="senha-repetida").type(OUTRA)
        await _clicar(user, "recuperar-acesso")
        await user.open("/")
        await user.should_see(NOME)


@pytest.mark.asyncio
async def test_conversao_que_falha_nao_deixa_sem_o_programa(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    estado = _estado(tmp_path)

    def falhar(*_: object) -> None:
        raise BancoError("disco cheio")

    monkeypatch.setattr(estado, "proteger", falhar)
    async with user_simulation(lambda: pagina_raiz(estado)) as user:
        await user.open("/")
        await user.should_not_see(marker="sem-senha")
        await _criar_senha(user)
        assert _texto(user, "erro-proteger") == "disco cheio"
        user.find(marker="sem-senha").click()
        await user.open("/configuracoes")
        await user.should_see(marker="banco-sem-senha")


@pytest.mark.asyncio
async def test_arquivo_que_ficou_sem_senha_e_mostrado(tmp_path: Path) -> None:
    estado = _estado(tmp_path)
    copia = tmp_path / "coir (cópia em conflito).db"
    copia.write_bytes(estado.banco.read_bytes())
    async with user_simulation(lambda: pagina_raiz(estado)) as user:
        await user.open("/")
        await _criar_senha(user)
        await user.should_see(marker="sem-protecao")
        await user.should_see(str(copia))
        await user.open("/configuracoes")
        await user.should_see(str(copia))


@pytest.mark.asyncio
async def test_configuracoes_troca_a_senha_e_mostra_a_chave(tmp_path: Path) -> None:
    estado, chave = _protegido(tmp_path)
    estado.desbloquear(SENHA)
    async with user_simulation(lambda: pagina_raiz(estado)) as user:
        await user.open("/configuracoes")
        await user.should_not_see(chave)
        user.find(marker="ver-chave").click()
        user.find(marker="senha-da-chave").type("errada")
        await _clicar(user, "mostrar-chave")
        await user.should_see("Senha incorreta.", retries=ESPERA)  # confere a senha sem a cortina
        assert _texto(user, "erro-chave") == "Senha incorreta."
        user.find(marker="senha-da-chave").clear().type(SENHA)
        await _clicar(user, "mostrar-chave")
        await user.should_see(chave, retries=ESPERA)
        user.find(marker="trocar-senha").click()
        user.find(marker="senha-atual").type(SENHA)
        user.find(marker="senha-nova").type(OUTRA)
        user.find(marker="senha-repetida").type(OUTRA)
        await _clicar(user, "trocar-senha-sim")
        await user.should_see("Senha trocada.", retries=ESPERA)
    estado.bloquear()
    estado.desbloquear(OUTRA)


# --------------------------------------------------------------------------------- bloqueio
def test_bloqueio_por_falta_de_uso(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    recarregadas: list[bool] = []
    monkeypatch.setattr(janelas, "recarregar_todas", lambda: recarregadas.append(True))
    estado, _ = _protegido(tmp_path)
    estado.desbloquear(SENHA)
    hora = [AGORA]
    estado.agora = lambda: hora[0]
    estado.usado()

    def passar(minutos: float) -> bool:
        hora[0] += timedelta(minutes=minutos)
        inatividade.conferir(estado)
        return estado.bloqueado

    assert not passar(14.9)
    estado.usado()
    assert not passar(14.9)
    with ocupado.processando("Importando"):
        assert not passar(600)  # trabalhando não é falta de uso, e a contagem recomeça
    assert not passar(14)
    with estado.segundo_plano.tarefa("Coletando"):
        assert not passar(60)
    assert not passar(-120)  # acertaram o relógio para trás
    assert not passar(14)
    assert passar(1) and recarregadas == [True]
    estado.desbloquear(SENHA)
    estado.usado()
    salvar_preferencia(inatividade.CHAVE, "0")
    assert not passar(10_000)
    salvar_preferencia(inatividade.CHAVE, "5")
    assert passar(0)


@pytest.mark.parametrize("texto", ["", "-1", "7", "zero", "²", "15.0", "9" * 400])
def test_tempo_escrito_errado_na_configuracao_vale_o_padrao(texto: str) -> None:
    salvar_preferencia(inatividade.CHAVE, texto)
    assert inatividade.minutos() == inatividade.PADRAO


def test_sem_senha_nao_ha_o_que_bloquear(tmp_path: Path) -> None:
    estado = _estado(tmp_path)
    hora = [AGORA]
    estado.agora = lambda: hora[0]
    estado.usado()
    hora[0] += timedelta(days=1)
    inatividade.conferir(estado)
    assert not estado.bloqueado and [t.nome for t in estado.titulares()] == [NOME]


def test_bloquear_esquece_o_que_ja_foi_lido(tmp_path: Path) -> None:
    estado, _ = _protegido(tmp_path)
    estado.desbloquear(SENHA)
    estado.escolher_padrao(AGORA.date())
    estado.entradas()
    estado.senhas_informadas.append("senha de um PDF")
    estado.importou(None, "notas", "1 nota")
    estado.bloquear()
    assert estado.titular is None and estado.ano is None and estado.importacao is None
    assert estado.senhas_informadas == []
    guardado = vars(estado)
    assert guardado["_cache"] == {} and guardado["_entradas"] is None
    with pytest.raises(BancoBloqueadoError):
        estado.titulares()


def test_calculo_em_andamento_no_bloqueio_nao_fica_na_memoria(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from coir.servicos import estado as modulo

    estado, _ = _protegido(tmp_path)
    estado.desbloquear(SENHA)
    ler = modulo.ler_entradas

    def ler_e_bloquear(*args: object) -> object:
        lidas = ler(*args)  # type: ignore[arg-type]
        estado.bloquear()
        return lidas

    monkeypatch.setattr(modulo, "ler_entradas", ler_e_bloquear)
    estado.entradas()
    assert vars(estado)["_entradas"] is None and vars(estado)["_cache"] == {}


# ------------------------------------------------------------------------- pastas e banco ruim
def test_trocar_para_uma_pasta_com_senha_bloqueia_a_antiga_e_nao_migra(tmp_path: Path) -> None:
    estado, _ = _protegido(tmp_path / "a")
    outro, _ = _protegido(tmp_path / "b")
    estado.desbloquear(SENHA)
    antes = outro.banco.read_bytes()
    estado.trocar_dados(tmp_path / "b", AGORA)
    assert estado.banco == outro.banco and estado.bloqueado
    assert outro.banco.read_bytes() == antes
    assert cofre.bloqueado(tmp_path / "a" / "coir.db")
    estado.desbloquear(SENHA)
    assert [t.nome for t in estado.titulares()] == [NOME]


@pytest.mark.asyncio
async def test_trocar_a_pasta_pela_tela_leva_a_porta_de_entrada(tmp_path: Path) -> None:
    _protegido(tmp_path / "b")
    estado, _ = _protegido(tmp_path / "a")
    estado.desbloquear(SENHA)
    seguiu: list[bool] = []

    def pagina() -> None:
        async def trocar() -> None:
            seguiu.append(await pasta_dados.trocar(estado, tmp_path / "b"))

        ui.button("trocar", on_click=trocar).mark("trocar")

    async with user_simulation(pagina) as user:
        await user.open("/")
        await _clicar(user, "trocar")
    assert seguiu == [False] and estado.bloqueado


@pytest.mark.asyncio
async def test_pasta_com_banco_cifrado_sem_a_chave_abre_pela_de_recuperacao(tmp_path: Path) -> None:
    """Só o ``coir.db`` foi copiado de outro computador, sem o ``coir.db.chave``."""
    outro, chave = _protegido(tmp_path / "b")
    for lugar in (outro.dados, outro.dados / "backups"):
        (lugar / "coir.db.chave").unlink()
    estado, _ = _protegido(tmp_path / "a")
    estado.desbloquear(SENHA)
    antes = outro.banco.read_bytes()
    gravadas: list[Path] = []
    estado.trocar_dados(tmp_path / "b", AGORA, salvar=gravadas.append)
    assert gravadas == [tmp_path / "b"] and estado.erro_abertura == acesso.SEM_CHAVE
    assert outro.banco.read_bytes() == antes
    async with user_simulation(lambda: pagina_raiz(estado)) as user:
        await user.open("/")
        await user.should_see(marker="tenho-chave")
        user.find(marker="chave-recuperacao").type(chave)
        user.find(marker="senha-nova").type(OUTRA)
        user.find(marker="senha-repetida").type(OUTRA)
        await _clicar(user, "recuperar-acesso")
    assert estado.erro_abertura is None and [t.nome for t in estado.titulares()] == [NOME]


@pytest.mark.asyncio
async def test_banco_sumido_e_senha_esquecida_deixa_comecar_do_zero(tmp_path: Path) -> None:
    estado, _ = _protegido(tmp_path)
    for a in (estado.banco, *(b.caminho for b in manutencao.backups(estado.banco))):
        a.unlink()
    async with user_simulation(lambda: pagina_raiz(estado)) as user:
        await user.open("/")
        await user.should_see(marker="desbloquear")
        user.find(marker="recuperar-do-zero").click()
        await user.should_see(marker="recuperar-do-zero-sim")
        await _clicar(user, "recuperar-do-zero-sim")
    assert not estado.bloqueado and not estado.existe


@pytest.mark.asyncio
async def test_com_o_banco_no_lugar_nao_se_oferece_comecar_do_zero(tmp_path: Path) -> None:
    estado, _ = _protegido(tmp_path)
    async with user_simulation(lambda: pagina_raiz(estado)) as user:
        await user.open("/")
        await user.should_see(marker="desbloquear")
        await user.should_not_see(marker="recuperar-do-zero")


@pytest.mark.asyncio
async def test_janela_sem_conexao_na_hora_do_bloqueio_tambem_recarrega(tmp_path: Path) -> None:
    """O computador voltou da suspensão e o temporizador bloqueou antes de a janela reconectar."""
    estado, _ = _protegido(tmp_path)
    estado.desbloquear(SENHA)
    async with user_simulation(lambda: ui.label("dados")) as user:
        await user.open("/")
        cliente = user.client
        assert cliente is not None
        cliente.tab_id = None
        assert not cliente.has_socket_connection
        cliente.outbox.messages.clear()
        inatividade.bloquear(estado)
        assert any("history.go(0)" in str(dados) for _, _, dados in cliente.outbox.messages)


def test_banco_danificado_desbloqueia_para_restaurar_um_backup(tmp_path: Path) -> None:
    estado, _ = _protegido(tmp_path)
    estado.banco.write_bytes(b"\x07" * 8192)
    estado.desbloquear(SENHA)
    assert estado.erro_abertura is not None and not estado.bloqueado
    [copia, *_] = manutencao.backups(estado.banco)
    manutencao.restaurar(estado.banco, copia.caminho, AGORA)
    estado.preparar(AGORA)
    assert [t.nome for t in estado.titulares()] == [NOME]
    assert not cofre.em_claro(estado.banco)


def test_chave_nova_nao_aparece_em_mensagens() -> None:
    chave = acesso.ChaveNova()
    assert re.fullmatch(r"([A-Z2-7]{4}-){6}[A-Z2-7]{4}", chave.texto)
    assert chave.texto not in repr(chave) and repr(chave.valor) not in repr(chave)
