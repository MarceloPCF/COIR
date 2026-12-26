"""F6: a janela abre com barra lateral, titular e ano; toda tela da navegação monta sem erro."""

import asyncio
from datetime import date, datetime
from pathlib import Path

import pytest
from nicegui.testing import User
from nicegui.testing.user_simulation import user_simulation

from coir.db.sessao import fazer_backup
from coir.servicos.estado import Estado
from coir.ui import tema
from coir.ui.app import GRUPOS, TELAS, montar, montar_erro
from tools.banco_demo import NOME, criar

HOJE = date(2026, 10, 16)


def _estado(banco: Path) -> Estado:
    estado = Estado(banco)
    estado.agora = lambda: datetime(2026, 10, 16, 12, 0, 0)
    return estado


@pytest.fixture(scope="module")
def banco(tmp_path_factory: pytest.TempPathFactory) -> Path:
    return criar(tmp_path_factory.mktemp("demo"))


@pytest.mark.asyncio
async def test_janela_mostra_titular_ano_e_navegacao(banco: Path) -> None:
    estado = _estado(banco)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/")
        await user.should_see(NOME)
        await user.should_see("2026")
        for tela in TELAS:
            await user.should_see(tela.rotulo)
    assert (estado.titular, estado.ano) == (1, 2026)


@pytest.mark.asyncio
@pytest.mark.parametrize("rota", [t.rota for t in TELAS])
async def test_cada_tela_abre(banco: Path, rota: str) -> None:
    estado = _estado(banco)
    tela = next(t for t in TELAS if t.rota == rota)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open(rota)
        await user.should_see(tela.rotulo)


@pytest.mark.asyncio
async def test_sem_banco_abre_sem_titular(tmp_path: Path) -> None:
    estado = _estado(tmp_path / "coir.db")
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/")
        await user.should_see("Painel")
    assert estado.titular is None and estado.ano == 2026


@pytest.mark.asyncio
async def test_clicar_na_barra_lateral_troca_de_tela(banco: Path) -> None:
    estado = _estado(banco)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/")
        user.find(marker="menu/darf").click()
        await user.should_see("Nenhuma DARF neste ano.", retries=50)


@pytest.mark.asyncio
async def test_menu_marca_a_tela_aberta(banco: Path) -> None:
    """Ao abrir, ao trocar de tela e no endereço com o número da nota: sempre um item só."""

    def marcados(user: User) -> list[str]:
        return [
            t.rota
            for t in TELAS
            if user.find(marker=f"menu{t.rota}").elements.pop().props.get("aria-current")
        ]

    async with user_simulation(lambda: montar(_estado(banco))) as user:
        await user.open("/")
        assert marcados(user) == ["/"]
        user.find(marker="menu/darf").click()
        await user.should_see("Nenhuma DARF neste ano.", retries=50)
        assert marcados(user) == ["/darf"]
        assert user.find(marker="menu/darf").elements.pop().props["active"]
    async with user_simulation(lambda: montar(_estado(banco))) as user:
        await user.open("/notas/1")
        assert marcados(user) == ["/notas"]


@pytest.mark.asyncio
async def test_topo_com_a_logomarca(tmp_path: Path) -> None:
    assert tema.simbolo_svg().startswith("<svg") and tema.ICONE.is_file()
    estado = _estado(tmp_path / "coir.db")
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/")
        await user.should_see(marker="marca")
        await user.should_see("Controle de Operações e Imposto de Renda")
        await user.should_not_see(marker="versao-topo")


@pytest.mark.asyncio
async def test_banco_que_nao_abre_mostra_o_motivo_e_as_pastas(tmp_path: Path) -> None:
    estado = _estado(tmp_path / "coir.db")
    mensagem = "o banco foi gravado por uma versão mais nova do COIR (revisão 9999)"
    async with user_simulation(lambda: montar_erro(estado, mensagem)) as user:
        await user.open("/")
        await user.should_see(mensagem)
        await user.should_see(f"Backups do banco: {tmp_path / 'backups'}")


def test_altura_do_menu_conta_com_todas_as_telas_e_grupos() -> None:
    """Tela nova sem mudar a conta faria o menu voltar a passar da janela."""
    linhas = sum(len(telas) + bool(grupo) for grupo, telas in GRUPOS)
    assert linhas == tema.LINHAS_DO_MENU


@pytest.mark.asyncio
async def test_banco_danificado_volta_ao_backup_pela_tela_de_erro(banco: Path) -> None:
    """Um clique restaura o backup e abre as telas, sem mexer em arquivo à mão."""
    agora = datetime(2026, 12, 24, 10)
    copia = fazer_backup(banco, agora)
    assert copia is not None
    banco.write_bytes(b"\0" * 4096 + banco.read_bytes()[4096:])
    estado = _estado(banco)
    abertas: list[str] = []
    async with user_simulation(
        lambda: montar_erro(estado, "danificado", lambda: abertas.append("telas"))
    ) as user:
        await user.open("/")
        user.find(marker=f"recuperar-{copia.name}").click()
        for _ in range(100):
            if abertas:
                break
            await asyncio.sleep(0.05)
    assert abertas == ["telas"] and estado.titulares()


@pytest.mark.asyncio
async def test_comecar_do_zero_pergunta_e_guarda_os_backups(banco: Path) -> None:
    copia = fazer_backup(banco, datetime(2026, 12, 24, 10))
    assert copia is not None
    banco.unlink()
    abertas: list[str] = []
    async with user_simulation(
        lambda: montar_erro(_estado(banco), "sumiu", lambda: abertas.append("telas"))
    ) as user:
        await user.open("/")
        user.find(marker="recuperar-do-zero").click()
        await user.should_see("Começar um banco vazio?")
        assert not abertas and copia.is_file()
        user.find(marker="recuperar-do-zero-sim").click()
        for _ in range(100):
            if abertas:
                break
            await asyncio.sleep(0.05)
    assert abertas == ["telas"] and not copia.exists()
    assert len(list(copia.parent.glob(f"anteriores-*/{copia.name}"))) == 1
