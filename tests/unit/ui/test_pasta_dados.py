"""Aviso, na abertura, de que a pasta de dados em uso não é a última escolhida no programa. Em
16/12/2026 o usuário restaurou um backup na pasta escolhida; no dia seguinte o COIR abriu na pasta
da variável ``COIR_DADOS``, com outro banco, sem dizer nada."""

import asyncio
import json
import os
from datetime import datetime
from pathlib import Path

import pytest
from nicegui.testing.user import User
from nicegui.testing.user_simulation import user_simulation

from coir.config import VAR_DADOS, salvar_dados_dir
from coir.db.sessao import Migracao
from coir.servicos.cadastros import adicionar_titular
from coir.servicos.estado import Estado
from coir.ui import ocupado
from coir.ui.app import montar, montar_erro
from tests.apoio import cpf_de_teste

AGORA = datetime(2026, 12, 17, 9, 0, 0)
ESPERA = 80


def _criar(pasta: Path, titular: str) -> Estado:
    estado = Estado(pasta / "coir.db")
    estado.agora = lambda: AGORA
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), titular)
    estado.invalidar()
    return estado


@pytest.fixture
def escolhida(tmp_path: Path) -> Path:
    """A pasta que o usuário escolheu no programa, com o seu banco."""
    pasta = tmp_path / "escolhida"
    _criar(pasta, "Titular da Escolhida")
    salvar_dados_dir(pasta)
    return pasta


@pytest.fixture
def estado(tmp_path: Path, escolhida: Path, monkeypatch: pytest.MonkeyPatch) -> Estado:
    """O programa aberto na pasta da variável, com outro banco."""
    da_variavel = tmp_path / "da-variavel"
    monkeypatch.setenv(VAR_DADOS, str(da_variavel))
    return _criar(da_variavel, "Titular da Variável")


def _gravada(configuracao: Path) -> str:
    return json.loads(configuracao.read_text(encoding="utf-8"))["dados"]


def _marcado(user: User, marca: str) -> bool:
    try:
        return any(e.visible for e in user.find(marker=marca).elements)
    except AssertionError:
        return False


# ------------------------------------------------------------------------------- a conferência
def test_sem_pasta_escolhida_ou_com_a_mesma_nao_ha_aviso(
    tmp_path: Path, configuracao_temporaria: Path
) -> None:
    estado = _criar(tmp_path / "dados", "Titular")
    assert estado.conferir_pasta_escolhida() is None  # nunca escolheu
    configuracao_temporaria.write_text('{"dados": "  ", "tema": "claro"}', encoding="utf-8")
    assert estado.conferir_pasta_escolhida() is None
    salvar_dados_dir(Path(f"{tmp_path / 'x' / '..' / 'dados'}{os.sep}"))  # escrita de outro jeito
    assert estado.conferir_pasta_escolhida() is None and estado.outra_pasta is None


def test_configuracao_ilegivel_nao_impede_de_abrir(
    tmp_path: Path, configuracao_temporaria: Path
) -> None:
    estado = _criar(tmp_path / "dados", "Titular")
    configuracao_temporaria.write_text("{quebrado", encoding="utf-8")
    assert estado.conferir_pasta_escolhida() is None


def test_pasta_escolhida_que_sumiu_ou_ficou_sem_banco_diz_o_problema(
    estado: Estado, escolhida: Path
) -> None:
    outra = estado.conferir_pasta_escolhida()
    assert outra is not None and outra.pasta == escolhida and outra.problema == ""
    (escolhida / "coir.db").unlink()
    outra = estado.conferir_pasta_escolhida()
    assert outra is not None and "não tem mais o banco" in outra.problema
    salvar_dados_dir(escolhida / "unidade-desconectada")
    outra = estado.conferir_pasta_escolhida()
    assert outra is not None and "desconectada" in outra.problema
    assert not (escolhida / "unidade-desconectada").exists()  # conferir não cria nada


def test_escolher_no_assistente_a_pasta_em_uso_encerra_a_divergencia(
    estado: Estado, configuracao_temporaria: Path
) -> None:
    estado.trocar_dados(estado.dados, AGORA)  # sem divergência conferida, como sempre: não grava
    assert _gravada(configuracao_temporaria) != str(estado.dados)
    assert estado.conferir_pasta_escolhida() is not None
    estado.trocar_dados(estado.dados, AGORA)
    assert _gravada(configuracao_temporaria) == str(estado.dados)
    assert estado.outra_pasta is None and estado.conferir_pasta_escolhida() is None


def test_conferencia_lenta_nao_desfaz_a_troca(
    estado: Estado, escolhida: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """A unidade de rede demora a responder e, enquanto isso, o usuário troca a pasta."""

    def troca_no_meio(_: object) -> bool:
        monkeypatch.undo()
        estado.trocar_dados(escolhida, AGORA, salvar=lambda _: None)
        return True

    monkeypatch.setattr("coir.servicos.estado.os.path.isdir", troca_no_meio)
    estado.conferir_pasta_escolhida()
    assert estado.dados == escolhida and estado.outra_pasta is None


def test_trocar_esquece_o_aviso_de_migracao_da_outra_pasta(estado: Estado, escolhida: Path) -> None:
    estado.migracao = Migracao("0013", "0014", None)
    estado.trocar_dados(escolhida, AGORA)
    assert estado.migracao is None


# -------------------------------------------------------------------------------------- a tela
@pytest.mark.asyncio
async def test_a_faixa_aparece_em_todas_as_telas_e_troca_a_pasta(
    estado: Estado, escolhida: Path, configuracao_temporaria: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    da_variavel = estado.dados
    bloqueios: list[str] = []
    trocar = estado.trocar_dados

    def espiar(pasta: Path, agora: datetime) -> None:
        bloqueios.append(ocupado.SITUACAO.texto)
        trocar(pasta, agora)

    monkeypatch.setattr(estado, "trocar_dados", espiar)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/importar")
        await user.should_see(marker="faixa-outra-pasta", retries=ESPERA)
        await user.should_see(f"Em uso agora: {da_variavel}")
        await user.should_see(f"Última escolhida no programa: {escolhida}")
        await user.should_see("A variável COIR_DADOS do Windows vale mais")
        await user.should_see("Titular da Variável")
        user.find(marker="usar-pasta-escolhida").click()
        await user.should_see("Titular da Escolhida", retries=ESPERA)
        await user.should_see("Ela vale até fechar o programa")
        await asyncio.sleep(0.3)
        assert not _marcado(user, "faixa-outra-pasta")
        assert estado.dados == escolhida and bloqueios == ["Abrindo a pasta de dados"]
        # a partir daqui vale o aviso de Configurações sobre a próxima abertura
        await user.open("/configuracoes")
        await user.should_see(marker="variavel-diferente")
        await asyncio.sleep(0.3)
        assert not _marcado(user, "faixa-outra-pasta")
    assert os.environ[VAR_DADOS] == str(da_variavel)
    assert _gravada(configuracao_temporaria) == str(escolhida)


@pytest.mark.parametrize("rota", ["/configuracoes", "/inicio"])
@pytest.mark.asyncio
async def test_nao_repete_o_aviso_da_variavel_nas_telas_que_ja_o_mostram(
    estado: Estado, rota: str
) -> None:
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open(rota)
        await user.should_see(marker="faixa-outra-pasta", retries=ESPERA)
        await asyncio.sleep(0.3)
        assert not _marcado(user, "variavel-igual") and not _marcado(user, "variavel-diferente")
        user.find(marker="continuar-pasta-em-uso").click()
        await user.should_see(marker="variavel-igual", retries=ESPERA)
        await asyncio.sleep(0.3)  # a faixa se refaz no próximo ciclo da janela
        assert not _marcado(user, "faixa-outra-pasta")


@pytest.mark.asyncio
async def test_continuar_na_pasta_em_uso_grava_a_escolha_e_o_aviso_nao_volta(
    estado: Estado, configuracao_temporaria: Path
) -> None:
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/")
        await user.should_see(marker="faixa-outra-pasta", retries=ESPERA)
        user.find(marker="continuar-pasta-em-uso").click()
        await user.should_see("A pasta em uso passou a ser a escolhida.")
        await asyncio.sleep(0.3)
        assert not _marcado(user, "faixa-outra-pasta")
        assert _gravada(configuracao_temporaria) == str(estado.dados)
        await user.open("/")  # outra abertura
        await asyncio.sleep(0.3)
        assert not _marcado(user, "faixa-outra-pasta")


@pytest.mark.asyncio
async def test_pasta_inacessivel_avisa_sem_oferecer_a_troca(estado: Estado, tmp_path: Path) -> None:
    sumiu = tmp_path / "pendrive" / "dados"
    salvar_dados_dir(sumiu)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/")
        await user.should_see(marker="pasta-indisponivel", retries=ESPERA)
        await user.should_see(f"Última escolhida no programa: {sumiu}")
        assert not _marcado(user, "usar-pasta-escolhida")
        assert _marcado(user, "continuar-pasta-em-uso")
    assert not sumiu.exists()


@pytest.mark.asyncio
async def test_troca_que_falha_avisa_e_fica_na_pasta_em_uso(
    estado: Estado, escolhida: Path, configuracao_temporaria: Path
) -> None:
    antes = estado.dados
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/")
        await user.should_see(marker="usar-pasta-escolhida", retries=ESPERA)
        (escolhida / "coir.db").write_bytes(b"nao e um banco do SQLite, e sim outro arquivo")
        user.find(marker="usar-pasta-escolhida").click()
        await user.should_see("Não foi possível usar a pasta", retries=ESPERA)
        assert _marcado(user, "faixa-outra-pasta")
    assert estado.dados == antes and _gravada(configuracao_temporaria) == str(escolhida)


@pytest.mark.asyncio
async def test_sem_divergencia_nada_aparece(
    estado: Estado, escolhida: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.delenv(VAR_DADOS)
    certo = Estado(escolhida / "coir.db")
    certo.agora = lambda: AGORA
    async with user_simulation(lambda: montar(certo)) as user:
        await user.open("/configuracoes")
        await user.should_see("Trocar a pasta")
        await asyncio.sleep(0.3)
        assert not _marcado(user, "faixa-outra-pasta")


@pytest.mark.asyncio
async def test_aberto_em_outra_pasta_sem_a_variavel_nao_culpa_a_variavel(
    estado: Estado, monkeypatch: pytest.MonkeyPatch
) -> None:
    """``coir ui --banco``: a pasta é outra por pedido de quem abriu."""
    monkeypatch.delenv(VAR_DADOS)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/")
        await user.should_see("O COIR foi aberto com outra pasta.", retries=ESPERA)
        await user.should_not_see(VAR_DADOS)


@pytest.mark.asyncio
async def test_banco_que_nao_abre_mostra_tambem_a_pasta_escolhida(
    estado: Estado, escolhida: Path
) -> None:
    async with user_simulation(lambda: montar_erro(estado, "banco mais novo")) as user:
        await user.open("/")
        await user.should_see(marker="erro-abertura")
        await user.should_see(f"Última escolhida no programa: {escolhida}", retries=ESPERA)
        assert not _marcado(user, "usar-pasta-escolhida")  # só informa
