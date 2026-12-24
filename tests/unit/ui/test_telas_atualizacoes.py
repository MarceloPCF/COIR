"""Tela Atualizações: o histórico antigo trazido de uma versão anterior, os selos e os avisos que
também vão ao sino e ao Painel. Tabelas sintéticas; nenhuma consulta à rede."""

import asyncio
from datetime import datetime, timedelta
from pathlib import Path

import pytest
from nicegui import ui
from nicegui.element import Element
from nicegui.testing import User
from nicegui.testing.user_interaction import UserInteraction
from nicegui.testing.user_simulation import user_simulation

from coir.servicos import coleta_b3
from coir.servicos.cadastros import adicionar_titular
from coir.servicos.estado import Estado
from coir.ui import dialogos
from coir.ui.app import montar
from tests.apoio import cpf_de_teste
from tests.unit.test_historico_b3 import tabelas_antigas, zip_antigo
from tests.unit.ui.test_telas import AGORA, ESPERA, _estado

FALTA = "Falta o histórico antigo da B3"


def _pronto(tmp_path: Path) -> Estado:
    estado = _estado(tmp_path / "dados" / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    return estado


def _texto(user: User, marca: str) -> str:
    [rotulo] = user.find(marker=marca).elements
    assert isinstance(rotulo, ui.label)
    return rotulo.text


async def _ve(user: User, texto: str) -> bool:
    try:
        await user.should_see(texto, retries=1)
    except AssertionError:
        return False
    return True


@pytest.mark.asyncio
async def test_traz_o_historico_da_pasta_antiga_e_o_aviso_some(tmp_path: Path) -> None:
    estado = _pronto(tmp_path)
    tabelas_antigas(tmp_path / "COIR-antigo" / "_internal" / "data")
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/atualizacoes")
        assert _texto(user, "selo-historico") == "Falta"
        assert FALTA in {p.rotulo for p in estado.pendencias()}
        user.find(marker="trazer-historico").click()
        await user.should_see("Trazer o histórico da versão anterior")
        [trazer] = user.find(marker="historico-confirmar").elements
        assert isinstance(trazer, ui.button) and not trazer.enabled
        campo = user.find(marker="historico-caminho")
        campo.type(str(tmp_path / "COIR-antigo")).trigger("keydown.enter")
        await user.should_see("Tabelas de 11/11/2026: 1 eventos e 2 proventos.", retries=ESPERA)
        assert trazer.enabled
        user.find(marker="historico-confirmar").click()
        await user.should_see("Histórico em uso: 1 evento(s) e 2 provento(s) a mais",
                              retries=ESPERA)  # fmt: skip
        assert _texto(user, "selo-historico") == "Em uso"
        await user.should_see("Em uso: pacote de 11/11/2026")
        await user.should_not_see(marker="sem-versao-anterior")
    assert FALTA not in {p.rotulo for p in estado.pendencias()}
    assert coleta_b3.situacao(estado.dados).data is None  # trazer não é coletar


@pytest.mark.asyncio
async def test_escolhe_o_zip_pela_janela_do_windows(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    estado = _pronto(tmp_path)
    arquivo = zip_antigo(tmp_path / "coir.zip", tabelas_antigas(tmp_path / "origem"))

    async def escolher(_inicial: Path | None = None) -> Path:
        return arquivo

    monkeypatch.setattr(dialogos, "escolher_zip", escolher)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/atualizacoes")
        user.find(marker="trazer-historico").click()
        user.find(marker="historico-zip").click()
        await user.should_see("Tabelas de 11/11/2026", retries=ESPERA)


@pytest.mark.asyncio
async def test_caminho_que_nao_serve_diz_por_que_e_nao_deixa_trazer(tmp_path: Path) -> None:
    estado = _pronto(tmp_path)
    tabelas_antigas(tmp_path / "boa")
    (tmp_path / "vazia").mkdir()
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/atualizacoes")
        user.find(marker="trazer-historico").click()
        [trazer] = user.find(marker="historico-confirmar").elements
        [campo] = user.find(marker="historico-caminho").elements
        assert isinstance(trazer, ui.button) and isinstance(campo, ui.input)
        for caminho, texto in (("", "Informe o caminho completo"),
                               ("COIR", "Informe o caminho completo"),
                               (str(tmp_path / "vazia"), "Não há tabelas da B3 em vazia"),
                               (str(tmp_path / "boa"), "Tabelas de 11/11/2026")):  # fmt: skip
            campo.set_value(caminho)
            user.find(marker="historico-caminho").trigger("keydown.enter")
            await user.should_see(texto, retries=ESPERA)
        assert trazer.enabled
        campo.set_value(str(tmp_path / "vazia"))  # outro caminho: o achado de antes não vale
        assert not trazer.enabled


@pytest.mark.asyncio
async def test_quem_nao_tem_versao_anterior_dispensa_o_aviso(tmp_path: Path) -> None:
    estado = _pronto(tmp_path)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/atualizacoes")
        [opcao] = user.find(marker="sem-versao-anterior").elements
        assert isinstance(opcao, ui.checkbox) and not opcao.value
        opcao.set_value(True)
        assert FALTA not in {p.rotulo for p in estado.pendencias()}
        opcao.set_value(False)
        assert FALTA in {p.rotulo for p in estado.pendencias()}


@pytest.mark.asyncio
@pytest.mark.parametrize("lugar", ["painel", "sino"])
async def test_os_avisos_vao_ao_sino_e_ao_painel_e_levam_a_tela(tmp_path: Path, lugar: str) -> None:
    estado = _pronto(tmp_path)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/")
        await user.should_see("Pendências", retries=ESPERA)
        achados: set[Element] = set()
        no_painel: list[Element] = []
        for _ in range(ESPERA):  # o sino e o Painel contam cada um na sua vez, em qualquer ordem
            achados = user.find(FALTA).elements if await _ve(user, FALTA) else set()
            no_painel = [e for e in achados if isinstance(e, ui.label)]
            if no_painel and len(achados) > len(no_painel):
                break
            await asyncio.sleep(0.1)
        assert no_painel and len(achados) > len(no_painel)
        assert all(e.text == FALTA for e in no_painel if isinstance(e, ui.label))  # sem o "1"
        await user.should_see("Tabelas da B3 ainda não coletadas neste computador")
        alvo = no_painel[0]
        if lugar == "sino":  # o texto fica dentro do item, e a simulação não sobe o clique até ele
            [texto] = achados - set(no_painel)
            assert texto.parent_slot is not None
            alvo = texto.parent_slot.parent
            assert isinstance(alvo, ui.item)
        UserInteraction(user, {alvo}, None).click()
        await user.should_see("Histórico antigo da B3", retries=ESPERA)


@pytest.mark.asyncio
async def test_configuracoes_ficou_sem_programa_nem_tabelas(tmp_path: Path) -> None:
    estado = _pronto(tmp_path)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/configuracoes")
        await user.should_see("Pasta de dados")
        for marca in ("atualizar-tudo", "voltar-tabelas", "coletar-b3", "trazer-historico"):
            await user.should_not_see(marker=marca)


@pytest.mark.asyncio
async def test_atualizar_tudo_faz_cada_parte_mesmo_que_outra_falhe(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Sem internet para o pacote e para o programa, a B3 ainda é coletada; no segundo clique do
    dia ela não é consultada de novo. Sem autorização, nada vai para a B3."""
    from coir.config import salvar_autorizacao_b3
    from coir.erros import AtualizacaoError
    from tests.unit.test_coleta_b3 import BolsaFalsa

    def sem_rede(_url: str) -> bytes:
        raise AtualizacaoError("sem internet")

    estado = _pronto(tmp_path)
    bolsa = BolsaFalsa()
    estado.baixar, estado.baixar_b3 = sem_rede, bolsa
    salvar_autorizacao_b3(False)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/atualizacoes")
        user.find(marker="atualizar-tudo").click()
        await user.should_see("Programa: não foi possível verificar: sem internet", retries=ESPERA)
        await user.should_see("CVM e Banco Central: tabelas não atualizadas: sem internet")
        await user.should_see("B3: nada foi consultado, falta a sua autorização")
        assert not bolsa.pedidos
        salvar_autorizacao_b3(True)
        user.find(marker="atualizar-tudo").click()
        await user.should_see("B3: tabelas da B3 atualizadas", retries=ESPERA)
        assert _texto(user, "selo-b3") == "Em dia"
        pedidos = len(bolsa.pedidos)
        assert pedidos
        user.find(marker="atualizar-tudo").click()
        await user.should_see("B3: já coletada hoje", retries=ESPERA)
        assert len(bolsa.pedidos) == pedidos


def test_a_verificacao_guarda_o_dia_e_a_falha_nao_o_perde(tmp_path: Path) -> None:
    from coir.servicos.atualizacao import AtualizacaoError
    from tests.unit.test_atualizacao_referencias import _github, _pacote

    estado = _pronto(tmp_path)
    assert estado.versao_verificada_em() is None
    estado.baixar = _github(_pacote(tmp_path))
    nova = estado.verificar_versao()
    assert nova is not None and nova.versao == "99.0.0"
    assert estado.versao_verificada_em() == AGORA.date()
    assert "Versão 99.0.0 do COIR disponível" in estado.atualizacoes().avisos

    def sem_rede(_url: str) -> bytes:
        raise AtualizacaoError("sem internet")

    estado.baixar = sem_rede
    depois: datetime = AGORA + timedelta(days=40)
    estado.agora = lambda: depois
    with pytest.raises(AtualizacaoError):
        estado.verificar_versao()
    assert estado.versao_verificada_em() == AGORA.date()
    estado.versao_nova = None
    assert "Versão nova do COIR não verificada há 40 dias" in estado.atualizacoes().avisos


def test_com_a_fonte_da_bolsa_desligada_nao_se_fala_da_b3(tmp_path: Path) -> None:
    estado = _pronto(tmp_path)
    estado.fonte_b3 = False
    situacao = estado.atualizacoes()
    assert situacao.bolsa is None and situacao.historico is None
    assert not [a for a in situacao.avisos if "B3" in a]
