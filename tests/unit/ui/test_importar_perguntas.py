"""Tela Importar: a pasta só é importada depois de mostrada, o titular novo só entra com
confirmação, a nota que já está em outra conta é perguntada e a importação pode ser desfeita
(pedidos do usuário de 16 e 17/12/2026)."""

import asyncio
import shutil
from collections.abc import Callable
from datetime import datetime
from pathlib import Path

import pytest
from nicegui import ui
from nicegui.elements.upload_files import SmallFileUpload
from nicegui.testing.user import User
from nicegui.testing.user_simulation import user_simulation

from coir.parsing.extrair import ResultadoExtracao
from coir.servicos import cadastros, lote, manutencao
from coir.servicos.estado import Estado
from coir.servicos.notas import listar
from coir.ui import dialogos, pastas
from coir.ui.app import montar
from tests.apoio import cpf_de_teste
from tests.unit.test_importador_b3 import movimentacao
from tools.banco_demo import FIXTURES, extrator

AGORA = datetime(2026, 10, 16, 12, 0, 0)
ESPERA = 80
MEU, OUTRO = cpf_de_teste(), cpf_de_teste("111444777")
XP, RICO = "xp_2026_08_bovespa", "rico_2015_11_bovespa"


def _leitor(**cpfs: str) -> Callable[[Path], ResultadoExtracao]:
    return lambda caminho: extrator(cpfs[caminho.stem])(caminho)


@pytest.fixture
def estado(tmp_path: Path) -> Estado:
    e = Estado(tmp_path / "dados" / "coir.db")
    e.agora = lambda: AGORA
    e.preparar(AGORA)
    cadastros.adicionar_titular(e.banco, MEU, "Titular da Casa")
    e.extrator = _leitor(**{XP: MEU, RICO: OUTRO})
    return e


def _na_pasta(estado: Estado, *nomes: str) -> None:
    estado.pasta_notas.mkdir(exist_ok=True)
    for n in nomes:
        shutil.copy(FIXTURES / f"{n}.txt", estado.pasta_notas / f"{n}.pdf")


def _marcado(user: User, marca: str) -> bool:
    """A marca está na tela?"""
    try:
        return bool(user.find(marker=marca).elements)
    except AssertionError:
        return False


def _apagar_janelas_fechadas(user: User) -> None:
    """A simulação enxerga a janela já fechada; no navegador ela some."""
    for marca in ("confirmar-pasta", "titular-novo", "nota-repetida"):
        if _marcado(user, marca):
            for cartao in user.find(marker=marca).elements:
                janela = cartao.parent_slot.parent if cartao.parent_slot else None
                if isinstance(janela, ui.dialog) and not janela.value:
                    janela.delete()


async def _pedir_a_pasta(user: User) -> None:
    _apagar_janelas_fechadas(user)
    user.find(marker="importar-pasta").click()
    await user.should_see(marker="confirmar-pasta", retries=ESPERA)


def _escolher(user: User, indice: int, opcao: str) -> None:
    [radio] = user.find(marker=f"titular-novo-{indice}").elements
    assert isinstance(radio, ui.radio)
    radio.set_value(opcao)


@pytest.mark.asyncio
async def test_a_pasta_so_e_importada_depois_de_mostrada(estado: Estado) -> None:
    _na_pasta(estado, XP)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/importar")
        await _pedir_a_pasta(user)
        await user.should_see(str(estado.pasta_notas))
        await user.should_see("1 PDF novo")
        assert listar(estado.banco, None, None) == []  # o clique na pasta não importa
        user.find(marker="cancelar-pasta").click()
        await asyncio.sleep(0.2)
        assert listar(estado.banco, None, None) == [] and manutencao.backups(estado.banco) == []
        await _pedir_a_pasta(user)
        user.find(marker="confirmar-importar").click()
        await user.should_see("notas gravadas", retries=ESPERA)
        assert len(listar(estado.banco, None, None)) == 1


@pytest.mark.asyncio
async def test_pasta_sem_nada_novo_so_avisa_e_reprocessar_diz_quantos(estado: Estado) -> None:
    _na_pasta(estado, XP)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/importar")
        await _pedir_a_pasta(user)
        user.find(marker="confirmar-importar").click()
        await user.should_see("notas gravadas", retries=ESPERA)
        await user.open("/importar")
        await _pedir_a_pasta(user)
        await user.should_see("Nada novo para importar (1 PDF)")
        await user.should_see("1 já importado: não entra de novo")
        assert not _marcado(user, "confirmar-importar")
        user.find(marker="cancelar-pasta").click()
        [opcao] = user.find(marker="reprocessar").elements
        assert isinstance(opcao, ui.checkbox)
        opcao.set_value(True)
        await _pedir_a_pasta(user)
        await user.should_see("com Reprocessar marcado, o COIR lê de novo")
        user.find(marker="confirmar-importar").click()
        await user.should_see("notas que já estavam no banco", retries=ESPERA)


@pytest.mark.asyncio
async def test_pasta_vazia_mostra_o_caminho(estado: Estado) -> None:
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/importar")
        await _pedir_a_pasta(user)
        await user.should_see("Nenhum PDF nesta pasta")
        await user.should_see(str(estado.pasta_notas))
        assert not _marcado(user, "confirmar-importar")


@pytest.mark.asyncio
async def test_trocar_a_pasta_pela_confirmacao(
    estado: Estado, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """O botão abre a escolha de pasta; a nova fica gravada e nada é importado."""
    _na_pasta(estado, RICO)
    certa = tmp_path / "minhas-notas"
    certa.mkdir()

    async def escolher(_inicial: Path) -> Path:
        return certa

    monkeypatch.setattr(pastas, "escolher_pasta", escolher)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/importar")
        await _pedir_a_pasta(user)
        user.find(marker="trocar-pasta").click()
        await user.should_see("Pasta trocada.", retries=ESPERA)
    assert estado.pasta_notas == certa.resolve() and listar(estado.banco, None, None) == []


@pytest.mark.asyncio
async def test_sem_janela_do_windows_o_trocar_abre_o_campo(
    estado: Estado, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(dialogos, "_powershell", lambda _inicial: None)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/importar")
        await _pedir_a_pasta(user)
        user.find(marker="trocar-pasta").click()
        await asyncio.sleep(0.3)
        [troca] = user.find(marker="pasta_notas-trocar").elements
        assert isinstance(troca, ui.expansion) and troca.value


@pytest.mark.asyncio
async def test_titular_novo_so_entra_com_confirmacao(estado: Estado) -> None:
    _na_pasta(estado, XP, RICO)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/importar")
        await _pedir_a_pasta(user)
        user.find(marker="confirmar-importar").click()
        await user.should_see(marker="titular-novo", retries=ESPERA)
        await user.should_see("FULANO DE TAL")
        await user.should_see(f"CPF {cadastros.mascarar_cpf(OUTRO)} · 1 nota em 1 arquivo")
        for inteiro in (OUTRO, f"{OUTRO[:3]}.{OUTRO[3:6]}.{OUTRO[6:9]}-{OUTRO[9:]}"):
            await user.should_not_see(inteiro)
        user.find(marker="continuar-titular-novo").click()  # sem escolher
        await user.should_see("Escolha o que fazer com as notas de cada titular.")
        user.find(marker="cancelar-titular-novo").click()
        await user.should_see("Importação cancelada: nada foi gravado.")
        assert listar(estado.banco, None, None) == [] and len(estado.titulares()) == 1
        assert manutencao.backups(estado.banco) == []

        await _pedir_a_pasta(user)
        user.find(marker="confirmar-importar").click()
        await user.should_see(marker="continuar-titular-novo", retries=ESPERA)
        _escolher(user, 0, "fora")
        user.find(marker="continuar-titular-novo").click()
        await user.should_see("notas deixadas de fora", retries=ESPERA)
        await user.should_see("deixado de fora")
        assert len(listar(estado.banco, None, None)) == 1 and len(estado.titulares()) == 1

        await _pedir_a_pasta(user)
        user.find(marker="confirmar-importar").click()
        await user.should_see(marker="continuar-titular-novo", retries=ESPERA)
        _escolher(user, 0, "criar")
        user.find(marker="continuar-titular-novo").click()
        await user.should_see("Titular criado pela nota", retries=ESPERA)
        assert len(listar(estado.banco, None, None)) == 2 and len(estado.titulares()) == 2


def _em_contas(estado: Estado, **pdfs: tuple[str, ...]) -> None:
    """Na pasta das notas, um PDF por item: nome=(fixture, conta impressa, CPF[, corretora])."""

    def ler(caminho: Path) -> ResultadoExtracao:
        fixture, conta, cpf, *corretora = pdfs[caminho.stem]
        lido = extrator(cpf)(FIXTURES / f"{fixture}.txt")
        res = ResultadoExtracao()
        for n in lido.notas:
            trocar = {"arquivo": caminho.name, "conta": conta}
            if corretora:
                trocar["corretora"] = corretora[0]
            res.notas.append(n.model_copy(update=trocar))
            res.clientes[res.notas[-1].chave] = lido.clientes[n.chave]
        return res

    estado.extrator = ler
    estado.pasta_notas.mkdir(exist_ok=True)
    for nome in pdfs:
        (estado.pasta_notas / f"{nome}.pdf").write_bytes(nome.encode())


def _ja_importado(estado: Estado, nome: str) -> None:
    arquivo = [estado.pasta_notas / f"{nome}.pdf"]
    lido = lote.ler(estado.banco, arquivo, estado.refs, AGORA, None, estado.extrator)
    assert lote.importar(estado.banco, lido, estado.refs, AGORA).notas_gravadas == 1


@pytest.mark.asyncio
async def test_nota_gravada_com_o_nome_generico_da_corretora_e_explicada(estado: Estado) -> None:
    """Lida antes pelo layout padrão ("CORRETORA nnn"), agora pelo perfil: a mesma pergunta, que
    diz com que nome a nota já está gravada."""
    _em_contas(estado, a=(XP, "111", MEU, "CORRETORA 999"), b=(XP, "111", MEU))
    _ja_importado(estado, "a")
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/importar")
        await _pedir_a_pasta(user)
        user.find(marker="confirmar-importar").click()
        await user.should_see(marker="nota-repetida", retries=ESPERA)
        await user.should_see("1 nota já está no COIR, com o nome antigo da corretora")
        await user.should_see("Já está gravada como CORRETORA 999, conta 111")
        user.find(marker="continuar-nota-repetida").click()
        await user.should_see("notas já em outra conta", retries=ESPERA)
        assert len(listar(estado.banco, None, None)) == 1


@pytest.mark.asyncio
async def test_nota_que_ja_esta_em_outra_conta_so_entra_se_o_usuario_pedir(
    estado: Estado,
) -> None:
    _em_contas(estado, a=(XP, "111", MEU), b=(XP, "222", MEU))
    _ja_importado(estado, "a")
    backups = len(manutencao.backups(estado.banco))
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/importar")
        await _pedir_a_pasta(user)
        user.find(marker="confirmar-importar").click()
        await user.should_see(marker="nota-repetida", retries=ESPERA)
        await user.should_see("1 nota já está no COIR, em outra conta")
        await user.should_see("Já está na conta 111; entraria na conta 222.")
        user.find(marker="cancelar-nota-repetida").click()
        await user.should_see("Importação cancelada: nada foi gravado.")
        assert len(listar(estado.banco, None, None)) == 1
        assert len(manutencao.backups(estado.banco)) == backups

        await _pedir_a_pasta(user)
        user.find(marker="confirmar-importar").click()
        await user.should_see(marker="continuar-nota-repetida", retries=ESPERA)
        [radio] = user.find(marker="nota-repetida-0").elements
        assert isinstance(radio, ui.radio) and radio.value == "fora"  # o padrão seguro
        user.find(marker="continuar-nota-repetida").click()
        await user.should_see("notas já em outra conta", retries=ESPERA)
        await user.should_see("já está em outra conta")
        await user.should_see(marker="info-outra-conta")
        assert len(listar(estado.banco, None, None)) == 1

        await _pedir_a_pasta(user)  # lembrado: nada a importar
        await user.should_see("Nada novo para importar (2 PDFs)")
        user.find(marker="cancelar-pasta").click()
        [opcao] = user.find(marker="reprocessar").elements
        assert isinstance(opcao, ui.checkbox)
        opcao.set_value(True)
        await _pedir_a_pasta(user)
        user.find(marker="confirmar-importar").click()
        await user.should_see(marker="continuar-nota-repetida", retries=ESPERA)
        [radio] = user.find(marker="nota-repetida-0").elements
        assert isinstance(radio, ui.radio)
        radio.set_value("importar")
        user.find(marker="continuar-nota-repetida").click()
        await user.should_see("gravada(s) na conta 222 a seu pedido", retries=ESPERA)
        assert len(listar(estado.banco, None, None)) == 2
        await user.should_see(marker="desfazer-importacao", retries=ESPERA)


@pytest.mark.asyncio
async def test_titular_novo_e_nota_repetida_sao_perguntados_um_depois_do_outro(
    estado: Estado,
) -> None:
    _em_contas(estado, a=(XP, "111", MEU), b=(XP, "222", MEU), c=(RICO, "333", OUTRO),
               d=(RICO, "444", OUTRO))  # fmt: skip
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/importar")
        await _pedir_a_pasta(user)
        user.find(marker="confirmar-importar").click()
        await user.should_see(marker="titular-novo", retries=ESPERA)
        assert not _marcado(user, "nota-repetida")
        _escolher(user, 0, "fora")
        user.find(marker="continuar-titular-novo").click()
        await user.should_see(marker="nota-repetida", retries=ESPERA)
        await user.should_see("1 nota veio duas vezes, em contas diferentes")
        await user.should_see("Também neste lote, na conta 111; entraria na conta 222.")
        assert not _marcado(user, "nota-repetida-1")  # a do titular deixado de fora não conta
        user.find(marker="continuar-nota-repetida").click()
        await user.should_see("notas deixadas de fora", retries=ESPERA)
        assert len(listar(estado.banco, None, None)) == 1 and len(estado.titulares()) == 1


@pytest.mark.asyncio
async def test_pdf_enviado_de_outro_titular_nao_fica_na_pasta_se_cancelar(estado: Estado) -> None:
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/importar")
        [envio] = user.find(marker="enviar-pdfs").elements
        assert isinstance(envio, ui.upload)
        conteudo = (FIXTURES / f"{RICO}.txt").read_bytes()
        await envio.handle_uploads([SmallFileUpload(f"{RICO}.pdf", "application/pdf", conteudo)])
        await user.should_see(marker="titular-novo", retries=ESPERA)
        user.find(marker="cancelar-titular-novo").click()
        await asyncio.sleep(0.2)
    assert not estado.pasta_notas.exists() and len(estado.titulares()) == 1


@pytest.mark.asyncio
async def test_desfazer_a_importacao_pela_tela(estado: Estado) -> None:
    _na_pasta(estado, XP)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/importar")
        assert not _marcado(user, "desfazer-importacao")
        await _pedir_a_pasta(user)
        user.find(marker="confirmar-importar").click()
        await user.should_see(marker="desfazer-importacao", retries=ESPERA)
        await user.open("/notas")
        await user.open("/importar")  # continua lá quando o usuário volta à tela
        user.find(marker="desfazer-importacao").click()
        await user.should_see("Desfazer esta importação?")
        await user.should_see("Os PDFs continuam na pasta")
        assert len(listar(estado.banco, None, None)) == 1  # só a pergunta
        user.find(marker="confirmar-desfazer").click()
        await user.should_see("Importação desfeita.", retries=ESPERA)
        assert not _marcado(user, "desfazer-importacao")
    assert listar(estado.banco, None, None) == []
    assert (estado.pasta_notas / f"{XP}.pdf").is_file()


@pytest.mark.asyncio
async def test_desfazer_some_ou_explica_quando_algo_foi_gravado_depois(estado: Estado) -> None:
    _na_pasta(estado, XP)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/importar")
        await _pedir_a_pasta(user)
        user.find(marker="confirmar-importar").click()
        await user.should_see(marker="desfazer-importacao", retries=ESPERA)
        cadastros.renomear_titular(estado.banco, 1, "Gravado depois")  # outra janela
        user.find(marker="desfazer-importacao").click()
        await user.should_see("algo mais foi gravado no banco")
        assert not _marcado(user, "confirmar-desfazer")
        await user.open("/importar")
        assert not _marcado(user, "desfazer-importacao")
    assert len(listar(estado.banco, None, None)) == 1


@pytest.mark.asyncio
async def test_planilhas_confirmam_a_pasta_com_o_titular_e_podem_ser_desfeitas(
    estado: Estado,
) -> None:
    estado.pasta_b3.mkdir()
    movimentacao(estado.pasta_b3)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/importar")
        user.find(marker="aba-b3").click()
        user.find(marker="importar-pasta-b3").click()
        await user.should_see(marker="confirmar-importar", retries=ESPERA)
        await user.should_see(str(estado.pasta_b3))
        await user.should_see("1 planilha nova")
        await user.should_see("Titular: Titular da Casa")
        estado.invalidar()
        assert estado.proventos()[0] == []
        user.find(marker="confirmar-importar").click()
        await user.should_see(marker="desfazer-importacao", retries=ESPERA)
        assert estado.proventos()[0]
        user.find(marker="importar-pasta-b3").click()
        await user.should_see("Nada novo para importar (1 planilha)", retries=ESPERA)
        user.find(marker="cancelar-pasta").click()
        user.find(marker="desfazer-importacao").click()
        await user.should_see("As planilhas continuam na pasta")
        user.find(marker="confirmar-desfazer").click()
        await user.should_see("Importação desfeita.", retries=ESPERA)
    assert estado.proventos()[0] == []
