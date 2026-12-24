"""Telas da coleta local da B3 (ADR 0006): seção em Atualizações, coleta na importação com o
botão dos nomes de pregão e a frase "Dados da B3 de dd/mm" em DARF e IRPF. B3 simulada."""

import json
import shutil
from pathlib import Path

import pytest
from nicegui import ui
from nicegui.elements.upload_files import SmallFileUpload
from nicegui.testing.user_simulation import user_simulation

from coir import referencias
from coir.config import coletar_ao_abrir
from coir.parsing.extrair import ResultadoExtracao
from coir.servicos import coleta_b3
from coir.servicos.cadastros import adicionar_titular
from coir.servicos.notas import listar
from coir.ui.app import montar
from tests.apoio import cpf_de_teste
from tests.conftest import B3_SINTETICA
from tests.unit.test_coleta_b3 import BOLETIM, CADASTRO, BolsaFalsa, _cotahist, _movimentar
from tests.unit.ui.test_telas import AGORA, ESPERA, _estado, _importar_a_pasta, notas


class BolsaComNome(BolsaFalsa):
    """O COTAHIST de 2008 traz o nome de pregão que a nota fictícia passa a imprimir."""

    def __call__(self, url: str) -> bytes:
        if "COTAHIST" in url:
            self.pedidos.append(url)
            return _cotahist(("20080418", "GGBR4", "GERDAU ALT", "PN N1"))
        return super().__call__(url)


@pytest.mark.asyncio
async def test_atualizacoes_coleta_mostra_a_data_e_guarda_a_opcao_ao_abrir(
    tmp_path: Path,
) -> None:
    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    estado.baixar_b3 = BolsaFalsa()
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/atualizacoes")
        await user.should_see("B3, coletada neste computador")
        await user.should_see("Nenhuma coleta neste computador ainda")
        await user.should_not_see(marker="voltar-b3")
        user.find(marker="coletar-b3").click()
        await user.should_see("Tabelas da B3 atualizadas", retries=ESPERA)
        await user.should_see("Em uso: coleta de 16/10/2026", retries=ESPERA)
        [opcao] = user.find(marker="coletar-b3-ao-abrir").elements
        assert isinstance(opcao, ui.checkbox) and opcao.value
        opcao.set_value(False)
    assert not coletar_ao_abrir()
    assert coleta_b3.situacao(tmp_path).data == AGORA.date()


@pytest.mark.asyncio
async def test_atualizacoes_sem_internet_avisa_e_mantem_as_tabelas(tmp_path: Path) -> None:
    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)  # conftest: a bolsa não responde
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/atualizacoes")
        user.find(marker="coletar-b3").click()
        await user.should_see("Tabelas da B3 não atualizadas (seguem as de antes)", retries=ESPERA)
        await user.should_see("Nenhuma coleta neste computador ainda")
    assert estado.refs.ativos


@pytest.mark.asyncio
async def test_darf_e_irpf_dizem_de_quando_sao_os_dados_da_b3(tmp_path: Path) -> None:
    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    estado.baixar_b3 = BolsaFalsa()
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/darf")
        await user.should_see("Dados da B3 ainda não coletados neste computador")
        estado.coletar_b3()
        for tela in ("/darf", "/declaracao"):
            await user.open(tela)
            await user.should_see("Dados da B3 de 16/10/2026")


@pytest.mark.asyncio
async def test_importar_coleta_e_nome_desconhecido_baixa_os_nomes_do_ano_e_importa_de_novo(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Nome de pregão que as tabelas não conhecem: a tela oferece baixar o COTAHIST só daquele
    ano e importa de novo o arquivo recusado, que então é gravado. Aqui o app lê a pasta local
    de verdade (o conftest a troca pelas tabelas sintéticas), que parte de uma coleta antiga."""
    atual = tmp_path / referencias.PASTA_B3_LOCAL / "atual"
    shutil.copytree(B3_SINTETICA, atual, ignore=shutil.ignore_patterns("*.md"))
    antiga = {"formato": 1, "data": "2026-10-01", "emissores": {}, "falhas": []}
    (atual / "coleta.json").write_text(json.dumps(antiga), encoding="utf-8")
    monkeypatch.setattr(
        referencias, "pasta_b3_local", lambda dados: dados / referencias.PASTA_B3_LOCAL
    )
    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    bolsa = BolsaComNome()
    estado.baixar_b3 = bolsa
    estado.pasta_notas.mkdir()
    origem = notas()[0]
    (estado.pasta_notas / f"{origem.stem}.pdf").write_bytes(origem.read_bytes())
    certo = estado.extrator
    assert certo is not None

    def nome_novo(caminho: Path) -> ResultadoExtracao:
        res = certo(caminho)
        [nota] = res.notas
        negocio = nota.negocios_bovespa[0].model_copy(update={"especificacao": "GERDAU ALT PN N1"})
        res.notas = [nota.model_copy(
            update={"negocios_bovespa": (negocio, *nota.negocios_bovespa[1:])})]  # fmt: skip
        return res

    estado.extrator = nome_novo
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/importar")
        await _importar_a_pasta(user)
        await user.should_see(marker="baixar-nomes-b3", retries=ESPERA)
        await user.should_see("Baixar nomes de 2008 e tentar de novo")
        assert coleta_b3.situacao(tmp_path).data == AGORA.date()  # coletou antes de ler
        assert listar(estado.banco, None, None) == []
        assert not any("COTAHIST" in u for u in bolsa.pedidos)
        user.find(marker="baixar-nomes-b3").click()
        await user.should_not_see(marker="baixar-nomes-b3", retries=ESPERA * 3)
        await user.should_see("gravado", retries=ESPERA)
    assert [u for u in bolsa.pedidos if "COTAHIST" in u] == [
        "https://bvmf.bmfbovespa.com.br/InstDados/SerHist/COTAHIST_A2008.ZIP"
    ]
    assert len(listar(estado.banco, None, None)) == 1


@pytest.mark.asyncio
async def test_importar_sem_internet_le_as_notas_com_as_tabelas_de_antes(tmp_path: Path) -> None:
    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)  # conftest: a bolsa não responde
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    estado.pasta_notas.mkdir()
    origem = notas()[0]
    (estado.pasta_notas / f"{origem.stem}.pdf").write_bytes(origem.read_bytes())
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/importar")
        await _importar_a_pasta(user)
        await user.should_see("Tabelas da B3 não atualizadas", retries=ESPERA)
        await user.should_see("notas gravadas", retries=ESPERA)
    assert len(listar(estado.banco, None, None)) == 1


@pytest.mark.asyncio
async def test_atualizacoes_importa_o_cadastro_e_recusa_o_arquivo_ruim(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    fechadas: list[str] = []  # quem tira o aviso da tela é o navegador, que a simulação não tem
    monkeypatch.setattr(ui.notification, "dismiss",
                        lambda n: fechadas.append(n.message.split(":")[0]))  # fmt: skip
    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    _movimentar(estado.banco, ("DIRR3", AGORA.date()))
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/atualizacoes")
        await user.should_see("Cadastro de ativos: nenhum")
        await user.should_see("fora do cadastro: DIRR3")
        [envio] = user.find(marker="enviar-cadastro-b3").elements
        assert isinstance(envio, ui.upload)
        await envio.handle_uploads([SmallFileUpload("x.csv", "text/csv", CADASTRO[:-60])])
        await user.should_see("Cadastro não importado", retries=ESPERA)
        await user.should_see("Cadastro de ativos: nenhum")
        await envio.handle_uploads([SmallFileUpload("x.csv", "text/csv", CADASTRO)])
        await user.should_see("Cadastro de ativos: 16/10/2026", retries=ESPERA)
        await user.should_not_see("fora do cadastro: DIRR3")
        assert fechadas == ["Cadastro não importado"]  # a recusa não fica ao lado do sucesso
        await envio.handle_uploads([SmallFileUpload("x.csv", "text/csv", CADASTRO)])
        await user.should_see("já estava em uso", retries=ESPERA)
        # no formato de hoje a data vem no nome do arquivo: a tela tem de passá-lo adiante
        nome = "Cadastro de instrumentos-15-10-2026.csv"
        await envio.handle_uploads([SmallFileUpload(nome, "text/csv", BOLETIM)])
        await user.should_see("o cadastro é de 15/10/2026, mais antigo", retries=ESPERA)
    assert coleta_b3.situacao(tmp_path).data is None  # importar não é coletar
