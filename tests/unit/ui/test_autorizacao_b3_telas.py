"""A pergunta antes da primeira consulta à bolsa (ADR 0006), em cada caminho das telas: abertura,
importação, "Baixar nomes", "Coletar agora" e a retirada em Atualizações. A bolsa simulada conta
os pedidos."""

import asyncio
import threading
from dataclasses import dataclass
from pathlib import Path

import pytest
from nicegui import ElementFilter, ui
from nicegui.testing import User
from nicegui.testing.user_simulation import user_simulation
from sqlalchemy import select

from coir.config import AutorizacaoB3, autorizacao_b3, salvar_autorizacao_b3
from coir.db.modelos import Operacao, TickerHistorico, Titular
from coir.db.sessao import conectar
from coir.parsing.extrair import ResultadoExtracao
from coir.servicos import coleta_b3, manutencao
from coir.servicos.cadastros import adicionar_titular
from coir.servicos.estado import Estado
from coir.servicos.notas import listar
from coir.ui.app import montar
from tests.apoio import cpf_de_teste
from tests.unit.test_coleta_b3 import BolsaFalsa
from tests.unit.ui.test_telas import AGORA, ESPERA, _estado, _importar_a_pasta, notas


@dataclass
class LancamentoFalso:
    ids: tuple[int, ...]


def _pronto(tmp_path: Path, com_nota: bool = False) -> tuple[Estado, BolsaFalsa]:
    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    bolsa = BolsaFalsa()
    estado.baixar_b3 = bolsa
    if com_nota:
        estado.pasta_notas.mkdir()
        origem = notas()[0]
        (estado.pasta_notas / f"{origem.stem}.pdf").write_bytes(origem.read_bytes())
    return estado, bolsa


async def _ate_coletar(bolsa: BolsaFalsa, dados: Path) -> None:
    for _ in range(ESPERA * 5):
        if bolsa.pedidos and coleta_b3.situacao(dados).data is not None:
            return
        await asyncio.sleep(0.1)
    raise AssertionError("a coleta autorizada não aconteceu")


async def _abrir(user: User, rota: str) -> None:
    await user.open(rota)
    await asyncio.sleep(0.2)


@pytest.mark.asyncio
async def test_abertura_pergunta_e_fechar_nao_autoriza(
    tmp_path: Path, sem_resposta_b3: None
) -> None:
    estado, bolsa = _pronto(tmp_path)
    async with user_simulation(lambda: montar(estado)) as user:
        await _abrir(user, "/atualizacoes")
        await _abrir(user, "/atualizacoes")  # página recarregada antes de responder: continua
        await user.should_see(coleta_b3.PERGUNTA)
        for rotulo, texto in coleta_b3.EXPLICACAO:
            await user.should_see(rotulo)
            await user.should_see(texto)
        user.find(marker="b3-depois").click()
        await user.should_see("ainda sem a sua resposta")
        assert autorizacao_b3() is AutorizacaoB3.NAO_PERGUNTADO
        await _abrir(user, "/darf")  # na mesma abertura, não insiste
        await user.should_not_see(marker="b3-sim")
    assert bolsa.pedidos == []


@pytest.mark.asyncio
async def test_abertura_autorizada_na_pergunta_coleta_em_segundo_plano(
    tmp_path: Path, sem_resposta_b3: None
) -> None:
    estado, bolsa = _pronto(tmp_path)
    async with user_simulation(lambda: montar(estado)) as user:
        await _abrir(user, "/atualizacoes")
        user.find(marker="b3-sim").click()
        await user.should_see("em segundo plano", retries=ESPERA)
        await _ate_coletar(bolsa, tmp_path)
    assert autorizacao_b3() is AutorizacaoB3.AUTORIZADO


@pytest.mark.asyncio
async def test_topo_mostra_o_andamento_em_qualquer_tela_e_diz_quando_termina(
    tmp_path: Path,
) -> None:
    """A coleta ao abrir demora minutos: o topo mostra que ela continua, troca de tela inclusive,
    e some com o aviso de como terminou."""
    estado, bolsa = _pronto(tmp_path)
    liberar = threading.Event()

    def baixar(url: str) -> bytes:
        liberar.wait(20)
        return bolsa(url)

    estado.baixar_b3 = baixar
    assert estado.coletar_b3_ao_abrir() is not None
    async with user_simulation(lambda: montar(estado)) as user:
        await _abrir(user, "/atualizacoes")
        await user.should_see("Atualizando os dados da B3", retries=ESPERA)
        tarefa = estado.segundo_plano.atual
        assert tarefa is not None
        tarefa.avancar(3, 12)
        await user.should_see("Atualizando os dados da B3 · 3 de 12", retries=ESPERA)
        [barra] = user.find(marker="andamento-barra").elements
        assert isinstance(barra, ui.linear_progress) and barra.value == 0.25
        assert "indeterminate" not in barra.props
        user.find(marker="menu/darf").click()
        await user.should_see("Atualizando os dados da B3 · 3 de 12", retries=ESPERA)
        liberar.set()
        await user.should_see("Dados da B3 atualizados.", retries=ESPERA)
        await user.should_not_see(marker="andamento", retries=ESPERA)


@pytest.mark.asyncio
async def test_recusado_nao_e_perguntado_de_novo_ao_reabrir(
    tmp_path: Path, sem_resposta_b3: None
) -> None:
    estado, bolsa = _pronto(tmp_path)
    async with user_simulation(lambda: montar(estado)) as user:
        await _abrir(user, "/atualizacoes")
        user.find(marker="b3-nao").click()
        await user.should_see("continua com os dados que já tem")
        await user.should_see("Consulta à B3: não autorizada")  # a tela aberta se redesenha
    assert autorizacao_b3() is AutorizacaoB3.RECUSADO
    reaberto, outra_bolsa = _estado(tmp_path / "coir.db"), BolsaFalsa()
    reaberto.baixar_b3 = outra_bolsa
    assert reaberto.coletar_b3_ao_abrir() is None
    async with user_simulation(lambda: montar(reaberto)) as user:
        await _abrir(user, "/atualizacoes")
        await user.should_not_see(marker="b3-sim")
        await user.should_see("Consulta à B3: não autorizada")
        await user.should_see(marker="enviar-cadastro-b3")  # o cadastro por arquivo continua
    assert bolsa.pedidos == outra_bolsa.pedidos == []


@pytest.mark.asyncio
@pytest.mark.parametrize("recusou", [False, True])
async def test_importar_sem_autorizacao_grava_as_notas_sem_consultar(
    recusou: bool, tmp_path: Path, sem_resposta_b3: None
) -> None:
    estado, bolsa = _pronto(tmp_path, com_nota=True)
    if recusou:
        salvar_autorizacao_b3(False)
    estado.perguntou_b3 = False
    async with user_simulation(lambda: montar(estado)) as user:
        await _abrir(user, "/importar")
        if not recusou:  # sem notas no banco ainda: a abertura já perguntou, e ficou para depois
            user.find(marker="b3-depois").click()
            estado.perguntou_b3 = False  # como quem abre o COIR pela primeira vez
        await _importar_a_pasta(user)
        await user.should_see("notas gravadas", retries=ESPERA)
        assert len(listar(estado.banco, None, None)) == 1
        if recusou:
            await asyncio.sleep(0.5)
            await user.should_not_see(marker="b3-sim")
        else:  # a pergunta só vem depois de gravar
            await user.should_see(marker="b3-sim", retries=ESPERA)
        assert bolsa.pedidos == []
        if not recusou:
            user.find(marker="b3-sim").click()
            await _ate_coletar(bolsa, tmp_path)
    # o que iria à B3: só os ativos da nota, e não as trocas de código do pacote, que a
    # importação grava no banco para todas as empresas
    with conectar(estado.banco) as fabrica, fabrica() as s:
        da_nota = set(s.scalars(select(Operacao.papel)))
        historico = set(s.scalars(select(TickerHistorico.ticker)))
    assert da_nota and len(historico) > 100
    assert coleta_b3.tickers_do_banco(estado.banco) == da_nota


@pytest.mark.asyncio
async def test_autorizar_depois_de_importar_mantem_o_desfazer(
    tmp_path: Path, sem_resposta_b3: None, monkeypatch: pytest.MonkeyPatch
) -> None:
    """O evento que a coleta autorizada trouxe é da mesma importação."""
    estado, _bolsa = _pronto(tmp_path, com_nota=True)
    estado.perguntou_b3 = True  # a da abertura já foi vista
    chamadas: list[int] = []

    def lancar(_todos: bool = False) -> LancamentoFalso:
        chamadas.append(1)
        if len(chamadas) == 1:
            estado.perguntou_b3 = False
            return LancamentoFalso(())
        with conectar(estado.banco) as fabrica, fabrica() as s:  # grava, como um evento gravaria
            s.add(Titular(cpf="9" * 11, nome="Gravação no lugar do evento"))
            s.commit()
        return LancamentoFalso((1,))

    monkeypatch.setattr(estado, "lancar_eventos_automaticos", lancar)
    async with user_simulation(lambda: montar(estado)) as user:
        await _abrir(user, "/importar")
        await _importar_a_pasta(user)
        await user.should_see(marker="b3-sim", retries=ESPERA * 3)
        user.find(marker="b3-sim").click()
        for _ in range(ESPERA * 5):
            feita = estado.importacao
            if len(chamadas) == 2 and feita is not None and "evento automático" in feita.texto:
                break
            await asyncio.sleep(0.1)
        feita = estado.importacao
        assert feita is not None and "1 evento automático" in feita.texto
        assert manutencao.por_que_nao_desfaz(estado.banco, feita) is None
        await user.should_see(marker="desfazer-importacao", retries=ESPERA)


@pytest.mark.asyncio
async def test_baixar_nomes_sem_autorizacao_abre_a_pergunta(
    tmp_path: Path, sem_resposta_b3: None
) -> None:
    salvar_autorizacao_b3(False)
    estado, bolsa = _pronto(tmp_path, com_nota=True)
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
        await _abrir(user, "/importar")
        await _importar_a_pasta(user)
        await user.should_see(marker="baixar-nomes-b3", retries=ESPERA)
        user.find(marker="baixar-nomes-b3").click()
        await user.should_see(marker="b3-sim", retries=ESPERA)
        assert bolsa.pedidos == []
        user.find(marker="b3-sim").click()
        for _ in range(ESPERA * 5):
            if any("COTAHIST" in u for u in bolsa.pedidos):
                break
            await asyncio.sleep(0.1)
    assert any("COTAHIST" in u for u in bolsa.pedidos)


@pytest.mark.asyncio
async def test_coletar_agora_pergunta_e_a_retirada_volta_a_bloquear(
    tmp_path: Path, sem_resposta_b3: None
) -> None:
    salvar_autorizacao_b3(False)
    estado, bolsa = _pronto(tmp_path)
    async with user_simulation(lambda: montar(estado)) as user:
        await _abrir(user, "/atualizacoes")
        user.find(marker="coletar-b3").click()
        await user.should_see(marker="b3-sim")
        assert bolsa.pedidos == []
        user.find(marker="b3-sim").click()  # autoriza e faz o que o botão pedia
        await user.should_see("Tabelas da B3 atualizadas", retries=ESPERA)
        await user.should_see("autorizada por você")
        assert bolsa.pedidos
        bolsa.pedidos.clear()
        user.find(marker="retirar-b3").click()
        await user.should_see("Autorização retirada")
        assert autorizacao_b3() is AutorizacaoB3.RECUSADO
        user.find(marker="coletar-b3").click()
        await asyncio.sleep(0.5)
        user.find(marker="coletar-b3").click()  # clique repetido: uma pergunta só
        await asyncio.sleep(0.5)
        with user:
            abertas = [d for d in ElementFilter(kind=ui.dialog, marker="autorizar-b3") if d.value]
        assert len(abertas) == 1
    assert bolsa.pedidos == []


@pytest.mark.asyncio
async def test_escolha_que_nao_grava_nao_autoriza(
    tmp_path: Path, sem_resposta_b3: None, monkeypatch: pytest.MonkeyPatch
) -> None:
    from coir.ui import autorizacao_b3 as pergunta

    def presa(_sim: bool) -> None:
        raise PermissionError("arquivo preso")

    monkeypatch.setattr(pergunta, "salvar_autorizacao_b3", presa)
    estado, bolsa = _pronto(tmp_path)
    async with user_simulation(lambda: montar(estado)) as user:
        await _abrir(user, "/atualizacoes")
        user.find(marker="b3-sim").click()
        await user.should_see("A escolha não foi gravada")
        await asyncio.sleep(0.3)
    assert bolsa.pedidos == [] and autorizacao_b3() is AutorizacaoB3.NAO_PERGUNTADO
