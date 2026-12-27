"""Tela Cadastros: a aba Termo (data da liquidação informada) e a custódia de opção, futuro e
posição vendida na aba Saldos iniciais."""

import asyncio
import sqlite3
from datetime import date, datetime
from decimal import Decimal as D
from pathlib import Path
from typing import Any

import pytest
from nicegui import ui
from nicegui.testing import User
from nicegui.testing.user_simulation import user_simulation

from coir.servicos import eventos, termo_informado
from coir.servicos.estado import Estado
from coir.ui.app import montar
from tools.banco_demo import criar

ESPERA = 80


@pytest.fixture
def banco(tmp_path: Path) -> Path:
    return criar(tmp_path)


@pytest.fixture
def termo(banco: Path) -> Path:
    """A compra de 300 GGBR4 de 18/04/2008 vira termo de 60 dias, que vence em 17/06/2008."""
    with sqlite3.connect(banco) as con:
        con.execute("update operacao set mercado='TERMO', prazo_termo_dias=60 where id=1")
    con.close()
    return banco


def _estado(banco: Path) -> Estado:
    estado = Estado(banco)
    estado.agora = lambda: datetime(2026, 12, 27, 12)
    estado.escolher_padrao(date(2026, 12, 27))
    return estado


def _linhas(user: User) -> list[dict[str, Any]]:
    grade = user.find(marker="grade-termo").elements.pop()
    assert isinstance(grade, ui.aggrid)
    return grade.options["rowData"]


async def _abrir_contrato(user: User) -> None:
    await user.open("/cadastros")
    user.find(marker="aba-termo").click()
    await user.should_see(marker="grade-termo", retries=ESPERA)
    user.find(marker="grade-termo").trigger("rowClicked", {"data": {"_chave": 0}})


@pytest.mark.asyncio
async def test_informar_trocar_e_apagar_a_data_do_termo(termo: Path) -> None:
    estado = _estado(termo)
    async with user_simulation(lambda: montar(estado)) as user:
        await _abrir_contrato(user)
        await user.should_see("vence em 17/06/2008", retries=ESPERA)
        user.find(marker="termo-salvar").click()
        await user.should_see("Informe ao menos uma data.", retries=ESPERA)
        user.find(marker="termo-data-0").type("2008-05-03")  # sábado
        user.find(marker="termo-salvar").click()
        await user.should_see("não é dia de pregão", retries=ESPERA)
        user.find(marker="termo-data-0").clear().type("2008-05-05")  # sem quantidade: tudo
        user.find(marker="termo-salvar").click()
        await user.should_see("1 data gravada.", retries=ESPERA)
        linha: dict[str, Any] = {}
        for _ in range(ESPERA):  # a grade antiga fica até a releitura terminar
            [linha] = _linhas(user)
            if "informada por você" in linha.values():
                break
            await asyncio.sleep(0.1)
        assert "05/05/2008" in linha.values() and "informada por você" in linha.values()
        [contrato] = _contratos(estado)
        assert [(p.data, p.quantidade) for p in contrato.informadas] == [(date(2008, 5, 5), D(300))]

        user.find(marker="grade-termo").trigger("rowClicked", {"data": {"_chave": 0}})
        await user.should_see(marker="termo-apagar", retries=ESPERA)
        user.find(marker="termo-apagar").click()
        await user.should_see("Data apagada.", retries=ESPERA)
        [contrato] = _contratos(estado)
        assert contrato.informadas == ()


def _contratos(estado: Estado) -> list[termo_informado.ContratoTermo]:
    return termo_informado.contratos(estado.banco, 1, estado.entradas(), estado.fiscais.calendario)


@pytest.mark.asyncio
async def test_sem_operacao_a_termo(banco: Path) -> None:
    async with user_simulation(lambda: montar(_estado(banco))) as user:
        await user.open("/cadastros")
        user.find(marker="aba-termo").click()
        await user.should_see("Nenhuma operação a termo nas notas.", retries=ESPERA)


@pytest.mark.asyncio
async def test_custodia_de_opcao_futuro_e_vendida(banco: Path) -> None:
    """Os campos aparecem só para quem precisa deles: a ação comprada continua com quatro."""
    async with user_simulation(lambda: montar(_estado(banco))) as user:
        await user.open("/cadastros")
        user.find(marker="aba-saldos").click()
        await user.should_see("Custódia em 31/12", retries=ESPERA)
        await user.should_not_see(marker="custodia-vencimento-0")
        await user.should_not_see(marker="custodia-limite-0")

        def lado(i: int, valor: str) -> None:
            campo = user.find(marker=f"custodia-lado-{i}").elements.pop()
            assert isinstance(campo, ui.select)
            with user:
                campo.set_value(valor)

        user.find(marker="custodia-ticker-0").type("PETR4")
        lado(0, "V")
        await user.should_see(marker="custodia-limite-0")
        await user.should_see("Valor recebido (R$)")
        user.find(marker="custodia-quantidade-0").type("1.000")
        user.find(marker="custodia-valor-0").type("15.000,00")
        with user:
            limite = user.find(marker="custodia-limite-0").elements.pop()
            assert isinstance(limite, ui.select)
            limite.set_value("S")

        user.find(marker="custodia-ticker-1").type("PETRA300")
        user.find(marker="custodia-quantidade-1").type("100")
        user.find(marker="custodia-valor-1").type("52,00")

        user.find(marker="custodia-ticker-2").type("WINJ26")
        await user.should_see("Ajustes acumulados (R$)")
        user.find(marker="custodia-quantidade-2").type("2")
        user.find(marker="gravar-custodia").click()  # em branco é diferente de zero
        await user.should_see("WINJ26, ajustes acumulados: valor inválido", retries=ESPERA)
        user.find(marker="custodia-valor-2").type("-150,00")
        user.find(marker="custodia-vencimento-2").type("2026-04-15")
        assert eventos.listar(banco, 1) == []
        user.find(marker="gravar-custodia").click()
        await user.should_see("3 ativos lançados na custódia", retries=ESPERA)
        await user.should_see("1.000 ações vendidas · recebido 15.000,00 · vendas no limite",
                              retries=ESPERA)  # fmt: skip
        await user.should_see("100 opções, vencimento em 16/01/2026 · custo 52,00")
        await user.should_see("2 contratos comprados, vencimento em 15/04/2026")
        await user.should_not_see(marker="custodia-limite-0")  # a linha voltou ao começo
    lidos = {e.dados.ticker: e.dados for e in eventos.listar(banco, 1)}
    assert lidos["PETR4"].vendas_no_limite is True and lidos["WINJ26"].valor == -150


@pytest.mark.asyncio
async def test_custodia_em_dobro_avisa_e_nao_grava(banco: Path) -> None:
    async with user_simulation(lambda: montar(_estado(banco))) as user:
        await user.open("/cadastros")
        user.find(marker="aba-saldos").click()
        user.find(marker="custodia-ticker-0").type("GGBR4")
        user.find(marker="custodia-quantidade-0").type("300")
        user.find(marker="custodia-valor-0").type("1000")
        user.find(marker="gravar-custodia").click()
        await user.should_see("somaria em dobro", retries=ESPERA)
    assert eventos.listar(banco, 1) == []
