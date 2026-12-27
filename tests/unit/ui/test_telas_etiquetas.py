"""Etiquetas de estratégia nas telas: marcar em Operações e ver o resultado em Resultados."""

import asyncio
import re
from datetime import date, datetime
from decimal import Decimal as D
from pathlib import Path
from typing import Any

import pytest
from nicegui import ui
from nicegui.testing import User
from nicegui.testing.user_simulation import user_simulation

from coir.domain.fiscal import Categoria
from coir.servicos import etiquetas, outros_custos
from coir.servicos.estado import Estado
from coir.servicos.operacoes import livro
from coir.ui.app import montar
from tools.banco_demo import criar

ESPERA = 80


@pytest.fixture
def banco(tmp_path: Path) -> Path:
    return criar(tmp_path)


def _estado(banco: Path, ano: int = 2024) -> Estado:
    estado = Estado(banco)
    estado.agora = lambda: datetime(2026, 10, 16, 12)
    estado.escolher_padrao(date(2026, 10, 16))
    estado.ano = ano
    return estado


def _grade(user: User, marca: str = "grade-operacoes") -> dict[str, Any]:
    grade = user.find(marker=marca).elements.pop()
    assert isinstance(grade, ui.aggrid)
    return grade.options


async def _marcar_na_grade(user: User, ids: list[int]) -> None:
    """As caixas marcadas moram no navegador: a tela pergunta a ele quais são."""
    user.javascript_rules[re.compile(r".*getSelectedRows.*")] = lambda _: ids
    user.find(marker="grade-operacoes").trigger("selectionChanged", {})
    marcadas = "operação marcada" if len(ids) == 1 else "operações marcadas"
    await user.should_see(f"{len(ids)} {marcadas}", retries=ESPERA)


def _por_etiqueta(banco: Path) -> dict[int, str]:
    return {o.id: o.etiqueta for o in livro(banco, 1, None) if o.etiqueta}


@pytest.mark.asyncio
async def test_criar_marcar_filtrar_e_tirar(banco: Path) -> None:
    async with user_simulation(lambda: montar(_estado(banco))) as user:
        await user.open("/operacoes")
        await user.should_see("Criar etiqueta", retries=ESPERA)
        await user.should_not_see(marker="por-etiqueta")
        assert _grade(user)["columnDefs"][-1]["hide"]  # quem não usa não ganha uma coluna vazia
        user.find(marker="abrir-etiquetas").click()
        await user.should_see("Nenhuma etiqueta criada.", retries=ESPERA)
        user.find(marker="nova-etiqueta").type("Milho")
        user.find(marker="criar-etiqueta").click()
        await user.should_see("0 marcações", retries=ESPERA)
        await user.should_see(marker="por-etiqueta", retries=ESPERA)
        assert not _grade(user)["columnDefs"][-1]["hide"]

        linha = next(x for x in _grade(user)["rowData"] if x["c4"] == "CCMH24")
        await _marcar_na_grade(user, [linha["_chave"]])
        user.find(marker="por-etiqueta").click()
        await user.should_see('"Milho" em', retries=ESPERA)
        marcadas = _por_etiqueta(banco)
        assert linha["_chave"] in marcadas and set(marcadas.values()) == {"Milho"}
        await user.should_see("Marque as operações na tabela")  # a seleção não fica para trás

        filtro = user.find(marker="filtro-etiqueta").elements.pop()
        assert isinstance(filtro, ui.select)
        filtro.set_value("Milho")
        assert {x["_chave"] for x in _grade(user)["rowData"]} == set(marcadas)
        filtro.set_value(etiquetas.SEM_ETIQUETA)
        assert not {x["_chave"] for x in _grade(user)["rowData"]} & set(marcadas)
        filtro.set_value("Milho")

        await _marcar_na_grade(user, [linha["_chave"]])
        user.find(marker="tirar-etiqueta").click()
        await user.should_see("Etiqueta tirada de", retries=ESPERA)
        assert _por_etiqueta(banco) == {} and _grade(user)["rowData"] == []


@pytest.mark.asyncio
async def test_janela_renomeia_apaga_com_confirmacao_e_recusa_repetida(banco: Path) -> None:
    ids = [etiquetas.criar(banco, 1, n) for n in ("giro", "longo")]
    etiquetas.marcar(banco, 1, [livro(banco, 1, 2024)[0].id], ids[0])
    async with user_simulation(lambda: montar(_estado(banco))) as user:
        await user.open("/operacoes")
        user.find(marker="abrir-etiquetas").click()
        await user.should_see("1 marcação", retries=ESPERA)
        nome = user.find(marker=f"nome-etiqueta-{ids[0]}")
        nome.clear().type("LONGO")
        user.find(marker=f"renomear-{ids[0]}").click()
        await user.should_see("já existe a etiqueta", retries=ESPERA)
        nome.clear().type("scalp")
        user.find(marker=f"renomear-{ids[0]}").click()
        for _ in range(ESPERA):  # a grade não é texto que o should_see ache
            if "scalp" in {x["c12"] for x in _grade(user)["rowData"]}:
                break
            await asyncio.sleep(0.1)
        assert {x["c12"] for x in _grade(user)["rowData"]} == {"", "scalp"}
        assert set(_por_etiqueta(banco).values()) == {"scalp"}

        user.find(marker=f"apagar-{ids[0]}").click()
        await user.should_see('Apagar "scalp"?', retries=ESPERA)
        assert len(etiquetas.listar(banco, 1)) == 2  # ainda não apagou
        user.find(marker=f"confirmar-apagar-{ids[0]}").click()
        await user.should_not_see('Apagar "scalp"?', retries=ESPERA)
        assert [x.nome for x in etiquetas.listar(banco, 1)] == ["longo"]
        assert _por_etiqueta(banco) == {}


@pytest.mark.asyncio
async def test_aba_por_etiqueta_soma_o_total_da_tela(banco: Path) -> None:
    """2024 dá 2.277,78 (ver test_telas_resultados). Com etiqueta, o milho: 4.590,00 - 1.446,76 -
    1.486,28 = 1.656,96. Sem ela, 620,82: as duas opções que viraram pó (-135,18) e o ajuste de
    756,00, de uma posição aberta em nota que não está no banco."""
    async with user_simulation(lambda: montar(_estado(banco))) as user:
        await user.open("/resultados")
        await user.should_see("Confere com a Apuração mensal do ano.", retries=ESPERA)
        user.find(marker="aba-etiquetas").click()
        await user.should_see(marker="ir-operacoes", retries=ESPERA)

    milho = etiquetas.criar(banco, 1, "Milho")
    etiquetas.marcar(
        banco, 1, [o.id for o in livro(banco, 1, None) if o.ativo.startswith("CCM")], milho
    )
    async with user_simulation(lambda: montar(_estado(banco))) as user:
        await user.open("/resultados")
        await user.should_see("Confere com a Apuração mensal do ano.", retries=ESPERA)
        user.find(marker="aba-etiquetas").click()
        await user.should_see(marker="grade-etiquetas", retries=ESPERA)
        opcoes = _grade(user, "grade-etiquetas")
        assert {x["c0"]: D(x["n3"]) for x in opcoes["rowData"]} == {
            "Milho": D("1656.96"), etiquetas.SEM_ETIQUETA: D("620.82")}  # fmt: skip
        assert opcoes["pinnedBottomRowData"][0]["c3"] == "2.277,78"
        await user.should_not_see(f'"{etiquetas.A_DEFINIR}"')
        user.find(marker="grade-etiquetas").trigger("rowClicked", {"data": opcoes["rowData"][0]})
        await user.should_see(marker="grade-operacoes-do-valor", retries=ESPERA)
        assert {x["c1"] for x in _grade(user, "grade-operacoes-do-valor")["rowData"]} == {"CCMH24"}

    outros_custos.gravar(banco, 1, 2024, 3, Categoria.COMUM, D(100), "")
    async with user_simulation(lambda: montar(_estado(banco))) as user:
        await user.open("/resultados")
        await user.should_see("Confere com a Apuração mensal do ano.", retries=ESPERA)
        user.find(marker="aba-etiquetas").click()
        await user.should_see(marker="grade-etiquetas", retries=ESPERA)
        opcoes = _grade(user, "grade-etiquetas")
        assert opcoes["rowData"][-1]["c0"] == "Outros custos lançados"
        assert opcoes["rowData"][-1]["c3"] == "-100,00"
        assert opcoes["pinnedBottomRowData"][0]["c3"] == "2.177,78"
