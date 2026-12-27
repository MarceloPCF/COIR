"""Tela Resultados (quatro abas) e o selo "novo" do menu, com o banco de demonstração."""

import asyncio
import json
from dataclasses import replace
from datetime import date, datetime
from decimal import Decimal as D
from pathlib import Path
from typing import Any

import pytest
from nicegui import ui
from nicegui.testing import User
from nicegui.testing.user_simulation import user_simulation

from coir.erros import MotorError
from coir.reports.fiscais import MESES
from coir.servicos.estado import Estado
from coir.servicos.resultados import FORA, Pendente, Resultados
from coir.servicos.resumo_mes import ResumoMes
from coir.ui import mascara
from coir.ui.app import TELAS, montar, nova
from tools.banco_demo import criar

AGORA = datetime(2026, 10, 16, 12, 0, 0)
ESPERA = 80


@pytest.fixture(scope="module")
def demo(tmp_path_factory: pytest.TempPathFactory) -> Path:
    return criar(tmp_path_factory.mktemp("demo-resultados"))


def _estado(banco: Path, ano: int = 2024) -> Estado:
    """2024: milho comum de 4.590,00 (10/01), 756,00 (04/01) e -1.486,28 (15/03), day trade de
    -1.446,76 (04/01), e duas opções da IRB que viraram pó (-72,10 e -63,08): 2.277,78."""
    estado = Estado(banco)
    estado.agora = lambda: AGORA
    estado.escolher_padrao(date(2026, 10, 16))
    estado.ano = ano
    return estado


def _grade(user: User, marca: str) -> dict[str, Any]:
    grade = user.find(marker=marca).elements.pop()
    assert isinstance(grade, ui.aggrid)
    return grade.options


def _linhas(user: User, marca: str) -> list[dict[str, Any]]:
    return _grade(user, marca)["rowData"]


def _escolher(user: User, marca: str, valor: object) -> None:
    campo = user.find(marker=marca).elements.pop()
    assert isinstance(campo, ui.select | ui.toggle)
    campo.set_value(valor)


@pytest.mark.asyncio
async def test_ativo_por_mes_soma_ou_separa_a_categoria_pelo_filtro(demo: Path) -> None:
    async with user_simulation(lambda: montar(_estado(demo))) as user:
        await user.open("/resultados")
        await user.should_see("Confere com a Apuração mensal do ano.", retries=ESPERA)
        opcoes = _grade(user, "grade-matriz")
        titulos = [c["headerName"] for c in opcoes["columnDefs"]]
        assert titulos[0] == "Ativo" and titulos[1:3] == ["Jan", "Fev"] and titulos[-1] == "Total"
        assert len(titulos) == 14 and "Categoria" not in titulos
        milho = next(x for x in opcoes["rowData"] if x["c0"] == "CCMH24")
        # 756,00 - 1.446,76 + 4.590,00 = 3.899,24 em janeiro; com março, 2.412,96
        assert (D(milho["n1"]), D(milho["n3"]), D(milho["n13"])) == (
            D("3899.24"), D("-1486.28"), D("2412.96"))  # fmt: skip
        assert opcoes["pinnedBottomRowData"][0]["c13"] == "2.277,78"

        _escolher(user, "filtro-categoria", "separadas")
        await asyncio.sleep(0.2)  # a mensagem é a mesma: espera a tabela nova
        linhas = {(x["c0"], x["selo"]): x["c13"] for x in _linhas(user, "grade-matriz")}
        assert linhas["CCMH24", ""] == "3.859,72" and linhas["CCMH24 DT", "DT"] == "-1.446,76"

        _escolher(user, "filtro-categoria", "Day trade")
        await user.should_see("Com filtro, o total não se compara")
        assert [x["c13"] for x in _linhas(user, "grade-matriz")] == ["-1.446,76"]


@pytest.mark.asyncio
async def test_trocar_o_periodo_termina_o_calculo_e_limpa_os_filtros(demo: Path) -> None:
    """O temporizador do cálculo já nasceu dentro da área que ele apaga: a tela girava sem fim."""
    async with user_simulation(lambda: montar(_estado(demo, 2023))) as user:  # vai até hoje
        await user.open("/resultados")
        await user.should_see("Confere com a Apuração mensal do ano.", retries=ESPERA)
        _escolher(user, "filtro-mercado", "Opções")
        _escolher(user, "periodo-resultados", True)
        await user.should_see("Confere com a Apuração mensal de todos os anos.", retries=ESPERA)
        titulos = [c["headerName"] for c in _grade(user, "grade-matriz")["columnDefs"]]
        assert titulos == ["Ativo", *map(str, range(2016, 2025)), "Total"]  # nada depois de 2024
        _escolher(user, "periodo-resultados", False)
        await user.should_see("Confere com a Apuração mensal do ano.", retries=ESPERA)


@pytest.mark.asyncio
async def test_clicar_num_valor_abre_as_operacoes_e_a_nota(demo: Path) -> None:
    estado = _estado(demo)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/resultados")
        await user.should_see("Confere com", retries=ESPERA)
        milho = next(x for x in _linhas(user, "grade-matriz") if x["c0"] == "CCMH24")
        user.find(marker="grade-matriz").trigger("cellClicked", {"data": milho, "colId": "c1"})
        await user.should_see("CCMH24 · Janeiro")
        linhas = _linhas(user, "grade-operacoes-do-valor")
        assert [x["c5"] for x in linhas] == ["756,00", "-1.446,76", "4.590,00"]
        assert all(isinstance(x["_chave"], int) for x in linhas)
        user.find(marker="grade-operacoes-do-valor").trigger("rowClicked", {"data": linhas[0]})
        await user.should_see(marker="lista-notas", retries=ESPERA)


@pytest.mark.asyncio
async def test_ganhos_e_perdas_e_futuros_seguem_o_filtro(demo: Path) -> None:
    async with user_simulation(lambda: montar(_estado(demo))) as user:
        await user.open("/resultados")
        await user.should_see("Confere com", retries=ESPERA)
        user.find(marker="aba-ganhos").click()
        # 756,00 e 4.590,00 são ajustes de posição de antes da primeira nota: valem, mas não contam
        await user.should_see("0 de 4 (0,00%)")
        await user.should_see("R$ 5.346,00")
        grafico = user.find(marker="grafico-mercado").elements.pop()
        assert isinstance(grafico, ui.echart)
        assert grafico.options["yAxis"][0]["data"] == ["Futuros", "Opções"]
        assert [s["data"] for s in grafico.options["series"]] == [
            [5346.0, 0.0], [-2933.04, -135.18]]  # fmt: skip

        _escolher(user, "filtro-mercado", "Opções")
        await user.should_see("0 de 2 (0,00%)")  # continua na mesma aba
        user.find(marker="aba-futuros").click()
        await user.should_see("Nenhum futuro encerrado com estes filtros.")
        _escolher(user, "filtro-mercado", "")
        await user.should_see(marker="grade-mercadorias")
        linhas = _linhas(user, "grade-mercadorias")
        assert [(x["c0"], x["c1"], x["c2"], x["c3"], x["c5"]) for x in linhas] == [
            ("Milho (CCM)", "1 contrato", "-1.446,76", "3.859,72", "2.412,96"),
            ("", "CCMH24", "-1.446,76", "3.859,72", "2.412,96"),
        ]


@pytest.mark.asyncio
async def test_olho_esconde_os_valores_das_tres_abas(
    demo: Path, configuracao_temporaria: Path
) -> None:
    configuracao_temporaria.write_text(json.dumps({mascara.CHAVE: "sim"}), encoding="utf-8")
    async with user_simulation(lambda: montar(_estado(demo))) as user:
        await user.open("/resultados")
        await user.should_see("Confere com", retries=ESPERA)
        assert {x["c13"] for x in _linhas(user, "grade-matriz")} == {mascara.MASCARA}
        user.find(marker="aba-ganhos").click()
        await user.should_see(f"R$ {mascara.MASCARA}")
        await user.should_not_see("5.346,00")
        grafico = user.find(marker="grafico-mercado").elements.pop()
        assert isinstance(grafico, ui.echart)
        assert set(grafico.options["yAxis"][1]["data"]) == {mascara.MASCARA}
        user.find(marker="aba-futuros").click()
        await user.should_see(marker="grade-mercadorias")
        assert {x["c5"] for x in _linhas(user, "grade-mercadorias")} == {mascara.MASCARA}


def _com(estado: Estado, monkeypatch: pytest.MonkeyPatch, **campos: Any) -> None:
    dados = estado.resultados()
    assert isinstance(dados, Resultados)
    novo = replace(dados, **campos)
    monkeypatch.setattr(estado, "resultados", lambda todos=False: novo)


@pytest.mark.asyncio
async def test_ativo_isolado_aparece_pendente_e_leva_aos_eventos(
    demo: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    estado = _estado(demo)
    _com(estado, monkeypatch, pendentes=(Pendente("DELT3", frozenset({3})),))
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/resultados")
        await user.should_see("Pendente: falta um evento", retries=ESPERA)
        delt = next(x for x in _linhas(user, "grade-matriz") if x["c0"] == "DELT3")
        assert (delt["c1"], delt["c3"], delt["c13"]) == ("", "pendente", "pendente")
        user.find(marker="grade-matriz").trigger("cellClicked", {"data": delt, "colId": "c3"})
        await user.should_see("Eventos lançados (", retries=ESPERA)


@pytest.mark.asyncio
async def test_valores_altos_saem_sem_centavos_e_a_diferenca_aparece(
    demo: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    estado = _estado(demo)
    dados = estado.resultados()
    assert dados is not None
    alto = replace(dados.itens[0], resultado=D("123456.78"), categoria=FORA)
    _com(estado, monkeypatch, itens=(alto,), custos=((date(2024, 5, 31), D("-10.00")),),
         apurado=D("-9.00"))  # fmt: skip
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/resultados")
        await user.should_see("diferença de R$ -1,00", retries=ESPERA)
        await user.should_see("não passam pela Apuração mensal")
        await user.should_see("sem os centavos")
        opcoes = _grade(user, "grade-matriz")
        assert ":valueFormatter" in opcoes["columnDefs"][1]
        assert ":valueFormatter" not in opcoes["columnDefs"][13]  # o total leva os centavos
        assert opcoes["rowData"][-1]["c0"] == "Outros custos lançados"
        assert opcoes["rowData"][-1]["c5"] == "-10,00"


@pytest.mark.asyncio
async def test_ano_sem_encerramento_mostra_a_tela_vazia(demo: Path) -> None:
    async with user_simulation(lambda: montar(_estado(demo, 2026))) as user:
        await user.open("/resultados")
        await user.should_see("Nenhuma operação encerrada neste período.", retries=ESPERA)
        await user.should_not_see(marker="filtro-categoria")  # nada para filtrar
        await user.should_see(marker="periodo-resultados")


# --------------------------------------------------------------------------------- selo "novo"
@pytest.mark.asyncio
async def test_selo_novo_continua_no_menu_depois_de_abrir_a_tela(demo: Path) -> None:
    async with user_simulation(lambda: montar(_estado(demo))) as user:
        await user.open("/")
        for _ in range(2):  # antes e depois de abrir
            await user.should_see(marker="novo/resultados")
            await user.should_see(marker="novo/atualizacoes")
            await user.should_not_see(marker="novo/darf")
            user.find(marker="menu/resultados").click()
            await user.should_see("Confere com", retries=ESPERA)


def test_selo_novo_sai_na_versao_seguinte_com_novidades() -> None:
    tela = next(t for t in TELAS if t.rota == "/resultados")
    mostra = {v: nova(tela, v) for v in ("3.2.2", "3.3.0", "3.3.4", "3.4.0", "4.0.0")}
    assert mostra == {"3.2.2": True, "3.3.0": True, "3.3.4": True, "3.4.0": False, "4.0.0": False}
    assert not nova(next(t for t in TELAS if t.rota == "/darf"), "3.3.0")


@pytest.mark.asyncio
async def test_resumo_do_mes_mostra_a_conta_e_esconde_os_filtros(demo: Path) -> None:
    """2024 do banco de demonstração: a tabela traz um mês por linha, começa na conta do mais
    recente e, ao clicar noutro, mostra a dele; o total é a soma dos meses do serviço."""
    estado = _estado(demo)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/resultados")
        await user.should_see(marker="grade-matriz", retries=ESPERA)
        await user.should_see(marker="filtro-corretora")
        user.find(marker="aba-resumo").click()
        await user.should_see(marker="grade-resumo", retries=ESPERA)
        await user.should_not_see(marker="filtro-corretora")
        meses = estado.resumo_meses()
        opcoes = _grade(user, "grade-resumo")
        assert len(opcoes["rowData"]) == len(meses)
        assert D(opcoes["pinnedBottomRowData"][0]["n5"]) == sum(
            (m.total_custos for m in meses), D(0))  # fmt: skip
        assert D(opcoes["pinnedBottomRowData"][0]["n10"]) == D("2277.78")  # como na matriz
        assert opcoes["columnDefs"][8]["hide"]  # sem capital devolvido no ano
        await user.should_see(f"Conta de {MESES[meses[-1].mes - 1].lower()} de 2024")
        user.find(marker="grade-resumo").trigger("rowClicked", {"data": opcoes["rowData"][0]})
        await user.should_see(f"Conta de {MESES[meses[0].mes - 1].lower()} de 2024")
        await user.should_see("Taxas BM&F (emol + f.gar)")

        # desde o início, uma linha por ano, e a aba continua a mesma
        _escolher(user, "periodo-resultados", True)
        await user.should_see("Clique num ano para ver a conta dele.", retries=ESPERA)
        anos = [x["c0"] for x in _linhas(user, "grade-resumo")]
        assert "2024" in anos and anos == sorted(set(anos))
        await user.should_see(f"Conta de {anos[-1]}")


@pytest.mark.asyncio
async def test_resumo_aparece_no_ano_em_que_so_houve_compra(demo: Path) -> None:
    """Sem nada encerrado não há resultado, mas há notas: a tela abre já no resumo."""
    estado = _estado(demo)
    mes = estado.resumo_meses()[-1]
    estado.resultados = lambda todos_os_anos=False: None  # type: ignore[method-assign]
    estado.resumo_meses = lambda todos_os_anos=False: [  # type: ignore[method-assign]
        replace(mes, provisorio=True, capital=D(30))]  # fmt: skip
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/resultados")
        await user.should_see(marker="grade-resumo", retries=ESPERA)
        assert "hide" not in _grade(user, "grade-resumo")["columnDefs"][8]
        await user.should_see(
            f"Resultado provisório em {MESES[mes.mes - 1].lower()} de 2024")  # fmt: skip
        await user.should_see("Capital devolvido")
        user.find(marker="aba-ganhos").click()
        await user.should_see("Nenhuma operação encerrada neste período.", retries=ESPERA)


@pytest.mark.asyncio
async def test_olho_esconde_os_valores_do_resumo(demo: Path, configuracao_temporaria: Path) -> None:
    configuracao_temporaria.write_text(json.dumps({mascara.CHAVE: "sim"}), encoding="utf-8")
    async with user_simulation(lambda: montar(_estado(demo))) as user:
        await user.open("/resultados")
        await user.should_see(marker="grade-matriz", retries=ESPERA)
        user.find(marker="aba-resumo").click()
        await user.should_see(marker="grade-resumo", retries=ESPERA)
        linha = _linhas(user, "grade-resumo")[0]
        assert linha["c9"] == linha["c10"] == mascara.MASCARA
        textos = [str(e.text) for e in user.find(marker="conta-do-mes").elements.pop().descendants()
                  if isinstance(e, ui.label)]  # fmt: skip
        assert mascara.MASCARA in textos and not any("," in t for t in textos)


@pytest.mark.asyncio
async def test_erro_nos_proventos_fica_so_no_resumo(demo: Path) -> None:
    estado = _estado(demo)

    def falha(todos_os_anos: bool = False) -> list[ResumoMes]:
        raise MotorError("crédito do JCP depois do pagamento")

    estado.resumo_meses = falha  # type: ignore[method-assign]
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/resultados")
        await user.should_see("Confere com a Apuração mensal do ano.", retries=ESPERA)
        user.find(marker="aba-resumo").click()
        await user.should_see("Não foi possível calcular o resumo: crédito do JCP", retries=ESPERA)
