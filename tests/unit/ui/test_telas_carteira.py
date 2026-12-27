"""As abas "Valor de mercado" e "FIIs" da Carteira, com o banco de demonstração e planilhas da B3
inventadas. Números conferidos à mão."""

import asyncio
from collections.abc import Iterator
from datetime import date, datetime
from decimal import Decimal as D
from pathlib import Path
from typing import Any

import pytest
from nicegui import ui
from nicegui.testing import User
from nicegui.testing.user_simulation import user_simulation

from coir.config import salvar_preferencia
from coir.erros import MotorError
from coir.servicos.b3 import importar_planilhas
from coir.servicos.estado import Estado
from coir.servicos.fiis import LinhaFii, MesFii, PainelFii
from coir.servicos.valor_mercado import CarteiraMercado, LinhaMercado, Situacao
from coir.ui import mascara
from coir.ui.app import montar
from tests.unit.test_importador_b3 import (
    CAB_ACOES,
    CAB_FUNDOS,
    CAB_MOV,
    CAB_OPCOES,
    PRECO,
    planilha,
)
from tools.banco_demo import criar

AGORA = datetime(2026, 10, 19, 12, 0, 0)
ESPERA = 80
DIA = date(2024, 1, 31)
XP = "XP INVESTIMENTOS"
FUNDOS = (("BCFF11", 10, 95), ("BRCR11", 3, 60), ("HGBS11", 4, 210))


def _posicao(pasta: Path, nome: str, fundos: list[tuple[str, int, int | None]]) -> Path:
    """GGBR4 300 a 21,37 e IRBRE35 600 valendo 1.842; faltam IRBRI258, CSNA3 e VALE5."""
    return planilha(pasta / nome, {
        "Posição - Ações": [[*CAB_ACOES, *PRECO],
                            ["GGBR4 - GERDAU", XP, "1", "GGBR4", "-", "BRGGBRACNPR8", "PN", "ITAU",
                             300, 21.37, 6411]],
        "Posição - Fundos": [CAB_FUNDOS, *(
            [t, XP, "1", t, "-", "-", "Cotas", "X", q, p, None if p is None else q * p]
            for t, q, p in fundos)],
        "Posição - Opções": [[*CAB_OPCOES, "Valor Atualizado"],
                             ["Opção", XP, "Compra", "Opção", "IRBRE35", "E35", "Comprador", 600,
                              1842]],
    })  # fmt: skip


@pytest.fixture(scope="module")
def com_b3(tmp_path_factory: pytest.TempPathFactory) -> Iterator[Path]:
    """Relatórios de 31/12/2023 (HGBS11 sem preço, 2 cotas de BRCR11) e de 31/01/2024 (completo), e
    três rendimentos: BCFF11 7,00 e 8,00, BRCR11 2,00."""
    from coir.config import salvar_autorizacao_b3

    pasta = tmp_path_factory.mktemp("demo-carteira")
    banco = criar(pasta / "demo")
    movimentos = planilha(pasta / "movimentacao-2024-01-31.xlsx", {"Movimentação": [
        CAB_MOV,
        ["Credito", "15/12/2023", "Rendimento", "BCFF11 - FUNDO", XP, 10, 0.7, 7],
        ["Credito", "15/01/2024", "Rendimento", "BCFF11 - FUNDO", XP, 10, 0.8, 8],
        ["Credito", "15/01/2024", "Rendimento", "BRCR11 - FUNDO", XP, 3, 0.67, 2],
    ]})  # fmt: skip
    dezembro = [("BCFF11", 10, 90), ("BRCR11", 2, 60), ("HGBS11", 4, None)]
    with pytest.MonkeyPatch.context() as mp:
        mp.setenv("COIR_CONFIG", str(pasta / "config.json"))
        salvar_autorizacao_b3(True)
        importar_planilhas(banco, [
            movimentos,
            _posicao(pasta, "relatorio-consolidado-anual-2023.xlsx", dezembro),
            _posicao(pasta, "relatorio-consolidado-mensal-2024-janeiro.xlsx", list(FUNDOS)),
        ], 1, AGORA)  # fmt: skip
    yield banco


def _estado(banco: Path, ano: int = 2024) -> Estado:
    estado = Estado(banco)
    estado.agora = lambda: AGORA
    estado.escolher_padrao(AGORA.date())
    estado.ano = ano
    return estado


def _grade(user: User, marca: str) -> dict[str, Any]:
    grade = user.find(marker=marca).elements.pop()
    assert isinstance(grade, ui.aggrid)
    return grade.options


def _linhas(user: User, marca: str) -> dict[str, dict[str, Any]]:
    return {x["c0"]: x for x in _grade(user, marca)["rowData"]}


def _escolher(user: User, marca: str, dia: str) -> None:
    campo = user.find(marker=marca).elements.pop()
    assert isinstance(campo, ui.select)
    campo.set_value(dia)


async def _abrir(user: User, aba: str, espera: str) -> None:
    await user.open("/carteira")
    user.find(marker=f"aba-{aba}").click()
    await user.should_see(espera, retries=ESPERA)


@pytest.mark.asyncio
async def test_valor_de_mercado_soma_o_relatorio_e_compara_com_o_custo(com_b3: Path) -> None:
    """6.411 + 1.842 + 950 + 180 + 840 = 10.223,00. Contra o custo: GGBR4 -12.275,92, IRBRE35
    +1.769,90, BCFF11 +49,71, BRCR11 -120,10, HGBS11 -160,33 = -10.736,74, sobre 20.959,74 =
    -51,23%. Os três que não estão no relatório aparecem assim, sem valor e sem zero."""
    async with user_simulation(lambda: montar(_estado(com_b3))) as user:
        await _abrir(user, "mercado", "R$ 10.223,00")
        await user.should_see("R$ -10.736,74")
        await user.should_see("-51,23%")
        await user.should_see("soma 5 dos 8 ativos")
        await user.should_see("Quantidade diferente: ")
        linhas = _linhas(user, "grade-mercado")
        ggbr = linhas["GGBR4"]
        assert (ggbr["c2"], ggbr["c6"], ggbr["c7"], ggbr["c8"]) == (
            "300", "21,37", "6.411,00", "-12.275,92")  # fmt: skip
        assert ggbr["c10"] == "62,71%"  # 6.411 / 10.223
        assert linhas["IRBRE35"]["c6"] == "3,07"  # 1.842 / 600
        for ticker in ("CSNA3", "VALE5", "IRBRI258"):
            assert linhas[ticker]["c6"] == "fora da B3"
            assert [linhas[ticker][f"c{i}"] for i in (7, 8, 9, 10)] == ["", "", "", ""]
        opcoes = _grade(user, "grade-mercado")
        rodape = opcoes["pinnedBottomRowData"][0]
        assert (rodape["c5"], rodape["c7"]) == (
            "20.959,74",
            "10.223,00",
        )  # sem os 63,08 de IRBRI258
        assert not opcoes["columnDefs"][3].get("hide")  # há quantidade diferente da B3
        # valores de milhões já espremeram a coluna do código até ela sumir
        assert all(c["minWidth"] >= 56 for c in opcoes["columnDefs"])
        assert opcoes["columnDefs"][0]["minWidth"] >= 90


@pytest.mark.asyncio
async def test_ativo_sem_preco_aparece_como_tal_e_a_data_vale_nas_duas_abas(com_b3: Path) -> None:
    """31/12/2023: HGBS11 sem preço; BRCR11 com 2 cotas na B3 e 3 no COIR, valor 120 e nenhuma
    comparação. Na aba de FIIs, a mesma data, e o peso passa a ser pelo custo: 900,29 / 2.200,72."""
    async with user_simulation(lambda: montar(_estado(com_b3))) as user:
        await _abrir(user, "mercado", "R$ 10.223,00")
        _escolher(user, "data-mercado", "2023-12-31")
        await user.should_see("Sem preço no relatório: HGBS11.", retries=ESPERA)
        await user.should_see("BRCR11 (3 no COIR e 2 na B3)")
        linhas = _linhas(user, "grade-mercado")
        assert (linhas["HGBS11"]["c6"], linhas["HGBS11"]["c7"]) == ("sem preço", "")
        assert (linhas["BRCR11"]["c7"], linhas["BRCR11"]["c8"]) == ("120,00", "sem comparação")
        user.find(marker="aba-fiis").click()
        await user.should_see("Peso pelo custo: HGBS11, BRCR11", retries=ESPERA)
        campo = user.find(marker="data-fiis").elements.pop()
        assert isinstance(campo, ui.select) and campo.value == "2023-12-31"
        assert _linhas(user, "grade-fiis")["BCFF11"]["c5"] == "40,91%"


@pytest.mark.asyncio
async def test_fiis_peso_recebido_e_rendimento(com_b3: Path) -> None:
    """Peso: 950 / 1.970 = 48,22%. BCFF11 pagou 15 em 2 meses sobre 900,29 = 1,67%; os três, 17
    sobre 2.200,72 = 0,77%. A parte da carteira não sai: há ativo comprado fora do relatório."""
    async with user_simulation(lambda: montar(_estado(com_b3))) as user:
        await user.open("/carteira")
        user.find(marker="aba-fiis").click()
        await user.should_see("Posição em", retries=ESPERA)
        # 2024 termina sem relatório, mas tem um em janeiro: a aba abre nele
        await user.should_see("R$ 1.970,00", retries=ESPERA)
        await user.should_see("R$ 2.200,72")
        await user.should_see("0,77%")
        await user.should_not_see("Parte da carteira")
        await user.should_see("A parte dos FIIs na carteira não aparece")
        await user.should_see("Recebido por mês, de fevereiro de 2023 a janeiro de 2024")
        bcff = _linhas(user, "grade-fiis")["BCFF11"]
        assert [bcff[f"c{i}"] for i in (1, 3, 4, 5, 6, 7, 8)] == [
            "10", "900,29", "950,00", "48,22%", "15,00", "2", "1,67%"]  # fmt: skip
        grafico = user.find(marker="grafico-fiis").elements.pop()
        assert isinstance(grafico, ui.echart)
        assert grafico.options["series"][0]["data"] == [0.0] * 10 + [7.0, 10.0]
        assert grafico.options["xAxis"]["data"][-1] == "Jan/24"

        # sem relatório na data: pelo custo, e a coluna de valor some
        _escolher(user, "data-fiis", "2024-12-31")
        await user.should_see("Parte da carteira, pelo custo", retries=ESPERA)
        assert _grade(user, "grade-fiis")["columnDefs"][4]["hide"] is True


@pytest.mark.asyncio
async def test_proventos_leva_a_aba_de_fiis(com_b3: Path) -> None:
    estado = _estado(com_b3)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/proventos")
        await user.should_see(marker="ver-fiis", retries=ESPERA)
        user.find(marker="ver-fiis").click()
        await user.should_see("R$ 1.970,00", retries=ESPERA)
        assert estado.aba_carteira is None  # na próxima vez, a Carteira abre na posição


@pytest.mark.asyncio
async def test_com_o_olho_fechado_nenhum_valor_aparece(com_b3: Path) -> None:
    salvar_preferencia(mascara.CHAVE, "sim")
    async with user_simulation(lambda: montar(_estado(com_b3))) as user:
        await _abrir(user, "mercado", "-51,23%")  # o percentual continua
        await user.should_not_see("10.223,00")
        linhas = _linhas(user, "grade-mercado")
        assert {linhas["GGBR4"][f"c{i}"] for i in (5, 7, 8)} == {mascara.MASCARA}
        assert linhas["GGBR4"]["c6"] == "21,37"  # preço à mostra, como o preço médio
        user.find(marker="aba-fiis").click()
        await user.should_see("0,77%", retries=ESPERA)
        await user.should_not_see("1.970,00")
        assert _linhas(user, "grade-fiis")["BCFF11"]["c6"] == mascara.MASCARA


@pytest.mark.asyncio
async def test_sem_relatorio_diz_o_que_importar(tmp_path: Path) -> None:
    banco = criar(tmp_path / "demo")
    async with user_simulation(lambda: montar(_estado(banco))) as user:
        await _abrir(user, "mercado", "Nenhum relatório consolidado da B3 com a posição.")
        user.find(marker="aba-fiis").click()
        await user.should_see("Nenhum rendimento nos 12 meses até a data.", retries=ESPERA)
        campo = user.find(marker="data-fiis").elements.pop()
        assert isinstance(campo, ui.select)
        assert campo.options == {"2024-12-31": "31/12/2024 (sem relatório da B3)"}


@pytest.mark.asyncio
async def test_relatorio_sem_nenhum_preco_pede_para_importar_de_novo(tmp_path: Path) -> None:
    banco = criar(tmp_path / "demo")
    antigo = planilha(tmp_path / "relatorio-consolidado-anual-2023.xlsx", {
        "Posição - Ações": [CAB_ACOES, ["GGBR4 - GERDAU", XP, "1", "GGBR4", "-", "BRGGBRACNPR8",
                                        "PN", "ITAU", 300]],
    })  # fmt: skip
    importar_planilhas(banco, [antigo], 1, AGORA)
    async with user_simulation(lambda: montar(_estado(banco, 2023))) as user:
        await _abrir(user, "mercado", "está no COIR sem os preços")
        await user.should_not_see(marker="grade-mercado")


@pytest.mark.asyncio
async def test_data_trocada_durante_o_calculo_e_erro_do_motor(com_b3: Path) -> None:
    """Vale a última data pedida, mesmo que a anterior termine depois; e o erro vira texto."""
    estado = _estado(com_b3)
    original = estado.carteira_mercado

    falhar: list[bool] = []

    def lenta(dia: date) -> Any:
        if falhar:
            raise MotorError("série sem vencimento")
        if dia == date(2024, 1, 31):
            import time

            time.sleep(0.6)
        return original(dia)

    estado.carteira_mercado = lenta  # type: ignore[method-assign]
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/carteira")
        user.find(marker="aba-mercado").click()
        await user.should_see(marker="data-mercado", retries=ESPERA)
        _escolher(user, "data-mercado", "2023-12-31")
        await user.should_see("Sem preço no relatório: HGBS11.", retries=ESPERA)
        await asyncio.sleep(0.8)
        await user.should_not_see("R$ 10.223,00")

        falhar.append(True)
        _escolher(user, "data-mercado", "2024-01-31")
        await user.should_see("Não foi possível calcular: série sem vencimento", retries=ESPERA)


def _linha(ticker: str, qtd: int, na_b3: int, custo: int, valor: int | None) -> LinhaMercado:
    situacao = Situacao.CONFERE if qtd == na_b3 else Situacao.SO_COIR
    preco = None if valor is None else D(valor) / na_b3
    return LinhaMercado(ticker, "Ação", D(qtd), D(na_b3), D(custo), preco,
                        None if valor is None else D(valor), situacao)  # fmt: skip


@pytest.mark.asyncio
async def test_posicao_vendida_item_fora_e_relatorio_sem_ativo_de_bolsa(com_b3: Path) -> None:
    """Vendida por 600 e que custaria 350 recomprar: ganho de 250. No relatório sem nenhum ativo
    da bolsa, o total é desconhecido, e não zero."""
    estado = _estado(com_b3)
    vendida = CarteiraMercado(DIA, (_linha("PETRA100", -100, -100, -600, -350),),
                              (("221005547", D(1000)),))  # fmt: skip
    so_coir = CarteiraMercado(DIA, (_linha("VALE3", 100, 0, 6000, None),))
    por_dia = {DIA: vendida, date(2023, 12, 31): so_coir}
    estado.carteira_mercado = por_dia.get  # type: ignore[method-assign]
    async with user_simulation(lambda: montar(estado)) as user:
        await _abrir(user, "mercado", "Recomprar as vendidas custaria")
        await user.should_see("R$ 350,00")
        await user.should_see("R$ 250,00")
        await user.should_see("Fora desta tela: 1 item do relatório sem código de negociação na")
        await user.should_see("com valor de R$ 1.000,00")

        _escolher(user, "data-mercado", "2023-12-31")
        await user.should_see("sem preço", retries=ESPERA)
        rodape = _grade(user, "grade-mercado")["pinnedBottomRowData"][0]
        assert (rodape["c5"], rodape["c7"], rodape["c8"]) == ("", "", "")


@pytest.mark.asyncio
async def test_avisos_dos_fiis(com_b3: Path) -> None:
    """Fundo isolado, fundo que pagou sem custo no período e relatório da data sem preço."""
    estado = _estado(com_b3)
    linhas = (
        LinhaFii("KNRI11", D(10), D(1000), None, D(1), D(0), 0, D(1000)),
        LinhaFii("HGLG11", D(0), D(0), None, None, D(0), 0, None, isolado=True),
        LinhaFii("MXRF11", D(0), D(0), None, None, D(30), 1, None),
    )
    painel = PainelFii(DIA, linhas, (MesFii(2024, 1, D(30), D(1000), D(0)),), D(1000), None, D(1),
                       D(1000), com_relatorio=True)  # fmt: skip
    estado.painel_fiis = lambda _dia: painel  # type: ignore[method-assign]
    async with user_simulation(lambda: montar(estado)) as user:
        await _abrir(user, "fiis", "Falta um evento em HGLG11")
        await user.should_see("Sem custo em nenhum dos 12 meses: MXRF11.")
        await user.should_see("Peso pelo custo: KNRI11 sem preço no relatório da B3")
        nomes = _linhas(user, "grade-fiis")
        assert set(nomes) == {"KNRI11", "HGLG11 (falta evento)", "MXRF11 (fora da carteira)"}
        assert nomes["MXRF11 (fora da carteira)"]["c8"] == "sem custo"
