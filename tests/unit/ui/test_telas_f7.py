"""F7a: telas 8 (opções), 9 (futuros), 10 (proventos), 11 (outros custos), 15 (conciliação) e a
importação das planilhas da B3, sem navegador e sem dados reais."""

import asyncio
import json
import threading
from datetime import date
from decimal import Decimal
from pathlib import Path
from typing import Any

import pytest
from nicegui import ui
from nicegui.elements.upload_files import SmallFileUpload
from nicegui.testing import User
from nicegui.testing.user_simulation import user_simulation

from coir.domain.fiscal import Categoria, TipoEvento
from coir.domain.proventos import Provento, TipoProvento
from coir.servicos import eventos, outros_custos
from coir.servicos.b3 import importar_planilhas
from coir.servicos.cadastros import adicionar_titular
from coir.ui import mascara, tema
from coir.ui.app import montar
from coir.ui.telas.opcoes import do_ano
from coir.ui.telas.proventos import CARTOES, SERIES
from tests.apoio import cpf_de_teste
from tests.unit.test_importador_b3 import CAB_ACOES, CAB_MOV, CAB_OPCOES, movimentacao, planilha
from tests.unit.ui.test_telas import AGORA, ESPERA, _cores_fixas, _estado
from tools.banco_demo import criar

D = Decimal


@pytest.fixture(scope="module")
def demo(tmp_path_factory: pytest.TempPathFactory) -> Path:
    return criar(tmp_path_factory.mktemp("demo-f7"))


def _grade(user: object, marca: str) -> ui.aggrid:
    grade = user.find(marker=marca).elements.pop()  # type: ignore[attr-defined]
    assert isinstance(grade, ui.aggrid)
    return grade


@pytest.mark.asyncio
async def test_opcoes_por_situacao_e_trilha_da_serie(demo: Path) -> None:
    """Demonstração: em jan/2023 a BTG abre IRBRE35 e IRBRI258 (abertas no fim do ano) e as
    séries N de fevereiro viram pó em 17/02/2023."""
    estado = _estado(demo)
    estado.titular, estado.ano = 1, 2023
    grupos = do_ano(estado.opcoes(), 2023)
    assert {c.ticker for c in grupos["aberta"]} == {"IRBRE35", "IRBRI258"}
    assert len(grupos["vencida (pó)"]) == 4
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/opcoes")
        await user.should_see("Vencidas (pó) (4)", retries=ESPERA)
        await user.should_see("Abertas (2)")
        user.find(marker="aba-vencida").click()
        grade = _grade(user, "grade-opcoes")
        linhas = grade.options["rowData"]
        assert {r["c0"] for r in linhas} == {c.ticker for c in grupos["vencida (pó)"]}
        assert all(r["c1"].startswith("Put") for r in linhas)  # letra N: put
        user.find(marker="grade-opcoes").trigger("rowClicked", {"data": linhas[0]})
        await user.should_see(f"Trilha de {linhas[0]['c0']}")
        passos = _grade(user, "trilha-opcao").options["rowData"]
        assert "opção não exercida no vencimento (pó)" in passos[-1]["c6"]


@pytest.mark.asyncio
async def test_futuros_resultado_do_ano_e_ajustes_do_contrato(demo: Path) -> None:
    estado = _estado(demo)
    estado.titular, estado.ano = 1, 2024
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/futuros")
        await user.should_see("Resultado de 2024", retries=ESPERA)
        await user.should_see("Nenhum contrato em aberto.")
        grade = _grade(user, "grade-futuros-mes")
        linha = grade.options["rowData"][0]
        assert linha["c0"] == "Janeiro"
        user.find(marker="grade-futuros-mes").trigger("rowClicked", {"data": linha})
        await user.should_see(f"Ajustes de {linha['c1']}")
        ajustes = _grade(user, "grade-ajustes")
        assert ajustes.options["rowData"]


@pytest.mark.asyncio
async def test_proventos_cartoes_grafico_e_tabela(tmp_path: Path) -> None:
    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    importar_planilhas(estado.banco, [movimentacao(tmp_path)], 1, AGORA)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/proventos")
        await user.should_see("Dividendos · isentos (09)", retries=ESPERA)
        await user.should_see("100,00")  # 2 x 50,00 de PETR4
        await user.should_see("sem valor")  # JCP da planilha de teste sem valor: aviso
        grade = _grade(user, "grade-proventos")
        assert [r["c1"] for r in grade.options["rowData"]] == ["PETR4", "PETR4"]
        grafico = user.find(marker="grafico-proventos").elements.pop()
        assert isinstance(grafico, ui.echart)


@pytest.mark.asyncio
async def test_proventos_grafico_segue_o_tema_da_janela(
    tmp_path: Path, configuracao_temporaria: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Como no Painel e na Carteira: textos, eixos, dica e séries com a cor do tema que a janela
    mostra (tema.cor_js), e trocar o tema no topo redesenha o gráfico. Toda espécie de provento
    dos cartões tem a sua série, inclusive os ETFs, e a legenda só lista as que o ano tem."""
    assert {tipo for tipo, _ in CARTOES} <= {tipo for tipo, _ in SERIES}
    assert all(set(cor) == {":color"} for _, cor in SERIES)
    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    importar_planilhas(estado.banco, [movimentacao(tmp_path)], 1, AGORA)
    proventos = estado.proventos

    def com_etf() -> tuple[list[Any], list[str]]:
        """O ano da planilha de teste só tem dividendo (o JCP sem valor vira aviso): entra um
        rendimento de ETF, que antes ficava fora das barras."""
        lista, avisos = proventos()
        dividendo = next(p for p in lista if p.tipo is TipoProvento.DIVIDENDO)
        etf = dividendo.model_copy(update={"tipo": TipoProvento.RENDIMENTO_ETF,
                                           "codigo": "ZZZZ11", "origem": "teste"})  # fmt: skip
        return [*lista, etf], avisos

    estado.proventos = com_etf  # type: ignore[method-assign]
    redesenhados: list[ui.echart] = []
    atualizar = ui.echart.update

    def espiar(self: ui.echart) -> None:
        redesenhados.append(self)
        atualizar(self)

    monkeypatch.setattr(ui.echart, "update", espiar)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/proventos")
        await user.should_see("Dividendos · isentos (09)", retries=ESPERA)
        grafico = user.find(marker="grafico-proventos").elements.pop()
        assert isinstance(grafico, ui.echart)
        o = grafico.options
        eixo = tema.cor_js("eixo")
        assert o["legend"]["textStyle"][":color"] == eixo
        assert o["xAxis"]["axisLabel"][":color"] == o["yAxis"]["axisLabel"][":color"] == eixo
        assert o["yAxis"]["splitLine"]["lineStyle"][":color"] == tema.cor_js("linha")
        assert o["tooltip"][":backgroundColor"] == tema.cor_js("superficie")
        assert o["tooltip"]["textStyle"][":color"] == tema.cor_js("tinta")
        # uma série por espécie que o ano tem; o ETF, sem par na paleta, com a cor da série de
        # gráficos do tema
        assert [s["name"] for s in o["series"]] == ["Dividendo", "Rendimento de ETF"]
        dividendo, etf = (s["itemStyle"] for s in o["series"])
        assert dividendo == {":color": tema.cor_js("caneta")}
        assert etf == {":color": tema.serie_js(7)}
        assert sum(o["series"][1]["data"]) == 50.0  # o dividendo copiado
        assert not _cores_fixas({k: v for k, v in o.items() if k != "series"})
        redesenhados.clear()
        user.find(marker="alternar-tema").click()
        assert grafico in redesenhados
    assert json.loads(configuracao_temporaria.read_text(encoding="utf-8"))["tema"] == "escuro"


@pytest.mark.asyncio
async def test_proventos_grafico_esconde_o_dinheiro(
    tmp_path: Path, configuracao_temporaria: Path
) -> None:
    """Olho fechado: eixo de valores e dica com a máscara, sem perder as cores do tema."""
    configuracao_temporaria.write_text(json.dumps({mascara.CHAVE: "sim"}), encoding="utf-8")
    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    importar_planilhas(estado.banco, [movimentacao(tmp_path)], 1, AGORA)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/proventos")
        await user.should_see("Dividendos · isentos (09)", retries=ESPERA)
        grafico = user.find(marker="grafico-proventos").elements.pop()
        assert isinstance(grafico, ui.echart)
        o = grafico.options
        assert o["yAxis"]["axisLabel"][":formatter"] == f"() => '{mascara.MASCARA}'"
        assert o["tooltip"][":valueFormatter"] == f"() => '{mascara.MASCARA}'"
        assert o["yAxis"]["axisLabel"][":color"] == tema.cor_js("eixo")
        assert o["tooltip"][":backgroundColor"] == tema.cor_js("superficie")


@pytest.mark.asyncio
async def test_outros_custos_grava_o_mes_e_zero_apaga(tmp_path: Path) -> None:
    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/outros-custos")
        await user.should_see("Outros custos dedutíveis")
        user.find(marker="descricao-3").type("corretagem do BTC")
        user.find(marker="custo-3-COMUM").type("abc").trigger("blur")
        await user.should_see("Março, comum: valor inválido. Digite só o número", retries=ESPERA)
        user.find(marker="custo-3-COMUM").clear().type("12,50").trigger("blur")
        await user.should_see("Março: reduz o resultado comum em 12,50", retries=ESPERA)
        await user.should_see("Total do ano: 12,50")
        [custo] = outros_custos.listar(estado.banco, 1)
        assert (custo.ano, custo.mes, custo.categoria, custo.valor, custo.descricao) == (
            2026,
            3,
            Categoria.COMUM,
            Decimal("12.50"),
            "corretagem do BTC",
        )
        user.find(marker="custo-3-COMUM").clear().type("0").trigger("blur")
        await user.should_see("Total do ano: 0,00", retries=ESPERA)
    assert outros_custos.listar(estado.banco, 1) == []


@pytest.mark.asyncio
async def test_conciliacao_mostra_as_diferencas_da_data(tmp_path: Path) -> None:
    banco = criar(tmp_path / "demo")
    btg = "BANCO BTG PACTUAL S/A."
    consolidado = planilha(tmp_path / "relatorio-consolidado-mensal-2024-janeiro.xlsx", {
        "Posição - Ações": [CAB_ACOES, ["ITSA4 - ITAUSA", btg, "2", "ITSA4", "-", "BRITSAACNPR7",
                                        "PN", "ITAU", 50]],
        "Posição - Opções": [CAB_OPCOES, ["Opção", btg, "Compra", "Opção", "IRBRE35", "E35",
                                          "Comprador", 600]],
    })  # fmt: skip
    importar_planilhas(banco, [consolidado], 1, AGORA)
    estado = _estado(banco)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/conciliacao")
        await user.should_see("Posição em 31/01/2024", retries=ESPERA)
        grade = _grade(user, "grade-conciliacao")
        por_codigo = {r["c1"]: r for r in grade.options["rowData"]}
        assert "IRBRE35" not in por_codigo  # confere: fora do filtro "só as diferenças"
        assert "só na B3" in por_codigo["ITSA4"]["c5"]
        user.find(marker="so-diferencas").click()
        grade = _grade(user, "grade-conciliacao")
        assert any(r["c1"] == "IRBRE35" for r in grade.options["rowData"])


@pytest.mark.asyncio
async def test_importar_planilhas_da_b3(tmp_path: Path) -> None:
    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    arquivo = movimentacao(tmp_path)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/importar")
        user.find(marker="aba-b3").click()
        [envio] = user.find(marker="enviar-planilhas").elements
        assert isinstance(envio, ui.upload)
        tipo = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        await envio.handle_uploads([SmallFileUpload(arquivo.name, tipo, arquivo.read_bytes())])
        await user.should_see(arquivo.name, retries=ESPERA)
        await user.should_see("movimentação · 4 novas de 4")
    assert (estado.dados / "_relatorios-b3" / arquivo.name).exists()
    estado.titular = 1
    assert [p.data for p in estado.proventos()[0]] == [date(2026, 9, 15)] * 2


@pytest.mark.asyncio
async def test_eventos_lanca_a_proposta_da_b3_e_recusa_o_que_nao_fecha(tmp_path: Path) -> None:
    """Tela 7: a proposta (desdobro da movimentação) vira evento com a data ex; uma incorporação
    maior que a posição não é gravada e o motivo aparece."""
    banco = criar(tmp_path / "demo")
    agora_b3 = "AGORA CORRETORA DE TITULOS E VALORES MOBILIARIOS S/A"
    movimentos = planilha(tmp_path / "movimentacao-2023.xlsx", {"Movimentação": [
        CAB_MOV,
        ["Credito", "03/03/2023", "Desdobro", "GGBR4 - GERDAU S.A.", agora_b3, 300, "-", "-"],
    ]})  # fmt: skip
    importar_planilhas(banco, [movimentos], 1, AGORA)
    estado = _estado(banco)
    estado.titular, estado.ano = 1, 2023
    from tests.unit.test_servicos_eventos import _pacote_eventos

    estado.pasta_refs = _pacote_eventos(tmp_path, [])  # sem os eventos reais do pacote da B3
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/eventos")
        await user.should_see("A conferir (1)", retries=ESPERA)
        await user.should_see("Eventos lançados (0)")
        linha = _grade(user, "grade-propostas").options["rowData"][0]
        user.find(marker="grade-propostas").trigger("rowClicked", {"data": linha})
        await user.should_see("Proposta da B3: Desdobro GGBR4")
        [data] = user.find(marker="conferir-data-evento").elements
        assert isinstance(data, ui.input)
        data.set_value("2023-03-01")  # data ex (a B3 traz o crédito)
        user.find(marker="conferir-gravar-evento").click()
        await user.should_see("Eventos lançados (1)", retries=ESPERA)
        await user.should_see("A conferir (0)")
        user.find(marker="aba-conversoes").click()
        user.find(marker="conversoes-ativo-evento").type("GGBR4")
        user.find(marker="conversoes-quantidade-evento").type("1000")  # a posição é 600
        user.find(marker="conversoes-recebido-evento").type("GOAU4")
        user.find(marker="conversoes-qtd-recebida-evento").type("500")
        user.find(marker="conversoes-gravar-evento").click()
        await user.should_see("não fecha com as operações", retries=ESPERA)
        await user.should_see("Eventos lançados (1)")
    [evento] = eventos.listar(banco, 1)
    assert (evento.dados.tipo, evento.dados.data, evento.dados.origem) == (
        TipoEvento.DESDOBRAMENTO,
        date(2023, 3, 1),
        "b3",
    )


@pytest.mark.asyncio
async def test_carteira_exporta_a_posicao_da_data(demo: Path) -> None:
    """A posição exportada tem arquivos próprios (não sobrescreve os relatórios do ano)."""
    estado = _estado(demo)
    estado.titular, estado.ano = 1, 2023
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/carteira")
        await user.should_see("posições em", retries=ESPERA)
        user.find(marker="exportar-carteira").click()
        await user.should_see("exportada", retries=ESPERA)
    pasta = demo.parent / "relatorios" / "carteira"
    nomes = sorted(p.name for p in pasta.iterdir())
    prefixo = "coir-carteira-2023-12-31-por-titular-titular1"
    assert nomes and all(n.startswith(prefixo) for n in nomes)


AVISO_NO_SITE = ("https://coir.com.br/novidades.html#v99.0.0",
                 "https://coir.com.br/docs/manual/atualizacao.html")  # fmt: skip


def _links_da_versao(user: User) -> tuple[str, ...]:
    """O aviso de versão nova leva ao site (novidades da versão e manual), não ao GitHub."""
    return tuple(str(user.find(marker=m).elements.pop().props["href"])
                 for m in ("versao-novidades", "versao-como-atualizar"))  # fmt: skip


@pytest.mark.asyncio
async def test_atualizacoes_troca_as_tabelas_e_o_painel_avisa(
    tmp_path: Path, configuracao_temporaria: Path
) -> None:
    """F7b: com a opção "só avisar", o Painel avisa do pacote novo; em Atualizações, "Atualizar
    tudo" verifica o programa e passa o pacote (conferido) a ser o em uso, sem outro clique."""
    from coir.ui import preferencias
    from tests.unit.test_atualizacao_referencias import _github, _pacote

    estado = _estado(tmp_path / "dados" / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    estado.baixar = _github(_pacote(tmp_path))
    preferencias.escolher_ao_abrir(preferencias.AoAbrir.AVISAR)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/")
        await user.should_see("Há tabelas de referência novas (01/01/2099).", retries=ESPERA)
        await user.should_see("Há uma versão nova do COIR: 99.0.0.")
        assert _links_da_versao(user) == AVISO_NO_SITE
        await user.open("/atualizacoes")
        await user.should_see("Versão nova: 99.0.0.")  # já achada pelo Painel
        await user.should_see("(o da instalação)")
        user.find(marker="atualizar-tudo").click()
        await user.should_see("Programa: há a versão 99.0.0", retries=ESPERA)
        await user.should_see("CVM e Banco Central: tabelas atualizadas")
        await user.should_see("Em uso: pacote de 01/01/2099 (baixado)")
        assert _links_da_versao(user) == AVISO_NO_SITE
        user.find(marker="atualizar-tudo").click()
        await user.should_see("as tabelas em uso já são as mais novas", retries=ESPERA)
    assert estado.refs.ativos  # relidas do pacote baixado


@pytest.mark.asyncio
async def test_painel_atualiza_as_tabelas_sozinho_e_voltar_desliga(
    tmp_path: Path, configuracao_temporaria: Path
) -> None:
    """Com "Atualizar as tabelas sozinho", abrir o Painel baixa e usa o pacote novo. Voltar à
    anterior muda a opção para "só avisar": senão a próxima abertura traria as tabelas de volta."""
    from coir.servicos import atualizacao
    from coir.ui import preferencias
    from tests.unit.test_atualizacao_referencias import _github, _pacote

    estado = _estado(tmp_path / "dados" / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    estado.baixar = _github(_pacote(tmp_path))
    preferencias.escolher_ao_abrir(preferencias.AoAbrir.ATUALIZAR)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/")
        await user.should_see("Tabelas da CVM e do Banco Central atualizadas (01/01/2099).",
                              retries=ESPERA)  # fmt: skip
        await user.should_see("DARF da vez", retries=ESPERA)  # refeito com as tabelas novas
        assert atualizacao.situacao(estado.dados).baixado
        estado.baixar_tabelas()
        estado.usar_tabelas()  # outro pacote: o primeiro vira o anterior
        await user.open("/atualizacoes")
        user.find(marker="voltar-tabelas").click()
        await user.should_see("Ao abrir, o COIR agora só avisa", retries=ESPERA)
        [escolha] = user.find(marker="ao-abrir").elements
        assert isinstance(escolha, ui.select)
        assert escolha.value is preferencias.AoAbrir.AVISAR
    assert preferencias.ao_abrir() is preferencias.AoAbrir.AVISAR


@pytest.mark.asyncio
async def test_painel_sem_rede_continua_com_as_tabelas_de_antes(
    tmp_path: Path, configuracao_temporaria: Path
) -> None:
    """O pacote aparece na consulta mas não baixa: o Painel avisa e nada muda."""
    from coir.erros import AtualizacaoError
    from coir.servicos import atualizacao
    from coir.ui import preferencias
    from tests.unit.test_atualizacao_referencias import _github, _pacote

    estado = _estado(tmp_path / "dados" / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    responder = _github(_pacote(tmp_path))

    downloads: list[str] = []

    def baixar(url: str) -> bytes:
        if url.endswith(".zip"):
            downloads.append(url)
            raise AtualizacaoError("sem conexão")
        return responder(url)

    estado.baixar = baixar
    preferencias.escolher_ao_abrir(preferencias.AoAbrir.ATUALIZAR)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/")
        await user.should_see("Há tabelas de referência novas (01/01/2099).", retries=ESPERA)
        await user.open("/darf")
        await user.open("/")  # não insiste a cada visita ao Painel
        await user.should_see("Há tabelas de referência novas (01/01/2099).", retries=ESPERA)
    assert len(downloads) == 1
    assert not atualizacao.situacao(estado.dados).baixado


@pytest.mark.asyncio
async def test_sair_do_painel_no_meio_do_download_deixa_para_a_proxima_visita(
    tmp_path: Path, configuracao_temporaria: Path
) -> None:
    """Trocar de tela cancela o temporizador do Painel com o pacote ainda baixando: nada é
    aplicado pela metade, e a volta ao Painel atualiza."""
    from coir.servicos import atualizacao
    from coir.ui import preferencias
    from tests.unit.test_atualizacao_referencias import _github, _pacote

    estado = _estado(tmp_path / "dados" / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    responder = _github(_pacote(tmp_path))
    baixando, liberar = threading.Event(), threading.Event()

    def baixar(url: str) -> bytes:
        if url.endswith(".zip"):
            baixando.set()
            liberar.wait(20)
        return responder(url)

    estado.baixar = baixar
    preferencias.escolher_ao_abrir(preferencias.AoAbrir.ATUALIZAR)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/")
        assert await asyncio.to_thread(baixando.wait, 20)
        await user.should_see("Baixando as tabelas da CVM e do Banco Central", retries=ESPERA)
        user.find(marker="menu/darf").click()
        await user.should_not_see("Painel de", retries=ESPERA)
        liberar.set()
        assert not atualizacao.situacao(estado.dados).baixado
        user.find(marker="menu/").click()
        await user.should_see("Tabelas da CVM e do Banco Central atualizadas (01/01/2099).",
                              retries=ESPERA)  # fmt: skip
    assert atualizacao.situacao(estado.dados).baixado


@pytest.mark.asyncio
async def test_proventos_data_do_credito_do_jcp_muda_o_ano(tmp_path: Path) -> None:
    """F8: JCP pago em 10/03/2026 a 17,5% (sem data: declarado em 2026); o usuário informa o
    crédito em 15/12/2025 pelo informe e o JCP passa para 2025."""
    from sqlalchemy import select

    from coir.db.modelos import MovimentacaoB3
    from coir.db.sessao import conectar

    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    mov = planilha(tmp_path / "movimentacao-2026-10-16.xlsx", {"Movimentação": [
        CAB_MOV,
        ["Credito", "10/03/2026", "Juros Sobre Capital Próprio", "ITSA4 - ITAUSA",
         "XP INVESTIMENTOS CCTVM S/A", 1000, "0,5", "412,50"],
    ]})  # fmt: skip
    importar_planilhas(estado.banco, [mov], 1, AGORA)
    with conectar(estado.banco) as fabrica, fabrica() as s:
        chave = s.scalars(select(MovimentacaoB3.chave)).one()
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/proventos")
        await user.should_see("Data do crédito do JCP", retries=ESPERA)
        await user.should_see("declarado em 2026 · sem data")
        user.find(marker=f"credito-{chave[:12]}").type("15/12/2025")
        user.find(marker=f"salvar-credito-{chave[:12]}").click()
        await user.should_see("declarado em 2025 · informada", retries=ESPERA)


@pytest.mark.asyncio
async def test_proventos_fundo_marcado_sem_isencao_vai_para_a_exclusiva(tmp_path: Path) -> None:
    """Rendimento de KNRI11 em 14/03/2026 (100 x 0,80 = 80,00, sem retenção): isento. O usuário
    marca o fundo desde 01/01/2026 (10% das cotas) e o rendimento passa para a exclusiva (06)."""
    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    mov = planilha(tmp_path / "movimentacao-2026-10-16.xlsx", {"Movimentação": [
        CAB_MOV,
        ["Credito", "14/03/2026", "Rendimento", "KNRI11 - KINEA RENDA IMOBILIARIA",
         "XP INVESTIMENTOS CCTVM S/A", 100, "0,8", "80,00"],
    ]})  # fmt: skip
    importar_planilhas(estado.banco, [mov], 1, AGORA)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/proventos")
        await user.should_see("Fundos sem isenção dos rendimentos", retries=ESPERA)
        await user.should_see("Rendimentos de FII · isentos")
        fundo = user.find(marker="fundo-nao-isento").elements.pop()
        motivo = user.find(marker="motivo-nao-isento").elements.pop()
        assert isinstance(fundo, ui.select) and isinstance(motivo, ui.select)
        fundo.set_value("KNRI11")
        user.find(marker="desde-nao-isento").type("01/01/2026")
        motivo.set_value("DEZ_POR_CENTO")
        user.find(marker="salvar-nao-isento").click()
        await user.should_see("FII e Fiagro sem isenção · exclusiva (06)", retries=ESPERA)
        await user.should_see("KNRI11: 01/01/2026 a em aberto")
        await user.should_not_see("Rendimentos de FII · isentos")


@pytest.mark.asyncio
async def test_proventos_origem_do_reembolso_informada(tmp_path: Path) -> None:
    """F9: reembolso de BTC sem provento do dia para comparar (origem não identificada); o
    usuário informa JCP pelo informe e a origem passa a valer, gravada no banco."""
    from sqlalchemy import select

    from coir.db.modelos import MovimentacaoB3, OrigemReembolso
    from coir.db.sessao import conectar

    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    mov = planilha(tmp_path / "movimentacao-2026-10-16.xlsx", {"Movimentação": [
        CAB_MOV,
        ["Credito", "10/03/2026", "Reembolso", "ITSA4 - ITAUSA",
         "XP INVESTIMENTOS CCTVM S/A", 0, "-", "37,15"],
    ]})  # fmt: skip
    importar_planilhas(estado.banco, [mov], 1, AGORA)
    with conectar(estado.banco) as fabrica, fabrica() as s:
        chave = s.scalars(select(MovimentacaoB3.chave)).one()
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/proventos")
        await user.should_see("Origem dos reembolsos de BTC", retries=ESPERA)
        await user.should_see("não identificada")
        seletor = user.find(marker=f"origem-{chave[:12]}").elements.pop()
        assert isinstance(seletor, ui.select)
        seletor.set_value("JCP")
        await user.should_see("Origem gravada.", retries=ESPERA)
        await user.should_see("informada", retries=ESPERA)
    with conectar(estado.banco) as fabrica, fabrica() as s:
        assert [o.origem for o in s.scalars(select(OrigemReembolso))] == ["JCP"]
    [p] = [x for x in estado.proventos()[0] if x.chave == chave]
    assert (p.reembolso_de, p.reembolso_informado) == ("JCP", True)


@pytest.mark.asyncio
async def test_declaracao_anual_ficha_a_ficha_e_lancado(demo: Path) -> None:
    """F8, tela 14: na demonstração, 2025 tem mapeamento (exercício 2026): Bens e Direitos com o
    item em carteira, renda variável por mês e a marcação "lançado" gravada no banco; 2023
    usa o mapeamento do exercício 2024, e 2016 não tem mapeamento e a tela avisa."""
    estado = _estado(demo)
    estado.titular, estado.ano = 1, 2025
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/declaracao")
        await user.should_see("Exercício 2026, ano-calendário 2025", retries=ESPERA)
        await user.should_see("03.01", retries=ESPERA)
        user.find(marker="ficha-rv").click()
        await user.should_see("Mercado à Vista - Ações", retries=ESPERA)
        user.find(marker="lancado-rv:01").click()
        for _ in range(ESPERA):  # a gravação roda numa thread
            if "rv:01" in estado.lancados():
                break
            await asyncio.sleep(0.1)
        assert "rv:01" in estado.lancados()
        user.find(marker="ficha-conferencia").click()
        await user.should_see("Nenhuma DIRPF deste ano-calendário", retries=ESPERA)
    estado.marcar_lancado("rv:01", False)
    estado.ano = 2023
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/declaracao")
        await user.should_see("Exercício 2024, ano-calendário 2023", retries=ESPERA)
    estado.ano = 2016
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/declaracao")
        await user.should_see("Sem o mapeamento das fichas do programa IRPF 2017",
                              retries=ESPERA)  # fmt: skip


@pytest.mark.asyncio
async def test_declaracao_marcar_e_desmarcar_depressa_grava_o_ultimo(demo: Path) -> None:
    """Marcar e logo desmarcar "lançado": as duas gravações rodam em threads e a primeira, se
    terminar por último, deixava o item lançado no banco com a caixa desmarcada na tela."""
    estado = _estado(demo)
    estado.titular, estado.ano = 1, 2025
    liberar, terminou = threading.Event(), threading.Event()
    marcar = estado.marcar_lancado

    def marcar_lento(chave: str, lancado: bool) -> None:
        if lancado:
            liberar.wait(10)
        marcar(chave, lancado)
        if lancado:
            terminou.set()

    estado.marcar_lancado = marcar_lento  # type: ignore[method-assign]
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/declaracao")
        await user.should_see("Exercício 2026, ano-calendário 2025", retries=ESPERA)
        await user.should_see("03.01", retries=ESPERA)  # a ficha inicial (bens) já aberta
        user.find(marker="ficha-rv").click()
        await user.should_see("Mercado à Vista - Ações", retries=ESPERA)
        [caixa] = user.find(marker="lancado-rv:01").elements
        assert isinstance(caixa, ui.checkbox)
        caixa.set_value(True)
        await asyncio.sleep(0.3)  # a marcação começa a gravar (e espera)
        caixa.set_value(False)
        await asyncio.sleep(0.3)
        liberar.set()
        for _ in range(ESPERA):
            if terminou.is_set():
                break
            await asyncio.sleep(0.1)
        await asyncio.sleep(0.5)  # a desmarcação, se esperava a vez, grava agora
        assert caixa.value is False
        assert "rv:01" not in estado.lancados()


@pytest.mark.asyncio
async def test_proventos_trocar_a_origem_depressa_grava_a_ultima(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Escolher JCP e logo Dividendos na origem do reembolso: as duas gravações rodam em threads
    e a primeira, se terminar por último, deixava JCP no banco com Dividendos escolhido."""
    from sqlalchemy import select

    from coir.db.modelos import MovimentacaoB3, OrigemReembolso
    from coir.db.sessao import conectar
    from coir.ui.telas import proventos as tela

    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    mov = planilha(tmp_path / "movimentacao-2026-10-16.xlsx", {"Movimentação": [
        CAB_MOV,
        ["Credito", "10/03/2026", "Reembolso", "ITSA4 - ITAUSA",
         "XP INVESTIMENTOS CCTVM S/A", 0, "-", "37,15"],
    ]})  # fmt: skip
    importar_planilhas(estado.banco, [mov], 1, AGORA)
    with conectar(estado.banco) as fabrica, fabrica() as s:
        chave = s.scalars(select(MovimentacaoB3.chave)).one()
    liberar, terminou = threading.Event(), threading.Event()
    informar = tela.informar_origem_reembolso

    def informar_lento(banco: Path, ch: str, origem: str | None, agora: object) -> None:
        if origem == "JCP":
            liberar.wait(10)
        informar(banco, ch, origem, agora)  # type: ignore[arg-type]
        if origem == "JCP":
            terminou.set()

    monkeypatch.setattr(tela, "informar_origem_reembolso", informar_lento)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/proventos")
        await user.should_see("Origem dos reembolsos de BTC", retries=ESPERA)
        seletor = user.find(marker=f"origem-{chave[:12]}").elements.pop()
        assert isinstance(seletor, ui.select)
        seletor.set_value("JCP")
        await asyncio.sleep(0.3)  # a gravação de JCP começa (e espera)
        seletor.set_value("DIVIDENDO")
        await asyncio.sleep(0.3)
        liberar.set()
        for _ in range(ESPERA):
            if terminou.is_set():
                break
            await asyncio.sleep(0.1)
        await asyncio.sleep(1)  # a escolha de Dividendos, se esperava a vez, grava agora
    with conectar(estado.banco) as fabrica, fabrica() as s:
        assert [o.origem for o in s.scalars(select(OrigemReembolso))] == ["DIVIDENDO"]


def _provento(codigo: str, ano: int, liquido: str) -> Provento:
    return Provento(
        data=date(ano, 5, 10), titular=1, codigo=codigo, empresa=codigo, instituicao="XP",
        tipo=TipoProvento.DIVIDENDO, quantidade=D(1), liquido=D(liquido), bruto=D(liquido),
        irrf=D(0), aliquota=D(0), ano_declaracao=ano, origem="mov:1",
    )  # fmt: skip


@pytest.mark.asyncio
async def test_proventos_por_ativo_junta_os_anos_antigos_e_abre_os_pagamentos(
    tmp_path: Path,
) -> None:
    """AAAA3 pagou 10,00 em cada ano de 2015 a 2026 (120,00) e BBBB4, 40,00 em 2026: 75% e 25%.
    Cabem oito anos (2019 a 2026); 2015 a 2018 somam 40,00 em "Antes de 2019"."""
    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    lista = [_provento("AAAA3", ano, "10.00") for ano in range(2015, 2027)]
    lista.append(_provento("BBBB4", 2026, "40.00"))
    estado.proventos = lambda: (lista, [])  # type: ignore[method-assign]
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/proventos")
        await user.should_see("Dividendos · isentos (09)", retries=ESPERA)
        user.find(marker="aba-por-ativo").click()
        await user.should_see(marker="grade-por-ativo", retries=ESPERA)
        opcoes = _grade(user, "grade-por-ativo").options
        titulos = [c["headerName"] for c in opcoes["columnDefs"]]
        assert titulos == ["Ativo", "Antes de 2019", *map(str, range(2019, 2027)),
                           "Total líquido", "Parte do total"]  # fmt: skip
        aaaa, bbbb = opcoes["rowData"]
        assert (aaaa["c1"], aaaa["c10"], aaaa["c11"]) == ("40,00", "120,00", "75,00%")
        assert (bbbb["c0"], bbbb["c1"], bbbb["c11"]) == ("BBBB4", "", "25,00%")
        assert opcoes["pinnedBottomRowData"][0]["c9"] == "50,00"  # 2026

        user.find(marker="grade-por-ativo").trigger("rowClicked", {"data": aaaa})
        await user.should_see("Proventos de AAAA3")
        assert len(_grade(user, "grade-pagamentos").options["rowData"]) == 12

        periodo = user.find(marker="periodo-por-ativo").elements.pop()
        assert isinstance(periodo, ui.toggle)
        estado.ano = 2026
        periodo.set_value(False)
        for _ in range(ESPERA):
            await asyncio.sleep(0.05)
            opcoes = _grade(user, "grade-por-ativo").options
            if len(opcoes["columnDefs"]) == 4:
                break
        # em 2026, BBBB4 pagou mais: 40,00 de 50,00
        assert [(x["c0"], x["c1"], x["c3"]) for x in opcoes["rowData"]] == [
            ("BBBB4", "1", "80,00%"), ("AAAA3", "1", "20,00%")]  # fmt: skip


@pytest.mark.asyncio
async def test_proventos_por_ativo_sem_nenhum_provento(tmp_path: Path) -> None:
    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/proventos")
        user.find(marker="aba-por-ativo").click()
        await user.should_see("Nenhum provento neste período.", retries=ESPERA)
