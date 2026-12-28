"""F6: fluxos das telas 1, 3, 4 e 5 sem navegador (assistente, importar, notas, operações)."""

import asyncio
import base64
import json
import os
import re
import threading
from collections.abc import Callable
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
from typing import Any

import pytest
from nicegui import app, run, ui
from nicegui import helpers as nicegui_helpers
from nicegui.elements.upload_files import SmallFileUpload
from nicegui.testing.user import User
from nicegui.testing.user_simulation import user_simulation
from sqlalchemy import select

from coir import auditoria
from coir.config import VAR_DADOS, VERSAO
from coir.db.modelos import Operacao
from coir.db.sessao import conectar
from coir.domain.fiscal import Apuracao, PosicaoAtivo, TipoAtivo, Visao
from coir.parsing.extrair import ResultadoExtracao
from coir.servicos import carteira as carteira_servico
from coir.servicos import manutencao
from coir.servicos.cadastros import adicionar_titular
from coir.servicos.estado import Estado, Pendencia
from coir.servicos.notas import listar
from coir.ui import ocupado, tema
from coir.ui.app import montar
from tests.apoio import cpf_de_teste
from tests.fiscal_cases.apoio import Livro
from tools import notas_ficticias
from tools.banco_demo import criar, extrator, notas

AGORA = datetime(2026, 10, 16, 12, 0, 0)
ESPERA = 80  # tentativas de 0,1 s (a importação roda numa thread)


def _estado(banco: Path) -> Estado:
    estado = Estado(banco)
    estado.agora = lambda: AGORA
    estado.extrator = extrator(cpf_de_teste())
    return estado


async def _importar_a_pasta(user: User) -> None:
    """O botão da pasta e a confirmação (nunca importa direto)."""
    user.find(marker="importar-pasta").click()
    await user.should_see(marker="confirmar-importar", retries=ESPERA)
    user.find(marker="confirmar-importar").click()


async def _continuar_pasta(user: User, estado: Estado) -> None:
    """O "Continuar" do primeiro passo: a troca da pasta roda numa thread, com a janela bloqueada (a
    simulação enxerga os passos seguintes antes da hora)."""
    user.find(marker="continuar-pasta").click()
    for _ in range(ESPERA):
        await asyncio.sleep(0.1)
        if estado.existe and not ocupado.SITUACAO.ativo:
            break
    await asyncio.sleep(0.2)  # os passos se refazem com o banco novo


@pytest.fixture(scope="module")
def demo(tmp_path_factory: pytest.TempPathFactory) -> Path:
    return criar(tmp_path_factory.mktemp("demo"))


@pytest.mark.asyncio
async def test_assistente_do_zero_pasta_titular_e_notas(
    tmp_path: Path, configuracao_temporaria: Path
) -> None:
    estado = _estado(tmp_path / "inicial" / "coir.db")
    dados = tmp_path / "meus-dados"
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/")
        await user.should_see("Bem-vindo ao COIR")
        user.find(marker="pasta-dados").clear().type(str(dados))
        await _continuar_pasta(user, estado)
        await user.should_see("Quem é o titular das notas?")
        assert estado.banco == dados / "coir.db" and estado.existe
        assert json.loads(configuracao_temporaria.read_text(encoding="utf-8")) == {
            "dados": str(dados),
            "fontes.b3_autorizacao": "sim",  # da configuração dos testes
        }
        user.find(marker="nome").type("Titular Novo")
        user.find(marker="cpf").type(cpf_de_teste())
        user.find(marker="cadastrar").click()
        await user.should_see("Importe as notas de corretagem")
        await user.should_see("Titular Novo")  # já no seletor do topo
        assert estado.pronto
        user.find(marker="concluir").click()
        await user.should_see("Painel")


@pytest.mark.asyncio
async def test_assistente_recusa_cpf_invalido(tmp_path: Path) -> None:
    estado = _estado(tmp_path / "coir.db")
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/")
        await _continuar_pasta(user, estado)
        await user.should_see("Quem é o titular das notas?")
        user.find(marker="nome").type("Fulano")
        user.find(marker="cpf").type("11111111111")
        user.find(marker="cadastrar").click()
        await user.should_see("CPF inválido")
    assert estado.titulares() == []


@pytest.mark.asyncio
async def test_importar_pdfs_escolhidos_copia_para_a_pasta_e_mostra_cada_arquivo(
    tmp_path: Path,
) -> None:
    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    arquivos = notas()[:2]
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/importar")
        await user.should_see("Notas de corretagem (PDF)")
        [envio] = user.find(marker="enviar-pdfs").elements
        assert isinstance(envio, ui.upload)
        await envio.handle_uploads(
            [SmallFileUpload(f"{a.stem}.pdf", "application/pdf", a.read_bytes()) for a in arquivos]
        )
        await user.should_see("notas gravadas", retries=ESPERA)
        for a in arquivos:
            await user.should_see(f"{a.stem}.pdf")
    copiados = sorted(p.name for p in estado.pasta_notas.iterdir())
    assert copiados == sorted(f"{a.stem}.pdf" for a in arquivos)
    assert len(listar(estado.banco, None, None)) >= len(arquivos)


@pytest.mark.asyncio
async def test_importar_a_pasta_das_notas(tmp_path: Path) -> None:
    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    estado.pasta_notas.mkdir()
    origem = notas()[0]
    (estado.pasta_notas / f"{origem.stem}.pdf").write_bytes(origem.read_bytes())
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/importar")
        await _importar_a_pasta(user)
        await user.should_see("notas gravadas", retries=ESPERA)
        await user.should_see("gravado")
    assert listar(estado.banco, None, None)
    assert [p.name for p in estado.pasta_notas.iterdir()] == [f"{origem.stem}.pdf"]  # sem cópia


@pytest.mark.asyncio
async def test_reprocessar_notas_ja_importadas_pela_tela(tmp_path: Path) -> None:
    """A nota lida errada na primeira vez é trocada quando a opção está marcada."""
    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    estado.pasta_notas.mkdir()
    origem = notas()[0]
    (estado.pasta_notas / f"{origem.stem}.pdf").write_bytes(origem.read_bytes())
    certo = estado.extrator
    assert certo is not None

    def errado(caminho: Path) -> ResultadoExtracao:
        res = certo(caminho)
        [nota] = res.notas
        negocio = nota.negocios_bovespa[0].model_copy(update={"quantidade": Decimal(999)})
        res.notas = [nota.model_copy(
            update={"negocios_bovespa": (negocio, *nota.negocios_bovespa[1:])})]  # fmt: skip
        return res

    estado.extrator = errado
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/importar")
        await _importar_a_pasta(user)
        await user.should_see("notas gravadas", retries=ESPERA)
        estado.extrator = certo
        [opcao] = user.find(marker="reprocessar").elements
        assert isinstance(opcao, ui.checkbox)
        opcao.set_value(True)
        await _importar_a_pasta(user)
        await user.should_see("notas substituídas", retries=ESPERA)
        [gravada] = listar(estado.banco, None, None)
        estado.ano = gravada.data.year
        await user.open(f"/notas/{gravada.id}")
        await user.should_see("Alterada por reprocessamento", retries=ESPERA)
        user.find(marker="ver-versao-anterior").click()
        await user.should_see("lida de", retries=ESPERA)


@pytest.mark.asyncio
async def test_importar_pergunta_o_codigo_do_nome_em_duvida_e_importa_de_novo(
    tmp_path: Path,
) -> None:
    """Nome de pregão que valia para dois códigos na data: a tela pergunta, guarda a escolha e
    importa de novo a nota recusada (decisão de 16/11/2026)."""
    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    estado.refs = estado.refs.model_copy(update={"nomes_historicos": {
        "empresaydr1": (("2000-01-03", "2026-11-09", "EMPY31"),
                        ("2000-01-03", "2026-11-09", "EMPY20")),
    }})  # fmt: skip
    estado.pasta_notas.mkdir()
    origem = notas()[0]
    (estado.pasta_notas / f"{origem.stem}.pdf").write_bytes(origem.read_bytes())
    certo = estado.extrator
    assert certo is not None

    def em_duvida(caminho: Path) -> ResultadoExtracao:
        res = certo(caminho)
        [nota] = res.notas
        negocio = nota.negocios_bovespa[0].model_copy(update={"especificacao": "EMPRESA Y DR1"})
        res.notas = [nota.model_copy(
            update={"negocios_bovespa": (negocio, *nota.negocios_bovespa[1:])})]  # fmt: skip
        return res

    estado.extrator = em_duvida
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/importar")
        await _importar_a_pasta(user)
        await user.should_see("Qual é o código do ativo?", retries=ESPERA)
        await user.should_see("EMPRESA Y DR1")
        [origem_data] = {n.data_pregao for n in em_duvida(origem).notas}
        assert listar(estado.banco, None, None) == []
        [escolha] = user.find(marker=f"codigo-empresaydr1-{origem_data:%Y%m%d}").elements
        assert isinstance(escolha, ui.radio)
        escolha.set_value("EMPY20")
        user.find(marker="gravar-codigos").click()
        await user.should_see("gravado", retries=ESPERA)
        await user.should_not_see("Qual é o código do ativo?", retries=ESPERA)
    assert len(listar(estado.banco, None, None)) == 1
    with conectar(estado.banco) as fabrica, fabrica() as s:
        papeis = set(s.scalars(select(Operacao.papel)))
    assert "EMPY20" in papeis and "EMPY31" not in papeis


@pytest.mark.asyncio
async def test_notas_abre_a_nota_com_a_conciliacao(demo: Path) -> None:
    estado = _estado(demo)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/notas")
        await user.should_see("Escolha uma nota na lista.")
        lista = user.find(marker="lista-notas").elements.pop()
        assert isinstance(lista, ui.aggrid)
        primeira = lista.options["rowData"][0]
        user.find(marker="lista-notas").trigger("rowClicked", {"data": primeira})
        await user.should_see("Conciliada", retries=ESPERA)
        await user.should_see("não está na pasta das notas")  # fixtures: sem PDF


@pytest.mark.asyncio
async def test_notas_amplia_a_pagina_do_pdf(tmp_path: Path) -> None:
    """A página ampliada aparecia em branco (q-img preguiçoso dentro do diálogo): agora é uma
    imagem simples, renderizada maior ao abrir."""
    estado = _estado(criar(tmp_path / "demo", pdfs=True))
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/notas")
        lista = user.find(marker="lista-notas").elements.pop()
        assert isinstance(lista, ui.aggrid)
        user.find(marker="lista-notas").trigger("rowClicked", {"data": lista.options["rowData"][0]})
        await user.should_see(marker="pagina-pdf", retries=ESPERA)
        user.find(marker="pagina-pdf").trigger("click")
        ampliada = user.find(marker="pagina-ampliada").elements.pop()
        assert isinstance(ampliada, ui.interactive_image)
        for _ in range(ESPERA):
            if ampliada.source:
                break
            await asyncio.sleep(0.1)
        assert str(ampliada.source).startswith("data:image/png;base64,")


@pytest.mark.asyncio
async def test_notas_pagina_atrasada_nao_cobre_a_pagina_escolhida_depois(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Clicar em "pág. 2" e logo em "pág. 1": a página 2, desenhada por último, não pode ficar na
    tela no lugar da página escolhida (nem a ampliação abrir uma e mostrar outra)."""
    from coir.servicos import notas as servico_notas

    estado = _estado(criar(tmp_path / "demo", pdfs=True))
    [nota] = [n for n in listar(estado.banco, None, None) if len(n.paginas) > 1]
    estado.ano = nota.data.year
    liberar, terminou = threading.Event(), threading.Event()

    def pagina_png(pdf: Path, pagina: int, largura: int = 1100, senhas: Any = ()) -> bytes:
        if pagina == 2:
            liberar.wait(10)
            terminou.set()
        return f"pagina-{pagina}".encode()

    monkeypatch.setattr(servico_notas, "pagina_png", pagina_png)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open(f"/notas/{nota.id}")
        await user.should_see(marker="pagina-pdf", retries=ESPERA)
        [imagem] = user.find(marker="pagina-pdf").elements
        assert isinstance(imagem, ui.image)
        mostrada = "data:image/png;base64," + base64.b64encode(b"pagina-1").decode()
        for _ in range(ESPERA):
            if imagem.source == mostrada:
                break
            await asyncio.sleep(0.1)
        user.find("pág. 2").click()
        await asyncio.sleep(0.3)  # a página 2 começa a ser desenhada (e espera)
        user.find("pág. 1").click()
        await asyncio.sleep(0.3)
        liberar.set()
        for _ in range(ESPERA):
            if terminou.is_set():
                break
            await asyncio.sleep(0.1)
        await asyncio.sleep(0.5)  # a tarefa da página 2 volta ao laço da janela
        assert imagem.source == mostrada


@pytest.mark.asyncio
async def test_notas_filtra_pelo_numero(demo: Path) -> None:
    estado = _estado(demo)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/notas")
        lista = user.find(marker="lista-notas").elements.pop()
        assert isinstance(lista, ui.aggrid)
        total = len(lista.options["rowData"])
        numero = lista.options["rowData"][0]["c2"]
        user.find(marker="filtro-numero").type(numero)
        await user.should_see(f"de {total} nota")
        assert all(numero in r["c2"] for r in lista.options["rowData"])


@pytest.mark.asyncio
async def test_notas_filtra_pelo_ativo(demo: Path) -> None:
    """O código em minúsculas e com espaço também serve; limpar o filtro volta a lista inteira."""
    estado = _estado(demo)
    estado.ano = 2023  # duas notas: uma de ações e opções, outra de futuros
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/notas")
        lista = user.find(marker="lista-notas").elements.pop()
        assert isinstance(lista, ui.aggrid)
        todas = estado.lista_notas()
        com_ele = {n.id for n in todas if "WINZ23" in n.ativos}
        assert len(com_ele) == 1 and len(todas) == 2
        user.find(marker="filtro-ativo-notas").type(" winz23 ")
        await user.should_see("1 de 2 notas")
        assert {r["_chave"] for r in lista.options["rowData"]} == com_ele
        user.find(marker="filtro-ativo-notas").clear()
        await user.should_see("2 de 2 notas")


@pytest.mark.asyncio
async def test_operacoes_filtra_por_ativo_e_soma_no_rodape(demo: Path) -> None:
    estado = _estado(demo)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/operacoes")
        grade = user.find(marker="grade-operacoes").elements.pop()
        assert isinstance(grade, ui.aggrid)
        linhas = grade.options["rowData"]
        assert linhas and grade.options["pinnedBottomRowData"][0]["c0"] == (
            f"{len(linhas)} operações"
        )
        ativo = linhas[0]["c4"]
        user.find(marker="filtro-ativo").type(ativo)
        await user.should_see("Operações")
        assert {r["c4"] for r in grade.options["rowData"]} <= {
            r["c4"] for r in linhas if ativo in r["c4"]
        }


@pytest.mark.asyncio
async def test_operacoes_historico_de_todos_os_anos(demo: Path) -> None:
    """O histórico de um ativo em todos os anos: com o interruptor, a grade passa a ter as
    operações de todos os anos (a demonstração tem notas de 2008 a 2026)."""
    estado = _estado(demo)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/operacoes")
        grade = user.find(marker="grade-operacoes").elements.pop()
        assert isinstance(grade, ui.aggrid)
        do_ano = {r["c0"][-4:] for r in grade.options["rowData"]}
        chave = user.find(marker="filtro-todos-os-anos").elements.pop()
        assert isinstance(chave, ui.switch)
        chave.set_value(True)
        await user.should_see("Operações")
        anos = {r["c0"][-4:] for r in grade.options["rowData"]}
    assert do_ano == {"2026"} and len(anos) > 1


@pytest.mark.asyncio
async def test_clicar_numa_operacao_abre_a_nota(demo: Path) -> None:
    estado = _estado(demo)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/operacoes")
        grade = user.find(marker="grade-operacoes").elements.pop()
        assert isinstance(grade, ui.aggrid)
        linha = grade.options["rowData"][0]
        user.find(marker="grade-operacoes").trigger("rowClicked", {"data": linha})
        await user.should_see(f"Nota {linha['c3']}", retries=ESPERA)
        await user.should_see("Conciliada", retries=ESPERA)


@pytest.mark.asyncio
async def test_endereco_de_nota_invalido(demo: Path) -> None:
    estado = _estado(demo)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/notas/abc")
        await user.should_see("Nota 'abc' inválida.")


@pytest.mark.asyncio
async def test_carteira_abre_a_trilha_do_pm(demo: Path) -> None:
    estado = _estado(demo)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/carteira")
        await user.should_see("posições em", retries=ESPERA)
        grade = user.find(marker="grade-carteira").elements.pop()
        assert isinstance(grade, ui.aggrid)
        linha = grade.options["rowData"][0]
        user.find(marker="grade-carteira").trigger("rowClicked", {"data": linha})
        await user.should_see(f"Trilha do PM: {linha['c0']}", retries=ESPERA)
        await user.should_see("vale a ordem dos negócios da nota")  # parecer de 16/11/2026


@pytest.mark.asyncio
async def test_carteira_mostra_a_distribuicao_pelo_custo(demo: Path) -> None:
    """Rosca pelo custo da grade: por ativo, as fatias somam o custo total da grade; por tipo e
    por corretora, troca o agrupamento (por corretora, com a nota do custo de cada uma)."""
    estado = _estado(demo)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/carteira")
        await user.should_see("posições em", retries=ESPERA)
        await user.should_see("Pelo custo de aquisição", retries=ESPERA)
        grade = user.find(marker="grade-carteira").elements.pop()
        assert isinstance(grade, ui.aggrid)
        tickers = {r["c0"] for r in grade.options["rowData"]}
        rosca = user.find(marker="grafico-distribuicao").elements.pop()
        assert isinstance(rosca, ui.echart)
        fatias = rosca.options["series"][0]["data"]
        assert {f["name"].split()[0] for f in fatias} <= tickers
        assert all(f["name"].endswith("%") for f in fatias)  # percentual de cada fatia
        total = grade.options["pinnedBottomRowData"][0]
        assert rosca.options["title"]["text"] == total[f"c{len(grade.options['columnDefs']) - 1}"]
        user.find(marker="agrupar-distribuicao").elements.pop().set_value("tipo")  # type: ignore[attr-defined]
        await asyncio.sleep(0.3)
        nomes: set[str] = set()
        for _ in range(ESPERA):
            rosca = user.find(marker="grafico-distribuicao").elements.pop()
            assert isinstance(rosca, ui.echart)
            nomes = {f["name"].rsplit("  ", 1)[0] for f in rosca.options["series"][0]["data"]}
            if not nomes & tickers:
                break
            await asyncio.sleep(0.1)
        assert nomes and not nomes & tickers  # tipos ("Ação", "FII/Fiagro"), não tickers
        user.find(marker="agrupar-distribuicao").elements.pop().set_value("corretora")  # type: ignore[attr-defined]
        await user.should_see("vale o custo médio de cada uma", retries=ESPERA)


@pytest.mark.asyncio
async def test_carteira_conta_na_nota_as_posicoes_com_custo_zero(demo: Path) -> None:
    """Uma posição comprada sem custo (direito recebido, bonificação sem valor) não tem fatia:
    a nota de baixo da rosca a conta, sem valor, junto com as vendidas e os termos."""
    estado = _estado(demo)
    carteira = estado.carteira

    def com_direito(ate: date, visao: Any) -> Any:
        posicoes, contas = carteira(ate, visao)
        titular = estado.titular or 1
        direito = PosicaoAtivo(titular=titular, corretora=None, conta=None, ativo=999_999,
                               ticker="ZZZZ12", tipo=TipoAtivo.DIREITO, vencimento=None,
                               quantidade=Decimal(10), custo=Decimal(0))  # fmt: skip
        lancada = PosicaoAtivo(titular=titular, corretora=None, conta=None, ativo=999_998,
                               ticker="ZZZZA10", tipo=TipoAtivo.OPCAO, vencimento=None,
                               quantidade=Decimal(-100), custo=Decimal("-50.00"))  # fmt: skip
        return [*posicoes, direito, lancada], contas

    estado.carteira = com_direito  # type: ignore[method-assign]
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/carteira")
        await user.should_see("1 posição com custo zero", retries=ESPERA)
        nota = user.find(marker="nota-distribuicao").elements.pop()
        assert isinstance(nota, ui.label)
        # as vendidas do banco de teste somam com a opção lançada daqui (termos, se houver)
        fim = r"Fora do gráfico: \d+ posições vendidas(, \d+ termos? a liquidar)? e 1 posição "
        assert re.search(fim + r"com custo zero\.$", nota.text)
        assert "R$" not in nota.text.split("Fora do gráfico")[1]
        rosca = user.find(marker="grafico-distribuicao").elements.pop()
        assert isinstance(rosca, ui.echart)
        assert all(not f["name"].startswith("ZZZZ12") for f in rosca.options["series"][0]["data"])


@pytest.mark.asyncio
async def test_carteira_rosca_por_setor_com_a_nota_da_fonte_e_sem_setor(demo: Path) -> None:
    """Por setor: a ação vai para o setor da companhia no cadastro da CVM (VALE3 -> "Mineração e
    siderurgia"), o fundo e o derivativo pelo tipo, e a ação sem setor encontrado (ZZZZ3) para
    "Sem setor", contada na nota de baixo, sem valor."""
    estado = _estado(demo)
    carteira = estado.carteira

    def com_acao_sem_setor(ate: date, visao: Any) -> Any:
        posicoes, contas = carteira(ate, visao)
        desconhecida = PosicaoAtivo(titular=estado.titular or 1, corretora=None, conta=None,
                                    ativo=999_997, ticker="ZZZZ3", tipo=TipoAtivo.ACAO,
                                    vencimento=None, quantidade=Decimal(10),
                                    custo=Decimal("100.00"))  # fmt: skip
        return [*posicoes, desconhecida], contas

    estado.carteira = com_acao_sem_setor  # type: ignore[method-assign]
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/carteira")
        await user.should_see("Pelo custo de aquisição", retries=ESPERA)
        user.find(marker="agrupar-distribuicao").elements.pop().set_value("setor")  # type: ignore[attr-defined]
        await user.should_see("no cadastro da CVM (dados abertos)", retries=ESPERA)
        nota = user.find(marker="nota-distribuicao").elements.pop()
        assert isinstance(nota, ui.label)
        assert '1 ação ou unit sem setor encontrado no cadastro da CVM: fica em "Sem setor".' in (
            nota.text
        )
        assert "R$" not in nota.text
        rosca = user.find(marker="grafico-distribuicao").elements.pop()
        assert isinstance(rosca, ui.echart)
        nomes = {f["name"].rsplit("  ", 1)[0] for f in rosca.options["series"][0]["data"]}
        assert {"Mineração e siderurgia", "Sem setor"} <= nomes
        grade = user.find(marker="grade-carteira").elements.pop()
        assert isinstance(grade, ui.aggrid)
        assert not nomes & {r["c0"] for r in grade.options["rowData"]}  # grupos, não tickers


def _cores_fixas(opcoes: object) -> list[str]:
    """As chaves de cor com valor fixo (sem o ":" da expressão avaliada no navegador)."""
    if isinstance(opcoes, list):
        return [c for item in opcoes for c in _cores_fixas(item)]
    if not isinstance(opcoes, dict):
        return []
    return [
        *(
            str(k)
            for k in opcoes
            if str(k).lower().endswith("color") and not str(k).startswith(":")
        ),
        *(c for v in opcoes.values() for c in _cores_fixas(v)),
    ]


@pytest.mark.asyncio
async def test_graficos_seguem_o_tema_da_janela(
    demo: Path, configuracao_temporaria: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Os gráficos desenham em canvas, que não lê as variáveis CSS: textos, eixos, dica e séries
    pegam a cor do tema que a janela mostra (tema.cor_js), e trocar o tema no topo redesenha os
    gráficos abertos."""
    estado = _estado(demo)
    redesenhados: list[ui.echart] = []
    atualizar = ui.echart.update

    def espiar(self: ui.echart) -> None:
        redesenhados.append(self)
        atualizar(self)

    monkeypatch.setattr(ui.echart, "update", espiar)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/")
        await user.should_see("Desde o início", retries=ESPERA)
        grafico = user.find(marker="grafico-resultado").elements.pop()
        assert isinstance(grafico, ui.echart)
        o = grafico.options
        eixo = tema.cor_js("eixo")
        assert tema.CLARO.eixo in eixo and tema.ESCURO.eixo in eixo
        assert o["legend"]["textStyle"][":color"] == eixo
        assert o["xAxis"]["axisLabel"][":color"] == o["yAxis"]["axisLabel"][":color"] == eixo
        assert o["tooltip"][":backgroundColor"] == tema.cor_js("superficie")
        assert o["tooltip"]["textStyle"][":color"] == tema.cor_js("tinta")
        cores = ("caneta", "caneta", "carimbo", "positivo", "eixo")
        assert [s["itemStyle"][":color"] for s in o["series"]] == [tema.cor_js(c) for c in cores]
        assert not _cores_fixas(o)  # nenhuma cor solta, que valeria só para um dos temas
        redesenhados.clear()
        user.find(marker="alternar-tema").click()
        assert grafico in redesenhados
        await user.open("/carteira")
        await user.should_see("Pelo custo de aquisição", retries=ESPERA)
        rosca = user.find(marker="grafico-distribuicao").elements.pop()
        assert isinstance(rosca, ui.echart)
        assert rosca.options["title"]["textStyle"][":color"] == tema.cor_js("tinta")
        assert rosca.options["legend"]["textStyle"][":color"] == eixo
        assert rosca.options["tooltip"][":borderColor"] == tema.cor_js("linha")
    assert json.loads(configuracao_temporaria.read_text(encoding="utf-8"))["tema"] == "escuro"


@pytest.mark.asyncio
async def test_carteira_rosca_atrasada_nao_cobre_o_agrupamento_escolhido_depois(
    demo: Path,
) -> None:
    """Trocar para Corretora e voltar para Ativo: a rosca por corretora, que termina de calcular
    por último, não pode tomar o lugar da rosca por ativo que ficou escolhida."""
    estado = _estado(demo)
    liberar, terminou = threading.Event(), threading.Event()
    carteira = estado.carteira

    def carteira_lenta(ate: date, visao: Any) -> Any:
        if visao is Visao.CORRETORA:
            liberar.wait(10)
            try:
                return carteira(ate, visao)
            finally:
                terminou.set()
        return carteira(ate, visao)

    estado.carteira = carteira_lenta  # type: ignore[method-assign]
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/carteira")
        await user.should_see("Pelo custo de aquisição", retries=ESPERA)
        [toggle] = user.find(marker="agrupar-distribuicao").elements
        toggle.set_value("corretora")  # type: ignore[attr-defined]
        await asyncio.sleep(0.3)  # a rosca por corretora começa a ser calculada (e espera)
        toggle.set_value("ativo")  # type: ignore[attr-defined]
        await asyncio.sleep(0.3)
        liberar.set()
        for _ in range(ESPERA):
            if terminou.is_set():
                break
            await asyncio.sleep(0.1)
        await asyncio.sleep(0.5)  # a tarefa atrasada volta ao laço da janela
        await user.should_not_see("vale o custo médio de cada uma")
        rosca = user.find(marker="grafico-distribuicao").elements.pop()
        assert isinstance(rosca, ui.echart)
        grade = user.find(marker="grade-carteira").elements.pop()
        assert isinstance(grade, ui.aggrid)
        tickers = {r["c0"] for r in grade.options["rowData"]}
        assert {f["name"].split()[0] for f in rosca.options["series"][0]["data"]} <= tickers


@pytest.mark.asyncio
async def test_carteira_rosca_por_setor_atrasada_nao_cobre_o_tipo_escolhido_depois(
    demo: Path,
) -> None:
    """Trocar para Setor e logo para Tipo: a busca dos setores, que termina por último, não pode
    pôr a rosca por setor no lugar da rosca por tipo que ficou escolhida."""
    estado = _estado(demo)
    liberar, terminou = threading.Event(), threading.Event()
    setores = estado.setores

    def setores_lentos(tickers: frozenset[str]) -> dict[str, str]:
        liberar.wait(10)
        try:
            return setores(tickers)
        finally:
            terminou.set()

    estado.setores = setores_lentos  # type: ignore[method-assign]
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/carteira")
        await user.should_see("Pelo custo de aquisição", retries=ESPERA)
        [toggle] = user.find(marker="agrupar-distribuicao").elements
        toggle.set_value("setor")  # type: ignore[attr-defined]
        await asyncio.sleep(0.3)  # a rosca por setor espera os setores
        toggle.set_value("tipo")  # type: ignore[attr-defined]
        await asyncio.sleep(0.3)
        liberar.set()
        for _ in range(ESPERA):
            if terminou.is_set():
                break
            await asyncio.sleep(0.1)
        await asyncio.sleep(0.5)  # a tarefa atrasada volta ao laço da janela
        await user.should_not_see("no cadastro da CVM (dados abertos)")
        rosca = user.find(marker="grafico-distribuicao").elements.pop()
        assert isinstance(rosca, ui.echart)
        nomes = {f["name"].rsplit("  ", 1)[0] for f in rosca.options["series"][0]["data"]}
        assert nomes and nomes <= set(carteira_servico.TIPOS.values())


@pytest.mark.asyncio
async def test_carteira_posicao_atrasada_nao_cobre_a_data_escolhida_depois(demo: Path) -> None:
    """Trocar a data duas vezes seguidas: a posição da primeira data, que termina de calcular por
    último (a segunda já estava calculada), não pode tomar o lugar da data que ficou no campo."""
    estado = _estado(demo)
    antiga = date(2025, 12, 31)
    liberar, terminou = threading.Event(), threading.Event()
    carteira, termos = estado.carteira, estado.termos

    def carteira_lenta(ate: date, visao: Any) -> Any:
        if ate == antiga:
            liberar.wait(10)
        return carteira(ate, visao)

    def termos_marcados(ate: date) -> Any:
        try:
            return termos(ate)
        finally:
            if ate == antiga:
                terminou.set()

    estado.carteira = carteira_lenta  # type: ignore[method-assign]
    estado.termos = termos_marcados  # type: ignore[method-assign]
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/carteira")
        await user.should_see("posições em 16/10/2026", retries=ESPERA)
        [campo] = user.find(marker="data-carteira").elements
        campo.set_value(antiga.isoformat())  # type: ignore[attr-defined]
        await asyncio.sleep(0.3)  # a posição de 31/12/2025 começa a ser calculada (e espera)
        campo.set_value("2026-10-16")  # type: ignore[attr-defined]
        await user.should_see("posições em 16/10/2026", retries=ESPERA)
        liberar.set()
        for _ in range(ESPERA):
            if terminou.is_set():
                break
            await asyncio.sleep(0.1)
        await asyncio.sleep(0.5)  # a tarefa da data antiga volta ao laço da janela
        await user.should_not_see("posições em 31/12/2025")
        await user.should_see("posições em 16/10/2026")


@pytest.mark.asyncio
async def test_apuracao_abre_a_memoria_do_mes(demo: Path) -> None:
    estado = _estado(demo)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/apuracao")
        await user.should_see("Apurado até 16/10/2026", retries=ESPERA)
        grade = user.find(marker="grade-apuracao").elements.pop()
        assert isinstance(grade, ui.aggrid)
        nomes = [c["headerName"] for c in grade.options["columnDefs"]]
        assert nomes[5:7] == ["Isento", "PME (isento)"]  # o resultado de PME aparece no mês
        agosto = next(r for r in grade.options["rowData"] if r["c0"] == "Agosto")
        user.find(marker="grade-apuracao").trigger("rowClicked", {"data": agosto})
        await user.should_see("Memória de agosto de 2026")
        await user.should_see("1. Limite de isenção (ações à vista)")
        await user.should_see("Movimentos do mês com resultado (13)")
        await user.should_see("Resultado por ativo")
        por_ativo = user.find(marker="movimentos-por-ativo").elements.pop()
        movimentos = user.find(marker="movimentos-mes").elements.pop()
        assert isinstance(por_ativo, ui.aggrid) and isinstance(movimentos, ui.aggrid)
        linhas = por_ativo.options["rowData"]
        assert linhas and len(movimentos.options["rowData"]) == 13
        # clicar numa linha mostra só os movimentos dela; clicar de novo mostra todos
        linha = linhas[0]
        user.find(marker="movimentos-por-ativo").trigger("rowClicked", {"data": linha})
        await user.should_see("Resultado por ativo")
        vistos = movimentos.options["rowData"]
        assert 0 < len(vistos) < 13 and {r["c1"] for r in vistos} == {linha["c0"]}
        user.find(marker="movimentos-por-ativo").trigger("rowClicked", {"data": linha})
        await user.should_see("Resultado por ativo")
        assert len(movimentos.options["rowData"]) == 13


@pytest.mark.asyncio
async def test_clicar_no_mes_do_grafico_do_painel_abre_a_apuracao(demo: Path) -> None:
    """No gráfico desde o início, o mês pode ser de outro ano: o ano do topo muda junto."""
    estado = _estado(demo)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/")
        await user.should_see("Clique num mês para ver a apuração dele.", retries=ESPERA)
        periodo = user.find(marker="periodo-resultado").elements.pop()
        assert isinstance(periodo, ui.toggle)
        periodo.set_value("inicio")
        grafico = user.find(marker="grafico-resultado").elements.pop()
        assert isinstance(grafico, ui.echart)
        i = grafico.options["xAxis"]["data"].index("jan/24")
        user.find(marker="grafico-resultado").trigger("click", i)  # o navegador manda a coluna
        await user.should_see("Memória de janeiro de 2024", retries=ESPERA)
        assert estado.ano == 2024 and estado.apuracao_escolhida is None
        await user.open("/apuracao")  # a escolha vale uma vez só
        await user.should_see("Apurado até 31/12/2024", retries=ESPERA)
        await user.should_not_see("Memória de")


@pytest.mark.asyncio
async def test_apuracao_mostra_as_partes_da_recompra_de_venda_a_descoberto(demo: Path) -> None:
    """Recompra em agosto de vendas a descoberto de junho (no limite) e julho (acima dele): a
    memória de agosto mostra uma linha por mês da venda, com a quantidade, o resultado, as vendas
    do mês e a isenção de cada parte (dados fictícios; a apuração vem do motor)."""
    livro = Livro()
    livro.nota(date(2026, 5, 5), livro.op("C", "XXXX3", 10000, "10"))
    livro.nota(date(2026, 6, 10), livro.op("V", "YYYY3", 1000, "15"))
    livro.nota(date(2026, 7, 15), livro.op("V", "YYYY3", 1000, "15"),
               livro.op("V", "XXXX3", 500, "12"))  # fmt: skip
    livro.nota(date(2026, 8, 18), livro.op("C", "YYYY3", 2000, "12"))
    apuracao = livro.apurar(date(2026, 8, 31))
    estado = _estado(demo)
    estado.titular, estado.ano = 1, 2026
    estado.apuracao = lambda ate: apuracao  # type: ignore[method-assign]
    estado.notas_das_operacoes = lambda: {}  # type: ignore[method-assign]
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/apuracao")
        await user.should_see("Apurado até", retries=ESPERA)
        grade = user.find(marker="grade-apuracao").elements.pop()
        assert isinstance(grade, ui.aggrid)
        julho = next(r for r in grade.options["rowData"] if r["c0"] == "Julho")
        user.find(marker="grade-apuracao").trigger("rowClicked", {"data": julho})
        await user.should_see("Memória de julho de 2026")
        await user.should_not_see("Recompras de venda a descoberto: limite do mês de cada venda")
        agosto = next(r for r in grade.options["rowData"] if r["c0"] == "Agosto")
        user.find(marker="grade-apuracao").trigger("rowClicked", {"data": agosto})
        await user.should_see("Recompras de venda a descoberto: limite do mês de cada venda")
        partes = user.find(marker="partes-recompra").elements.pop()
        assert isinstance(partes, ui.aggrid)
        linhas = [[r[f"c{i}"] for i in range(7)] for r in partes.options["rowData"]]
        assert linhas == [
            ["18/08/2026", "YYYY3", "06/2026", "1.000", "3.000,00", "15.000,00", "isento"],
            ["18/08/2026", "YYYY3", "07/2026", "1.000", "3.000,00", "21.000,00", "tributável"],
        ]
        # a coluna Isenção dos movimentos continua com a marca do movimento inteiro
        movimentos = user.find(marker="movimentos-mes").elements.pop()
        assert isinstance(movimentos, ui.aggrid)
        assert [r["c9"] for r in movimentos.options["rowData"]] == ["isento em parte"]


@pytest.mark.asyncio
async def test_relatorios_mostra_e_exporta(demo: Path, tmp_path: Path) -> None:
    estado = _estado(demo)
    destino = tmp_path / "relatorios"
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/relatorios")
        await user.should_see("Resumo fiscal do ano", retries=ESPERA)
        user.find(marker="relatorio-livro-de-notas").click()
        await user.should_see("Livro de notas", retries=ESPERA)
        user.find(marker="formato-pdf").click()  # desmarca
        user.find(marker="formato-csv").click()
        user.find(marker="pasta-relatorios").clear().type(str(destino))
        user.find(marker="exportar").click()
        await user.should_see("1 arquivo gravado", retries=ESPERA)
    assert [p.name for p in destino.iterdir()] == ["coir-2026-titular1.xlsx"]


@pytest.mark.asyncio
async def test_relatorio_com_muitas_secoes_mostra_uma_por_vez(
    demo: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """A conferência do PM tem uma seção por ativo: dezenas de grades de uma vez derrubavam a
    conexão da página; acima do limite, uma grade por vez, escolhida na lista."""
    from coir.ui.telas import relatorios as tela

    monkeypatch.setattr(tela, "MAX_SECOES", 1)
    estado = _estado(demo)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/relatorios")
        await user.should_see("Resumo fiscal do ano", retries=ESPERA)
        user.find(marker="relatorio-conferencia-pm").click()
        await user.should_see(marker="secao-relatorio", retries=ESPERA)
        escolha = user.find(marker="secao-relatorio").elements.pop()
        assert isinstance(escolha, ui.select) and len(escolha.options) > 1


@pytest.mark.asyncio
async def test_operacoes_finalizadas_numa_grade_com_filtros_e_resumo(demo: Path) -> None:
    """Operações finalizadas do ano numa grade só, com o resumo por categoria e tipo; filtrar
    pelo ativo deixa só as dele e o resumo acompanha (2016: day trade da nota XP antiga)."""
    estado = _estado(demo)
    estado.ano = 2016
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/relatorios")
        await user.should_see("Resumo fiscal do ano", retries=ESPERA)
        user.find(marker="relatorio-operacoes-finalizadas").click()
        await user.should_see("Resultado por categoria e tipo", retries=ESPERA)
        # a vista que abre é por ativo, mês a mês; a operação a operação fica um clique adiante
        vista = user.find(marker="finalizadas-vista").elements.pop()
        assert isinstance(vista, ui.toggle) and vista.value == "ativo"
        vista.set_value("operacao")
        await user.should_see(marker="finalizadas")
        grade = user.find(marker="finalizadas").elements.pop()
        resumo = user.find(marker="finalizadas-resumo").elements.pop()
        assert isinstance(grade, ui.aggrid) and isinstance(resumo, ui.aggrid)
        ativo = grade.options["rowData"][0]["c1"]
        user.find(marker="finalizadas-ativo").type(ativo)
        await user.should_see("Resultado por categoria e tipo")
        assert {r["c1"] for r in grade.options["rowData"]} == {ativo}
        assert resumo.options["pinnedBottomRowData"][0]["c2"] == str(len(grade.options["rowData"]))
        vista.set_value("ativo")
        await user.should_see(marker="finalizadas-por-ativo")
        meses = [g for g in user.find(marker="finalizadas-por-ativo").elements
                 if isinstance(g, ui.aggrid)]  # fmt: skip
        assert meses and {r["c0"] for g in meses for r in g.options["rowData"]} == {ativo}
        # clicar numa linha do mês abre só as operações daquele ativo naquele dia
        linha = meses[0].options["rowData"][0]
        total = len(grade.options["rowData"])
        if len(meses) == 1:
            user.find(marker="finalizadas-por-ativo").trigger("rowClicked", {"data": linha})
            await user.should_see(marker="finalizadas")
            assert vista.value == "operacao"
            assert 0 < len(grade.options["rowData"]) <= total
            assert {r["c1"] for r in grade.options["rowData"]} == {linha["c0"]}


@pytest.mark.asyncio
async def test_darf_marcar_como_paga(tmp_path: Path) -> None:
    from datetime import date
    from decimal import Decimal

    from coir.servicos import darf
    from tests.unit.test_servicos_darf import MESES

    estado = _estado(tmp_path / "coir.db")
    estado.agora = lambda: datetime(2026, 4, 2, 10, 0, 0)
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    estado.darfs = lambda: darf.darfs(  # type: ignore[method-assign]
        MESES, darf.pagamentos(estado.banco, 1), date(2026, 4, 2), estado.fiscais
    )
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/darf")
        await user.should_see("2 DARFs em atraso", retries=ESPERA)  # jan e fev
        grade = user.find(marker="grade-darf").elements.pop()
        assert isinstance(grade, ui.aggrid)
        fevereiro = next(r for r in grade.options["rowData"] if r["c0"] == "02/2026")
        assert (fevereiro["c1"], fevereiro["c6"]) == ("6015", "em atraso")
        # largura mínima em que a data cabe inteira (conferida na captura: antes saía "30/04/2...")
        minimas = {c["headerName"]: c["minWidth"] for c in grade.options["columnDefs"]}
        assert minimas["Vencimento"] >= 88 and minimas["Pago em"] >= 88
        user.find(marker="grade-darf").trigger("rowClicked", {"data": fevereiro})
        await user.should_see("DARF de fevereiro/2026")
        await user.should_see("93,10")  # 91,59 + multa de 0,60 + juros de 0,91 até hoje
        user.find(marker="data-pagamento").clear().type("2026-04-01")
        user.find(marker="valor-pagamento").clear().type("93,10")
        user.find(marker="salvar-pagamento").click()
        await user.should_see("Pagamento registrado", retries=ESPERA)
        await user.should_see("Pago em 01/04/2026: 93,10", retries=ESPERA)
    pago = darf.pagamentos(estado.banco, 1)[(2026, 2)]
    assert (pago.data, pago.valor) == (date(2026, 4, 1), Decimal("93.10"))


@pytest.mark.asyncio
async def test_painel_abre_a_darf_atrasada_de_outro_ano(demo: Path) -> None:
    """A DARF da vez é de 2023 com o Painel em 2026: o botão leva à DARF no ano dela, já aberta,
    com o formulário de pagamento fixo (antes era um painel retrátil que fechava ao clicar)."""
    estado = _estado(demo)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/")
        await user.should_see("Competência 02/2023", retries=ESPERA)
        user.find(marker="ver-darf").click()
        await user.should_see("Registrar o pagamento", retries=ESPERA)
    assert estado.ano == 2023 and estado.darf_escolhida is None


@pytest.mark.asyncio
async def test_painel_trocar_o_ano_durante_o_calculo_nao_da_erro(
    demo: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """O usuário troca o ano enquanto o Painel ainda calcula: a tela é refeita e o cálculo antigo
    termina numa tela que não existe mais. Antes: "ValueError: list.remove(x): x not in list" ao
    tirar o indicador de espera (relatado ao abrir o zip de 10/11/2026)."""
    estado = _estado(demo)
    liberar = threading.Event()
    original = estado.apuracao

    def apuracao_lenta(ate: date) -> Apuracao:
        liberar.wait(10)
        return original(ate)

    estado.apuracao = apuracao_lenta  # type: ignore[method-assign]
    erros: list[Exception] = []
    tratar = app.handle_exception
    monkeypatch.setattr(app, "handle_exception", lambda e: (erros.append(e), tratar(e)))
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/")
        await user.should_see("Painel de 2026")
        await asyncio.sleep(0.3)  # o cálculo do Painel começou e espera
        ano = next(s for s in user.find(kind=ui.select).elements if s.props.get("label") == "Ano")
        ano.set_value(2025)
        await user.should_see("Painel de 2025")
        liberar.set()
        await user.should_see("DARF", retries=ESPERA)
        await asyncio.sleep(0.3)  # o cálculo da tela antiga termina depois
    assert erros == []


async def _ate(condicao: Callable[[], bool], o_que: str) -> None:
    """Espera a condição (sem prazo fixo de sleep, que falha numa máquina lenta)."""
    for _ in range(ESPERA * 2):
        if condicao():
            return
        await asyncio.sleep(0.05)
    raise AssertionError(f"não aconteceu a tempo: {o_que}")


def _avisos_do_nicegui(monkeypatch: pytest.MonkeyPatch) -> list[str]:
    """Guarda os avisos "uma vez só" do NiceGUI (elemento apagado e ainda usado etc.), que vão
    para o Registro de atividades do usuário."""
    avisos: list[str] = []
    monkeypatch.setattr(nicegui_helpers, "warn_once", lambda msg, **_: avisos.append(msg))
    return avisos


@pytest.mark.asyncio
async def test_sino_trocar_o_ano_durante_o_calculo_nao_da_aviso(
    demo: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """O sino conta as pendências depois de desenhar; trocar o ano refaz o topo e o cálculo antigo
    terminava limpando a lista do sino apagado. Antes: "An element has been deleted but is still
    being used" no Registro de atividades (relatado em 10/11/2026)."""
    estado = _estado(demo)
    liberar = threading.Event()
    original = estado.pendencias
    chamadas = {"comecadas": 0, "terminadas": 0}

    def pendencias_lentas() -> list[Pendencia]:
        chamadas["comecadas"] += 1
        try:
            liberar.wait(10)
            return original()
        finally:
            chamadas["terminadas"] += 1

    estado.pendencias = pendencias_lentas  # type: ignore[method-assign]
    avisos = _avisos_do_nicegui(monkeypatch)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/")
        await user.should_see("Painel de 2026")
        # o Painel e o sino pedem as pendências e ficam esperando
        await _ate(lambda: chamadas["comecadas"] >= 2, "o sino começar a contar")
        ano = next(s for s in user.find(kind=ui.select).elements if s.props.get("label") == "Ano")
        ano.set_value(2025)
        await user.should_see("Painel de 2025")
        await _ate(lambda: chamadas["comecadas"] >= 4, "o sino novo começar a contar")
        liberar.set()
        await _ate(
            lambda: chamadas["terminadas"] == chamadas["comecadas"], "os cálculos terminarem"
        )
        await user.should_see("DARF", retries=ESPERA)
    assert avisos == []


def _erros_da_interface(monkeypatch: pytest.MonkeyPatch) -> list[Exception]:
    """Guarda as exceções que o NiceGUI mandaria ao Registro de atividades."""
    erros: list[Exception] = []
    tratar = app.handle_exception
    monkeypatch.setattr(app, "handle_exception", lambda e: (erros.append(e), tratar(e)))
    return erros


TELAS_QUE_CALCULAM = (
    "/", "/resultados", "/apuracao", "/darf", "/proventos", "/declaracao", "/relatorios",
    "/carteira",
    "/eventos", "/opcoes", "/futuros", "/conciliacao",
)  # fmt: skip


@pytest.mark.asyncio
async def test_trocar_o_ano_durante_o_calculo_de_cada_tela_nao_da_erro_nem_aviso(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Toda tela que calcula numa thread: o ano muda (a tela e o sino são refeitos) antes de o
    cálculo terminar. O timer apagado com a tela cancela o cálculo: o run.io_bound levanta
    CancelledError (no NiceGUI 3 devolvia None e a função seguia), e nada pode mexer nos elementos
    apagados."""
    estado = _estado(criar(tmp_path))  # banco próprio: a tela Eventos lança os automáticos
    liberar = [threading.Event()]
    # chamadas começadas, à espera (corrotinas) e em thread: a thread de um cálculo cancelado
    # continua presa depois que o run.io_bound já levantou CancelledError
    conta = {"comecadas": 0, "esperando": 0, "threads": 0}
    trava = threading.Lock()
    original = run.io_bound

    async def io_bound_preso(f: Any, *args: Any, **kwargs: Any) -> Any:
        evento = liberar[0]

        def preso() -> Any:
            try:
                evento.wait(10)  # o cálculo "demora" até a tela ser refeita
                return f(*args, **kwargs)
            finally:
                with trava:
                    conta["threads"] -= 1

        with trava:
            conta["comecadas"] += 1
            conta["esperando"] += 1
            conta["threads"] += 1
        try:
            return await original(preso)
        finally:
            conta["esperando"] -= 1

    monkeypatch.setattr(run, "io_bound", io_bound_preso)
    avisos, erros = _avisos_do_nicegui(monkeypatch), _erros_da_interface(monkeypatch)
    async with user_simulation(lambda: montar(estado)) as user:
        for i, rota in enumerate(TELAS_QUE_CALCULAM):
            liberar[0] = threading.Event()
            antes = conta["comecadas"]
            await user.open(rota)
            # a tela e o sino começaram a calcular e esperam
            await _ate(lambda a=antes: conta["comecadas"] - a >= 2, f"{rota} calcular")
            ano = next(s for s in user.find(kind=ui.select).elements
                       if s.props.get("label") == "Ano")  # fmt: skip
            ano.set_value(2025 if i % 2 == 0 else 2026)
            liberar[0].set()
            await _ate(lambda: conta["esperando"] == conta["threads"] == 0, f"{rota} terminar")
            assert (avisos, erros) == ([], []), rota


@pytest.mark.asyncio
async def test_darf_trocar_o_ano_enquanto_grava_o_pagamento_nao_da_aviso(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Um clique não é cancelado junto com a tela: a gravação termina depois e a tela DARF ia
    recarregar a lista que a troca de ano já tinha apagado. O pagamento continua gravado."""
    from coir.servicos import darf

    estado = _estado(criar(tmp_path))
    liberar, gravando = threading.Event(), threading.Event()
    original = darf.registrar_pagamento

    def registrar_lento(*args: Any, **kwargs: Any) -> Any:
        gravando.set()
        liberar.wait(10)
        return original(*args, **kwargs)

    monkeypatch.setattr(darf, "registrar_pagamento", registrar_lento)
    avisos, erros = _avisos_do_nicegui(monkeypatch), _erros_da_interface(monkeypatch)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/")
        await user.should_see("Competência 02/2023", retries=ESPERA)
        user.find(marker="ver-darf").click()
        await user.should_see("Registrar o pagamento", retries=ESPERA)
        user.find(marker="salvar-pagamento").click()
        await _ate(gravando.is_set, "a gravação começar")
        ano = next(s for s in user.find(kind=ui.select).elements if s.props.get("label") == "Ano")
        ano.set_value(2025)
        await user.should_see("As DARFs de 2025", retries=ESPERA)
        liberar.set()
        # o aviso sai no mesmo passo em que a tela DARF antiga se recarregaria
        await user.should_see("Pagamento registrado", retries=ESPERA)
    assert (avisos, erros) == ([], [])
    assert (2023, 2) in darf.pagamentos(estado.banco, estado.titular or 0)


@pytest.mark.asyncio
async def test_painel_mostra_darf_pendencias_e_grafico(demo: Path) -> None:
    estado = _estado(demo)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/")
        await user.should_see("Painel de 2026")
        await user.should_see("Competência 02/2023", retries=ESPERA)  # atraso de outro ano
        await user.should_see("DARFs em atraso (2023")
        grafico = user.find(marker="grafico-resultado").elements.pop()
        assert isinstance(grafico, ui.echart)
        nomes = [s["name"] for s in grafico.options["series"]]
        assert nomes == ["Comum", "Isento", "Day trade", "FII", "Acumulado"]
        assert grafico.options["xAxis"]["data"][0] == "Jan"  # o ano escolhido (2026)
        meses_do_ano = len(grafico.options["xAxis"]["data"])
        acumulado = grafico.options["series"][-1]["data"]
        mensal = [sum(s["data"][i] for s in grafico.options["series"][:4])
                  for i in range(meses_do_ano)]  # fmt: skip
        assert acumulado[-1] == pytest.approx(sum(mensal))  # a linha soma os meses
        user.find(marker="periodo-resultado").elements.pop().set_value("inicio")  # type: ignore[attr-defined]
        await user.should_see("Desde o início")
        grafico = user.find(marker="grafico-resultado").elements.pop()
        assert isinstance(grafico, ui.echart)
        rotulos = grafico.options["xAxis"]["data"]
        assert len(rotulos) > meses_do_ano and rotulos[-1].endswith("/26")  # todos os anos


@pytest.mark.asyncio
async def test_cadastros_adiciona_e_renomeia_titular(tmp_path: Path) -> None:
    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Primeiro")
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/cadastros")
        await user.should_see("Primeiro")
        await user.should_see("CPF ***.***.247-** · id 1")  # nunca o CPF inteiro
        user.find(marker="novo-titular").click()
        user.find(marker="novo-nome").type("Segundo")
        user.find(marker="novo-cpf").type(cpf_de_teste("111444777"))
        user.find(marker="cadastrar-titular").click()
        await user.should_see("Titular cadastrado.", retries=ESPERA)
        user.find(marker="renomear-1").click()
        user.find(marker="nome-novo").clear().type("Primeiro Renomeado")
        user.find(marker="salvar-nome").click()
        await user.should_see("Primeiro Renomeado")
    assert sorted(t.nome for t in estado.titulares()) == ["Primeiro Renomeado", "Segundo"]


@pytest.mark.asyncio
async def test_configuracoes_backup_restaurar_e_tema(
    tmp_path: Path, configuracao_temporaria: Path
) -> None:
    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Antes")
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/configuracoes")
        await user.should_see("Nenhum backup ainda.")
        await user.should_see("Licença e código-fonte")  # avisos legais da AGPL
        [fonte] = user.find(marker="codigo-fonte").elements
        assert isinstance(fonte, ui.link)
        assert fonte.props["href"] == f"https://github.com/MarceloPCF/COIR/tree/v{VERSAO}"
        user.find(marker="fazer-backup").click()
        await user.should_see("Backup feito", retries=ESPERA)
        from coir.servicos.cadastros import renomear_titular

        renomear_titular(estado.banco, 1, "Depois")
        estado.agora = lambda: datetime(2026, 10, 16, 12, 5, 0)  # outro nome de backup
        [copia] = manutencao.backups(estado.banco)
        user.find(marker=f"restaurar-{copia.caminho.name}").click()
        user.find(marker="confirmar-restaurar").click()
        await user.should_see("Banco restaurado", retries=ESPERA)
        radio = user.find(marker="tema").elements.pop()
        assert isinstance(radio, ui.radio)
        radio.set_value("escuro")
        await user.should_see("Configurações")
    assert [t.nome for t in estado.titulares()] == ["Antes"]
    assert len(list((tmp_path / "backups").glob("coir-*.db"))) == 2  # o de antes da restauração
    assert json.loads(configuracao_temporaria.read_text(encoding="utf-8"))["tema"] == "escuro"


@pytest.mark.asyncio
async def test_configuracoes_avisa_que_a_variavel_aponta_para_outra_pasta(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """COIR_DADOS vale mais que a pasta escolhida: na próxima abertura o COIR usa a da variável."""
    em_uso, da_variavel = tmp_path / "em-uso", tmp_path / "da-variavel"
    em_uso.mkdir()
    monkeypatch.setenv(VAR_DADOS, str(da_variavel))
    estado = _estado(em_uso / "coir.db")
    estado.preparar(AGORA)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/configuracoes")
        await user.should_see(marker="variavel-diferente")
        await user.should_see(f"Em uso agora: {em_uso}")
        await user.should_see(f"Na próxima abertura: {da_variavel}")
        await user.should_see("na próxima abertura, o COIR vai usar outra pasta")
        await user.should_see("procure por “variáveis de ambiente”")
        await user.should_not_see(marker="variavel-igual")
    assert os.environ[VAR_DADOS] == str(da_variavel)  # o COIR só avisa
    assert not da_variavel.exists()


@pytest.mark.asyncio
async def test_configuracoes_com_a_variavel_na_pasta_em_uso_mostra_so_uma_linha(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setenv(VAR_DADOS, f"{tmp_path}{os.sep}")  # a barra no fim não faz diferença
    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/configuracoes")
        await user.should_see(marker="variavel-igual")
        await user.should_see("só vale até fechar o programa")
        await user.should_not_see(marker="variavel-diferente")


@pytest.mark.parametrize("valor", [None, "  "])
@pytest.mark.asyncio
async def test_configuracoes_e_assistente_sem_a_variavel_nao_mostram_aviso(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, valor: str | None
) -> None:
    if valor is None:
        monkeypatch.delenv(VAR_DADOS, raising=False)
    else:
        monkeypatch.setenv(VAR_DADOS, valor)
    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    async with user_simulation(lambda: montar(estado)) as user:
        for rota, texto in (("/configuracoes", "Trocar a pasta"), ("/inicio", "Continuar")):
            await user.open(rota)
            await user.should_see(texto)
            await user.should_not_see(marker="variavel-igual")
            await user.should_not_see(marker="variavel-diferente")
            await user.should_not_see(VAR_DADOS)


@pytest.mark.asyncio
async def test_assistente_troca_a_pasta_e_o_aviso_da_variavel_acompanha(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Antes da troca, a linha de que ela só vale até fechar; ao voltar ao passo, o aviso com as
    duas pastas."""
    inicial, nova = tmp_path / "inicial", tmp_path / "nova"
    monkeypatch.setenv(VAR_DADOS, str(inicial))
    ja_usada = _estado(nova / "coir.db")  # com titular, o passo 2 tem o botão Voltar
    nova.mkdir()
    ja_usada.preparar(AGORA)
    adicionar_titular(ja_usada.banco, cpf_de_teste(), "Titular")
    estado = _estado(inicial / "coir.db")
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/inicio")
        await user.should_see(marker="variavel-igual")
        user.find(marker="pasta-dados").clear().type(str(nova))
        user.find(marker="continuar-pasta").click()
        await user.should_see("Titular já cadastrado", retries=ESPERA)
        assert estado.dados == nova
        await user.should_not_see(marker="variavel-igual")  # o passo 1 já está refeito
        await user.should_see(f"Em uso agora: {nova}")
        await user.should_see(f"Na próxima abertura: {inicial}")


@pytest.mark.asyncio
async def test_suporte_prepara_confere_e_grava_o_zip(tmp_path: Path) -> None:
    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    nome, texto = notas_ficticias.textos(notas_ficticias.carregar())[0]
    nota = notas_ficticias.pdf(texto, tmp_path / f"{nome}.pdf")
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/suporte")
        await user.should_see("Enviar notas para suporte")
        await user.should_see("Dados para ocultar")
        [envio] = user.find(marker="suporte-pdfs").elements
        assert isinstance(envio, ui.upload)
        await envio.handle_uploads(
            [SmallFileUpload(f"{nome}.pdf", "application/pdf", nota.read_bytes())]
        )
        await user.should_see("nota-01: 1 página, ", retries=ESPERA)
        [zip_] = user.find(marker="suporte-zip").elements
        assert isinstance(zip_, ui.button) and not zip_.enabled  # só depois de conferir
        user.find(marker="suporte-conferi").click()
        assert zip_.enabled
        user.find(marker="suporte-zip").click()
        await user.should_see("Gravado:")
        await user.should_see("Envie para suporte.coir@gmail.com")  # o alto da tela já tem o e-mail
    assert len(list((estado.dados / "suporte").glob("*/notas-para-suporte-*.zip"))) == 1


@pytest.mark.asyncio
async def test_suporte_mostra_os_contatos(tmp_path: Path) -> None:
    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/suporte")
        await user.should_see(marker="suporte-contatos")
        links = {
            e.props["href"]
            for linha in user.find(marker="suporte-contatos").elements
            for e in linha.descendants()
            if isinstance(e, ui.link)
        }
    assert links == {
        "mailto:suporte.coir@gmail.com",
        "https://coir.com.br",
        "https://www.instagram.com/coirapp/",
        "https://www.youtube.com/@coirapp",
    }


@pytest.mark.asyncio
async def test_suporte_prepara_o_registro(tmp_path: Path) -> None:
    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    auditoria.configurar(estado.dados, "9.9.9")
    estado.agora = datetime.now  # o registro é do relógio de verdade, não do AGORA dos testes
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/suporte")
        await user.should_see("Enviar o registro ao suporte")
        user.find(marker="registro-preparar").click()
        await user.should_see("Escrever e-mail", retries=ESPERA)
    assert len(list((estado.dados / "suporte").glob("registro-*/registro-para-suporte-*.zip"))) == 1


@pytest.mark.asyncio
async def test_suporte_grava_os_dados_para_ocultar(tmp_path: Path) -> None:
    from coir.servicos import suporte

    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/suporte")
        user.find(marker="ocultar-nome").type("Fulana de Tal")
        user.find(marker="ocultar-cpf").type(cpf_de_teste())
        user.find(marker="ocultar-cidade").type("Cidade Exemplo")
        user.find(marker="ocultar-gravar").click()
        await user.should_see("Dados para ocultar gravados.")
    [d] = suporte.carregar_dados(estado.dados)
    assert (d.nome, d.cpf, d.cidade) == ("Fulana de Tal", cpf_de_teste(), "Cidade Exemplo")


@pytest.mark.asyncio
async def test_importar_troca_a_pasta_das_notas(
    tmp_path: Path, configuracao_temporaria: Path
) -> None:
    """A pasta das notas pode ser outra (a que o usuário já usa); fica na configuração."""
    estado = _estado(tmp_path / "dados" / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    minhas = tmp_path / "minhas-notas"
    minhas.mkdir()
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/importar")
        user.find(marker="pasta_notas-campo").clear().type(str(minhas))
        user.find(marker="pasta_notas-usar").click()
        await user.should_see("Pasta trocada.")
    assert estado.pasta_notas == minhas.resolve()
    assert json.loads(configuracao_temporaria.read_text(encoding="utf-8"))["pasta_notas"]


@pytest.mark.asyncio
async def test_cadastros_grava_o_prejuizo_inicial(tmp_path: Path) -> None:
    """Quem começa sem as notas antigas informa o prejuízo a compensar em 31/12."""
    from decimal import Decimal

    from coir.servicos import saldos_iniciais

    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/cadastros")
        user.find(marker="aba-saldos").click()
        await user.should_see(
            'Prejuízo de FII e Fiagro vai em "FII e Fiagro", também no day trade', retries=ESPERA
        )
        user.find(marker="saldo-comum").type("1.234,56")
        user.find(marker="saldo-fii").type("10")
        user.find(marker="salvar-saldos").click()
        await user.should_see("Saldos iniciais gravados.", retries=ESPERA)
    saldo = saldos_iniciais.ler(estado.banco, 1)
    assert saldo is not None
    assert (saldo.ano, saldo.comum, saldo.day_trade, saldo.fii) == (
        2025, Decimal("1234.56"), Decimal("0"), Decimal("10"))  # fmt: skip


@pytest.mark.asyncio
async def test_nota_manual_grava_mostra_e_remove(tmp_path: Path) -> None:
    """Nota manual (24/11/2026): o formulário cria a conta nova, grava, a nota aparece marcada
    como manual e sai pela remoção com confirmação."""
    from coir.servicos import nota_manual as nm

    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    estado.ano = 2025
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/notas")
        user.find(marker="nova-nota-manual").click()
        await user.should_see("Digite a nota como a corretora", retries=ESPERA)
        user.find(marker="manual-corretora").type("XP")
        user.find(marker="manual-numero-conta").type("123")
        user.find(marker="manual-data").type("2025-03-10")
        user.find(marker="manual-ativo-0").type("PETR4")
        user.find(marker="manual-quantidade-0").type("100")
        user.find(marker="manual-preco-0").type("30,00")
        user.find(marker="manual-custo-emolumentos").type("0,90")
        user.find(marker="manual-conferir").click()
        await user.should_see("Valor das operações R$ 3.000,00", retries=ESPERA)
        user.find(marker="manual-gravar").click()
        await user.should_see("Nota M1 gravada", retries=ESPERA)
        [gravada] = listar(estado.banco, None, None)
        assert nm.eh_manual(gravada.arquivo) and gravada.custos == Decimal("0.90")
        await user.open(f"/notas/{gravada.id}")
        await user.should_see("Nota digitada à mão", retries=ESPERA)
        user.find(marker="remover-nota-manual").click()
        await user.should_see("Remover a nota manual M1?", retries=ESPERA)
        user.find(marker="remover-sim").click()
        await user.should_see("Nota M1 removida", retries=ESPERA)
    assert listar(estado.banco, None, None) == []


@pytest.mark.asyncio
async def test_nota_manual_parecida_pede_confirmacao(tmp_path: Path) -> None:
    """A mesma nota digitada de novo com outro número (M2) mostra a M1 da mesma conta e pregão e
    só grava em "Gravar mesmo assim"."""
    estado = _estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    estado.ano = 2025

    async def preencher(user: Any, conta_nova: bool) -> None:
        user.find(marker="nova-nota-manual").click()
        await user.should_see("Digite a nota como a corretora", retries=ESPERA)
        if conta_nova:
            user.find(marker="manual-corretora").type("XP")
            user.find(marker="manual-numero-conta").type("123")
        user.find(marker="manual-data").type("2025-03-10")
        user.find(marker="manual-ativo-0").type("PETR4")
        user.find(marker="manual-quantidade-0").type("100")
        user.find(marker="manual-preco-0").type("30,00")
        user.find(marker="manual-gravar").click()

    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/notas")
        await preencher(user, conta_nova=True)
        await user.should_see("Nota M1 gravada", retries=ESPERA)
        await user.open("/notas")
        await preencher(user, conta_nova=False)
        await user.should_see("Já há nota nesta conta e pregão", retries=ESPERA)
        await user.should_see("nota M1 (manual)")
        assert len(listar(estado.banco, None, None)) == 1
        user.find(marker="parecida-gravar").click()
        await user.should_see("Nota M2 gravada", retries=ESPERA)
    assert len(listar(estado.banco, None, None)) == 2


@pytest.mark.asyncio
async def test_darf_paga_que_deixou_de_existir_continua_na_tela(tmp_path: Path) -> None:
    """O pagamento de maio (sem imposto na apuração de hoje) aparece com a explicação e pode ser
    desfeito; e alterar um pagamento não apaga a observação gravada."""
    from coir.servicos import darf
    from tests.unit.test_servicos_darf import MESES

    estado = _estado(tmp_path / "coir.db")
    estado.agora = lambda: datetime(2026, 7, 2, 10, 0, 0)
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    for m, valor in ((2, "93.10"), (5, "50.00")):
        darf.registrar_pagamento(
            estado.banco, estado.dados, 1, 2026, m, date(2026, 6, 1), Decimal(valor),
            estado.agora(), observacao="pix do banco",
        )  # fmt: skip
    estado.darfs = lambda: darf.darfs(  # type: ignore[method-assign]
        MESES, darf.pagamentos(estado.banco, 1), date(2026, 7, 2), estado.fiscais, 2026
    )
    async with user_simulation(lambda: montar(estado)) as user:
        await user.open("/darf")
        await user.should_see(marker="grade-darf", retries=ESPERA)
        grade = user.find(marker="grade-darf").elements.pop()
        assert isinstance(grade, ui.aggrid)
        linhas = {r["c0"]: r for r in grade.options["rowData"]}
        user.find(marker="grade-darf").trigger("rowClicked", {"data": linhas["02/2026"]})
        await user.should_see("DARF de fevereiro/2026")
        user.find(marker="valor-pagamento").clear().type("95,00")
        user.find(marker="salvar-pagamento").click()
        await user.should_see("Pago em 01/06/2026: 95,00", retries=ESPERA)
        assert darf.pagamentos(estado.banco, 1)[(2026, 2)].observacao == "pix do banco"
        user.find(marker="grade-darf").trigger("rowClicked", {"data": linhas["05/2026"]})
        await user.should_see(marker="pagamento-sem-darf")
        await user.should_see("50,00 maior que o devido")
        user.find(marker="desfazer-pagamento").click()
        await user.should_see("Registro de pagamento desfeito", retries=ESPERA)
    assert set(darf.pagamentos(estado.banco, 1)) == {(2026, 2)}
