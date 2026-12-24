"""Peças comuns das telas: aviso longo recolhido, colunas sem valor escondidas, botões só com ícone
e os nomes das telas no registro de atividades."""

import ast
from collections.abc import Iterator
from decimal import Decimal
from pathlib import Path

import pytest
from nicegui import ui
from nicegui.testing.user_simulation import user_simulation

import coir.ui
from coir.reports.modelo import Coluna, Secao, TipoColuna, Valor
from coir.servicos.manutencao import NOMES_TELA, RE_TELA
from coir.ui import tabela
from coir.ui.aviso import LONGO, aviso

PASTA_UI = Path(coir.ui.__file__).parent
T = TipoColuna


@pytest.mark.asyncio
async def test_aviso_longo_comeca_recolhido_e_abre_no_botao() -> None:
    rotulos: list[ui.label] = []

    def pagina() -> None:
        rotulos.append(aviso("x" * LONGO))
        rotulos.append(aviso("Regra e fonte. " * 30))

    async with user_simulation(pagina) as user:
        await user.open("/")
        curto, longo = rotulos
        assert "coir-recolhido" not in curto.classes and "coir-recolhido" in longo.classes
        await user.should_see("Regra e fonte.")  # o texto inteiro está na página
        user.find("Ler tudo").click()
        await user.should_see("Recolher")
        assert "coir-recolhido" not in longo.classes
        user.find("Recolher").click()
        await user.should_see("Ler tudo")
        assert "coir-recolhido" in longo.classes


def _secao(*linhas: tuple[Decimal | None, ...], sempre: int | None = None) -> Secao:
    numeros = tuple(Coluna(f"N{i}", T.DINHEIRO, sempre=i == sempre) for i in range(6))
    com_mes: tuple[tuple[Valor, ...], ...] = tuple(("Janeiro", *x) for x in linhas)
    return Secao("Teste", (Coluna("Mês"), *numeros), com_mes, total=("Ano", *linhas[0]))


@pytest.mark.asyncio
async def test_colunas_sem_valor_comecam_escondidas_e_a_tela_diz_quantas() -> None:
    z, v = Decimal(0), Decimal("10.50")
    grades: list[ui.aggrid] = []

    def pagina() -> None:
        grades.append(tabela.secao(_secao((v, z, None, z, v, v), (z, z, z, z, -v, v))))
        grades.append(tabela.secao(_secao((z, z, z, z, z, z))))  # toda zerada: mostra tudo
        # "Situação em 31/12" do ano anterior: o zero vai para a declaração
        grades.append(tabela.secao(_secao((v, z, v, v, v, v), sempre=1)))

    async with user_simulation(pagina) as user:
        await user.open("/")
        await user.should_see("3 coluna(s) sem valor escondida(s)")
    com_valor, zerada, situacao = (
        [bool(c.get("hide")) for c in g.options["columnDefs"]] for g in grades
    )
    assert com_valor == [False, False, True, True, True, False, False]
    assert not any(zerada) and not any(situacao)


def _botoes_so_com_icone(arvore: ast.AST) -> Iterator[tuple[int, str]]:
    """Linha e cadeia (``ui.button(...).props(...)...``) de cada botão criado sem texto."""
    pais = {filho: pai for pai in ast.walk(arvore) for filho in ast.iter_child_nodes(pai)}
    for no in ast.walk(arvore):
        if not (isinstance(no, ast.Call) and ast.unparse(no.func) == "ui.button" and not no.args):
            continue
        topo: ast.AST = no
        while isinstance(pais[topo], ast.Attribute | ast.Call):
            topo = pais[topo]
        yield no.lineno, ast.unparse(topo)


def test_botao_so_com_icone_tem_nome_para_o_leitor_de_tela() -> None:
    achados = [(arquivo.name, linha, cadeia) for arquivo in sorted(PASTA_UI.rglob("*.py"))
               for linha, cadeia in _botoes_so_com_icone(
                   ast.parse(arquivo.read_text(encoding="utf-8")))]  # fmt: skip
    assert achados
    assert not [(a, linha) for a, linha, cadeia in achados if "aria-label" not in cadeia]


def test_todo_arquivo_de_tela_tem_nome_no_registro_de_atividades() -> None:
    telas = PASTA_UI / "telas"
    arquivos = [p for p in telas.rglob("*.py") if p.name != "__init__.py"]
    for arquivo in arquivos:
        [tela] = RE_TELA.findall(f'File "coir\\ui\\{arquivo.relative_to(PASTA_UI)}", line 1')
        assert tela in NOMES_TELA, arquivo.name
    assert {"eventos", "simulacao"} <= {
        p.stem if p.parent == telas else p.parent.name for p in arquivos
    }
