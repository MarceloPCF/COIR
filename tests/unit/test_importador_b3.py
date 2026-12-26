"""F7a: planilhas da Área do Investidor da B3 (geradas no teste, sem dados reais)."""

from collections.abc import Mapping, Sequence
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

import pytest
from openpyxl import Workbook
from sqlalchemy import select

from coir.db.modelos import PosicaoB3
from coir.db.sessao import conectar
from coir.domain.b3 import TipoPlanilha
from coir.erros import ImportacaoError
from coir.importers import b3
from coir.servicos.b3 import conferir_planilhas, importar_planilhas
from coir.servicos.cadastros import adicionar_titular
from coir.servicos.estado import Estado
from tests.apoio import cpf_de_teste

D = Decimal
AGORA = datetime(2026, 10, 19, 12, 0, 0)
CAB_MOV = ["Entrada/Saída", "Data", "Movimentação", "Produto", "Instituição", "Quantidade",
           "Preço unitário", "Valor da Operação"]  # fmt: skip
CAB_NEG = ["Data do Negócio", "Tipo de Movimentação", "Mercado", "Prazo/Vencimento",
           "Instituição", "Código de Negociação", "Quantidade", "Preço", "Valor"]  # fmt: skip
CAB_ACOES = ["Produto", "Instituição", "Conta", "Código de Negociação", "CNPJ da Empresa",
             "Código ISIN / Distribuição", "Tipo", "Escriturador", "Quantidade"]  # fmt: skip
CAB_OPCOES = ["Produto", "Instituição", "Tipo de opção", "Variável", "Código de Negociação",
              "Série", "Condição", "Quantidade"]  # fmt: skip
CAB_EMPRESTIMOS = ["Produto", "Instituição", "Natureza", "Número de Contrato", "Quantidade"]
XP = "XP INVESTIMENTOS CCTVM S/A"


def planilha(caminho: Path, abas: Mapping[str, Sequence[Sequence[object]]]) -> Path:
    livro = Workbook()
    livro.remove(livro.active)  # type: ignore[arg-type]
    for nome, linhas in abas.items():
        folha = livro.create_sheet(nome)
        for linha in linhas:
            folha.append(list(linha))
    livro.save(caminho)
    return caminho


def movimentacao(pasta: Path, nome: str = "movimentacao-2026-10-15.xlsx",
                 extra: list[list[object]] | None = None) -> Path:  # fmt: skip
    linhas: list[Sequence[object]] = [
        CAB_MOV,
        ["Credito", "15/09/2026", "Dividendo", "PETR4 - PETROLEO BRASILEIRO S/A PETROBRAS", XP,
         100, 0.5, 50],
        ["Credito", "15/09/2026", "Dividendo", "PETR4 - PETROLEO BRASILEIRO S/A PETROBRAS", XP,
         100, 0.5, 50],  # igual à anterior: legítima, não pode sumir
        ["Credito", "01/09/2026", "Juros Sobre Capital Próprio", "ITSA4 - ITAUSA S/A", XP, "1.000",
         "-", "-"],
        ["Debito", "02/09/2026", "Transferência - Liquidação", "Opção de Compra - PETRK300", XP,
         200, 1.25, 250],
        *(extra or []),
    ]  # fmt: skip
    return planilha(pasta / nome, {"Movimentação": linhas})


def test_movimentacao_lida_com_codigo_numero_e_vazio(tmp_path: Path) -> None:
    linhas = b3.movimentacao(movimentacao(tmp_path))
    assert b3.tipo(tmp_path / "movimentacao-2026-10-15.xlsx") is TipoPlanilha.MOVIMENTACAO
    assert [x.codigo for x in linhas] == ["PETR4", "PETR4", "ITSA4", "PETRK300"]
    assert linhas[2].quantidade == D(1000) and linhas[2].preco is None and linhas[2].valor is None
    assert linhas[0].preco == D("0.5") and linhas[3].entrada is False


def test_negociacao_e_cabecalho_alterado(tmp_path: Path) -> None:
    caminho = planilha(tmp_path / "negociacao.xlsx", {"Negociação": [
        CAB_NEG,
        ["14/08/2026", "Venda", "Mercado à Vista", "-", XP, "CSMG3", 100, 55.47, 5547],
        ["10/03/2026", "Compra", "Futuro", "15/04/2026", XP, "WINJ26", 5, 130000, 650000],
    ]})  # fmt: skip
    [venda, futuro] = b3.negociacao(caminho)
    assert (venda.cv, venda.vencimento, venda.preco) == ("V", None, D("55.47"))
    assert futuro.vencimento == date(2026, 4, 15)
    ruim = planilha(tmp_path / "ruim.xlsx", {"Negociação": [CAB_NEG[:-1]]})
    with pytest.raises(ImportacaoError, match="colunas ausentes Valor"):
        b3.negociacao(ruim)


def test_posicao_do_consolidado_anual(tmp_path: Path) -> None:
    caminho = planilha(tmp_path / "relatorio-consolidado-anual-2025.xlsx", {
        "Posição - Ações": [CAB_ACOES,
                            ["ITSA4 - ITAUSA", XP, "123", "ITSA4", "-", "BRITSAACNPR7", "PN",
                             "ITAU", 1500],
                            [None, None, None, None, None, None, None, None, "Total"]],
        "Posição - Empréstimos": [CAB_EMPRESTIMOS, ["ITSA4 - ITAUSA", XP, "Doador", "1", 500]],
        "Posição - Opções": [CAB_OPCOES, ["Opção", XP, "Compra", "Opção", "ITSAL110", "L110",
                                          "LANÇADOR", 1000]],
    })  # fmt: skip
    posicoes = b3.posicao(caminho)
    assert {p.data for p in posicoes} == {date(2025, 12, 31)}
    assert [(p.origem, p.codigo, p.quantidade) for p in posicoes] == [
        ("acao", "ITSA4", D(1500)), ("emprestimo", "ITSA4", D(500)),
        ("opcao", "ITSAL110", D(-1000))]  # fmt: skip


def test_posicao_sem_a_copia_da_serie_sem_nome(tmp_path: Path) -> None:
    """Consolidado mensal de set/2026: a B3 repetiu séries com Produto " - Opção" (a negociação
    do mês confirma uma posição só); a linha sem nome e sem par fica."""
    btg = "BANCO BTG PACTUAL S/A."
    caminho = planilha(tmp_path / "relatorio-consolidado-mensal-2026-setembro.xlsx", {
        "Posição - Opções": [CAB_OPCOES,
                             [" - Opção", btg, "Compra", "Opção", "TAEEK451", "K451",
                              "Lançador", 1000],
                             [" - Opção", btg, "Compra", "Opção", "COGNL45", "L45",
                              "Comprador", 2000],
                             ["Opção de Compra - TAEEK451", btg, "Compra", "Opção", "TAEEK451",
                              "K451", "Lançador", 1000]],
    })  # fmt: skip
    assert sorted((p.codigo, p.quantidade) for p in b3.posicao(caminho)) == [
        ("COGNL45", D(2000)), ("TAEEK451", D(-1000))]  # fmt: skip


@pytest.mark.parametrize(
    ("nome", "data"),
    [("relatorio-consolidado-mensal-2026-setembro.xlsx", date(2026, 9, 30)),
     ("relatorio-consolidado-mensal-2024-fevereiro.xlsx", date(2024, 2, 29)),
     ("relatorio-consolidado-mensal-2025-dezembro.xlsx", date(2025, 12, 31))],
)  # fmt: skip
def test_data_da_posicao_pelo_nome(nome: str, data: date) -> None:
    assert b3.data_do_consolidado(Path(nome)) == data


def test_planilha_desconhecida_e_recusada(tmp_path: Path) -> None:
    caminho = planilha(tmp_path / "x.xlsx", {"Outra": [["a"]]})
    with pytest.raises(ImportacaoError, match="não é planilha"):
        b3.tipo(caminho)


def test_importar_nao_duplica_exportacoes_sobrepostas(tmp_path: Path) -> None:
    estado = Estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    antiga = movimentacao(tmp_path, "movimentacao-antiga.xlsx")
    nova = movimentacao(tmp_path, "movimentacao-nova.xlsx", extra=[
        ["Credito", "20/09/2026", "Rendimento", "KNRI11 - KINEA RENDA IMOBILIARIA", XP, 10, 1,
         10]])  # fmt: skip
    rel = importar_planilhas(estado.banco, [antiga], 1, AGORA)
    assert [(a.tipo, a.linhas, a.novas) for a in rel.arquivos] == [
        (TipoPlanilha.MOVIMENTACAO, 4, 4)]  # fmt: skip
    rel = importar_planilhas(estado.banco, [nova, antiga], 1, AGORA)
    assert [(a.linhas, a.novas, a.detalhe) for a in rel.arquivos] == [
        (5, 1, "01/09/2026 a 20/09/2026"), (0, 0, "já importado")]  # fmt: skip


def test_reimportar_a_posicao_da_mesma_data_substitui(tmp_path: Path) -> None:
    estado = Estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    nome = "relatorio-consolidado-anual-2025.xlsx"
    linha = ["ITSA4 - ITAUSA", XP, "123", "ITSA4", "-", "BRITSAACNPR7", "PN", "ITAU", 1500]
    (tmp_path / "a").mkdir()
    (tmp_path / "b").mkdir()
    planilha(tmp_path / "a" / nome, {"Posição - Ações": [CAB_ACOES, linha]})
    planilha(tmp_path / "b" / nome, {"Posição - Ações": [CAB_ACOES, [*linha[:-1], 1600]]})
    importar_planilhas(estado.banco, [tmp_path / "a" / nome], 1, AGORA)
    rel = importar_planilhas(estado.banco, [tmp_path / "b" / nome], 1, AGORA)
    assert rel.arquivos[0].detalhe == "posição em 31/12/2025"
    from sqlalchemy import select

    from coir.db.modelos import PosicaoB3
    from coir.db.sessao import conectar

    with conectar(estado.banco) as fabrica, fabrica() as s:
        assert list(s.scalars(select(PosicaoB3.quantidade))) == [D(1600)]


def test_proventos_saem_da_movimentacao_importada(tmp_path: Path) -> None:
    from coir.domain.proventos import TipoProvento

    estado = Estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    importar_planilhas(estado.banco, [movimentacao(tmp_path)], 1, AGORA)
    estado.titular = 1
    lista, avisos = estado.proventos()
    assert [p.tipo for p in lista] == [TipoProvento.DIVIDENDO, TipoProvento.DIVIDENDO]
    assert any("sem valor" in a for a in avisos)  # JCP da planilha de teste sem valor


# ------------------------------------------------------------------------------- conciliação
def test_conciliacao_com_o_consolidado(tmp_path: Path) -> None:
    """Banco de demonstração em 31/01/2024 (Ágora GGBR4 300; BTG opções IRBRE35 600 e IRBRI258
    300): a B3 mostra GGBR4 300 na Ágora, IRBRE35 600 e uma ação que o COIR não tem."""
    from coir import referencias
    from coir.servicos.conciliacao import conciliar, datas_b3
    from tools.banco_demo import criar

    banco = criar(tmp_path / "demo")
    agora = "Ágora Corretora de Títulos"
    btg = "BANCO BTG PACTUAL S/A."
    consolidado = planilha(tmp_path / "relatorio-consolidado-mensal-2024-janeiro.xlsx", {
        "Posição - Ações": [CAB_ACOES,
                            ["GGBR4 - GERDAU", agora, "1", "GGBR4", "-", "BRGGBRACNPR8", "PN",
                             "ITAU", 300],
                            ["ITSA4 - ITAUSA", btg, "2", "ITSA4", "-", "BRITSAACNPR7", "PN",
                             "ITAU", 50],
                            ["XPTO11 - RENDA FIXA", btg, "2", "221005547", "-", "-", "-", "-", 1]],
        "Posição - Opções": [CAB_OPCOES, ["Opção", btg, "Compra", "Opção", "IRBRE35", "E35",
                                          "Comprador", 600]],
    })  # fmt: skip
    importar_planilhas(banco, [consolidado], 1, AGORA)
    assert datas_b3(banco, 1) == [date(2024, 1, 31)]
    c = conciliar(banco, referencias.carregar(), referencias.carregar_fiscais(), 1,
                  date(2024, 1, 31))  # fmt: skip
    por_codigo = {x.codigo: x for x in c.linhas}
    assert por_codigo["GGBR4"].confere and por_codigo["IRBRE35"].confere
    assert (por_codigo["ITSA4"].b3, por_codigo["ITSA4"].coir) == (D(50), D(0))
    assert "só na B3" in por_codigo["ITSA4"].causa
    assert por_codigo["IRBRI258"].diferenca == D(300)  # só no COIR
    assert any("221005547" in a for a in c.avisos)  # renda fixa: fora


def test_liquidacao_d_mais_2_e_d_mais_3() -> None:
    """Ações liquidam em D+2 pregões desde 27/05/2019 (antes D+3); 28/12/2023 (qui) -> 03/01/2024
    (29/12 e 01/01 sem pregão)."""
    from coir import referencias
    from coir.servicos.conciliacao import _liquidacao  # pyright: ignore[reportPrivateUsage]

    fiscais = referencias.carregar_fiscais()
    assert _liquidacao(date(2023, 12, 28), "VISTA", fiscais) == date(2024, 1, 3)
    assert _liquidacao(date(2019, 5, 2), "VISTA", fiscais) == date(2019, 5, 7)
    assert _liquidacao(date(2023, 12, 28), "CALL", fiscais) is None


@pytest.mark.parametrize(
    ("texto", "esperado"),
    [("1.000", D(1000)), ("1.234,56", D("1234.56")), ("0.5", D("0.5")), ("12,5", D("12.5")),
     ("1.000.000", D(1000000)), ("3.669", D(3669)), ("0.125", D("0.125")),
     ("1234.567", D("1234.567"))],
)  # fmt: skip
def test_numero_em_texto_milhar_e_decimal(texto: str, esperado: Decimal) -> None:
    """Revisão F7a: "0.5" é meio (antes virava 5); um ponto com três casas depois é milhar."""
    assert b3._numero(texto, "teste") == esperado  # pyright: ignore[reportPrivateUsage]
    with pytest.raises(ImportacaoError, match="ilegível"):
        b3._numero("1.2.3", "teste")  # pyright: ignore[reportPrivateUsage]


@pytest.mark.parametrize("conteudo", [b"", b"\x00\x01lixo", b"%PDF-1.4 renomeado para xlsx"])
def test_xlsx_vazio_corrompido_ou_de_outro_tipo_vira_erro_de_importacao(
    tmp_path: Path, conteudo: bytes
) -> None:
    """Antes: BadZipFile do openpyxl, que a tela mostrava como erro inesperado (varredura de
    11/2026)."""
    arquivo = tmp_path / "movimentacao.xlsx"
    arquivo.write_bytes(conteudo)
    with pytest.raises(ImportacaoError, match="não é uma planilha do Excel válida"):
        b3.tipo(arquivo)


def test_xlsx_com_a_aba_corrompida_vira_erro_de_importacao(tmp_path: Path) -> None:
    """Zip válido com o XML da aba cortado: o openpyxl (read_only) só percebe ao ler as linhas,
    com ParseError; vira ImportacaoError com o nome do arquivo (revisão da varredura 11/2026)."""
    import io
    import zipfile

    livro = Workbook()
    folha = livro.active
    assert folha is not None
    folha.title = "Movimentação"
    folha.append(list(b3.COLUNAS[TipoPlanilha.MOVIMENTACAO]))
    folha.append(["Credito"] * 8)
    original = io.BytesIO()
    livro.save(original)
    saida = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(original.getvalue())) as zin, zipfile.ZipFile(saida, "w") as z:
        for item in zin.infolist():
            dados = zin.read(item.filename)
            if item.filename.startswith("xl/worksheets/sheet"):
                dados = dados[: len(dados) // 2]
            z.writestr(item, dados)
    arquivo = tmp_path / "quebrado.xlsx"
    arquivo.write_bytes(saida.getvalue())
    assert b3.tipo(arquivo) is TipoPlanilha.MOVIMENTACAO
    with pytest.raises(
        ImportacaoError, match=r"quebrado.xlsx, aba Movimentação: planilha corrompida"
    ):
        b3.movimentacao(arquivo)


CAB_BDR = ["Produto", "Instituição", "Conta", "Código de Negociação", "Código ISIN / Distribuição",
           "Tipo", "Escriturador", "Quantidade"]  # fmt: skip


def _anual_com_bdr(pasta: Path, extra: Mapping[str, Sequence[Sequence[object]]]) -> Path:
    return planilha(pasta / "relatorio-consolidado-anual-2021.xlsx", {
        "Posição - Ações": [CAB_ACOES, ["ITSA4 - ITAUSA", XP, "123", "ITSA4", "-", "BRITSAACNPR7",
                                        "PN", "ITAU", 1500]],
        "Posição - BDR": [CAB_BDR, ["AAPL34 - APPLE INC", XP, "123", "AAPL34", "BRAAPLBDR004",
                                    "DRN", "BRADESCO", 30],
                          [None, None, None, None, None, None, None, "Total"]],
        **extra,
    })  # fmt: skip


def test_bdr_em_aba_propria_entra_na_posicao(tmp_path: Path) -> None:
    """Consolidado anual com a aba "Posição - BDR": até a 3.2.2 ela era ignorada sem aviso, e a
    Conciliação acusava diferença nesses BDRs. Renda fixa e Tesouro são conhecidas e ficam fora."""
    caminho = _anual_com_bdr(tmp_path, {"Posição - Tesouro Direto": [["Produto"], ["Tesouro"]]})
    assert [(p.origem, p.codigo, p.quantidade) for p in b3.posicao(caminho)] == [
        ("acao", "ITSA4", D(1500)), ("acao", "AAPL34", D(30))]  # fmt: skip
    assert b3.abas_desconhecidas(caminho) == []


def test_aba_de_posicao_desconhecida_e_avisada(tmp_path: Path) -> None:
    estado = Estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    titular = adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    caminho = _anual_com_bdr(tmp_path, {"Posição - Novidade": [["Produto"], ["X"]]})
    [r] = importar_planilhas(estado.banco, [caminho], titular, AGORA).arquivos
    assert r.novas == 2 and "não leu: Posição - Novidade" in r.detalhe


def test_relatorio_so_com_aba_desconhecida_nao_apaga_a_posicao_da_data(tmp_path: Path) -> None:
    """Gravar zero linhas trocaria a posição que já está lá por nada: é recusado."""
    estado = Estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    titular = adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    importar_planilhas(estado.banco, [_anual_com_bdr(tmp_path, {})], titular, AGORA)
    novo = planilha(tmp_path / "relatorio-consolidado-anual-2021.xlsx",
                    {"Posição - Novidade": [["Produto"], ["X"]]})  # fmt: skip
    [r] = importar_planilhas(estado.banco, [novo], titular, AGORA).arquivos
    assert r.recusada and "Posição - Novidade" in r.detalhe
    with conectar(estado.banco) as fabrica, fabrica() as s:
        assert sorted(s.scalars(select(PosicaoB3.codigo))) == ["AAPL34", "ITSA4"]


def test_reimportar_completa_a_posicao_gravada_sem_os_bdrs(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """O arquivo importado por uma versão que não lia a aba de BDR: o mesmo arquivo, de novo,
    completa a posição (com backup) em vez de responder "já importado"; na terceira vez, nada."""
    estado = Estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    titular = adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    outro = adicionar_titular(estado.banco, cpf_de_teste("111444777"), "Outro")
    caminho = _anual_com_bdr(tmp_path, {})
    with monkeypatch.context() as m:
        m.setattr(b3, "ABA_POSICAO_BDR", "aba que não existe")
        assert importar_planilhas(estado.banco, [caminho], titular, AGORA).novas == 1
    assert conferir_planilhas(estado.banco, [caminho]).novos == 1
    caminho = caminho.rename(caminho.with_name("copia do relatorio.xlsx"))  # vale o nome gravado
    rel = importar_planilhas(estado.banco, [caminho], titular, AGORA)
    assert (rel.novas, rel.arquivos[0].linhas) == (1, 2) and rel.backup is not None
    assert "completada" in rel.arquivos[0].detalhe
    with conectar(estado.banco) as fabrica, fabrica() as s:
        assert sorted(s.scalars(select(PosicaoB3.codigo))) == ["AAPL34", "ITSA4"]
        assert set(s.scalars(select(PosicaoB3.data))) == {date(2021, 12, 31)}
    assert conferir_planilhas(estado.banco, [caminho]).novos == 0
    rel = importar_planilhas(estado.banco, [caminho], titular, AGORA)
    assert rel.arquivos[0].detalhe == "já importado" and rel.backup is None
    [r] = importar_planilhas(estado.banco, [caminho], outro, AGORA).arquivos
    assert r.detalhe == "já importado em outro titular"


def test_reimportar_nao_troca_a_posicao_de_um_arquivo_mais_recente(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    estado = Estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    titular = adicionar_titular(estado.banco, cpf_de_teste(), "Titular")
    velho = _anual_com_bdr(tmp_path, {})
    (tmp_path / "novo").mkdir()
    novo = planilha(tmp_path / "novo" / velho.name, {"Posição - Ações": [
        CAB_ACOES, ["ITSA4 - ITAUSA", XP, "123", "ITSA4", "-", "BRITSAACNPR7", "PN", "ITAU", 1600],
    ]})  # fmt: skip
    with monkeypatch.context() as m:
        m.setattr(b3, "ABA_POSICAO_BDR", "aba que não existe")
        importar_planilhas(estado.banco, [velho, novo], titular, AGORA)
    [r] = importar_planilhas(estado.banco, [velho], titular, AGORA).arquivos
    assert r.detalhe == "já importado"
    with conectar(estado.banco) as fabrica, fabrica() as s:
        assert list(s.scalars(select(PosicaoB3.quantidade))) == [D(1600)]
