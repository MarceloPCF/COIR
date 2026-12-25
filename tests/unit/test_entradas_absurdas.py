"""O que o usuário pode digitar ou enviar de errado: o COIR recusa com uma mensagem, sem travar e
sem gravar. Os casos são os que passavam (ou derrubavam a tela) nos ataques de 24/12/2026."""

from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
from typing import Any

import pytest

from coir import referencias
from coir.db.sessao import migrar
from coir.domain import limites
from coir.domain.fiscal import Categoria, SaldoInicial, TipoEvento
from coir.erros import ImportacaoError, MotorError
from coir.importers import b3
from coir.parsing.texto_pdf import PdfError, paginas
from coir.servicos import b3 as servico_b3
from coir.servicos import cadastros, carne_leao, darf, eventos, outros_custos, saldos_iniciais
from coir.servicos import nota_manual as nm
from coir.servicos.b3 import importar_planilhas
from coir.servicos.estado import Estado
from coir.servicos.eventos.dados import DadosEvento
from tests.apoio import cpf_de_teste
from tests.fiscal_cases.apoio import Livro
from tests.unit.test_importador_b3 import CAB_MOV, CAB_NEG, XP, planilha
from tools.notas_ficticias import pdf

AGORA = datetime(2026, 12, 24, 10)
REFS = referencias.carregar(None)
FISCAIS = referencias.carregar_fiscais(None)
D = Decimal
MOV = ["Credito", "15/09/2026", "Dividendo", "PETR4 - PETROLEO", XP, 100, 0.5, 50]
NEG = ["15/09/2026", "Compra", "Mercado à Vista", "-", XP, "PETR4", 100, 10.5, 1050]


@pytest.fixture
def banco(tmp_path: Path) -> Path:
    caminho = tmp_path / "coir.db"
    migrar(caminho, AGORA)
    cadastros.adicionar_titular(caminho, cpf_de_teste(), "Teste")
    return caminho


def _nota(dia: date = date(2026, 3, 5), quantidade: str = "100", preco: str = "30",
          mercado: str = "VISTA", prazo: str = "", numero: str = "1") -> nm.NotaManual:  # fmt: skip
    linha = nm.LinhaBovespa("C", mercado, "PETR4", D(quantidade), D(preco), prazo)
    return nm.NotaManual(conta_id=None, data=dia, numero=numero, segmento=nm.Segmento.BOVESPA,
                         bovespa=(linha,), corretora="XP", conta="123")  # fmt: skip


@pytest.mark.parametrize("ruim", ["NaN", "Infinity", "1E+999999", 1e308, -5, "1e5", "1.2.3",
                                  "9" * 44, "#REF!", True])  # fmt: skip
@pytest.mark.parametrize("coluna", [5, 6, 7])
def test_planilha_com_numero_impossivel(tmp_path: Path, ruim: object, coluna: int) -> None:
    linha: list[object] = [*MOV]
    linha[coluna] = ruim
    arquivo = planilha(tmp_path / "movimentacao-2026.xlsx", {"Movimentação": [CAB_MOV, linha]})
    with pytest.raises(ImportacaoError, match=r"linha|número"):
        b3.movimentacao(arquivo)


def test_planilha_com_data_impossivel_ou_linha_sem_a_primeira_coluna(tmp_path: Path) -> None:
    """A linha preenchida sem a coluna que marca o rodapé não some calada."""
    for ruim in ("15/09/0026", "01/01/9999", "31/02/2026", None):
        arquivo = planilha(tmp_path / "negociacao-2026.xlsx",
                           {"Negociação": [CAB_NEG, [ruim, *NEG[1:]]]})  # fmt: skip
        with pytest.raises(ImportacaoError):
            b3.negociacao(arquivo)


def test_celula_vazia_no_fim_da_linha_e_sem_valor(tmp_path: Path) -> None:
    arquivo = planilha(tmp_path / "movimentacao-2026.xlsx",
                       {"Movimentação": [CAB_MOV, [*MOV[:7], None]]})  # fmt: skip
    [linha] = b3.movimentacao(arquivo)
    assert linha.valor is None


def test_xlsx_com_bytes_trocados_vira_erro_de_importacao(tmp_path: Path) -> None:
    """Qualquer estrago no arquivo é erro do COIR, nunca do zlib ou do zipfile."""
    arquivo = planilha(tmp_path / "movimentacao-2026.xlsx", {"Movimentação": [CAB_MOV, MOV]})
    original = arquivo.read_bytes()
    recusados = 0
    for i in range(0, len(original), max(1, len(original) // 150)):
        estragado = bytearray(original)
        estragado[i] ^= 0xFF
        arquivo.write_bytes(estragado)
        try:
            b3.movimentacao(arquivo)
        except ImportacaoError:
            recusados += 1
    assert recusados > 50


def test_planilha_ruim_nao_derruba_as_outras(tmp_path: Path, banco: Path) -> None:
    ruim = planilha(tmp_path / "movimentacao-1.xlsx",
                    {"Movimentação": [CAB_MOV, MOV, [*MOV[:5], "NaN", 1, 1]]})  # fmt: skip
    boa = planilha(tmp_path / "movimentacao-2.xlsx", {"Movimentação": [CAB_MOV, MOV]})
    rel = importar_planilhas(banco, [ruim, boa], 1, AGORA)
    assert [(a.recusada, a.novas) for a in rel.arquivos] == [(True, 0), (False, 1)]
    assert rel.recusadas == 1 and "NaN" in rel.arquivos[0].detalhe
    # a recusada não fica marcada como importada: corrigida, entra
    assert importar_planilhas(banco, [ruim], 1, AGORA).recusadas == 1


def test_pdf_com_pagina_estragada(tmp_path: Path) -> None:
    """O PDF abre, e a página não: erro da nota, e não do leitor de PDF."""
    arquivo = pdf("NOTA DE CORRETAGEM", tmp_path / "nota.pdf")
    dados = arquivo.read_bytes()
    estragado = dados.replace(b"/Type /Page\n", b"/Type /Pxge\n")
    assert estragado != dados
    arquivo.write_bytes(estragado)
    with pytest.raises(PdfError):
        paginas(arquivo)


@pytest.mark.parametrize("nota", [
    _nota(date(2026, 12, 25)), _nota(date(26, 3, 5)), _nota(quantidade="0.5"),
    _nota(quantidade="999999999999999"), _nota(preco="0.0000000001"),
    _nota(quantidade="99999999", preco="99999999"), _nota(numero="x" * 41),
    _nota(numero="a\0b"), _nota(mercado="TERMO", prazo="²"), _nota(mercado="TERMO", prazo="0"),
    _nota(mercado="TERMO", prazo="9" * 30), _nota(mercado="OPCAO DE COMPRA", prazo="²²/26"),
])  # fmt: skip
def test_nota_manual_impossivel(banco: Path, nota: nm.NotaManual) -> None:
    with pytest.raises(ImportacaoError):
        nm.gravar(banco, 1, nota, REFS, FISCAIS, AGORA)


def test_lancamentos_impossiveis(banco: Path, tmp_path: Path) -> None:
    def saldo(ano: int, comum: str) -> SaldoInicial:
        return SaldoInicial(titular=1, ano=ano, comum=D(comum), day_trade=D(0), fii=D(0),
                            darf_acumulado=D(0))  # fmt: skip

    for ano, valor in ((0, "10"), (2030, "10"), (2024, "0.001"), (2024, "999999999999999")):
        with pytest.raises(ImportacaoError):
            saldos_iniciais.gravar(banco, saldo(ano, valor), 1, AGORA)
    for ano, valor in ((0, "10"), (10000, "10"), (2026, "NaN"), (2026, "999999999999999")):
        with pytest.raises(ImportacaoError):
            outros_custos.gravar(banco, 1, ano, 3, Categoria.COMUM, D(valor))
        with pytest.raises(ImportacaoError):
            carne_leao.informar_outros(banco, 1, ano, 3, D(valor), AGORA)
        with pytest.raises(ImportacaoError):
            darf.registrar_pagamento(banco, tmp_path, 1, ano, 3, date(2026, 4, 30), D(valor),
                                     AGORA)  # fmt: skip
    for nome in ("x" * 121, "a\u202eb", " "):
        with pytest.raises(ImportacaoError):
            cadastros.adicionar_titular(banco, cpf_de_teste("111444777"), nome)


def test_evento_impossivel(banco: Path) -> None:
    nm.gravar(banco, 1, _nota(), REFS, FISCAIS, AGORA)

    def salvar(dia: date, quantidade: str) -> None:
        d = DadosEvento(tipo=TipoEvento.BONIFICACAO, data=dia, conta=1, ticker="PETR4", cv="C",
                        quantidade=D(quantidade), valor=D(0))  # fmt: skip
        eventos.salvar_lote(banco, 1, [(d, None)], REFS, FISCAIS, AGORA.date())

    for dia, quantidade in ((date(2026, 12, 25), "10"), (date(9999, 12, 31), "10"),
                            (date(2026, 6, 1), "999999999999999")):  # fmt: skip
        with pytest.raises(ImportacaoError):
            salvar(dia, quantidade)
    salvar(date(2026, 6, 1), "10")


@pytest.mark.parametrize("tipo", [TipoEvento.DIREITO_NAO_EXERCIDO, TipoEvento.DIREITO_RECEBIDO,
                                  TipoEvento.EXERCICIO_DIREITO])  # fmt: skip
def test_evento_de_direito_lancado_na_acao(tipo: TipoEvento) -> None:
    """ "Direito não exercido" em PETR4 baixaria os 3.000,00 das ações como perda."""
    livro = Livro()
    livro.nota(date(2024, 2, 1), livro.op("C", "PETR4", 100, "30"))
    exercicio = tipo is TipoEvento.EXERCICIO_DIREITO
    livro.evento(date(2024, 3, 1), "PETR4", tipo, "C" if tipo is TipoEvento.DIREITO_RECEBIDO
                 else None, "100", "100" if exercicio else "0", para="VALE3" if exercicio else None,
                 quantidade_destino="10" if exercicio else None)  # fmt: skip
    with pytest.raises(MotorError, match="não é direito nem recibo de subscrição"):
        livro.movimentos(date(2024, 6, 28))


def test_relogio_atrasado_vira_pendencia_e_nao_trava(banco: Path) -> None:
    """Nota de 2026 com o relógio do computador em 2019: as telas abrem em 2019, e a pendência diz
    o que conferir."""
    nm.gravar(banco, 1, _nota(), REFS, FISCAIS, AGORA)
    estado = Estado(banco)
    estado.agora = lambda: datetime(2019, 1, 2, 10)  # type: ignore[method-assign]
    estado.escolher_padrao(date(2019, 1, 2))
    assert estado.ano == 2019
    assert any("depois de hoje" in p.rotulo for p in estado.pendencias())


def test_limites() -> None:
    assert limites.texto("  Maria   da Silva ", "nome", 40) == "Maria da Silva"
    assert limites.texto("José 😀", "nome", 40) == "José 😀"
    limites.numero(D("0.10"), "valor", limites.CENTAVO)
    limites.numero(D("10.00"), "quantidade", D(1))
    with pytest.raises(ImportacaoError, match="no máximo 2 casas"):
        limites.numero(D("0.101"), "valor", limites.CENTAVO)
    with pytest.raises(ImportacaoError, match="número inteiro"):
        limites.numero(D("0.5"), "quantidade", D(1))


def test_lote_de_planilhas_e_tudo_ou_nada(
    tmp_path: Path, banco: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Regra 8: falha que não é da planilha (disco, programa) desfaz também as que já entraram."""
    um = planilha(tmp_path / "movimentacao-1.xlsx", {"Movimentação": [CAB_MOV, MOV]})
    dois = planilha(tmp_path / "movimentacao-2.xlsx", {"Movimentação": [CAB_MOV, MOV, MOV]})
    original = servico_b3._importar

    def falha_na_segunda(s: Any, caminho: Path, *resto: Any) -> Any:
        if caminho == dois:
            raise OSError("disco cheio")
        return original(s, caminho, *resto)

    monkeypatch.setattr(servico_b3, "_importar", falha_na_segunda)
    with pytest.raises(OSError, match="disco cheio"):
        importar_planilhas(banco, [um, dois], 1, AGORA)
    monkeypatch.undo()
    assert importar_planilhas(banco, [um], 1, AGORA).arquivos[0].novas == 1  # não tinha ficado
