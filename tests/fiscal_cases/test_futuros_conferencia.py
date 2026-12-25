"""O que a leitura recusa e o que o motor faz com a nota já gravada: negócio de futuro com
quantidade zero e ajuste de contrato em US$ que não corresponde ao dólar da época.

O ajuste diário em reais é (preço de ajuste - preço) x contratos x tamanho x taxa de câmbio do dia
(contratos da B3 do Futuro de S&P 500, de ether e de solana; IN RFB 1.585/2015 art. 61: o
resultado é a soma dos ajustes). O dólar de referência é a PTAX do BCB em
data/dolar_quinzena.csv: 5,5646 em 13/06/2025, então o câmbio de uma nota de julho de 2025 tem de
ficar entre a metade e o dobro disso. Casos fechados à mão."""

from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

import pytest

from coir import referencias
from coir.db.sessao import migrar
from coir.domain.fiscal import Categoria, NotaMotor, PosicaoFuturo
from coir.domain.nota import NotaExtraida, Segmento
from coir.engine.futuros import movimentos_futuros
from coir.erros import ConciliacaoError, ExtracaoError, ImportacaoError, MotorError
from coir.parsing import futuros
from coir.parsing.extrair import ResultadoExtracao
from coir.parsing.normalizar import operacoes, operacoes_novas
from coir.servicos import nota_manual as nm
from coir.servicos.apuracao import (
    _ajustes,  # pyright: ignore[reportPrivateUsage]
    apurar_banco,
)
from coir.servicos.cadastros import adicionar_titular
from coir.servicos.importacao import RelatorioImportacao, aplicar_tabelas, importar_lista
from tests.apoio import cpf_de_teste
from tests.fiscal_cases.test_futuros_commodities import REFS, neg, nota

D = Decimal
FISCAIS = referencias.carregar_fiscais()
AGORA = datetime(2026, 12, 25, 12, 0)
DIA = date(2025, 7, 3)
VENC = date(2025, 7, 25)


def _day_trade(contrato: str, compra: str, venda: str, valor: str, dia: date = DIA) -> NotaExtraida:
    return nota(dia, neg("C", contrato, 2, compra, "DAY TRADE", "0", VENC),
                neg("V", contrato, 2, venda, "DAY TRADE", valor, VENC))  # fmt: skip


# ------------------------------------------------------------------------------ contrato em US$
@pytest.mark.parametrize(
    ("valor", "aceita"),
    [
        ("110.00", True),  # 2 x 5 x 2 = 20 US$ x 5,50
        ("55.65", True),  # metade do dólar de referência: 20 x 2,7823 = 55,646
        ("222.58", True),  # o dobro: 20 x 11,1292 = 222,584
        ("55.60", False),
        ("222.65", False),
        ("-110.00", False),  # crédito lido como débito
        ("1100.00", False),  # uma casa a mais
        ("11.00", False),  # uma casa a menos
        ("0.00", False),  # o ajuste não foi lido
    ],
)
def test_ajuste_em_dolar_tem_de_corresponder_ao_cambio_da_epoca(valor: str, aceita: bool) -> None:
    """Solana, 2 contratos de 5, de 150,00 a 152,00: 20 US$ de ganho."""
    n = _day_trade("SOLN25", "150.00", "152.00", valor)
    if aceita:
        assert len(operacoes_novas(n, REFS, {})) == 2
    else:
        with pytest.raises(ConciliacaoError, match=r"SOLN25.*dólar"):
            operacoes_novas(n, REFS, {})


def test_um_negocio_so_com_linha_de_ajuste_tambem_e_conferido() -> None:
    """Compra 4 WSP a 6.900 com PA 6.910: 10 x 2,50 x 4 = 100 US$; com 5,10, 510,00 C. Um par só
    não tem outra linha com que comparar, e antes qualquer valor passava."""

    def do_dia(valor: str) -> NotaExtraida:
        return nota(date(2026, 2, 10), neg("C", "WSPH26", 3, "6910.00", "AJUPOS", "100.00"),
                    neg("C", "WSPH26", 4, "6900.00", "NORMAL", valor))  # fmt: skip

    assert len(operacoes_novas(do_dia("510.00"), REFS, {})) == 1
    for errado in ("-510.00", "5100.00"):
        with pytest.raises(ConciliacaoError, match="WSPH26"):
            operacoes_novas(do_dia(errado), REFS, {})


@pytest.mark.parametrize("valor", ["0.00", "0.01", "0.02"])
def test_ajuste_de_centavos_nao_e_recusado_pelo_arredondamento(valor: str) -> None:
    """2 ether de 0,25 com 0,005 de diferença: 0,0025 US$ x 5,50 = 0,01375. Impresso como 0,00,
    0,01 ou 0,02, o câmbio "seria" 0, 4 ou 8: só o arredondamento de cada linha."""
    assert len(operacoes_novas(_day_trade("ETRN25", "2500.000", "2500.005", valor), REFS, {})) == 2


def test_abertura_sem_preco_de_ajuste_nao_tem_como_ser_conferida() -> None:
    """Limite conhecido: a nota só com a compra não traz o preço de ajuste, então não há com o que
    comparar o valor impresso (no PDF, resta a soma do resumo)."""
    n = nota(DIA, neg("C", "SOLN25", 2, "150.00", "NORMAL", "-1100.00", VENC))
    assert len(operacoes_novas(n, REFS, {})) == 1


def test_day_trade_no_zero_a_zero_nao_tem_o_que_conferir() -> None:
    assert len(operacoes_novas(_day_trade("SOLN25", "150.00", "150.00", "0"), REFS, {})) == 2


def test_contrato_em_reais_nao_depende_do_dolar() -> None:
    """Bitcoin em R$: 1.000 x 0,01 x 2 = 20,00."""
    assert len(operacoes_novas(_day_trade("BITN25", "580000", "581000", "20.00"), REFS, {})) == 2


def test_sem_a_tabela_do_dolar_so_o_sinal_e_conferido() -> None:
    """Pacote de tabelas antigo, sem dolar_quinzena.csv: a nota certa segue entrando, e o ajuste
    com o sinal trocado, que nenhum câmbio explica, segue recusado."""
    sem = REFS.model_copy(update={"dolar": ()})
    assert len(operacoes_novas(_day_trade("SOLN25", "150.00", "152.00", "1100.00"), sem, {})) == 2
    with pytest.raises(ConciliacaoError, match="SOLN25"):
        operacoes_novas(_day_trade("SOLN25", "150.00", "152.00", "-110.00"), sem, {})


def test_dolar_de_referencia_e_o_ultimo_ate_o_dia() -> None:
    cotacao = REFS.dolar_em(DIA)
    assert cotacao is not None and (cotacao.data, cotacao.compra) == (
        date(2025, 6, 13),
        D("5.5646"),
    )
    antiga = REFS.dolar_em(date(2000, 1, 3))  # antes da tabela: a primeira
    assert antiga is not None and antiga.data == date(2007, 12, 14)
    futura = REFS.dolar_em(date(2040, 1, 3))  # tabela atrasada: a última que há
    assert futura is not None and futura.data == max(c.data for c in REFS.dolar)


# ---------------------------------------------------------------------------- quantidade zero
@pytest.mark.parametrize("tipo", ["NORMAL", "DAY TRADE"])
def test_negocio_com_quantidade_zero_e_recusado_na_leitura(tipo: str) -> None:
    n = nota(DIA, neg("C", "BITN25", 0, "580000", tipo, "0", VENC))
    with pytest.raises(ExtracaoError, match=r"BITN25.*quantidade zero"):
        operacoes_novas(n, REFS, {})


def _motor(*notas: NotaExtraida, custos: tuple[str, ...]) -> list[NotaMotor]:
    return [
        NotaMotor(id=i, titular=1, conta=1, corretora="XP", numero=str(i), data=n.data_pregao,
                  custos=D(c), irrf=D(0), irrf_day_trade=D(0), ajustes=_ajustes(n, REFS))
        for i, (n, c) in enumerate(zip(notas, custos, strict=True), 1)
    ]  # fmt: skip


def _aberta() -> NotaExtraida:
    """Vende 1 BIT a 585.000 com PA 585.500 em 01/07/2025: 500 x 0,01 = 5,00 D."""
    return nota(date(2025, 7, 1), neg("V", "BITN25", 1, "585000", "NORMAL", "-5.00", VENC))


def test_negocio_zerado_ja_gravado_nao_derruba_a_apuracao() -> None:
    """Sem valor nem custo, ele não encerra nada: a posição segue com -5,00 - 0,35 = -5,35. Antes o
    motor dividia por zero e nenhum mês era apurado."""
    zerada = nota(DIA, neg("C", "BITN25", 0, "580000", "NORMAL", "0", VENC))
    abertas: list[PosicaoFuturo] = []
    motor = _motor(_aberta(), zerada, custos=("0.35", "0"))
    assert movimentos_futuros(motor, date(2025, 7, 10), None, abertas) == []
    assert [(p.quantidade, p.acumulado) for p in abertas] == [(D(-1), D("-5.35"))]


@pytest.mark.parametrize(("valor", "custo"), [("10.00", "0"), ("0", "0.35")])
def test_negocio_zerado_com_valor_ou_custo_falha_alto(valor: str, custo: str) -> None:
    """Valor ou custo sem contrato nenhum: não há regra que diga para onde vai."""
    ruim = nota(DIA, neg("C", "BITN25", 0, "580000", "NORMAL", valor, VENC))
    with pytest.raises(MotorError, match=r"nota 2 de 03/07/2025.*BITN25.*quantidade zero") as erro:
        movimentos_futuros(_motor(_aberta(), ruim, custos=("0.35", custo)), date(2025, 7, 10))
    assert erro.value.data == DIA  # antes dela o livro fechou


# ------------------------------------------------------------------- caminhos de entrada e banco
def _titular(banco: Path) -> int:
    migrar(banco, AGORA)
    return adicionar_titular(banco, cpf_de_teste(), "Titular de Teste")


def _importar(banco: Path, pasta: Path, *notas: NotaExtraida) -> RelatorioImportacao:
    pasta.mkdir(exist_ok=True)
    por_nome = {f"n{n.numero}.pdf": n for n in notas}
    for nome in por_nome:
        (pasta / nome).write_bytes(nome.encode())

    def extrator(caminho: Path) -> ResultadoExtracao:
        return ResultadoExtracao(notas=[por_nome[caminho.name].model_copy(
            update={"arquivo": caminho.name})])  # fmt: skip

    return importar_lista(banco, [pasta / nome for nome in por_nome], REFS, AGORA,
                          titular=cpf_de_teste(), extrator=extrator)  # fmt: skip


def test_importacao_recusa_as_duas_e_grava_a_boa(tmp_path: Path) -> None:
    banco = tmp_path / "coir.db"
    _titular(banco)
    zero = nota(DIA, neg("C", "BITN25", 0, "580000", "NORMAL", "0", VENC), numero="1")
    sinal = _day_trade("SOLN25", "150.00", "152.00", "-110.00").model_copy(update={"numero": "2"})
    boa = _day_trade("SOLN25", "150.00", "152.00", "110.00").model_copy(update={"numero": "3"})
    rel = _importar(banco, tmp_path / "a", zero, sinal, boa)
    assert rel.notas_gravadas == 1
    assert sorted(r.nota or "" for r in rel.rejeitadas) == ["1", "2"]


def test_nota_ruim_ja_gravada_nao_impede_abrir_importar_nem_apurar(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Gravada por uma versão anterior, que não conferia: as releituras do que está no banco (ao
    abrir e a cada importação) não podem passar a falhar por causa dela. Julho de 2025, sem custos:
    -5,00 do BIT vendido, que vence em 25/07, e -110,00 (o valor gravado) + 20,00 de day trade."""
    banco = tmp_path / "coir.db"
    _titular(banco)
    zero = nota(DIA, neg("C", "BITN25", 0, "580000", "NORMAL", "0", VENC), numero="2")
    sinal = _day_trade("SOLN25", "150.00", "152.00", "-110.00").model_copy(update={"numero": "3"})
    with monkeypatch.context() as antiga:
        antiga.setattr(futuros, "conferir_entrada", lambda *_: None)
        assert _importar(banco, tmp_path / "a", _aberta(), zero, sinal).notas_gravadas == 3
    aplicar_tabelas(banco, REFS, AGORA)
    nova = _day_trade("BITN25", "580000", "581000", "20.00").model_copy(update={"numero": "4"})
    assert _importar(banco, tmp_path / "b", nova).notas_gravadas == 1
    [mes] = apurar_banco(banco, REFS, FISCAIS, date(2025, 7, 31)).meses
    assert {c.categoria: c.resultado for c in mes.categorias if c.resultado} == {
        Categoria.COMUM: D("-5.00"),
        Categoria.DAY_TRADE: D("-90.00"),
    }


def test_nota_manual_com_sinal_trocado_em_dolar_e_recusada(tmp_path: Path) -> None:
    """O resumo da nota digitada sai das próprias linhas: a conciliação não pega o sinal trocado."""
    banco = tmp_path / "coir.db"
    titular = _titular(banco)

    def digitada(valor: str) -> nm.NotaManual:
        extraida = _day_trade("SOLN25", "150.00", "152.00", valor)
        return nm.de_extraida(extraida, None)

    with pytest.raises(ImportacaoError, match="SOLN25"):
        nm.gravar(banco, titular, digitada("-110.00"), REFS, FISCAIS, AGORA)
    assert nm.gravar(banco, titular, digitada("110.00"), REFS, FISCAIS, AGORA).nota_id


def test_a_releitura_do_banco_continua_sem_a_conferencia_de_entrada() -> None:
    n = _day_trade("SOLN25", "150.00", "152.00", "-110.00")
    assert n.segmento is Segmento.BMF and len(operacoes(n, REFS, {})) == 2
