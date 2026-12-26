"""F6: situação das DARFs, multa até hoje ou até o pagamento e o registro do pagamento."""

from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

import pytest

from coir import referencias
from coir.domain.fiscal import MesApurado
from coir.erros import ImportacaoError
from coir.servicos import darf
from coir.servicos.cadastros import adicionar_titular
from coir.servicos.estado import Estado
from tests.apoio import cpf_de_teste

D = Decimal
Z = D(0)
FISCAIS = referencias.carregar_fiscais()
AGORA = datetime(2026, 4, 2, 10, 0, 0)


def mes(m: int, darf_: str = "0", acumulado: str = "0", vencimento: date | None = None,
        ano: int = 2026) -> MesApurado:  # fmt: skip
    return MesApurado(
        titular=1, ano=ano, mes=m, categorias=(), imposto=D(darf_), irrf_mes=Z,
        irrf_saldo_anterior=Z, irrf_deduzido=Z, irrf_saldo=Z, imposto_devido=D(darf_),
        darf_acumulado_anterior=Z, darf=D(darf_), darf_acumulado=D(acumulado),
        vencimento=vencimento,
    )  # fmt: skip


MESES = [
    mes(12, "0", acumulado="8.20", ano=2025),  # abaixo do mínimo: soma à de janeiro
    mes(1, "120.00", vencimento=date(2026, 2, 27)),  # paga
    mes(2, "91.59", vencimento=date(2026, 3, 31)),  # em atraso em 02/04
    mes(3, "18.20", vencimento=date(2026, 4, 30)),  # ainda no prazo
    mes(4, "12.00"),  # mês corrente (02/04): em apuração, valor parcial
    mes(5),  # sem imposto: fora da lista
]


def test_situacao_e_multa_de_cada_darf() -> None:
    pagos = {(2026, 1): darf.Pagamento(date(2026, 3, 3), D("122.00"), None, "")}
    linhas = darf.darfs(MESES, pagos, AGORA.date(), FISCAIS)
    assert [(x.mes, x.situacao) for x in linhas] == [
        (12, darf.Situacao.ACUMULADA), (1, darf.Situacao.PAGA), (2, darf.Situacao.EM_ATRASO),
        (3, darf.Situacao.A_PAGAR), (4, darf.Situacao.EM_APURACAO)]  # fmt: skip
    acumulada, paga, atrasada, a_pagar, em_apuracao = linhas
    # paga em 03/03 (terça), venceu sexta 27/02: conta de 02/03 (1º dia útil) = 2 dias = 0,66%
    # 120,00 x 0,66% = 0,792 -> 0,79 (truncado); juros: pago no mês seguinte ao do vencimento,
    # só o 1% = 1,20 (Lei 9.430/1996 art. 61 §3º); total 121,99; pago 122,00 -> 0,01 a maior
    assert paga.multa is not None and (paga.multa.dias, paga.multa.valor) == (2, D("0.79"))
    assert paga.juros is not None and paga.juros.valor == D("1.20")
    assert paga.diferenca == D("0.01") and paga.pago_em_atraso
    # vence terça 31/03; hoje 02/04: 2 dias; 91,59 x 0,66% = 0,604494 -> 0,60; juros de abril
    # (mês seguinte ao do vencimento): 1% = 0,9159 -> 0,91; total 93,10
    assert atrasada.multa is not None and atrasada.multa.valor == D("0.60")
    assert atrasada.juros is not None and atrasada.juros.valor == D("0.91")
    assert atrasada.total == D("93.10") and atrasada.diferenca is None
    assert acumulada.vencimento is None and acumulada.multa is None
    assert a_pagar.multa is None and a_pagar.total == D("18.20")
    assert em_apuracao.vencimento is None and em_apuracao.total == D("12.00")
    assert {x.codigo for x in linhas} == {"6015"}


@pytest.fixture
def estado(tmp_path: Path) -> Estado:
    e = Estado(tmp_path / "coir.db")
    e.preparar(AGORA)
    adicionar_titular(e.banco, cpf_de_teste(), "Titular")
    return e


def test_registrar_pagamento_com_comprovante_e_desfazer(estado: Estado) -> None:
    darf.registrar_pagamento(estado.banco, estado.dados, 1, 2026, 2, date(2026, 4, 1),
                             D("92.19"), AGORA, ("recibo.pdf", b"%PDF-1.4 x"), " pix ")  # fmt: skip
    [(chave, pago)] = darf.pagamentos(estado.banco, 1).items()
    assert chave == (2026, 2) and pago.valor == D("92.19") and pago.observacao == "pix"
    assert pago.comprovante == "comprovantes/2026/darf-2026-02-titular1.pdf"
    assert (estado.dados / pago.comprovante).read_bytes() == b"%PDF-1.4 x"
    # alterar mantém o comprovante já guardado
    darf.registrar_pagamento(estado.banco, estado.dados, 1, 2026, 2, date(2026, 4, 1),
                             D("92.20"), AGORA)  # fmt: skip
    assert darf.pagamentos(estado.banco, 1)[(2026, 2)].comprovante == pago.comprovante
    darf.excluir_pagamento(estado.banco, 1, 2026, 2)
    assert darf.pagamentos(estado.banco, 1) == {}
    assert (estado.dados / pago.comprovante).is_file()  # o comprovante não é apagado


@pytest.mark.parametrize(
    ("dia", "valor", "comprovante", "erro"),
    [
        (date(2026, 4, 3), "10", None, "futura"),
        (date(2026, 2, 27), "10", None, "anterior ao fim da competência"),
        (date(2026, 4, 1), "0", None, "valor"),
        (date(2026, 4, 1), "10", ("x.pdf", b"nao e pdf"), "não é PDF"),
    ],
)
def test_pagamento_invalido_e_recusado(
    estado: Estado, dia: date, valor: str, comprovante: tuple[str, bytes] | None, erro: str
) -> None:
    with pytest.raises(ImportacaoError, match=erro):
        darf.registrar_pagamento(estado.banco, estado.dados, 1, 2026, 2, dia, D(valor), AGORA,
                                 comprovante)  # fmt: skip


@pytest.mark.parametrize(
    ("texto", "valor"),
    [("1.234,56", "1234.56"), ("1234,56", "1234.56"), ("523.47", "523.47"), ("523.4", "523.4"),
     ("1.234", "1234"), ("1.234.567", "1234567"), ("R$ 92,19", "92.19"), ("92", "92"),
     ("abc", None), ("", None), ("-5", "-5"), ("1e400", None), ("1e9", None), ("NaN", None),
     ("Infinity", None), ("1_000", None), ("1,2,3", None), ("9999999999999999", None),
     (",5", "0.5"), ("5,", "5"), ("+5", "5"), (".5", "0.5"), ("1.234,", "1234"),
     # o ponto que não separa grupos de três é o decimal: "0.125" não pode virar 125
     ("0.125", "0.125"), ("12.3456", "12.3456"), ("1234.567", "1234.567"), ("-0.125", "-0.125"),
     ("0.001", "0.001"), ("-1.234", "-1234"), ("1.234,567", "1234.567"),
     # ponto e vírgula trocados, ou milhar fora do lugar: não dá para saber o valor
     ("1,234.56", None), ("1.23.4", None), ("12.34.567,8", None), ("1.2345,6", None)],
)  # fmt: skip
def test_valor_digitado_no_formato_brasileiro(texto: str, valor: str | None) -> None:
    """Revisão I3: "523.47" (ponto decimal) não pode virar 52.347."""
    from coir.ui.entrada import valor_br

    assert valor_br(texto) == (D(valor) if valor else None)


def test_competencia_e_comprovante_validados(estado: Estado) -> None:
    with pytest.raises(ImportacaoError, match="competência inválida"):
        darf.registrar_pagamento(estado.banco, estado.dados, 1, 2026, 13, date(2026, 4, 1),
                                 D("1"), AGORA)  # fmt: skip
    grande = b"%PDF" + b"0" * darf.LIMITE_COMPROVANTE
    with pytest.raises(ImportacaoError, match="10 MB"):
        darf.registrar_pagamento(estado.banco, estado.dados, 1, 2026, 2, date(2026, 4, 1),
                                 D("1"), AGORA, ("x.pdf", grande))  # fmt: skip
    assert not (estado.dados / darf.PASTA_COMPROVANTES).exists()


def test_pagamento_aparece_nas_darfs_do_estado(estado: Estado) -> None:
    """Revisão I6: o caminho real do cache (sem substituir estado.darfs) vê o pagamento."""
    from coir.domain.fiscal import Apuracao

    estado.agora = lambda: AGORA
    estado.titular, estado.ano = 1, 2026
    apuracao = Apuracao(movimentos=(), meses=tuple(MESES), exclusiva=(), irrf_anual=())
    estado.apuracao = lambda ate: apuracao  # type: ignore[method-assign]
    [antes] = [x for x in estado.darfs() if x.mes == 2]
    assert antes.situacao is darf.Situacao.EM_ATRASO
    darf.registrar_pagamento(estado.banco, estado.dados, 1, 2026, 2, date(2026, 4, 1),
                             D("92.19"), AGORA)  # fmt: skip
    estado.invalidar()
    [depois] = [x for x in estado.darfs() if x.mes == 2]
    assert depois.situacao is darf.Situacao.PAGA and depois.pagamento is not None
    assert {x.ano for x in estado.darfs_todos_os_anos()} == {2025, 2026}


def test_resumo_do_painel() -> None:
    from coir.servicos import painel

    linhas = darf.darfs(MESES, {}, AGORA.date(), FISCAIS)
    r = painel.resumo([m for m in MESES if m.ano == 2026], linhas)
    assert r.imposto_devido == D("241.79")  # 120,00 + 91,59 + 18,20 + 12,00
    assert (r.darfs_pagas, r.darfs_emitidas) == (0, 3)  # jan, fev, mar (fora acumulada e abril)
    # o pagamento de um mês que ficou sem DARF não é uma DARF emitida
    pago = darf.Pagamento(date(2026, 6, 30), D("50"), None, "")
    linhas = darf.darfs(MESES, {(2026, 5): pago}, AGORA.date(), FISCAIS, 2026)
    r = painel.resumo([m for m in MESES if m.ano == 2026], linhas)
    assert (r.darfs_pagas, r.darfs_emitidas) == (0, 3)
    vez = painel.da_vez(linhas)
    assert vez is not None and (vez.ano, vez.mes) == (2026, 1)  # a mais antiga em atraso


def test_pagamento_de_mes_que_ficou_sem_darf_continua_na_lista() -> None:
    """Varredura de 26/12/2026: paga a DARF de janeiro, uma nota lançada depois zera o imposto do
    mês. O registro sumia da tela (sem como ver, desfazer ou saber que há valor a pedir de volta).
    Pago 122,00, devido 0,00: 122,00 a maior."""
    pago = darf.Pagamento(date(2026, 3, 3), D("122.00"), None, "")
    meses = [mes(1), mes(2, "91.59", vencimento=date(2026, 3, 31))]
    zerada, fevereiro = sorted(darf.darfs(meses, {(2026, 1): pago}, AGORA.date(), FISCAIS, 2026),
                               key=lambda x: x.mes)  # fmt: skip
    assert (zerada.mes, zerada.situacao, zerada.principal, zerada.total) == (
        1, darf.Situacao.PAGA, Z, Z)  # fmt: skip
    assert zerada.sem_darf and zerada.pagamento == pago and zerada.diferenca == D("122.00")
    assert not fevereiro.sem_darf and fevereiro.situacao is darf.Situacao.EM_ATRASO
    # na lista de um ano, o pagamento de outro não entra; na de todos os anos, sim
    de_2025 = {(2025, 5): pago}
    assert [x.ano for x in darf.darfs(meses, de_2025, AGORA.date(), FISCAIS, 2026)] == [2026]
    assert {x.ano for x in darf.darfs(meses, de_2025, AGORA.date(), FISCAIS)} == {2025, 2026}


def test_pagamento_do_carne_leao_sem_calculo_leva_a_pendencia() -> None:
    from coir.domain.carne_leao import MesCarneLeao

    pago = darf.Pagamento(date(2026, 3, 3), D("10.50"), None, "")
    janeiro = MesCarneLeao(titular=1, ano=2026, mes=1, recebimentos=(), pendencia="falta o informe")
    [linha] = darf.darfs_carne_leao([janeiro], {(2026, 1): pago}, AGORA.date(), FISCAIS, 2026)
    assert (linha.codigo, linha.natureza, linha.sem_darf) == ("0190", darf.CARNE_LEAO, True)
    assert linha.pendencia == "falta o informe"
