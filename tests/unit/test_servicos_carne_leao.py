"""Carnê-leão do dividendo de BDR no banco: informe do depositário, outros rendimentos do mês, a
DARF 0190 ao lado da 6015 (pagamentos separados pelo código) e as fichas da declaração."""

from collections.abc import Callable
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

import pytest

from coir import referencias
from coir.db.modelos import ArquivoB3, MovimentacaoB3
from coir.db.sessao import conectar
from coir.domain.carne_leao import InformeBdr
from coir.erros import ImportacaoError
from coir.servicos import carne_leao, darf
from coir.servicos.cadastros import adicionar_titular
from coir.servicos.estado import Estado
from tests.apoio import cpf_de_teste

D = Decimal
FISCAIS = referencias.carregar_fiscais()
AGORA = datetime(2025, 12, 15, 10, 0, 0)


@pytest.fixture
def estado(tmp_path: Path) -> Estado:
    e = Estado(tmp_path / "coir.db")
    e.preparar(AGORA)
    e.agora = lambda: AGORA  # em 15/12/2025: a DARF de outubro (até 28/11) está em atraso
    adicionar_titular(e.banco, cpf_de_teste(), "Titular")
    with conectar(e.banco) as fabrica, fabrica.begin() as s:
        arquivo = ArquivoB3(sha256="0" * 64, nome="mov.xlsx", tipo="movimentacao", titular_id=1,
                            importado_em=AGORA, linhas=2)  # fmt: skip
        s.add(arquivo)
        s.flush()
        for chave, movimentacao, codigo in (("bdr", "Dividendo", "XBDR34"),
                                            ("acao", "Dividendo", "ITSA4")):  # fmt: skip
            s.add(MovimentacaoB3(chave=chave, arquivo_id=arquivo.id, titular_id=1,
                                 data=date(2025, 10, 20), entrada=True, movimentacao=movimentacao,
                                 produto=f"{codigo} - EMPRESA", codigo=codigo,
                                 instituicao="CORRETORA", quantidade=D(100), preco=D("9.30"),
                                 valor=D("930.00")))  # fmt: skip
    return e


def test_informe_grava_altera_e_apaga(estado: Estado) -> None:
    informe = InformeBdr(bruto_usd=D("2000.00"), imposto_usd=D("0"), compensa=True)
    carne_leao.informar(estado.banco, FISCAIS, "bdr", informe, AGORA)
    assert carne_leao.informes(estado.banco, 1) == {"bdr": informe}
    outro = InformeBdr(bruto_usd=D("2000.00"), imposto_usd=D("600.00"), compensa=False)
    carne_leao.informar(estado.banco, FISCAIS, "bdr", outro, AGORA)
    assert carne_leao.informes(estado.banco, 1) == {"bdr": outro}
    carne_leao.informar(estado.banco, FISCAIS, "bdr", None, AGORA)
    assert carne_leao.informes(estado.banco, 1) == {}


@pytest.mark.parametrize(("chave", "bruto", "imposto", "erro"), [
    ("acao", "10.00", "0", "só o dividendo de BDR"),
    ("nada", "10.00", "0", "não encontrada"),
    ("bdr", "0", "0", "bruto"),
    ("bdr", "10.001", "0", "bruto"),
    ("bdr", "10.00", "10.00", "menor que o bruto"),
])  # fmt: skip
def test_informe_invalido_e_recusado(estado: Estado, chave: str, bruto: str, imposto: str,
                                     erro: str) -> None:  # fmt: skip
    informe = InformeBdr(bruto_usd=D(bruto), imposto_usd=D(imposto))
    with pytest.raises(ImportacaoError, match=erro):
        carne_leao.informar(estado.banco, FISCAIS, chave, informe, AGORA)


def test_outros_rendimentos_do_mes(estado: Estado) -> None:
    carne_leao.informar_outros(estado.banco, 1, 2025, 10, D("3000.00"), AGORA)
    assert carne_leao.outros(estado.banco, 1) == {(1, 2025, 10): D("3000.00")}
    carne_leao.informar_outros(estado.banco, 1, 2025, 10, None, AGORA)
    assert carne_leao.outros(estado.banco, 1) == {}
    with pytest.raises(ImportacaoError, match="mês"):
        carne_leao.informar_outros(estado.banco, 1, 2025, 13, D("1"), AGORA)


def test_pagamentos_separados_por_codigo(estado: Estado) -> None:
    """A DARF 6015 e a 0190 da mesma competência têm pagamentos e comprovantes próprios."""
    darf.registrar_pagamento(estado.banco, estado.dados, 1, 2025, 10, date(2025, 11, 20),
                             D("100.00"), AGORA)  # fmt: skip
    darf.registrar_pagamento(estado.banco, estado.dados, 1, 2025, 10, date(2025, 12, 15),
                             D("1960.49"), AGORA, ("r.pdf", b"%PDF-1.4"), "",
                             darf.CARNE_LEAO)  # fmt: skip
    assert darf.pagamentos(estado.banco, 1)[(2025, 10)].valor == D("100.00")
    pago = darf.pagamentos(estado.banco, 1, darf.CARNE_LEAO)[(2025, 10)]
    assert pago.valor == D("1960.49")
    assert pago.comprovante == "comprovantes/2025/darf-0190-2025-10-titular1.pdf"
    darf.excluir_pagamento(estado.banco, 1, 2025, 10, darf.CARNE_LEAO)
    assert darf.pagamentos(estado.banco, 1, darf.CARNE_LEAO) == {}
    assert (2025, 10) in darf.pagamentos(estado.banco, 1)


def test_darf_0190_na_tela_e_nas_fichas(estado: Estado) -> None:
    """Caso BDR-CL-02: US$ 2.000 em 20/10/2025 -> carnê-leão 1.850,40, DARF 0190 até 28/11/2025;
    pago em 15/12/2025 com multa 91,59 e juros 18,50. Na declaração: coluna Exterior de outubro
    10.640,40 e Carnê-Leão 1.850,40 (só o principal; P&R IRPF 2026 pergunta 271)."""
    carne_leao.informar(estado.banco, FISCAIS, "bdr", InformeBdr(bruto_usd=D("2000.00")), AGORA)
    estado.escolher_padrao(AGORA.date())
    estado.ano = 2025
    [linha] = [x for x in estado.darfs() if x.codigo == "0190"]
    assert (linha.mes, linha.principal, linha.vencimento) == (10, D("1850.40"), date(2025, 11, 28))
    assert linha.situacao is darf.Situacao.EM_ATRASO
    assert linha.multa is not None and linha.multa.valor == D("91.59")
    assert linha.juros is not None and linha.juros.valor == D("18.50")
    f, _ = estado.fichas_irpf()
    assert f is not None and [(x.mes, x.exterior, x.carne_leao) for x in f.pf_exterior] == [
        (10, D("10640.40"), D("0"))]  # fmt: skip
    assert any("multa isolada de 50%" in a for a in f.avisos)
    darf.registrar_pagamento(estado.banco, estado.dados, 1, 2025, 10, date(2025, 12, 15),
                             D("1960.49"), AGORA, codigo=darf.CARNE_LEAO)  # fmt: skip
    estado.invalidar()
    [linha] = [x for x in estado.darfs() if x.codigo == "0190"]
    assert linha.situacao is darf.Situacao.PAGA and linha.diferenca == D("0.00")
    f, _ = estado.fichas_irpf()
    assert f is not None and f.pf_exterior[0].carne_leao == D("1850.40")


@pytest.mark.parametrize("lista", ["darfs", "darfs_todos_os_anos", "carne_leao"])
def test_trocar_o_titular_no_meio_do_calculo_nao_mistura_cpfs(estado: Estado, lista: str) -> None:
    """O titular 1 deve o carnê-leão de 10/2025 e o 2 não tem nada. Trocar de titular (e de ano)
    durante o cálculo de um guardava a lista dele com a DARF 0190 do outro, ou sem ela."""
    carne_leao.informar(estado.banco, FISCAIS, "bdr", InformeBdr(bruto_usd=D("2000.00")), AGORA)
    outro = adicionar_titular(estado.banco, cpf_de_teste("111444777"), "Outro")
    guardado, calculando = estado._guardado, False  # pyright: ignore[reportPrivateUsage]

    def troca_no_meio(chave: tuple[object, ...], calcular: Callable[[], object]) -> object:
        def trocar() -> object:
            nonlocal calculando
            if not calculando:
                calculando = True
                estado.titular, estado.ano = 3 - (estado.titular or 0), 2024
            return calcular()

        return guardado(chave, trocar)

    estado._guardado = troca_no_meio  # type: ignore[method-assign]
    for titular, quantas in ((1, 1), (outro, 0)):
        for _ in range(2):  # a segunda vez vem do que ficou guardado
            estado.titular, estado.ano, calculando = titular, 2025, False
            assert len(getattr(estado, lista)()) == quantas


def test_sem_informe_vira_pendencia(estado: Estado) -> None:
    estado.escolher_padrao(AGORA.date())
    [p] = [x for x in estado.pendencias() if x.rota == "/proventos"]
    assert p.quantidade == 1 and "informe do depositário" in p.texto
    assert not [x for x in estado.darfs_todos_os_anos() if x.codigo == "0190"]


def test_migracao_0014_poe_6015_nos_pagamentos_antigos_e_desce(tmp_path: Path) -> None:
    """Pagamento gravado na 0013 vira 6015; descer para a 0013 apaga só os 0190."""
    from alembic import command
    from sqlalchemy import insert, text

    from coir.db.modelos import Base
    from coir.db.sessao import _config_alembic, criar_engine  # pyright: ignore[reportPrivateUsage]

    engine = criar_engine(tmp_path / "coir.db")
    with engine.begin() as c:
        config = _config_alembic()
        config.attributes["connection"] = c
        command.upgrade(config, "0013")
        c.execute(insert(Base.metadata.tables["titular"]).values(cpf=cpf_de_teste(), nome="T"))
        c.execute(text("INSERT INTO darf_pagamento (titular_id, ano, mes, data_pagamento, "
                       "valor_pago, observacao, registrado_em) VALUES (1, 2025, 9, "
                       "'2025-10-20', '50.00', '', '2025-10-20 10:00:00')"))  # fmt: skip
        command.upgrade(config, "0014")
        assert c.execute(text("SELECT codigo FROM darf_pagamento")).scalars().all() == ["6015"]
        c.execute(text("INSERT INTO darf_pagamento (titular_id, ano, mes, codigo, "
                       "data_pagamento, valor_pago, observacao, registrado_em) VALUES (1, 2025, "
                       "9, '0190', '2025-10-20', '9.00', '', '2025-10-20 10:00:00')"))  # fmt: skip
        command.downgrade(config, "0013")
        assert c.execute(text("SELECT valor_pago FROM darf_pagamento")).scalars().all() == [
            "50.00"]  # fmt: skip
    engine.dispose()
