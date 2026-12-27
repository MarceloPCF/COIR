"""Custódia inicial de opção, futuro e posição vendida pelo serviço (tela Cadastros e CSV): o que se
aceita, o que se recusa e o que chega ao motor. As regras fiscais e os números conferidos à mão
ficam em tests/fiscal_cases/test_custodia_derivativos.py."""

from dataclasses import replace
from datetime import date
from decimal import Decimal
from pathlib import Path

import pytest
from sqlalchemy import select

from coir import referencias
from coir.db.modelos import Conta, Corretora
from coir.db.sessao import conectar
from coir.domain.fiscal import Categoria, TipoAtivo, TipoEvento, Visao
from coir.erros import CoirError, ImportacaoError
from coir.servicos import eventos
from coir.servicos.apuracao import apurar_banco, carteira_banco
from coir.servicos.derivativos import ciclos_opcoes, futuros_banco
from coir.servicos.eventos import DadosEvento
from tools.banco_demo import criar

D = Decimal
REFS, FISCAIS = referencias.carregar(), referencias.carregar_fiscais()
FIM = date(2025, 12, 31)
CONTA = 4  # a corretora dela depende da ordem de importação das notas


@pytest.fixture
def banco(tmp_path: Path) -> Path:
    return criar(tmp_path)


def _dados(ticker: str, cv: str = "C", quantidade: str = "1000", valor: str = "500",
           **outros: object) -> DadosEvento:  # fmt: skip
    base = DadosEvento(tipo=TipoEvento.CUSTODIA_INICIAL, data=FIM, conta=CONTA, ticker=ticker,
                       cv=cv, quantidade=D(quantidade), valor=D(valor))  # type: ignore[arg-type]  # fmt: skip
    return replace(base, **outros)  # type: ignore[arg-type]


def _salvar(banco: Path, *lote: DadosEvento) -> list[int]:
    return list(eventos.salvar_lote(banco, 1, [(d, None) for d in lote], REFS, FISCAIS))


def _janeiro(banco: Path, mes: int = 1) -> Decimal:
    ap = apurar_banco(banco, REFS, FISCAIS, date(2026, 12, 31))
    return sum((c.resultado for m in ap.meses if (m.ano, m.mes) == (2026, mes)
                for c in m.categorias if c.categoria is Categoria.COMUM), D(0))  # fmt: skip


def test_opcao_calcula_o_vencimento_e_vira_po(banco: Path) -> None:
    """A série A vence na terceira sexta de janeiro; sem venda, o prêmio é perda nesse dia."""
    _salvar(banco, _dados("petra300 "))
    [lancado] = eventos.listar(banco, 1)
    assert (lancado.dados.ticker, lancado.dados.vencimento) == ("PETRA300", date(2026, 1, 16))
    movimentos = apurar_banco(banco, REFS, FISCAIS, date(2026, 12, 31)).movimentos
    [ciclo] = [
        c for c in ciclos_opcoes(list(movimentos), [], 1, {}, REFS) if c.ticker == "PETRA300"
    ]
    assert (ciclo.abertura, ciclo.fim, ciclo.premio, ciclo.resultado) == (
        FIM, date(2026, 1, 16), D("-500"), D("-500"))  # fmt: skip
    assert _janeiro(banco) == D("-500")


def test_opcao_longa_usa_o_ano_informado(banco: Path) -> None:
    _salvar(banco, _dados("PETRA300", vencimento=date(2027, 1, 1)))
    assert eventos.listar(banco, 1)[0].dados.vencimento == date(2027, 1, 15)


def test_vendida_guarda_a_resposta_do_limite(banco: Path) -> None:
    _salvar(banco, _dados("PETR4", "V", vendas_no_limite=True),
            _dados("HGLG11", "V", vendas_no_limite=True))  # fmt: skip
    respostas = {e.dados.ticker: e.dados.vendas_no_limite for e in eventos.listar(banco, 1)}
    assert respostas == {"PETR4": True, "HGLG11": None}  # só a ação tem a isenção
    posicoes, _ = carteira_banco(banco, REFS, FISCAIS, FIM, Visao.TITULAR)
    assert {(p.ticker, p.quantidade) for p in posicoes} >= {("PETR4", D(-1000)),
                                                            ("HGLG11", D(-1000))}  # fmt: skip


def test_futuro_com_perda_acumulada(banco: Path) -> None:
    venc = date(2026, 4, 15)
    _salvar(banco, _dados("WINJ26", "V", "2", "-150,5".replace(",", "."), vencimento=venc))
    assert eventos.listar(banco, 1)[0].dados.futuro
    [aberta] = futuros_banco(banco, REFS, FISCAIS, 1, FIM).abertas
    assert (aberta.mercadoria, aberta.quantidade, aberta.acumulado) == ("WINJ26", -2, D("-150.5"))
    assert _janeiro(banco, 4) == D("-150.5")
    posicoes, _ = carteira_banco(banco, REFS, FISCAIS, FIM, Visao.TITULAR)
    assert "WINJ26" not in {p.ticker for p in posicoes}  # não é bem


def test_futuro_da_custodia_recebe_os_ajustes_das_notas(banco: Path) -> None:
    """O banco tem ajustes de CCMH24 em janeiro de 2024 sem a abertura. Com a posição vendida de 4 e
    1.000,00 acumulados em 31/12/2023, o resultado total sobe exatamente isso e o aviso some."""

    def comum() -> tuple[Decimal, list[str]]:
        f = futuros_banco(banco, REFS, FISCAIS, 1, date(2024, 12, 31))
        return (sum((m.resultado for m in f.realizados if m.ticker == "CCMH24"
                     and m.categoria is Categoria.COMUM), D(0)),
                [a for a in f.avisos if "sem posição aberta" in a])  # fmt: skip

    antes, avisos = comum()
    assert avisos
    _salvar(banco, _dados("CCMH24", "V", "4", "1000", data=date(2023, 12, 31),
                          vencimento=date(2024, 3, 15)))  # fmt: skip
    assert comum() == (antes + 1000, [])


@pytest.mark.parametrize(
    ("dados", "erro"),
    [
        (_dados("WINJ26"), "informe o dia do vencimento"),
        (_dados("WINJ26", vencimento=date(2026, 5, 13)), "vence em 04/2026"),
        (_dados("WINJ26", vencimento=date(2026, 4, 12)), "não é dia de pregão"),  # domingo
        (_dados("WINZ25", vencimento=date(2025, 12, 17)), "não estava aberto em"),
        (_dados("PETRB300", vencimento=date(2026, 3, 20)), "vencimento em 02"),
        (_dados("PETRA300", vencimento=date(2025, 1, 17)), "venceu em 17/01/2025"),
        (_dados("PETRA300", quantidade="1.5"), "número inteiro"),
        (_dados("PETRA300", valor="0"), "custo de aquisição"),
        (_dados("PETRA300", "V", valor="0"), "valor recebido na venda"),
        (_dados("PETR4", "V", valor="-10"), "valor"),
        (_dados("PETR4", vencimento=date(2026, 1, 16)), "vencimento só vale"),
        (_dados("PETR4", data=date(2025, 6, 30)), "31/12"),
        (_dados("PETR1", "V"), "não há norma"),
    ],
)  # fmt: skip
def test_recusas(banco: Path, dados: DadosEvento, erro: str) -> None:
    with pytest.raises(CoirError, match=erro):
        _salvar(banco, dados)
    assert eventos.listar(banco, 1) == []


def test_recusa_a_posicao_que_as_notas_ja_dao(banco: Path) -> None:
    """As notas de demonstração deixam 300 GGBR4 em 31/12/2025 e 2.000 CSNA3 vendidas: a custódia do
    mesmo ativo nessa data dobraria. Antes da primeira nota, pode."""
    with pytest.raises(ImportacaoError, match="já dão a posição de 300 em"):
        _salvar(banco, _dados("GGBR4", quantidade="300"))
    with pytest.raises(ImportacaoError, match="em dobro"):
        _salvar(banco, _dados("CSNA3", "V"))
    _salvar(banco, _dados("GGBR4", quantidade="100", data=date(2007, 12, 31)))
    # o ativo que já tem custódia de um ano anterior aceita outra parte (ações de PME)
    _salvar(banco, _dados("GGBR4", quantidade="50"))


def test_recusa_o_futuro_que_as_notas_ja_dao(banco: Path) -> None:
    venc = date(2024, 3, 15)
    fim = date(2023, 12, 31)
    _salvar(banco, _dados("CCMH24", "V", "4", "0", data=fim, vencimento=venc))
    # duas contas no mesmo sentido somam; em sentidos contrários, nada é gravado
    _salvar(banco, _dados("CCMH24", "V", "1", "0", data=fim, vencimento=venc, conta=1))
    with pytest.raises(CoirError, match="líquid"):
        _salvar(banco, _dados("CCMH24", "C", "1", "0", data=fim, vencimento=venc, conta=2))
    assert len(eventos.listar(banco, 1)) == 2


def test_comprado_e_vendido_em_contas_diferentes_nada_grava(banco: Path) -> None:
    with pytest.raises(CoirError, match="lance só o líquido"):
        _salvar(banco, _dados("PETR4"), _dados("PETR4", "V", conta=1))
    assert eventos.listar(banco, 1) == []


@pytest.mark.parametrize(
    ("ticker", "especie"),
    [("PETR4", "acao"), ("petra300", "opcao"), ("PETRM250W2", "opcao"), ("WINJ26", "futuro"),
     ("WINZ25", "outro"), ("HGLG11", "outro"), ("", "outro"), ("BITH11", "outro")],
)  # fmt: skip
def test_especie(ticker: str, especie: str) -> None:
    assert eventos.especie_da_custodia(ticker, FIM, REFS, FISCAIS) == especie


def test_csv_com_opcao_e_futuro(banco: Path, tmp_path: Path) -> None:
    """A coluna ``vencimento`` é opcional. Como nos outros eventos do CSV, o ativo já tem de estar
    no banco (aqui, de um lançamento pela tela, depois excluído)."""
    pela_tela = _salvar(banco, _dados("PETRA300", "V", valor="795"),
                        _dados("WINJ26", quantidade="2", vencimento=date(2026, 4, 15)))  # fmt: skip
    for i in pela_tela:
        eventos.excluir(banco, 1, i, REFS, FISCAIS)
    arquivo = tmp_path / "eventos.csv"
    arquivo.write_text(
        "data,corretora,conta,ticker,tipo,cv,quantidade,valor,corretora_destino,conta_destino,"
        "observacao,origem,vencimento\n"
        "2025-12-31,XP,0,PETRA300,CUSTODIA_INICIAL,V,1000,795.00,,,,,2026-01-16\n"
        "2025-12-31,XP,0,WINJ26,CUSTODIA_INICIAL,C,2,-150.00,,,,,2026-04-15\n",
        encoding="utf-8",
    )
    for _ in range(2):  # a segunda vez não duplica
        with conectar(banco) as fabrica, fabrica() as s:
            eventos.importar_eventos(s, eventos.ler_csv(arquivo), REFS, FISCAIS)
    lidos = {e.dados.ticker: e.dados for e in eventos.listar(banco, 1)}
    assert lidos["PETRA300"].vencimento == date(2026, 1, 16) and lidos["WINJ26"].valor == -150
    assert len(lidos) == len(eventos.listar(banco, 1)) == 2
    assert _janeiro(banco) == D("795.00")


CABECALHO = ("data,corretora,conta,ticker,tipo,cv,quantidade,valor,corretora_destino,conta_destino,"
             "observacao,origem,vencimento\n")  # fmt: skip


def _csv(banco: Path, tmp_path: Path, *linhas: str) -> eventos.RelatorioEventos:
    arquivo = tmp_path / "eventos.csv"
    texto = CABECALHO
    for linha in linhas:
        ticker, cv, quantidade, valor, *vencimento = linha.split()
        conta = "AGORA" if ticker == "GGBR4" else "XP"
        texto += (f"2025-12-31,{conta},0,{ticker},CUSTODIA_INICIAL,{cv},{quantidade},{valor},,,,,"
                  f"{''.join(vencimento)}\n")  # fmt: skip
    arquivo.write_text(texto, encoding="utf-8")
    with conectar(banco) as fabrica, fabrica() as s:
        return eventos.importar_eventos(s, eventos.ler_csv(arquivo), REFS, FISCAIS)


@pytest.mark.parametrize(
    ("linhas", "erro"),
    [
        (["GGBR4 C 100 3000 2026-04-15"], "vencimento só vale para opção e contrato futuro"),
        (["WINJ26 C 2 0"], "informe o dia do vencimento"),
        (["WINJ26 C 2 0 2026-05-13"], "vence em 04/2026"),
        (["PETRA300 C 100 50 2026-03-10"], "série é de vencimento em 01"),
        (["GGBR4 C 300 6000"], "somaria em dobro"),
        (["GGBR4 V 1000 15000"], "somaria em dobro"),
    ],
)
def test_csv_tem_as_mesmas_recusas_da_tela(
    banco: Path, tmp_path: Path, linhas: list[str], erro: str
) -> None:
    """Nada entra pela metade, e a apuração continua de pé."""
    for i in _salvar(banco, _dados("PETRA300"),
                     _dados("WINJ26", quantidade="2", vencimento=date(2026, 4, 15))):  # fmt: skip
        eventos.excluir(banco, 1, i, REFS, FISCAIS)
    with pytest.raises(ImportacaoError, match=erro):
        _csv(banco, tmp_path, *linhas)
    assert eventos.listar(banco, 1) == [] and _janeiro(banco) == 0


def test_csv_com_futuro_comprado_e_vendido_nao_derruba_a_apuracao(
    banco: Path, tmp_path: Path
) -> None:
    [i] = _salvar(banco, _dados("WINJ26", quantidade="2", vencimento=date(2026, 4, 15)))
    eventos.excluir(banco, 1, i, REFS, FISCAIS)
    with pytest.raises(ImportacaoError, match="WINJ26"):
        _csv(banco, tmp_path, "WINJ26 C 2 0 2026-04-15", "WINJ26 V 1 0 2026-04-15")
    assert eventos.listar(banco, 1) == []


def test_csv_sem_o_vencimento_da_opcao_e_o_mesmo_lancamento_da_tela(
    banco: Path, tmp_path: Path
) -> None:
    with conectar(banco) as fabrica, fabrica() as s:
        xp = s.scalars(select(Conta).join(Corretora).where(Corretora.nome == "XP")).one().id
    _salvar(banco, _dados("PETRA300", "V", valor="795", conta=xp))
    assert _csv(banco, tmp_path, "PETRA300 V 1000 795").ja_no_banco == 1
    assert len(eventos.listar(banco, 1)) == 1


def test_a_mesma_posicao_em_dois_anos_seguidos_e_recusada(banco: Path) -> None:
    """Quem lança a custódia de novo no ano seguinte dobraria a posição; outra quantidade é uma
    parte lançada à parte (PME) e passa."""
    antes = replace(_dados("MGLU3", quantidade="100"), data=date(2024, 12, 31))
    _salvar(banco, antes)
    with pytest.raises(ImportacaoError, match="somaria em dobro"):
        _salvar(banco, _dados("MGLU3", quantidade="100"))
    _salvar(banco, _dados("MGLU3", quantidade="40"))


def test_contrato_futuro_ja_vencido_nao_vira_acao(banco: Path) -> None:
    with pytest.raises(ImportacaoError, match="não estava aberto em 31/12/2025"):
        _salvar(banco, _dados("WINZ25", quantidade="2"))


def test_valor_negativo_so_no_futuro(banco: Path) -> None:
    with pytest.raises(CoirError):
        eventos.salvar(banco, 1, replace(_dados("PETR4"), tipo=TipoEvento.BONIFICACAO,
                                         valor=D(-1)), REFS, FISCAIS)  # fmt: skip


def test_tipo_do_futuro_no_motor(banco: Path) -> None:
    from coir.servicos.apuracao import ler_entradas

    _salvar(banco, _dados("BITF26", quantidade="1", valor="0", vencimento=date(2026, 1, 30)))
    [e] = ler_entradas(banco, REFS, FISCAIS)[1]
    assert e.tipo_ativo is TipoAtivo.FUTURO and e.grupo is not None and not e.entrega_fisica
