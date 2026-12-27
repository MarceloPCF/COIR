"""Etiquetas de estratégia: a marca sobrevive ao reprocessamento sem mudar o livro, e o resultado
por etiqueta soma o total. Números conferidos à mão; nenhuma regra fiscal nova."""

from collections.abc import Callable
from dataclasses import replace
from datetime import date, datetime
from decimal import Decimal as D
from pathlib import Path

import pytest
from sqlalchemy import select

from coir import referencias
from coir.db import repositorio as repo
from coir.db.modelos import Conta, NotaCorretagem, Operacao, OperacaoEtiquetada
from coir.db.sessao import conectar, migrar
from coir.domain.fiscal import (
    Categoria,
    Evento,
    Grupo,
    Movimento,
    NotaMotor,
    OperacaoMotor,
    TipoAtivo,
    TipoEvento,
)
from coir.engine.movimentos import movimentar
from coir.erros import ImportacaoError
from coir.parsing.extrair import ResultadoExtracao, extrair_pdf
from coir.servicos import etiquetas as e
from coir.servicos import nota_manual as nm
from coir.servicos import resultados
from coir.servicos.cadastros import adicionar_titular
from coir.servicos.estado import Estado
from coir.servicos.etiquetas_resultado import atribuir
from coir.servicos.importacao import importar_lista
from coir.servicos.operacoes import livro
from tests.apoio import cpf_de_teste
from tools import notas_ficticias
from tools.banco_demo import criar

AGORA = datetime(2026, 12, 27, 12, 0)
REFS = referencias.carregar()
FISCAIS = referencias.carregar_fiscais()
Z = D(0)
A_DEFINIR, SEM = e.A_DEFINIR, e.SEM_ETIQUETA


# ------------------------------------------------------------------------- resultado de cada passo
def _mov(origem: str, apos: str, resultado: str = "0", *, ativo: int | None = 1, dia: int = 1,
         tipo: TipoAtivo = TipoAtivo.ACAO, categoria: Categoria = Categoria.COMUM,
         ticker: str = "ALFA3", quantidade: str = "0", titular: int = 1) -> Movimento:  # fmt: skip
    return Movimento(
        data=date(2026, 3, dia), titular=titular, conta=1, corretora="XP", ativo=ativo,
        ticker=ticker, origem=origem, regra="", categoria=categoria, grupo=Grupo.A_VISTA, tipo=tipo,
        cv=None, quantidade=D(quantidade), valor=Z, custos=Z, resultado=D(resultado),
        quantidade_apos=D(apos), custo_apos=Z,
    )  # fmt: skip


def _ops(**etiquetas: str) -> list[e.OperacaoMarcavel]:
    """``o1="giro"``: a operação 1 com a etiqueta giro."""
    return [e.OperacaoMarcavel(int(k[1:]), int(k[1:]), date(2026, 3, 1), k[1:], "ALFA3", False,
                               D(1), v) for k, v in etiquetas.items()]  # fmt: skip


def _finais(movimentos: list[Movimento], ops: list[e.OperacaoMarcavel]) -> list[str]:
    """A etiqueta dos passos com resultado."""
    todas = atribuir(movimentos, 1, ops)
    assert len(todas) == len(movimentos)
    return [x for m, x in zip(movimentos, todas, strict=True) if m.resultado]


def test_a_etiqueta_da_abertura_vai_ate_a_posicao_zerar() -> None:
    """Compra marcada, venda parcial e venda final sem marca; a compra seguinte é outra posição."""
    passos = [_mov("op:1", "100"), _mov("op:2", "60", "5"), _mov("op:3", "0", "7"),
              _mov("op:4", "50"), _mov("op:5", "0", "9")]  # fmt: skip
    assert _finais(passos, _ops(o1="giro", o2="", o3="", o4="", o5="")) == ["giro", "giro", SEM]


def test_a_etiqueta_do_encerramento_vale_mais_que_a_da_abertura() -> None:
    passos = [_mov("op:1", "100"), _mov("op:2", "60", "5"), _mov("op:3", "0", "7")]
    assert _finais(passos, _ops(o1="giro", o2="longo", o3="")) == ["longo", "giro"]


@pytest.mark.parametrize("segunda", ["", "longo"])
def test_abertura_misturada_fica_a_definir(segunda: str) -> None:
    passos = [_mov("op:1", "100"), _mov("op:2", "200"), _mov("op:3", "0", "7")]
    assert _finais(passos, _ops(o1="giro", o2=segunda, o3="")) == [A_DEFINIR]
    assert _finais(passos, _ops(o1="giro", o2=segunda, o3="giro")) == ["giro"]


def test_opcao_vendida_que_vence_leva_a_etiqueta_da_venda() -> None:
    passos = [_mov("op:1", "-100", tipo=TipoAtivo.OPCAO),
              _mov("vencimento", "0", "30", tipo=TipoAtivo.OPCAO)]  # fmt: skip
    assert _finais(passos, _ops(o1="venda coberta")) == ["venda coberta"]


def test_venda_que_inverte_a_posicao_fecha_uma_e_abre_outra() -> None:
    """Vende 150 com 100 em carteira: o resultado é da compra; a recompra, da venda a descoberto."""
    passos = [_mov("op:1", "100"), _mov("op:2", "-50", "5"), _mov("op:3", "0", "7")]
    assert _finais(passos, _ops(o1="giro", o2="", o3="")) == ["giro", SEM]
    assert _finais(passos, _ops(o1="giro", o2="queda", o3="")) == ["queda", "queda"]


def test_day_trade_nao_mexe_na_posicao_e_basta_marcar_um_lado() -> None:
    dt = _mov("op:2,3", "100", "4", categoria=Categoria.DAY_TRADE)
    passos = [_mov("op:1", "100"), dt, _mov("op:4", "0", "7")]
    assert _finais(passos, _ops(o1="longo", o2="scalp", o3="", o4="")) == ["scalp", "longo"]
    assert _finais(passos, _ops(o1="longo", o2="", o3="", o4="")) == [SEM, "longo"]
    assert _finais(passos, _ops(o1="longo", o2="a", o3="b", o4="")) == [A_DEFINIR, "longo"]


def test_eventos_continuam_a_etiqueta() -> None:
    """Bonificação e amortização na mesma posição; incorporação leva para a outra ação."""
    passos = [
        _mov("op:1", "100"), _mov("evento:1", "110"), _mov("evento:2", "110", "3"),
        _mov("evento:3", "0"), _mov("evento:3", "55", ativo=2), _mov("op:2", "0", "7", ativo=2),
    ]  # fmt: skip
    assert _finais(passos, _ops(o1="longo", o2="")) == ["longo", "longo"]


def test_cisao_leva_a_etiqueta_sem_tirar_da_origem() -> None:
    passos = [
        _mov("op:1", "100"), _mov("evento:3", "100"), _mov("evento:3", "20", ativo=2),
        _mov("op:2", "0", "7", ativo=2), _mov("op:3", "0", "8"),
    ]  # fmt: skip
    assert _finais(passos, _ops(o1="longo", o2="", o3="")) == ["longo", "longo"]


def test_evento_que_zera_e_reabre_no_mesmo_dia_continua_a_etiqueta() -> None:
    def passos(dia: int) -> list[Movimento]:
        return [_mov("op:1", "100"), _mov("evento:1", "0", dia=2),
                _mov("evento:2", "10", dia=dia), _mov("op:2", "0", "7", dia=9)]  # fmt: skip

    assert _finais(passos(2), _ops(o1="longo", o2="")) == ["longo"]
    assert _finais(passos(3), _ops(o1="longo", o2="")) == [SEM]


def test_direito_recebido_de_graca_nao_mistura_a_etiqueta_da_acao() -> None:
    direito = {"ativo": 2, "tipo": TipoAtivo.DIREITO}
    passos = [_mov("op:1", "100"), _mov("evento:1", "10", **direito),
              _mov("evento:2", "0", **direito), _mov("evento:2", "110"),
              _mov("op:2", "0", "7")]  # fmt: skip
    assert _finais(passos, _ops(o1="longo", o2="")) == ["longo"]


def test_saldo_inicial_sem_etiqueta_mistura_com_a_compra_marcada() -> None:
    passos = [_mov("evento:1", "100"), _mov("op:1", "200"), _mov("op:2", "0", "7")]
    assert _finais(passos, _ops(o1="giro", o2="")) == [A_DEFINIR]


def test_custo_lancado_e_outro_titular_ficam_sem_etiqueta() -> None:
    passos = [_mov("op:1", "100"), _mov("custo:1", "0", "-5", ativo=None),
              _mov("op:1", "0", "9", titular=2)]  # fmt: skip
    assert _finais(passos, _ops(o1="giro")) == [SEM, SEM]


# ---------------------------------------------------------------------------------------- futuros
def _fut(nota: int, etiqueta: str, quantidade: str, *, dt: bool = False) -> e.OperacaoMarcavel:
    return e.OperacaoMarcavel(100 + nota, nota, date(2026, 3, nota), str(nota), "WINZ26", dt,
                              D(quantidade), etiqueta)  # fmt: skip


def _fecha(nota: int, quantidade: str, resultado: str, dt: bool = False) -> Movimento:
    return _mov(f"nota:{nota}", "0", resultado, ativo=None, tipo=TipoAtivo.FUTURO, ticker="WINZ26",
                dia=nota, quantidade=quantidade,
                categoria=Categoria.DAY_TRADE if dt else Categoria.COMUM)  # fmt: skip


def test_futuro_leva_a_etiqueta_da_abertura_ate_zerar_o_contrato() -> None:
    """Abre 3 na nota 1, fecha 1 na 2 e 4 na 3 (fecha 2 e abre 2 no outro sentido, sem etiqueta),
    e o vencimento encerra os 2."""
    fim = _mov("vencimento", "0", "8", ativo=None, tipo=TipoAtivo.FUTURO, ticker="WINZ26", dia=9)
    movimentos = [_fecha(2, "1", "5"), _fecha(3, "2", "6"), fim]
    ops = [_fut(1, "tendência", "3"), _fut(2, "", "1"), _fut(3, "", "4")]
    assert _finais(movimentos, ops) == ["tendência", "tendência", SEM]
    ops[2] = _fut(3, "reversão", "4")
    assert _finais(movimentos, ops) == ["tendência", "reversão", "reversão"]


def test_day_trade_de_futuro_e_a_posicao_da_mesma_nota_nao_se_misturam() -> None:
    movimentos = [_fecha(2, "0", "5", dt=True), _fecha(2, "3", "6")]
    ops = [_fut(1, "tendência", "3"), _fut(2, "", "3"), _fut(2, "scalp", "10", dt=True)]
    assert _finais(movimentos, ops) == ["scalp", "tendência"]


def test_contrato_que_mudou_de_tamanho_continua_com_a_etiqueta() -> None:
    """A bolsa multiplicou a posição de 1 por 10: os encerramentos somam mais que a abertura."""
    movimentos = [_fecha(2, "5", "5"), _fecha(3, "5", "6")]
    ops = [_fut(1, "cripto", "1"), _fut(2, "", "5"), _fut(3, "", "5")]
    assert _finais(movimentos, ops) == ["cripto", "cripto"]


def test_futuro_aberto_e_encerrado_na_mesma_nota_nao_fica_na_posicao() -> None:
    """A nota 1 compra 5 e vende 5; a 2 compra 5; a 3 encerra. A posição é só da nota 2."""
    movimentos = [_fecha(1, "5", "5"), _fecha(3, "5", "6")]
    ops = [_fut(1, "antiga", "10"), _fut(2, "nova", "5"), _fut(3, "", "5")]
    assert _finais(movimentos, ops) == ["antiga", "nova"]


def test_custodia_inicial_de_futuro_e_a_posicao_sem_etiqueta() -> None:
    """2 contratos na custódia de 31/12/2025 e 4 no sentido contrário na nota 1: ela encerra os 2
    e abre 2, que o vencimento encerra com a etiqueta dela. Sem etiqueta na nota que só encerra,
    o resultado fica sem etiqueta, e não com a de quem abriu depois."""
    custodia = Evento(id=1, data=date(2025, 12, 31), titular=1, conta=1, corretora="XP", ativo=0,
                      ticker="WINZ26", tipo=TipoEvento.CUSTODIA_INICIAL,
                      tipo_ativo=TipoAtivo.FUTURO, cv="V", quantidade=D(2))  # fmt: skip
    fim = _mov("vencimento", "0", "8", ativo=None, tipo=TipoAtivo.FUTURO, ticker="WINZ26", dia=9)
    movimentos = [_fecha(1, "2", "5"), fim]
    assert atribuir(movimentos, 1, [_fut(1, "hedge", "4")], [custodia]) == ["hedge", "hedge"]
    movimentos = [_fecha(1, "2", "5"), _fecha(3, "4", "6")]
    ops = [_fut(1, "", "2"), _fut(2, "nova", "4"), _fut(3, "", "4")]
    assert atribuir(movimentos, 1, ops, [custodia]) == [SEM, "nova"]


# --------------------------------------------------------------------------------- com o motor real
def _negocio(i: int, cv: str, quantidade: str, preco: str, **dados: object) -> OperacaoMotor:
    padrao: dict[str, object] = {"ativo": 1, "ticker": "ALFA3", "tipo": TipoAtivo.ACAO,
                                 "mercado": "VISTA"}  # fmt: skip
    return OperacaoMotor.model_validate({
        "id": i, "ordem": i, "cv": cv, "quantidade": D(quantidade), "preco": D(preco),
        "total": D(quantidade) * D(preco), **padrao, **dados})  # fmt: skip


def _do_motor(notas: dict[int, list[OperacaoMotor]], **etiquetas: str) -> list[tuple[D, str]]:
    """Dia -> negócios (uma nota por dia). O resultado de cada passo do motor e a etiqueta dele."""
    lidas = [
        NotaMotor(id=dia, titular=1, conta=1, corretora="XP", numero=str(dia),
                  data=date(2026, 3, dia), custos=Z, irrf=Z, irrf_day_trade=Z, operacoes=tuple(ops))
        for dia, ops in notas.items()
    ]  # fmt: skip
    movimentos = movimentar(lidas, (), FISCAIS.parametros, date(2026, 12, 31))
    marcaveis = [
        e.OperacaoMarcavel(o.id, n.id, n.data, n.numero, o.ticker, False, o.quantidade,
                           etiquetas.get(f"o{o.id}", ""))
        for n in lidas for o in n.operacoes
    ]  # fmt: skip
    nomes = atribuir(movimentos, 1, marcaveis)
    return [(m.resultado, x) for m, x in zip(movimentos, nomes, strict=True) if m.resultado]


@pytest.mark.parametrize("marcada", [True, False])
def test_day_trade_nao_pega_a_etiqueta_da_compra_comum_do_mesmo_dia(marcada: bool) -> None:
    """Compra 100 a 10 e vende 100 a 11 (day trade, +100); no mesmo dia, compra 1.000 a 10,50 para
    a carteira, que sai depois a 12 (+1.500)."""
    notas = {
        2: [_negocio(1, "C", "100", "10", marcada_dt=marcada),
            _negocio(2, "V", "100", "11", marcada_dt=marcada), _negocio(3, "C", "1000", "10.5")],
        9: [_negocio(4, "V", "1000", "12")],
    }  # fmt: skip
    assert _do_motor(notas, o1="scalp", o3="longo") == [(D(100), "scalp"), (D(1500), "longo")]
    assert _do_motor(notas, o3="longo") == [(D(100), SEM), (D(1500), "longo")]


def test_excedente_do_day_trade_abre_a_posicao_com_a_mesma_etiqueta() -> None:
    """Compra 300 a 10 e vende 100 a 11 no dia (+100); as 200 que sobram saem a 13 (+600)."""
    notas = {2: [_negocio(1, "C", "300", "10"), _negocio(2, "V", "100", "11")],
             9: [_negocio(3, "V", "200", "13")]}  # fmt: skip
    assert _do_motor(notas, o1="giro") == [(D(100), "giro"), (D(600), "giro")]


def test_venda_a_descoberto_e_inversao_com_o_motor() -> None:
    """Compra 100 a 10; vende 150 a 12 (+200 nas 100, e 50 a descoberto); recompra a 11 (+50)."""
    notas = {2: [_negocio(1, "C", "100", "10")], 3: [_negocio(2, "V", "150", "12")],
             9: [_negocio(3, "C", "50", "11")]}  # fmt: skip
    assert _do_motor(notas, o1="longo") == [(D(200), "longo"), (D(50), SEM)]
    assert _do_motor(notas, o2="queda") == [(D(200), "queda"), (D(50), "queda")]


# --------------------------------------------------------------------------------------- cadastro
@pytest.fixture
def banco(tmp_path: Path) -> Path:
    caminho = tmp_path / "coir.db"
    migrar(caminho, AGORA)
    adicionar_titular(caminho, cpf_de_teste(), "Titular de Teste")
    return caminho


def test_cadastro_da_etiqueta(banco: Path) -> None:
    giro = e.criar(banco, 1, "  Giro   curto ")
    e.criar(banco, 1, "Ágio")
    assert [x.nome for x in e.listar(banco, 1)] == ["Giro curto", "Ágio"]
    for nome in ("", "giro CURTO", "x" * 41, "sem etiqueta", "A definir", "a\u200bb"):
        with pytest.raises(ImportacaoError):
            e.criar(banco, 1, nome)
    e.renomear(banco, 1, giro, "GIRO CURTO")  # o próprio nome, só com outra caixa
    outro = adicionar_titular(banco, cpf_de_teste("111444777"), "Outro Titular")
    e.criar(banco, outro, "Giro curto")  # cada titular tem as suas
    for acao in (lambda: e.remover(banco, outro, giro), lambda: e.marcar(banco, outro, [], giro),
                 lambda: e.renomear(banco, outro, giro, "x")):  # fmt: skip
        with pytest.raises(ImportacaoError, match="não encontrada"):
            acao()
    assert e.remover(banco, 1, giro) == 0
    assert [x.nome for x in e.listar(banco, 1)] == ["Ágio"]


# ----------------------------------------------------------------------- marcação e reprocessamento
@pytest.fixture
def pdf(tmp_path: Path) -> Path:
    nome, texto = notas_ficticias.textos(notas_ficticias.carregar())[0]
    return notas_ficticias.pdf(texto, tmp_path / f"{nome}.pdf")


def _lida(pdf: Path, negocio: dict[str, object] | None = None,
          **nota: str) -> Callable[[Path], ResultadoExtracao]:  # fmt: skip
    """A primeira leitura, com um dado da nota ou do primeiro negócio errado."""

    def extrair(_: Path) -> ResultadoExtracao:
        res = extrair_pdf(pdf)
        cliente = next(iter(res.clientes.values()))
        [certa] = res.notas
        primeiro, *resto = certa.negocios_bovespa
        errada = certa.model_copy(update={
            **nota, "negocios_bovespa": (primeiro.model_copy(update=negocio or {}), *resto)
        })  # fmt: skip
        res.notas, res.clientes = [errada], {errada.chave: cliente}
        return res

    return extrair


def _importar(banco: Path, pdf: Path, extrator: object = None, reprocessar: bool = False) -> None:
    importar_lista(banco, [pdf], REFS, AGORA, extrator=extrator,  # type: ignore[arg-type]
                   reprocessar=reprocessar)  # fmt: skip


def _marcadas(banco: Path) -> dict[tuple[str, str], str]:
    return {(o.ativo, o.cv): o.etiqueta for o in livro(banco, 1, None) if o.etiqueta}


def _operacoes(banco: Path) -> list[tuple[object, ...]]:
    with conectar(banco) as fabrica, fabrica() as s:
        return [(o.id, o.nota_id, o.ordem, o.papel, o.cv, o.preco, o.quantidade, o.total)
                for o in s.scalars(select(Operacao).order_by(Operacao.id))]  # fmt: skip


def test_marcar_vale_para_os_negocios_iguais_da_nota_e_nao_muda_o_livro(tmp_path: Path) -> None:
    banco = criar(tmp_path)
    antes = _operacoes(banco)
    linhas = livro(banco, 1, None)
    alvo = linhas[0]
    iguais = {o.id for o in linhas if (o.id_nota, o.ativo, o.cv, o.day_trade)
              == (alvo.id_nota, alvo.ativo, alvo.cv, alvo.day_trade)}  # fmt: skip
    giro, longo = e.criar(banco, 1, "giro"), e.criar(banco, 1, "longo")
    assert e.marcar(banco, 1, [alvo.id], giro) == len(iguais)
    assert {o.id for o in livro(banco, 1, None) if o.etiqueta == "giro"} == iguais
    assert e.marcar(banco, 1, [alvo.id], longo) == len(iguais)  # troca, não soma
    assert {o.etiqueta for o in livro(banco, 1, None)} == {"", "longo"}
    e.marcar(banco, 1, [alvo.id], None)
    assert {o.etiqueta for o in livro(banco, 1, None)} == {""}
    with pytest.raises(ImportacaoError, match="não encontrada"):
        e.marcar(banco, 1, [alvo.id, 999_999], giro)
    assert {o.etiqueta for o in livro(banco, 1, None)} == {""}  # nada pela metade
    assert _operacoes(banco) == antes


@pytest.mark.parametrize(
    ("negocio", "nota"),
    [
        ({"quantidade": D(999)}, {}),  # valor corrigido: mesma chave
        ({}, {"numero": "999999"}),  # número lido errado: a nota troca de chave
        ({"observacao": "D"}, {}),  # a marca de day trade saiu na releitura
    ],
)
def test_a_etiqueta_sobrevive_ao_reprocessamento(
    tmp_path: Path, pdf: Path, negocio: dict[str, object], nota: dict[str, str]
) -> None:
    banco = tmp_path / "coir.db"
    _importar(banco, pdf, _lida(pdf, negocio, **nota))
    primeira = livro(banco, 1, None)[0]
    e.marcar(banco, 1, [primeira.id], e.criar(banco, 1, "giro"))
    _importar(banco, pdf, reprocessar=True)
    relida = livro(banco, 1, None)[0]
    # a releitura corrigiu a nota
    assert (relida.nota, relida.quantidade, relida.day_trade) != (
        primeira.nota, primeira.quantidade, primeira.day_trade
    )  # fmt: skip
    assert _marcadas(banco) == {(primeira.ativo, primeira.cv): "giro"}
    assert e.soltas(banco, 1) == []


def test_codigo_lido_errado_leva_a_etiqueta_pelo_negocio(tmp_path: Path, pdf: Path) -> None:
    banco = tmp_path / "coir.db"
    _importar(banco, pdf)
    certa = livro(banco, 1, None)[0]
    banco = tmp_path / "outro.db"
    _importar(banco, pdf, _lida(pdf, {"especificacao": "VALE3"}))
    errada = livro(banco, 1, None)[0]
    assert errada.ativo == "VALE3" != certa.ativo
    e.marcar(banco, 1, [errada.id], e.criar(banco, 1, "giro"))
    _importar(banco, pdf, reprocessar=True)
    assert _marcadas(banco) == {(certa.ativo, certa.cv): "giro"}


def test_operacao_que_sumiu_deixa_a_marca_solta_e_ela_volta(tmp_path: Path, pdf: Path) -> None:
    """A nota manual removida: a marca não se perde, e volta a valer se a nota voltar."""
    banco = tmp_path / "coir.db"
    migrar(banco, AGORA)
    adicionar_titular(banco, cpf_de_teste(), "Titular de Teste")
    manual = nm.de_extraida(extrair_pdf(pdf).notas[0], None)
    nota = nm.gravar(banco, 1, manual, REFS, FISCAIS, AGORA).nota_id
    alvo = livro(banco, 1, None)[0]
    e.marcar(banco, 1, [alvo.id], e.criar(banco, 1, "giro"))
    nota = nm.gravar(banco, 1, replace(manual, numero="M77"), REFS, FISCAIS, AGORA,
                     substituir=nota).nota_id  # fmt: skip
    assert _marcadas(banco) == {(alvo.ativo, alvo.cv): "giro"}  # corrigir o número leva a marca
    nm.remover(banco, 1, nota, REFS, FISCAIS, AGORA)
    [solta] = e.soltas(banco, 1)
    assert (solta.etiqueta, solta.nota, solta.ativo, solta.cv) == ("giro", "M77", alvo.ativo,
                                                                   alvo.cv)  # fmt: skip
    nm.gravar(banco, 1, replace(manual, numero="M77"), REFS, FISCAIS, AGORA)
    assert _marcadas(banco) == {(alvo.ativo, alvo.cv): "giro"} and e.soltas(banco, 1) == []
    assert e.descartar_soltas(banco, 1, [solta.id]) == 0  # voltou a ter operação: fica
    [registro] = livro(banco, 1, None)[:1]
    nm.remover(banco, 1, registro.id_nota, REFS, FISCAIS, AGORA)
    assert e.descartar_soltas(banco, 1, [solta.id]) == 1 and e.soltas(banco, 1) == []


def test_renormalizacao_leva_a_etiqueta_e_nao_acorda_a_solta(tmp_path: Path, pdf: Path) -> None:
    """A tabela de tickers mudou e as operações da nota são gravadas de novo: a marca do código
    antigo vai para o novo; a que já estava sem operação não cai em outra."""
    banco = tmp_path / "coir.db"
    _importar(banco, pdf)
    alvo, outra = livro(banco, 1, None)[:2]
    e.marcar(banco, 1, [alvo.id], e.criar(banco, 1, "giro"))
    e.marcar(banco, 1, [outra.id], e.criar(banco, 1, "solta"))
    with conectar(banco) as fabrica, fabrica.begin() as s:
        for marca in s.scalars(select(OperacaoEtiquetada)):
            if marca.ticker == outra.ativo:
                marca.categoria = "DAY_TRADE"  # não há day trade deste ativo na nota
            else:
                marca.ticker = "VELHO3"
        s.get_one(Operacao, alvo.id).ticker_impresso = "VELHO3"
        s.get_one(Operacao, alvo.id).papel = "VELHO3"
    assert _marcadas(banco) == {("VELHO3", alvo.cv): "giro"}
    _importar(banco, pdf)
    assert _marcadas(banco) == {(alvo.ativo, alvo.cv): "giro"}
    assert [m.etiqueta for m in e.soltas(banco, 1)] == ["solta"]


def test_nota_que_vai_para_outro_titular_nao_leva_a_etiqueta(tmp_path: Path, pdf: Path) -> None:
    banco = tmp_path / "coir.db"
    _importar(banco, pdf)
    primeira = livro(banco, 1, None)[0]
    e.marcar(banco, 1, [primeira.id], e.criar(banco, 1, "giro"))
    outro = adicionar_titular(banco, cpf_de_teste("111444777"), "Outro Titular")
    with conectar(banco) as fabrica, fabrica.begin() as s:
        [velha] = s.scalars(select(NotaCorretagem))
        fotos = repo.etiquetas_da_nota(s, velha)
        conta = Conta(titular_id=outro, corretora_id=velha.conta.corretora_id, numero="outra")
        s.add(conta)
        s.flush()
        velha.conta_id = conta.id
        s.flush()
        s.refresh(velha)
        repo.levar_etiquetas(s, fotos, [velha])
    assert _marcadas(banco) == {} and livro(banco, outro, None)[0].etiqueta == ""
    assert [m.etiqueta for m in e.soltas(banco, 1)] == ["giro"]


def test_remover_a_etiqueta_tira_as_marcas_e_deixa_as_operacoes(tmp_path: Path) -> None:
    banco = criar(tmp_path)
    antes = _operacoes(banco)
    giro = e.criar(banco, 1, "giro")
    e.marcar(banco, 1, [o.id for o in livro(banco, 1, None)], giro)
    [cadastro] = e.listar(banco, 1)
    assert e.remover(banco, 1, giro) == cadastro.operacoes > 0
    with conectar(banco) as fabrica, fabrica() as s:
        assert s.scalars(select(OperacaoEtiquetada)).all() == []
    assert _operacoes(banco) == antes


# ------------------------------------------------------------------------------- soma com o motor
@pytest.mark.parametrize("todos", [False, True])
def test_as_etiquetas_somam_o_total_e_a_apuracao_nao_muda(tmp_path: Path, todos: bool) -> None:
    banco = criar(tmp_path)
    estado = Estado(banco)
    estado.agora = lambda: datetime(2026, 10, 16, 12)
    estado.escolher_padrao(date(2026, 10, 16))
    anos = estado.anos(date(2026, 10, 16))
    antes: dict[int, tuple[D, D]] = {}
    contagem: dict[int, resultados.Parte] = {}
    for estado.ano in anos:
        res = estado.resultados(todos)
        assert res is not None
        antes[estado.ano] = (resultados.soma(res.itens), res.apurado)
        contagem[estado.ano] = resultados.ganhos_e_perdas(res.itens).total
    nomes = ["a", "b", "c"]
    ids = [e.criar(banco, 1, n) for n in nomes]
    for i, o in enumerate(livro(banco, 1, None)):  # três etiquetas e um quarto sem nenhuma
        if i % 4 < 3:
            e.marcar(banco, 1, [o.id], ids[i % 4])
    usadas: set[str] = set()
    for estado.ano in anos:
        res = estado.resultados(todos)
        assert res is not None and res.confere
        partes = resultados.por_etiqueta(res.por_etiqueta)
        assert resultados.ganhos_e_perdas(res.itens).total == contagem[estado.ano]
        assert sum((p.liquido for p in partes), Z) == antes[estado.ano][0]
        assert (resultados.soma(res.itens), res.apurado) == antes[estado.ano]
        for p in partes:
            da_etiqueta = [x for x in res.por_etiqueta if x.etiqueta == p.nome]
            assert resultados.soma(da_etiqueta) == p.liquido
        usadas |= {p.nome for p in partes}
    assert usadas & set(nomes)
