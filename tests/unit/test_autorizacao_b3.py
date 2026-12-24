"""Sem o "sim" do usuário, nenhum caminho consulta a bolsa (ADR 0006). As telas ficam em
``tests/unit/ui/test_autorizacao_b3_telas.py``."""

import sys
from datetime import date, datetime
from pathlib import Path

import pytest
from typer.testing import CliRunner

from coir.cli import app
from coir.coleta import b3
from coir.config import (
    CHAVE_AUTORIZACAO_B3,
    AutorizacaoB3,
    arquivo_config,
    autorizacao_b3,
    coletar_ao_abrir,
    salvar_autorizacao_b3,
    salvar_preferencia,
)
from coir.erros import ConfiguracaoError
from coir.servicos import coleta_b3
from coir.servicos.coleta_b3 import SemAutorizacaoError
from coir.servicos.estado import Estado
from tests.unit.test_coleta_b3 import CADASTRO, DIA, USUARIO, BolsaFalsa, _coletar, _consulta

BAIXAR = b3.baixar  # a de verdade, guardada antes do bloqueio de rede dos testes
SEM_SIM = [AutorizacaoB3.NAO_PERGUNTADO, AutorizacaoB3.RECUSADO]


@pytest.fixture
def pedidos(monkeypatch: pytest.MonkeyPatch) -> list[str]:
    """Os pedidos que chegariam à rede por qualquer caminho que use a consulta padrão."""
    bolsa = BolsaFalsa()
    monkeypatch.setattr(b3, "baixar", lambda url, **_conferir: bolsa(url))
    return bolsa.pedidos


def _escolher(escolha: AutorizacaoB3) -> None:
    salvar_preferencia(CHAVE_AUTORIZACAO_B3, escolha.value)


@pytest.mark.parametrize("escolha", SEM_SIM)
def test_sem_autorizacao_o_servico_nao_consulta(
    escolha: AutorizacaoB3, tmp_path: Path, pedidos: list[str]
) -> None:
    _escolher(escolha)
    estado = Estado(tmp_path / "coir.db")
    estado.preparar(DIA)
    with pytest.raises(SemAutorizacaoError, match="autoriz"):
        estado.coletar_b3()
    with pytest.raises(SemAutorizacaoError):
        estado.coletar_b3([2019])  # os nomes de pregão de um ano
    with pytest.raises(SemAutorizacaoError):
        coleta_b3.coletar(tmp_path, tmp_path / "coir.db", DIA)
    assert coletar_ao_abrir()  # a opção de coletar ao abrir não vale como autorização
    assert estado.coletar_b3_ao_abrir() is None
    assert pedidos == []
    assert not (tmp_path / "b3_local" / "bruto").exists()


@pytest.mark.parametrize("escolha", SEM_SIM)
def test_sem_autorizacao_a_linha_de_comando_nao_consulta_e_diz_por_que(
    escolha: AutorizacaoB3, tmp_path: Path, pedidos: list[str], monkeypatch: pytest.MonkeyPatch
) -> None:
    _escolher(escolha)
    monkeypatch.setenv("COIR_DADOS", str(tmp_path))
    (tmp_path / "_notas-corretagens").mkdir()
    r = CliRunner().invoke(app, ["tabelas-b3", "coletar", "--ano", "2019"])
    assert r.exit_code == 1 and "B3 não consultada" in r.output, r.output
    r = CliRunner().invoke(app, ["importar"])
    assert r.exit_code == 0, r.output  # a importação segue
    assert r.output.count("B3 não consultada") == 1 and "Arquivos lidos: 0" in r.output
    assert pedidos == []
    assert autorizacao_b3() is escolha  # não consultar não é responder


def test_linha_de_comando_autoriza_consulta_e_retira(
    tmp_path: Path, pedidos: list[str], monkeypatch: pytest.MonkeyPatch, sem_resposta_b3: None
) -> None:
    monkeypatch.setenv("COIR_DADOS", str(tmp_path))
    r = CliRunner().invoke(app, ["tabelas-b3", "autorizar"])
    assert r.exit_code == 0 and "O que vai para a B3" in r.output, r.output
    assert autorizacao_b3() is AutorizacaoB3.AUTORIZADO
    assert CliRunner().invoke(app, ["tabelas-b3", "coletar"]).exit_code == 0
    assert pedidos
    pedidos.clear()
    assert CliRunner().invoke(app, ["tabelas-b3", "autorizar", "--retirar"]).exit_code == 0
    assert CliRunner().invoke(app, ["tabelas-b3", "coletar"]).exit_code == 1
    assert pedidos == []


@pytest.mark.parametrize(
    "resposta, escolha, consulta",
    [("s", AutorizacaoB3.AUTORIZADO, True), ("n", AutorizacaoB3.RECUSADO, False),
     ("", AutorizacaoB3.NAO_PERGUNTADO, False), ("talvez", AutorizacaoB3.NAO_PERGUNTADO, False)],
)  # fmt: skip
def test_no_terminal_a_pergunta_aparece_e_enter_nao_autoriza(
    resposta: str, escolha: AutorizacaoB3, consulta: bool, tmp_path: Path, pedidos: list[str],
    monkeypatch: pytest.MonkeyPatch, sem_resposta_b3: None,
) -> None:  # fmt: skip
    from coir.cli import importacao

    monkeypatch.setattr(sys.stdin, "isatty", lambda: True, raising=False)
    monkeypatch.setattr("builtins.input", lambda *_a: resposta)
    feito = importacao._coletar_b3(  # pyright: ignore[reportPrivateUsage]
        tmp_path, tmp_path / "coir.db", DIA, perguntar=True
    )
    assert (feito, bool(pedidos)) == (consulta, consulta)
    assert autorizacao_b3() is escolha


def test_terminal_sem_ninguem_nao_derruba_a_importacao(
    tmp_path: Path, pedidos: list[str], monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str], sem_resposta_b3: None,
) -> None:  # fmt: skip
    """No Windows, a entrada NUL se diz terminal e devolve fim de arquivo; e a configuração pode
    estar estragada na hora de gravar."""
    from coir.cli import importacao

    def fim(*_a: object) -> str:
        raise EOFError

    def perguntar() -> bool:
        return importacao._coletar_b3(  # pyright: ignore[reportPrivateUsage]
            tmp_path, tmp_path / "coir.db", DIA, antes=True, perguntar=True
        )

    monkeypatch.setattr(sys.stdin, "isatty", lambda: True, raising=False)
    monkeypatch.setattr("builtins.input", fim)
    assert not perguntar()
    assert "falta a sua autorização" in capsys.readouterr().out
    assert autorizacao_b3() is AutorizacaoB3.NAO_PERGUNTADO

    def estragada(_sim: bool) -> None:
        raise ConfiguracaoError("config.json ilegível")

    monkeypatch.setattr("builtins.input", lambda *_a: "s")
    monkeypatch.setattr("coir.config.salvar_autorizacao_b3", estragada)
    assert not perguntar()
    assert "não foi gravada" in capsys.readouterr().out
    assert pedidos == []


def test_retirar_entre_as_tentativas_do_mesmo_pedido(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    tentativas: list[int] = []

    def fora_do_ar(*_a: object, **_k: object) -> None:
        tentativas.append(1)
        salvar_autorizacao_b3(False)
        raise OSError("sem resposta")

    monkeypatch.setattr(b3, "baixar", BAIXAR)
    monkeypatch.setattr("urllib.request.urlopen", fora_do_ar)
    monkeypatch.setattr("time.sleep", lambda _s: None)
    with pytest.raises(SemAutorizacaoError):
        coleta_b3.coletar(tmp_path, tmp_path / "coir.db", DIA)
    assert len(tentativas) == 1


def test_lista_noutro_formato_nao_derruba_as_outras_fontes(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(b3, "empresas", lambda _obter: ["texto"])
    bolsa = BolsaFalsa()
    r = _coletar(tmp_path, bolsa)
    assert set(r.fontes) == {coleta_b3.EMPRESAS}
    assert any("GetListFunds" in u for u in bolsa.pedidos)


def test_escolha_persiste_e_na_duvida_nao_autoriza(sem_resposta_b3: None) -> None:
    assert autorizacao_b3() is AutorizacaoB3.NAO_PERGUNTADO
    salvar_autorizacao_b3(True)
    assert autorizacao_b3() is AutorizacaoB3.AUTORIZADO  # lida do arquivo, como ao reabrir
    salvar_autorizacao_b3(False)
    assert autorizacao_b3() is AutorizacaoB3.RECUSADO
    salvar_preferencia(CHAVE_AUTORIZACAO_B3, "talvez")
    assert autorizacao_b3() is AutorizacaoB3.NAO_PERGUNTADO
    arquivo = arquivo_config()
    assert arquivo is not None
    arquivo.write_text("{estragado", encoding="utf-8")
    assert autorizacao_b3() is AutorizacaoB3.NAO_PERGUNTADO


def test_retirar_no_meio_para_a_coleta(tmp_path: Path) -> None:
    class RetiraNoMeio(BolsaFalsa):
        def __call__(self, url: str) -> bytes:
            resposta = super().__call__(url)
            if "GetListedSupplementCompany" in url:
                salvar_autorizacao_b3(False)
            return resposta

    bolsa = RetiraNoMeio()
    with pytest.raises(SemAutorizacaoError, match="não autorizou"):
        _coletar(tmp_path, bolsa)
    assert "GetListedSupplementCompany" in bolsa.pedidos[-1]  # nada depois da retirada
    assert coleta_b3.situacao(tmp_path).data is None


def test_recusado_segue_com_os_dados_que_tem_e_importa_o_cadastro(
    tmp_path: Path, pedidos: list[str]
) -> None:
    _coletar(tmp_path, BolsaFalsa())
    salvar_autorizacao_b3(False)
    estado = Estado(tmp_path / "coir.db")
    estado.agora = lambda: datetime(2026, 12, 22, 9, 0)
    assert estado.situacao_b3() == "Dados da B3 de 19/10/2026"  # de quando são, como sempre
    assert estado.importar_cadastro_b3(CADASTRO).data == date(2026, 10, 16)
    assert pedidos == []


def test_o_que_a_pergunta_diz_que_vai_e_so_o_que_vai(tmp_path: Path) -> None:
    """O texto cita códigos, nome de pregão e o ano da nota; o resto dos pedidos é igual para todo
    mundo. Mudou aqui, muda ``coleta_b3.EXPLICACAO``."""
    bolsa = BolsaFalsa()
    _coletar(tmp_path, bolsa, anos_nomes=[2019])
    consultas = [_consulta(u) for u in bolsa.pedidos if "COTAHIST" not in u]
    codigos = {str(c[k]) for c in consultas for k in ("issuingCompany", "idCEM") if k in c}
    assert codigos <= {t[:4] for t in USUARIO} | {
        str(f["acronym"]) for f in bolsa.fundos if f["typeName"] == "ETF-RF"
    }
    assert {k for c in consultas for k in c} == {
        "language", "pageNumber", "pageSize", "typeFund",  # iguais para todo mundo
        "issuingCompany", "idCEM", "idFNET", "tradingName",  # códigos e nome de pregão
    }  # fmt: skip
    assert [u for u in bolsa.pedidos if "COTAHIST" in u] == [b3.B3_COTAHIST.format(ano=2019)]
    vai = dict(coleta_b3.EXPLICACAO)["O que vai para a B3"]
    for dito in ("códigos", "nome de pregão", "o ano dela", "endereço de internet", "COIR"):
        assert dito in vai
    assert b3.AGENTE.startswith("COIR")
