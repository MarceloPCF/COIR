"""Pacote de tabelas ou configuração estragados no disco: o programa abre do mesmo jeito e avisa
(ataques de 24/12/2026: um em cada cinco estragos impedia o COIR de abrir)."""

import json
import re
import shutil
from pathlib import Path

import pytest

from coir import arquivos, config, referencias
from coir.config import VAR_CONFIG
from coir.erros import ConfiguracaoError
from coir.servicos.estado import Estado


@pytest.fixture
def baixada(tmp_path: Path) -> Path:
    """Um pacote baixado mais novo que o da instalação."""
    pasta = tmp_path / referencias.PASTA_BAIXADA
    shutil.copytree(referencias.pasta_data(), pasta)
    pacote = pasta / referencias.PACOTE
    info = json.loads(pacote.read_text(encoding="utf-8")) | {"data": "2099-01-01"}
    pacote.write_text(json.dumps(info), encoding="utf-8")
    return pasta


@pytest.mark.parametrize("estrago", ["vazio", "metade", "falta"])
@pytest.mark.parametrize("nome", ["ativos.csv", "feriados.csv", "contratos_futuros.csv"])
def test_arquivo_danificado_vale_a_tabela_da_instalacao(
    tmp_path: Path, baixada: Path, nome: str, estrago: str
) -> None:
    """Com o selo, nem o arquivo vazio (que carregaria sem erro, sem dado nenhum) passa calado."""
    arquivos.selar(baixada)
    assert Estado(tmp_path / "coir.db").pasta_refs == baixada
    alvo = baixada / nome
    conteudo = alvo.read_bytes()
    if estrago == "falta":
        alvo.unlink()
    else:
        alvo.write_bytes(b"" if estrago == "vazio" else conteudo[: len(conteudo) // 2])
    estado = Estado(tmp_path / "coir.db")
    assert estado.pasta_refs == referencias.pasta_efetiva(None)
    assert estado.aviso_pacote is not None and "danificadas" in estado.aviso_pacote


def test_pacote_sem_selo_que_nao_carrega(tmp_path: Path, baixada: Path) -> None:
    """Baixado por versão anterior: sem somas para conferir, o erro ao ler decide."""
    assert Estado(tmp_path / "coir.db").aviso_pacote is None
    (baixada / "contratos_futuros.csv").write_bytes(b"\xff\xfe\0")
    referencias.limpar_caches()
    estado = Estado(tmp_path / "coir.db")
    assert estado.pasta_refs == referencias.pasta_efetiva(None) and estado.aviso_pacote


def test_configuracao_ilegivel_vale_a_copia(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Queda de energia deixa o arquivo com zeros: a pasta de dados escolhida não se perde."""
    arquivo = tmp_path / "config.json"
    ambiente = {VAR_CONFIG: str(arquivo)}
    config.salvar_dados_dir(tmp_path / "dados", ambiente)
    arquivo.write_bytes(b"\0" * 80)
    assert config.dados_escolhida(ambiente) == tmp_path / "dados"
    config.salvar_preferencia("tema", "escuro", ambiente)  # e a próxima gravação conserta
    assert json.loads(arquivo.read_text(encoding="utf-8"))["dados"] == str(tmp_path / "dados")
    arquivo.write_text("{", encoding="utf-8")
    arquivo.with_name("config.json.copia").write_text("[]", encoding="utf-8")
    with pytest.raises(ConfiguracaoError, match=re.escape("Apague esse arquivo")):
        config.dados_escolhida(ambiente)


def test_pasta_escolhida_que_sumiu(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """A unidade externa desconectada não pode virar "primeiro uso"."""
    monkeypatch.setenv(VAR_CONFIG, str(tmp_path / "config.json"))
    monkeypatch.delenv(config.VAR_DADOS, raising=False)
    pasta = tmp_path / "sumiu"
    config.salvar_dados_dir(pasta)
    assert "não foi encontrada" in (Estado(pasta / "coir.db").falha_ao_abrir() or "")
    pasta.mkdir()
    assert Estado(pasta / "coir.db").falha_ao_abrir() is None


def test_arquivo_estranho_na_pasta_nao_derruba_as_tabelas(tmp_path: Path, baixada: Path) -> None:
    """O Windows e o Dropbox criam arquivos próprios em qualquer pasta."""
    arquivos.selar(baixada)
    (baixada / "desktop.ini").write_text("[.ShellClassInfo]", encoding="utf-8")
    (baixada / "ativos (cópia em conflito).csv").write_text("x", encoding="utf-8")
    estado = Estado(tmp_path / "coir.db")
    assert estado.pasta_refs == baixada and estado.aviso_pacote is None
