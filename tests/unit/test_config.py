import logging
import shutil
import sys
from collections.abc import Iterator
from logging.handlers import RotatingFileHandler
from pathlib import Path

import pytest

from coir import auditoria
from coir.config import (
    ARQUIVO_REGISTRO,
    PASTA_PADRAO,
    VAR_DADOS,
    configurar_registro,
    dados_da_variavel,
    dados_dir,
    mesma_pasta,
)
from coir.erros import ConfiguracaoError


def test_variavel_de_ambiente_tem_precedencia(tmp_path: Path) -> None:
    assert dados_dir(ambiente={VAR_DADOS: str(tmp_path)}) == tmp_path


def test_sem_variavel_usa_pasta_padrao_na_home() -> None:
    assert dados_dir(ambiente={}) == Path.home() / PASTA_PADRAO


def test_variavel_vazia_usa_padrao() -> None:
    assert dados_dir(ambiente={VAR_DADOS: "  "}) == Path.home() / PASTA_PADRAO


def test_exigir_pasta_inexistente_falha_alto(tmp_path: Path) -> None:
    inexistente = tmp_path / "nao-existe"
    with pytest.raises(ConfiguracaoError, match=VAR_DADOS):
        dados_dir(exigir=True, ambiente={VAR_DADOS: str(inexistente)})


def test_exigir_pasta_existente(tmp_path: Path) -> None:
    assert dados_dir(exigir=True, ambiente={VAR_DADOS: str(tmp_path)}) == tmp_path


def test_le_os_environ_por_padrao(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv(VAR_DADOS, str(tmp_path))
    assert dados_dir() == tmp_path


def test_pasta_da_variavel(tmp_path: Path) -> None:
    assert dados_da_variavel({}) is None
    assert dados_da_variavel({VAR_DADOS: "  "}) is None
    assert dados_da_variavel({VAR_DADOS: f" {tmp_path} "}) == tmp_path
    assert dados_da_variavel({VAR_DADOS: "~/x"}) == Path.home() / "x"


def test_mesma_pasta_ignora_barra_no_fim_e_caminho_relativo(tmp_path: Path) -> None:
    dados = tmp_path / "Dados"
    dados.mkdir()
    assert mesma_pasta(Path(f"{dados}/"), dados)
    assert mesma_pasta(tmp_path / "outra" / ".." / "Dados", dados)
    assert not mesma_pasta(tmp_path / "outra", dados)


@pytest.mark.skipif(sys.platform != "win32", reason="só o Windows ignora maiúsculas")
def test_mesma_pasta_ignora_maiusculas_no_windows(tmp_path: Path) -> None:
    (tmp_path / "Dados").mkdir()
    assert mesma_pasta(tmp_path / "DADOS", tmp_path / "Dados")
    assert mesma_pasta(tmp_path / "AINDA-NAO-EXISTE", tmp_path / "ainda-nao-existe")


# ------------------------------------------------------------- registro ao trocar de pasta
def _coir_logs() -> list[logging.Handler]:
    return [h for h in logging.getLogger().handlers
            if str(getattr(h, "baseFilename", "")).endswith("coir.log")]  # fmt: skip


@pytest.fixture
def registro_limpo() -> Iterator[None]:
    """Os ``coir.log`` que o teste ligou saem do logger raiz e são fechados no fim."""
    antes = set(logging.getLogger().handlers)
    yield
    for h in _coir_logs():
        if h not in antes:
            logging.getLogger().removeHandler(h)
            h.close()


def _texto(arquivo: Path) -> str:
    return arquivo.read_text(encoding="utf-8") if arquivo.is_file() else ""


@pytest.mark.usefixtures("registro_limpo")
def test_trocar_de_pasta_grava_so_na_nova_e_solta_a_antiga(tmp_path: Path) -> None:
    """Depois da troca (assistente, faixa da abertura, Configurações), cada linha vai só para a
    pasta em uso; o ``coir.log`` e o ``auditoria.jsonl`` da anterior ficam fechados."""
    pasta_a, pasta_b = tmp_path / "A", tmp_path / "B"
    configurar_registro(pasta_a)
    configurar_registro(pasta_b)
    logging.getLogger("coir.teste").warning("linha depois da troca")
    for h in logging.getLogger().handlers:
        h.flush()
    auditoria.desligar()  # fecha o jsonl de B para ler

    assert "linha depois da troca" in _texto(pasta_b / ARQUIVO_REGISTRO)
    assert "linha depois da troca" not in _texto(pasta_a / ARQUIVO_REGISTRO)
    assert '"log.registro"' in _texto(pasta_b / auditoria.ARQUIVO)
    assert '"log.registro"' not in _texto(pasta_a / auditoria.ARQUIVO)
    assert len(_coir_logs()) == 1
    shutil.rmtree(pasta_a)  # no Windows falha se algum arquivo de A ainda estiver aberto


@pytest.mark.usefixtures("registro_limpo")
def test_configurar_de_novo_a_mesma_pasta_nao_duplica(tmp_path: Path) -> None:
    dados = tmp_path / "Dados"
    configurar_registro(dados)
    configurar_registro(dados)
    configurar_registro(tmp_path / "outra" / ".." / "Dados")  # a mesma, escrita de outro jeito
    assert len(_coir_logs()) == 1
    auditoria.desligar()
    assert _texto(dados / auditoria.ARQUIVO).count('"sessao.inicio"') == 1  # nem reabre


@pytest.mark.usefixtures("registro_limpo")
def test_trocar_de_pasta_nao_mexe_em_manipulador_de_terceiros(tmp_path: Path) -> None:
    """Um arquivo de log que outro componente pôs no logger raiz, mesmo chamado coir.log, fica."""
    alheio = RotatingFileHandler(tmp_path / "alheio" / "coir.log", delay=True)
    raiz = logging.getLogger()
    raiz.addHandler(alheio)
    try:
        configurar_registro(tmp_path / "A")
        configurar_registro(tmp_path / "B")
        assert alheio in raiz.handlers
    finally:
        raiz.removeHandler(alheio)
        alheio.close()
