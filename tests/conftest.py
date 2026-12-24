"""Configuração comum dos testes."""

from collections.abc import Iterator
from pathlib import Path

import pytest
from hypothesis import settings

from coir import auditoria, referencias
from coir.config import (
    CHAVE_AUTORIZACAO_B3,
    VAR_CONFIG,
    dados_dir,
    salvar_autorizacao_b3,
    salvar_preferencia,
)

# Testes de propriedade determinísticos (mesmos exemplos em toda execução e no CI). Sem prazo por
# exemplo: o tempo depende da carga da máquina (um SQLite criado por exemplo passava dos 200 ms
# num Windows ocupado) e faria o mesmo exemplo passar ou falhar conforme o momento.
settings.register_profile("coir", derandomize=True, print_blob=True, deadline=None)
settings.load_profile("coir")


@pytest.fixture(autouse=True)
def _config_isolada(
    tmp_path_factory: pytest.TempPathFactory, monkeypatch: pytest.MonkeyPatch
) -> None:
    """A configuração gravada pelo programa no %APPDATA% da máquina (pasta de dados, pasta das
    notas, tema) não vaza para os testes. A consulta à bolsa já vem autorizada; os testes da
    autorização começam de ``sem_resposta_b3``. Numa pasta à parte: ``tmp_path`` começa vazia."""
    monkeypatch.setenv(VAR_CONFIG, str(tmp_path_factory.mktemp("config") / "config.json"))
    salvar_autorizacao_b3(True)


@pytest.fixture
def sem_resposta_b3() -> None:
    """Quem nunca respondeu se o COIR pode consultar a bolsa (primeira vez)."""
    salvar_preferencia(CHAVE_AUTORIZACAO_B3, "")


@pytest.fixture(autouse=True)
def _registro_desligado() -> Iterator[None]:
    """O registro de auditoria que um teste ligou não fica ligado no próximo."""
    yield
    auditoria.desligar()


# tabelas da bolsa sintéticas, escritas à mão para os testes (as reais são coletadas no computador
# de cada usuário e nunca entram no repositório, ADR 0006)
B3_SINTETICA = Path(__file__).parent / "fixtures" / "b3_local"
# já na importação: módulos de teste carregam as tabelas no nível do módulo (REFS = carregar())
referencias.definir_fonte_b3("local", B3_SINTETICA)


@pytest.fixture(autouse=True)
def _fonte_b3_ligada(request: pytest.FixtureRequest, monkeypatch: pytest.MonkeyPatch,
                     ) -> Iterator[None]:  # fmt: skip
    """A fonte da bolsa (chave fontes.b3, estado do processo) lê as tabelas sintéticas, inclusive
    pelo Estado (que pede a pasta local da pasta de dados); o golden lê a coleta real de
    COIR_DADOS. O que um teste desligou volta ligado."""
    if request.node.get_closest_marker("golden"):  # inclusive o Estado de uma cópia do banco
        local = referencias.pasta_b3_local(dados_dir())
    else:
        local = B3_SINTETICA
    monkeypatch.setattr(referencias, "pasta_b3_local", lambda _dados: local)
    referencias.definir_fonte_b3("local", local)
    yield
    referencias.definir_fonte_b3("local", local)


@pytest.fixture(autouse=True)
def _sem_rede_da_bolsa(request: pytest.FixtureRequest, monkeypatch: pytest.MonkeyPatch) -> None:
    """Nenhum teste consulta a B3 de verdade: o Estado e quem usar o padrão recebem uma consulta
    que falha (o teste que precisa de resposta passa um ``obter`` simulado). Quem escapar disso
    (função guardada antes da troca) para no ``urlopen``, com um erro que ninguém trata."""
    from coir.coleta import b3

    def sem_rede(url: str, *_args: object, **_kw: object) -> bytes:
        raise b3.ColetaError(f"consulta à bolsa nos testes: {url[:60]}")

    monkeypatch.setattr(b3, "baixar", sem_rede)
    if request.node.get_closest_marker("golden"):  # a cobertura do mercado baixa o que falta
        return

    def rede_aberta(*_args: object, **_kw: object) -> None:
        raise AssertionError("teste tentou acessar a internet de verdade")

    monkeypatch.setattr("urllib.request.urlopen", rede_aberta)


def pytest_collection_modifyitems(config: pytest.Config, items: list[pytest.Item]) -> None:
    """Pula os testes ``golden`` quando a pasta de dados reais (COIR_DADOS) não existe."""
    if dados_dir().is_dir():
        return
    pular = pytest.mark.skip(reason="pasta de dados reais (COIR_DADOS) ausente")
    for item in items:
        if "golden" in item.keywords:
            item.add_marker(pular)
