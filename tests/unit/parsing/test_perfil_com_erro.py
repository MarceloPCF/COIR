"""Um perfil de corretora com erro não derruba os outros (coir/parsing/paginas.py).

Antes, um único YAML inválido impedia a leitura de qualquer nota ("Erro inesperado" na tela).
Agora o perfil ruim fica de fora, aparece no log e só a nota que ele deveria reconhecer recebe
o motivo, com o nome do arquivo.
"""

from collections.abc import Iterator
from pathlib import Path

import pytest

from coir.parsing import paginas
from coir.parsing.paginas import (
    CorretoraDesconhecida,
    carregar_perfis,
    classificar,
    perfis_com_erro,
)

PERFIS_DO_PROGRAMA = Path(paginas.__file__).parent / "profiles"


@pytest.fixture
def pasta_de_perfis(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> Iterator[Path]:
    pasta = tmp_path / "profiles"
    pasta.mkdir()
    (pasta / "bb.yaml").write_text(
        (PERFIS_DO_PROGRAMA / "bb.yaml").read_text(encoding="utf-8"), encoding="utf-8"
    )
    (pasta / "quebrado.yaml").write_text("corretora: SEM_OUTROS_CAMPOS\n", encoding="utf-8")
    monkeypatch.setattr(paginas.resources, "files", lambda _pacote: tmp_path)
    paginas._carregar.cache_clear()
    yield pasta
    paginas._carregar.cache_clear()


def test_perfil_valido_continua_carregado_com_um_arquivo_quebrado(
    pasta_de_perfis: Path,
) -> None:
    assert [p.corretora for p in carregar_perfis()] == ["BB"]
    assert perfis_com_erro() == ("quebrado.yaml",)


def test_nota_sem_perfil_valido_informa_o_arquivo_com_erro(pasta_de_perfis: Path) -> None:
    with pytest.raises(CorretoraDesconhecida) as aviso:
        classificar("texto qualquer, sem nome, CNPJ nem código de corretora conhecidos")
    assert "quebrado.yaml" in str(aviso.value)
    assert "corretora não identificada" in str(aviso.value)  # a mensagem original continua
    assert "Suporte" in str(aviso.value)


def test_sem_arquivo_com_erro_a_mensagem_e_a_de_corretora_desconhecida(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    pasta = tmp_path / "profiles"
    pasta.mkdir()
    (pasta / "bb.yaml").write_text(
        (PERFIS_DO_PROGRAMA / "bb.yaml").read_text(encoding="utf-8"), encoding="utf-8"
    )
    monkeypatch.setattr(paginas.resources, "files", lambda _pacote: tmp_path)
    paginas._carregar.cache_clear()
    try:
        with pytest.raises(CorretoraDesconhecida) as aviso:
            classificar("texto qualquer")
        assert "perfil com erro" not in str(aviso.value)
    finally:
        paginas._carregar.cache_clear()
