"""Aviso de versão nova do programa (F9): só avisa, a partir do último release do GitHub, e leva
ao site do COIR (novidades da versão e manual de como atualizar), não à página do release."""

import json

import pytest

from coir.erros import AtualizacaoError
from coir.servicos import versao

PAGINA = "https://github.com/MarceloPCF/COIR/releases/tag/v3.0.1"


def _github(resposta: object) -> versao.Baixar:
    def obter(url: str) -> bytes:
        assert url == versao.ULTIMO
        return json.dumps(resposta).encode()

    return obter


@pytest.mark.parametrize(
    ("instalada", "publicada", "avisa"),
    [
        ("3.0.0", "v3.0.1", True),
        ("3.0.0", "v3.1.0", True),
        ("3.0.0.dev0", "v3.0.0", True),  # a de desenvolvimento é anterior ao lançamento
        ("3.0.0", "v3.0.0", False),
        ("3.1.0", "v3.0.9", False),
        ("3.0.0", "v2.2.0", False),  # o último release ainda é o da v2
    ],
)
def test_avisa_so_versao_mais_nova(instalada: str, publicada: str, avisa: bool) -> None:
    nova = versao.nova(instalada, _github({"tag_name": publicada, "html_url": PAGINA}))
    assert (nova is not None) is avisa
    if nova is not None:
        assert nova.versao == publicada[1:]
        assert nova.novidades == f"https://coir.com.br/novidades.html#v{publicada[1:]}"
        assert nova.como_atualizar == "https://coir.com.br/docs/manual/atualizacao.html"


def test_aviso_leva_ao_site_e_nao_ao_github() -> None:
    nova = versao.nova("3.0.0", _github({"tag_name": "v3.1.7", "html_url": PAGINA}))
    assert nova is not None
    for link in (nova.novidades, nova.como_atualizar):
        assert link.startswith("https://coir.com.br/") and "github" not in link


def test_versao_com_sufixo_vai_ao_topo_das_novidades() -> None:
    """Só a versão lançada (X.Y.Z) tem seção nas novidades; a outra abre a página no topo."""
    nova = versao.nova("3.0.0", _github({"tag_name": "v3.1.7-correcao", "html_url": PAGINA}))
    assert nova is not None and nova.novidades == "https://coir.com.br/novidades.html"


@pytest.mark.parametrize(
    "resposta",
    [
        {"tag_name": "v9.0.0", "html_url": PAGINA, "draft": True},
        {"tag_name": "v9.0.0", "html_url": PAGINA, "prerelease": True},
        {"tag_name": "referencias-2099.01.01", "html_url": PAGINA},
        {"tag_name": "v9.0.0", "html_url": "https://exemplo.com/falso"},  # link fora do repositório
        [],
    ],
)
def test_resposta_estranha_nao_avisa(resposta: object) -> None:
    assert versao.nova("3.0.0", _github(resposta)) is None


def test_resposta_que_nao_e_json_falha_alto() -> None:
    with pytest.raises(AtualizacaoError):
        versao.nova("3.0.0", lambda _url: b"<html>")
