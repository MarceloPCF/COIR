"""Conferência do pacote ao abrir o COIR (empacotamento/verificar_pacote.py): o manifesto gerado
pelo empacotador acusa arquivo faltando, binário trocado e tamanho diferente, e não bloqueia um
pacote sem manifesto."""

import ast
from pathlib import Path

import pytest

from empacotamento import verificar_pacote as vp

RAIZ = Path(__file__).resolve().parents[2]


@pytest.fixture
def interna(tmp_path: Path) -> Path:
    pasta = tmp_path / "_internal"
    (pasta / "sqlalchemy" / "util").mkdir(parents=True)
    (pasta / "sqlalchemy" / "util" / "_collections_cy.cp313-win_amd64.pyd").write_bytes(b"BIN1")
    (pasta / "base.dll").write_bytes(b"DLL-original")
    (pasta / "dados.txt").write_text("texto", encoding="utf-8")
    vp.gerar_manifesto(pasta, "3.1.8")
    return pasta


def test_pacote_integro_nao_tem_problema(interna: Path) -> None:
    assert vp.conferir(interna) == []


def test_manifesto_nao_se_lista_a_si_mesmo(interna: Path) -> None:
    dados = vp.json.loads((interna / vp.NOME_MANIFESTO).read_text(encoding="utf-8"))
    assert vp.NOME_MANIFESTO not in dados["arquivos"]
    assert dados["versao"] == "3.1.8"


def test_arquivo_faltando_e_nomeado(interna: Path) -> None:
    arquivo = interna / "sqlalchemy" / "util" / "_collections_cy.cp313-win_amd64.pyd"
    arquivo.unlink()
    problemas = vp.conferir(interna)
    assert len(problemas) == 1
    assert "_collections_cy" in problemas[0] and "faltando" in problemas[0]


def test_binario_trocado_de_mesmo_tamanho_e_detectado_pelo_hash(interna: Path) -> None:
    (interna / "base.dll").write_bytes(b"DLL-originaX")  # mesmo tamanho (12 bytes), outro conteúdo
    problemas = vp.conferir(interna)
    assert problemas == ["base.dll: conteúdo diferente do pacote original"]


def test_texto_com_tamanho_diferente_e_detectado(interna: Path) -> None:
    (interna / "dados.txt").write_text("texto mudado", encoding="utf-8")
    assert vp.conferir(interna) == ["dados.txt: tamanho diferente do pacote original"]


def test_pacote_sem_manifesto_nao_e_bloqueado(tmp_path: Path) -> None:
    (tmp_path / "_internal").mkdir()
    assert vp.conferir(tmp_path / "_internal") == []


def test_manifesto_ilegivel_vira_problema(interna: Path) -> None:
    (interna / vp.NOME_MANIFESTO).write_text("não é json", encoding="utf-8")
    [problema] = vp.conferir(interna)
    assert vp.NOME_MANIFESTO in problema and "ilegível" in problema


def test_entrada_malformada_no_manifesto_vira_manifesto_ilegivel(interna: Path) -> None:
    (interna / vp.NOME_MANIFESTO).write_text(
        '{"versao": "x", "arquivos": {"a.dll": {"crc32": "00"}}}', encoding="utf-8"
    )
    [problema] = vp.conferir(interna)
    assert "ilegível" in problema


def test_arquivo_travado_e_nomeado_sem_derrubar_a_conferencia(
    interna: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    def travado(_caminho: Path) -> str:
        raise PermissionError("em uso por outro processo")

    monkeypatch.setattr(vp, "_crc32", travado)
    problemas = vp.conferir(interna)
    assert "base.dll: não foi possível ler" in problemas


def test_mensagem_lista_os_arquivos_e_diz_o_que_fazer() -> None:
    texto = vp.mensagem(["a.pyd: faltando"] * 12)
    assert "a.pyd: faltando" in texto
    assert "e mais 2" in texto
    assert "baixe" in texto.lower() and "SHA256" in texto


def test_fora_do_pacote_congelado_nao_faz_nada(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.delattr(vp.sys, "frozen", raising=False)
    vp.verificar_e_avisar(janela=False)  # não levanta, não lê nada


@pytest.mark.parametrize("launcher", ["coir_janela.py", "coir_cli.py"])
def test_launcher_confere_antes_de_importar_o_coir(launcher: str) -> None:
    """A conferência vem antes de qualquer import do COIR: uma falha de módulo do COIR aconteceria
    antes de qualquer aviso (foi o caso do erro "No module named ..."). E vem depois do
    freeze_support, para os processos filhos (janela, leitura em paralelo) não a refazerem."""
    fonte = (RAIZ / "empacotamento" / launcher).read_text(encoding="utf-8")
    arvore = ast.parse(fonte)
    importa_verificador = [
        n.lineno for n in ast.walk(arvore)
        if isinstance(n, ast.Import) and any(a.name == "verificar_pacote" for a in n.names)
    ]  # fmt: skip
    importa_coir = [
        n.lineno for n in ast.walk(arvore)
        if isinstance(n, ast.ImportFrom) and (n.module or "").startswith("coir")
    ]  # fmt: skip
    chamada = fonte.index("verificar_pacote.verificar_e_avisar(")
    assert importa_verificador and importa_coir
    assert max(importa_verificador) < min(importa_coir)
    assert fonte.index("multiprocessing.freeze_support()") < chamada < fonte.index("from coir")
