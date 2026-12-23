"""Cópia das tabelas da bolsa na pasta de dados ao abrir (``b3_local/semente``): a versão seguinte
parte dela, por isso os nomes, o rótulo e a pasta sempre inteira são um contrato."""

import json
import shutil
from datetime import datetime
from pathlib import Path

import pytest

from coir import referencias
from coir.db.sessao import NOME_BANCO
from coir.fontes.provedores import b3
from coir.servicos import atualizacao
from coir.servicos.estado import Estado

AGORA = datetime(2026, 12, 23, 12, 0, 0)
NOVE = {
    "ativos_b3.csv", "emissores_b3.csv", "eventos_b3.csv", "instrumentos_b3.csv",
    "nomes_pregao_b3.csv", "opcoes_raiz_b3.csv", "proventos_b3.csv", "proventos_historico_b3.csv",
    "tipos_ativo_b3.csv",
}  # fmt: skip


def _pacote(pasta: Path, data: str = "2026-11-11", marca: str = "a") -> Path:
    pasta.mkdir(parents=True, exist_ok=True)
    for nome in NOVE:
        (pasta / nome).write_bytes(f"coluna\r\n{marca} {nome} ção\n".encode())
    (pasta / "pacote.json").write_text(json.dumps({"formato": 3, "data": data}), encoding="utf-8")
    return pasta


def _conteudo(pasta: Path) -> dict[str, bytes]:
    return {p.name: p.read_bytes() for p in pasta.iterdir()}


def _tabelas(pasta: Path) -> dict[str, bytes]:
    return {n: (pasta / n).read_bytes() for n in NOVE}


def _rotulo(dados: Path) -> str:
    return (dados / "b3_local" / "semente.txt").read_text(encoding="utf-8")


def test_abrir_o_app_copia_as_tabelas_em_uso_e_a_segunda_abertura_nao_regrava(
    tmp_path: Path,
) -> None:
    dados = tmp_path / "dados"
    estado = Estado(dados / NOME_BANCO)
    estado.preparar(AGORA)
    semente = dados / "b3_local" / "semente"
    assert _conteudo(semente) == _tabelas(estado.pasta_refs)
    assert set(_conteudo(semente)) == NOVE
    info = referencias.info_pacote(estado.pasta_refs)
    assert info is not None and _rotulo(dados) == f"pacote de {info[1]:%d/%m/%Y}"
    assert {p.name for p in (dados / "b3_local").iterdir()} == {"semente", "semente.txt"}

    (semente / "ativos_b3.csv").write_text("marca", encoding="utf-8")  # sumiria se regravasse
    Estado(dados / NOME_BANCO).preparar(AGORA)
    assert (semente / "ativos_b3.csv").read_text(encoding="utf-8") == "marca"


def test_pacote_mais_novo_troca_e_mais_antigo_nao(tmp_path: Path) -> None:
    dados = tmp_path / "dados"
    velho = _pacote(tmp_path / "velho", "2026-11-11", "velho")
    novo = _pacote(tmp_path / "novo", "2026-12-01", "novo")  # mês maior, dia menor
    assert atualizacao.guardar_tabelas_b3(dados, velho)
    assert atualizacao.guardar_tabelas_b3(dados, novo)
    assert _conteudo(dados / "b3_local" / "semente") == _tabelas(novo)
    assert _rotulo(dados) == "pacote de 01/12/2026"
    assert not atualizacao.guardar_tabelas_b3(dados, velho)
    assert not atualizacao.guardar_tabelas_b3(dados, novo)
    assert _conteudo(dados / "b3_local" / "semente") == _tabelas(novo)


@pytest.mark.parametrize("rotulo", [None, "outro texto", "pacote de 99/99/2026"])
def test_copia_sem_data_legivel_e_refeita(tmp_path: Path, rotulo: str | None) -> None:
    dados, origem = tmp_path / "dados", _pacote(tmp_path / "origem")
    base = dados / "b3_local"
    (base / "semente").mkdir(parents=True)
    if rotulo is not None:
        (base / "semente.txt").write_text(rotulo, encoding="utf-8")
    assert atualizacao.guardar_tabelas_b3(dados, origem)
    assert _conteudo(base / "semente") == _tabelas(origem)
    assert _rotulo(dados) == "pacote de 11/11/2026"


def test_nao_mexe_na_pasta_de_uma_versao_mais_nova(tmp_path: Path) -> None:
    dados = tmp_path / "dados"
    (dados / "b3_local" / "atual").mkdir(parents=True)
    assert not atualizacao.guardar_tabelas_b3(dados, _pacote(tmp_path / "origem"))
    assert [p.name for p in (dados / "b3_local").iterdir()] == ["atual"]


@pytest.mark.parametrize("falta", sorted(NOVE | {"pacote.json"}))
def test_faltando_um_arquivo_nao_copia_nada(tmp_path: Path, falta: str) -> None:
    origem = _pacote(tmp_path / "origem")
    (origem / falta).unlink()
    assert not atualizacao.guardar_tabelas_b3(tmp_path / "dados", origem)
    assert not (tmp_path / "dados").exists()


def test_tabela_so_com_cabecalho_nao_substitui_a_copia_boa(tmp_path: Path) -> None:
    dados = tmp_path / "dados"
    bom = _pacote(tmp_path / "bom", "2026-11-11", "bom")
    vazio = _pacote(tmp_path / "vazio", "2026-12-01", "vazio")
    (vazio / "eventos_b3.csv").write_bytes(b"coluna\r\n")
    assert atualizacao.guardar_tabelas_b3(dados, bom)
    assert not atualizacao.guardar_tabelas_b3(dados, vazio)
    assert _conteudo(dados / "b3_local" / "semente") == _tabelas(bom)


def test_com_a_fonte_da_bolsa_desligada_nao_copia(tmp_path: Path) -> None:
    origem = _pacote(tmp_path / "origem")
    b3.ligar(False)
    try:
        assert not atualizacao.guardar_tabelas_b3(tmp_path / "dados", origem)
    finally:
        b3.ligar(True)
    assert not (tmp_path / "dados").exists()


def test_copia_interrompida_nao_deixa_a_pasta_pela_metade(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    dados = tmp_path / "dados"
    velho = _pacote(tmp_path / "velho", "2026-11-11", "velho")
    novo = _pacote(tmp_path / "novo", "2026-12-01", "novo")
    semente = dados / "b3_local" / "semente"
    assert atualizacao.guardar_tabelas_b3(dados, velho)
    copiar, feitas = shutil.copyfile, list[Path]()

    def disco_cheio(origem: Path, destino: Path) -> object:
        feitas.append(destino)
        if len(feitas) == 5:
            raise OSError("disco cheio")
        return copiar(origem, destino)

    with monkeypatch.context() as m:
        m.setattr(atualizacao.shutil, "copyfile", disco_cheio)
        with pytest.raises(OSError, match="disco cheio"):
            atualizacao.guardar_tabelas_b3(dados, novo)
    assert _conteudo(semente) == _tabelas(velho) and _rotulo(dados) == "pacote de 11/11/2026"

    renomear = Path.rename

    def em_uso(self: Path, destino: Path) -> Path:
        if self.name == "semente.tmp":
            raise PermissionError("em uso")
        return renomear(self, destino)

    with monkeypatch.context() as m:
        m.setattr(Path, "rename", em_uso)
        with pytest.raises(PermissionError):
            atualizacao.guardar_tabelas_b3(dados, novo)
    assert _conteudo(semente) == _tabelas(velho)  # a anterior volta inteira

    assert atualizacao.guardar_tabelas_b3(dados, novo)  # a próxima abertura limpa e refaz
    assert _conteudo(semente) == _tabelas(novo) and _rotulo(dados) == "pacote de 01/12/2026"
    assert {p.name for p in (dados / "b3_local").iterdir()} == {"semente", "semente.txt"}


def test_queda_no_meio_da_troca_recupera_a_copia_anterior(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """O processo morreu entre as duas renomeações (sem ``semente``) e a cópia seguinte falha."""
    base = tmp_path / "dados" / "b3_local"
    velho = _pacote(tmp_path / "velho", "2026-11-11", "velho")
    novo = _pacote(tmp_path / "novo", "2026-12-01", "novo")
    assert atualizacao.guardar_tabelas_b3(tmp_path / "dados", velho)
    (base / "semente").rename(base / "semente.velha")
    (base / "semente.txt").unlink()
    (base / "semente.tmp").mkdir()

    def disco_cheio(*_: object) -> None:
        raise OSError("disco cheio")

    with monkeypatch.context() as m:
        m.setattr(atualizacao.shutil, "copyfile", disco_cheio)
        with pytest.raises(OSError, match="disco cheio"):
            atualizacao.guardar_tabelas_b3(tmp_path / "dados", novo)
    assert _conteudo(base / "semente") == _tabelas(velho)
    assert atualizacao.guardar_tabelas_b3(tmp_path / "dados", novo)
    assert _conteudo(base / "semente") == _tabelas(novo)


def test_erro_de_disco_so_vai_para_o_log_e_o_app_abre(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, caplog: pytest.LogCaptureFixture
) -> None:
    def falha(*_: object) -> bool:
        raise PermissionError("sem permissão")

    monkeypatch.setattr(atualizacao, "guardar_tabelas_b3", falha)
    estado = Estado(tmp_path / NOME_BANCO)
    estado.preparar(AGORA)
    assert estado.existe and estado.aviso_tabelas is None
    assert "tabelas da bolsa não copiadas" in caplog.text


def test_tabelas_passadas_pelo_teste_nao_sao_copiadas(tmp_path: Path) -> None:
    estado = Estado(tmp_path / NOME_BANCO, refs=referencias.carregar())
    estado.preparar(AGORA)
    assert not (tmp_path / "b3_local").exists()
