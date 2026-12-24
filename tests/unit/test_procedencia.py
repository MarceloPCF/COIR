"""Manifesto de procedência de data/: todo arquivo declarado, com categoria, licença e fonte."""

import csv
import shutil
from pathlib import Path

import pytest

from tools.procedencia import DATA, TABELAS_B3, ProcedenciaError, conferir, origens


def test_data_real_tem_procedencia_completa() -> None:
    entradas = conferir()
    assert {e.categoria for e in entradas.values()} == {"projeto", "curadoria", "norma", "cvm",
                                                        "bcb"}  # fmt: skip
    assert entradas["instituicoes_b3.csv"].categoria == "curadoria"  # "b3" só no nome
    assert entradas["selic_mensal.csv"].licenca == "ODbL-1.0"


def test_lista_das_tabelas_da_bolsa_e_uma_so() -> None:
    from coir.fontes.provedores import b3

    assert set(b3.ARQUIVOS) == TABELAS_B3 and len(TABELAS_B3) == 9
    assert "instituicoes_b3.csv" not in TABELAS_B3  # curadoria: só "b3" no nome


def test_nenhuma_tabela_da_bolsa_no_repositorio() -> None:
    """ADR 0006: as tabelas da bolsa são coletadas em cada computador; nenhuma fica no
    repositório (nem em data/ nem em outra pasta versionada, fora as sintéticas dos testes)."""
    import subprocess

    versionados = subprocess.run(["git", "ls-files"], capture_output=True, text=True, check=True,
                                 cwd=DATA.parent).stdout.splitlines()  # fmt: skip
    achados = [f for f in versionados if Path(f).name in TABELAS_B3
               and not f.startswith("tests/fixtures/b3_local/")]  # fmt: skip
    assert achados == []


def test_tabela_da_bolsa_em_data_falha(tmp_path: Path) -> None:
    pasta = _copia(tmp_path)
    (pasta / "ativos_b3.csv").write_text("nome_pregao,ticker\n", encoding="utf-8")
    with (pasta / "procedencia.csv").open("a", encoding="utf-8") as manifesto:
        manifesto.write("ativos_b3.csv,cvm,ODbL-1.0,disfarçada\n")
    with pytest.raises(ProcedenciaError, match="tabela da bolsa"):
        conferir(pasta)


def test_eventos_tem_so_origens_da_sua_fonte() -> None:
    assert set(origens(DATA, "eventos_cvm.csv", "cvm")) == {"cvm_fre", "cvm_ipe"}


def _copia(tmp_path: Path) -> Path:
    pasta = tmp_path / "data"
    shutil.copytree(DATA, pasta)
    return pasta


def test_arquivo_novo_sem_procedencia_falha(tmp_path: Path) -> None:
    pasta = _copia(tmp_path)
    (pasta / "novo.csv").write_text("a\n1\n", encoding="utf-8")
    with pytest.raises(ProcedenciaError, match=r"novo\.csv"):
        conferir(pasta)


def test_entrada_sem_arquivo_falha(tmp_path: Path) -> None:
    pasta = _copia(tmp_path)
    (pasta / "feriados.csv").unlink()
    with pytest.raises(ProcedenciaError, match=r"feriados\.csv"):
        conferir(pasta)


def test_categoria_desconhecida_falha(tmp_path: Path) -> None:
    pasta = _copia(tmp_path)
    manifesto = pasta / "procedencia.csv"
    texto = manifesto.read_text(encoding="utf-8")
    manifesto.write_text(texto.replace("selic_mensal.csv,bcb", "selic_mensal.csv,x"), "utf-8")
    with pytest.raises(ProcedenciaError, match="categoria"):
        conferir(pasta)


def test_origem_desconhecida_falha(tmp_path: Path) -> None:
    pasta = _copia(tmp_path)
    eventos = pasta / "eventos_cvm.csv"
    with eventos.open(encoding="utf-8", newline="") as f:
        linhas = list(csv.DictReader(f))
    linhas[0]["origem"] = "cvm_fre+b3"  # linha da bolsa no arquivo da CVM
    with eventos.open("w", encoding="utf-8", newline="") as f:
        escritor = csv.DictWriter(f, fieldnames=list(linhas[0]))
        escritor.writeheader()
        escritor.writerows(linhas)
    with pytest.raises(ProcedenciaError, match="origem desconhecida"):
        conferir(pasta)


def test_zip_do_programa_recusa_tabela_da_bolsa(tmp_path: Path) -> None:
    """ADR 0006: nenhuma tabela da bolsa no pacote do programa (nem dentro do _internal/data)."""
    from tools.empacotar import montar_zip

    pasta = tmp_path / "COIR" / "_internal" / "data"
    pasta.mkdir(parents=True)
    (pasta / "nomes_pregao_b3.csv").write_text("nome_pregao,ticker,desde,ate,tipo\n", "utf-8")
    with pytest.raises(SystemExit, match="nomes_pregao_b3"):
        montar_zip(tmp_path / "COIR", "9.9.9", tmp_path / "dist")
    assert not (tmp_path / "dist").exists()
