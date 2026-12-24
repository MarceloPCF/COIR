"""Histórico antigo da bolsa trazido de uma versão anterior (pasta ou zip) e o que está em dia.

Tabelas sintéticas (``tests/fixtures/b3_local``); os casos mexem só em linhas inventadas aqui.
"""

import csv
import io
import shutil
import zipfile
from datetime import date, datetime
from pathlib import Path

import pytest

from coir.coleta.local import (
    ARQUIVOS,
    ATIVOS,
    COLUNAS,
    EVENTOS,
    HISTORICO,
    NOMES,
    PROVENTOS,
    linhas_de,
)
from coir.servicos import coleta_b3, em_dia, historico_b3
from coir.servicos.coleta_b3 import ColetaB3Error, Situacao
from coir.servicos.historico_b3 import HistoricoB3Error, procurar
from tests.conftest import B3_SINTETICA
from tests.unit.test_coleta_b3 import BolsaFalsa, _coletar

HOJE = date(2026, 12, 23)
PACOTE = '{"formato": 3, "data": "2026-11-11"}'


def _linhas(pasta: Path, nome: str) -> list[dict[str, str]]:
    return [dict(r) for r in linhas_de((pasta / nome).read_text(encoding="utf-8"))]


def _gravar(pasta: Path, nome: str, linhas: list[dict[str, str]]) -> None:
    saida = io.StringIO()
    escritor = csv.DictWriter(saida, COLUNAS[nome], lineterminator="\n")
    escritor.writeheader()
    escritor.writerows(linhas)
    (pasta / nome).write_text(saida.getvalue(), encoding="utf-8", newline="")


def _evento(data_com: str, fator: str = "100", tipo: str = "DESDOBRAMENTO") -> dict[str, str]:
    return {**dict.fromkeys(COLUNAS[EVENTOS], ""), "emissor": "ITSA", "isin": "BRITSAACNPR7",
            "tipo": tipo, "fator": fator, "data_com": data_com, "aprovado_em": data_com,
            "isin_emitido": "BRITSAACNPR7", "origem": "b3"}  # fmt: skip


def tabelas_antigas(pasta: Path) -> Path:
    """As tabelas sintéticas mais um evento e um provento que "a bolsa não lista mais"."""
    pasta.mkdir(parents=True)
    for nome in ARQUIVOS:
        shutil.copy2(B3_SINTETICA / nome, pasta / nome)
    _gravar(pasta, EVENTOS, [_evento("2001-05-10")])
    _gravar(pasta, PROVENTOS, [
        {**dict.fromkeys(COLUNAS[PROVENTOS], ""), "emissor": "ITSA", "isin": "BRITSAACNPR7",
         "tipo": "DIVIDENDO", "valor": "0.5", "aprovado_em": "2001-03-01",
         "data_com": "2001-03-05"}
    ])  # fmt: skip
    _gravar(pasta, HISTORICO, [
        {"emissor": "ITSA", "classe": "PN", "tipo": "JRS CAP PROPRIO", "valor": "0.1",
         "aprovado_em": "2016-03-01", "data_com": "2016-03-05"}
    ])  # fmt: skip
    (pasta / "pacote.json").write_text(PACOTE, encoding="utf-8")
    return pasta


def _antiga_da_coleta(tmp: Path) -> Path:
    """A mesma tabela antiga com os nomes vigentes que a bolsa simulada devolve: a coleta seguinte
    não pode parecer uma lista cortada."""
    _coletar(tmp / "outro", BolsaFalsa())
    pasta = tabelas_antigas(tmp / "velho")
    shutil.copy2(tmp / "outro" / "b3_local" / "atual" / ATIVOS, pasta / ATIVOS)
    return pasta


def zip_antigo(destino: Path, pasta: Path, dentro: str = "COIR/_internal/data") -> Path:
    with zipfile.ZipFile(destino, "w", zipfile.ZIP_DEFLATED) as z:
        for arquivo in pasta.iterdir():
            z.write(arquivo, f"{dentro}/{arquivo.name}")
        z.writestr("COIR/COIR.exe", b"MZ")
    return destino


# ----------------------------------------------------------------------------- achar as tabelas
@pytest.mark.parametrize(
    "lugar", [".", "data", "_internal/data", "COIR/_internal/data", "referencias/atual"]
)
def test_acha_as_tabelas_na_pasta_do_programa_na_data_ou_na_de_dados(
    tmp_path: Path, lugar: str
) -> None:
    tabelas_antigas(tmp_path / "velho" / lugar if lugar != "." else tmp_path / "velho")
    achado = procurar(tmp_path / "velho")
    assert achado.data == date(2026, 11, 11)
    assert achado.rotulo == "pacote de 11/11/2026"
    assert (achado.eventos, achado.proventos) == (1, 2)


def test_acha_no_zip_sem_extrair_nada(tmp_path: Path) -> None:
    pasta = tabelas_antigas(tmp_path / "origem")
    arquivo = zip_antigo(tmp_path / "coir.zip", pasta)
    antes = sorted(tmp_path.rglob("*"))
    assert procurar(arquivo) == procurar(pasta)
    assert sorted(tmp_path.rglob("*")) == antes


def test_a_copia_da_3_1_9_tem_a_data_no_rotulo(tmp_path: Path) -> None:
    pasta = tabelas_antigas(tmp_path / "dados" / "b3_local" / "semente")
    (pasta / "pacote.json").unlink()
    (pasta.parent / "semente.txt").write_text("pacote de 12/11/2026", encoding="utf-8")
    assert procurar(tmp_path / "dados").data == date(2026, 11, 12)


def test_com_dois_lugares_vale_o_mais_novo(tmp_path: Path) -> None:
    tabelas_antigas(tmp_path / "x" / "data")
    nova = tabelas_antigas(tmp_path / "x" / "referencias" / "atual")
    (nova / "pacote.json").write_text('{"formato": 3, "data": "2026-12-01"}', encoding="utf-8")
    assert procurar(tmp_path / "x").data == date(2026, 12, 1)


def test_evento_dos_documentos_da_cvm_nao_entra_nas_tabelas_da_bolsa(tmp_path: Path) -> None:
    """Até a 3.1.2 eles vinham na mesma tabela; hoje são do pacote público."""
    pasta = tabelas_antigas(tmp_path / "velho")
    eventos = _linhas(pasta, EVENTOS)
    _gravar(pasta, EVENTOS, [*eventos, {**eventos[0], "data_com": "2002-01-02",
                                        "origem": "cvm_fre"}])  # fmt: skip
    assert procurar(pasta).eventos == len(eventos)


def test_pasta_ou_zip_que_nao_serve_diz_por_que(tmp_path: Path) -> None:
    vazia = tmp_path / "vazia"
    vazia.mkdir()
    with pytest.raises(HistoricoB3Error, match="não há tabelas da B3"):
        procurar(vazia)
    with pytest.raises(HistoricoB3Error, match="não encontrei"):
        procurar(tmp_path / "sumiu")
    ruim = tmp_path / "ruim.zip"
    ruim.write_bytes(b"isto nao e um zip")
    with pytest.raises(HistoricoB3Error, match=r"não foi possível ler ruim\.zip"):
        procurar(ruim)
    outra = tabelas_antigas(tmp_path / "outra")
    (outra / EVENTOS).write_text("emissor,isin\nX,Y\n", encoding="utf-8")
    with pytest.raises(HistoricoB3Error, match="colunas de outra versão"):
        procurar(outra)
    (outra / EVENTOS).write_bytes(b"\xff\xfe\x00")
    with pytest.raises(HistoricoB3Error, match="danificado"):
        procurar(zip_antigo(tmp_path / "danificado.zip", outra))
    sem = tabelas_antigas(tmp_path / "sem")
    _gravar(sem, EVENTOS, [])
    with pytest.raises(HistoricoB3Error, match="sem nenhuma linha"):
        procurar(sem)


def test_tabelas_enormes_sao_recusadas_antes_de_ler(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    pasta = tabelas_antigas(tmp_path / "velho")
    monkeypatch.setattr(historico_b3, "LIMITE", 100)
    for origem in (pasta, zip_antigo(tmp_path / "grande.zip", pasta)):
        with pytest.raises(HistoricoB3Error, match="grandes demais"):
            procurar(origem)


# ------------------------------------------------------------------------------------- trazer
def test_trazer_sem_nada_em_uso_poe_as_tabelas_em_uso_sem_contar_como_coleta(
    tmp_path: Path,
) -> None:
    achado = procurar(tabelas_antigas(tmp_path / "velho"))
    dados = tmp_path / "dados"
    trazidas = coleta_b3.trazer(dados, achado.tabelas, achado.rotulo)
    assert trazidas.eventos == achado.eventos and trazidas.divergentes == 0
    s = coleta_b3.situacao(dados)
    assert (s.data, s.semente) == (None, "pacote de 11/11/2026")
    assert s.data_semente == date(2026, 11, 11)


def test_trazer_so_acrescenta_mantem_a_coleta_e_voltar_desfaz(tmp_path: Path) -> None:
    achado = procurar(_antiga_da_coleta(tmp_path))
    dados = tmp_path / "dados"
    _coletar(dados, BolsaFalsa())
    atual = dados / "b3_local" / "atual"
    antes = {n: _linhas(atual, n) for n in ARQUIVOS}
    s_antes = coleta_b3.situacao(dados)
    trazidas = coleta_b3.trazer(dados, achado.tabelas, achado.rotulo)
    assert trazidas.eventos > 0
    eventos = _linhas(atual, EVENTOS)
    assert all(e in eventos for e in antes[EVENTOS])  # nada do que estava em uso saiu nem mudou
    assert "2001-05-10" in {e["data_com"] for e in eventos}
    assert {n["nome_pregao"] for n in antes[NOMES]} <= {
        n["nome_pregao"] for n in _linhas(atual, NOMES)
    }
    s = coleta_b3.situacao(dados)
    assert (s.data, s.emissores, s.falhas) == (s_antes.data, s_antes.emissores, s_antes.falhas)
    assert s.semente == "pacote de 11/11/2026"
    # de novo não acrescenta nada
    assert coleta_b3.trazer(dados, achado.tabelas, achado.rotulo).eventos == 0
    coleta_b3.voltar(dados)
    coleta_b3.voltar(dados)
    assert "2001-05-10" in {e["data_com"] for e in _linhas(atual, EVENTOS)}


def test_evento_antigo_que_a_bolsa_corrigiu_fica_de_fora_sem_dobrar_a_posicao(
    tmp_path: Path,
) -> None:
    """Em uso, a bolsa já corrigiu o fator de um e a data de outro; o terceiro ela não lista mais.
    Dois eventos no mesmo dia que a tabela antiga já conhecia juntos continuam os dois."""
    antiga = tabelas_antigas(tmp_path / "velho")
    _gravar(antiga, EVENTOS, [
        _evento("2010-04-01", "10"), _evento("2012-04-01", "50"), _evento("2001-05-10"),
        _evento("2015-06-01", "20"), _evento("2015-06-01", "5", "BONIFICACAO"),
    ])  # fmt: skip
    em_uso = tabelas_antigas(tmp_path / "em-uso")
    _gravar(em_uso, EVENTOS, [
        _evento("2010-04-01", "12"), _evento("2012-04-10", "50"), _evento("2015-06-01", "20"),
    ])  # fmt: skip
    dados = tmp_path / "dados"
    coleta_b3.trazer(dados, procurar(em_uso).tabelas, "em uso")
    trazidas = coleta_b3.trazer(dados, procurar(antiga).tabelas, "velho")
    eventos = _linhas(dados / "b3_local" / "atual", EVENTOS)
    assert [(e["data_com"], e["fator"]) for e in eventos] == [
        ("2001-05-10", "100"), ("2010-04-01", "12"), ("2012-04-10", "50"), ("2015-06-01", "5"),
        ("2015-06-01", "20"),
    ]  # fmt: skip
    assert (trazidas.eventos, trazidas.divergentes) == (2, 2)


def test_o_historico_continua_depois_da_coleta_e_de_refazer(tmp_path: Path) -> None:
    achado = procurar(_antiga_da_coleta(tmp_path))
    dados = tmp_path / "dados"
    _coletar(dados, BolsaFalsa())
    coleta_b3.trazer(dados, achado.tabelas, achado.rotulo)
    atual = dados / "b3_local" / "atual"
    _coletar(dados, BolsaFalsa(), datetime(2026, 11, 20, 10))
    assert "2001-05-10" in {e["data_com"] for e in _linhas(atual, EVENTOS)}
    assert coleta_b3.situacao(dados).semente == "pacote de 11/11/2026"
    coleta_b3.refazer(dados, date(2026, 11, 20))
    assert "2001-05-10" in {e["data_com"] for e in _linhas(atual, EVENTOS)}


def test_tabela_ruim_nao_mexe_no_que_esta_em_uso(tmp_path: Path) -> None:
    achado = procurar(tabelas_antigas(tmp_path / "velho"))
    dados = tmp_path / "dados"
    _coletar(dados, BolsaFalsa())
    base = dados / "b3_local"
    antes = {n: (base / "atual" / n).read_bytes() for n in ARQUIVOS}
    ruins = {**achado.tabelas, EVENTOS: "emissor,isin\nX,Y\n"}
    with pytest.raises(ColetaB3Error, match="não servem"):
        coleta_b3.trazer(dados, ruins, "x")
    assert {n: (base / "atual" / n).read_bytes() for n in ARQUIVOS} == antes
    assert coleta_b3.situacao(dados).semente == ""


def test_as_tabelas_guardadas_pela_3_1_9_entram_em_uso_ao_abrir(tmp_path: Path) -> None:
    shutil.copytree(B3_SINTETICA, tmp_path / "b3_local" / "semente")
    (tmp_path / "b3_local" / "semente.txt").write_text("pacote de 11/11/2026", encoding="utf-8")
    assert coleta_b3.usar_semente(tmp_path)
    assert coleta_b3.situacao(tmp_path).semente == "pacote de 11/11/2026"
    assert coleta_b3.situacao(tmp_path).data is None  # não é coleta: a primeira ainda falta
    assert not coleta_b3.usar_semente(tmp_path)
    assert not coleta_b3.usar_semente(tmp_path / "outra")  # sem semente, nada a fazer


# --------------------------------------------------------------------------- o que está em dia
def test_programa_em_dia_velho_e_com_versao_nova() -> None:
    novo, velho = date(2026, 12, 20), date(2026, 11, 11)
    assert em_dia.programa(HOJE, velho, novo, None) == em_dia.EmDia("Em dia", True)
    assert em_dia.programa(HOJE, velho, novo, "3.3.0").aviso == "Versão 3.3.0 do COIR disponível"
    assert em_dia.programa(HOJE, novo, velho, None).aviso == (
        "Versão nova do COIR não verificada há 42 dias"
    )
    # nunca verificou: só avisa quando o programa instalado já não é novo
    assert em_dia.programa(HOJE, novo, None, None) == em_dia.EmDia(
        "Ainda não verificada", True, neutro=True
    )
    assert em_dia.programa(HOJE, velho, None, None).aviso == (
        "Versão nova do COIR ainda não verificada neste computador"
    )
    # 30 dias certos ainda não avisa
    assert em_dia.programa(HOJE, None, date(2026, 11, 23), None).ok
    assert not em_dia.programa(HOJE, None, date(2026, 11, 22), None).ok


@pytest.mark.parametrize(
    ("hoje", "ultimo", "aviso"),
    [
        (date(2026, 12, 23), (2026, 11), ""),
        (date(2026, 12, 23), (2026, 10), "Falta a Selic de 11/2026"),
        # até o dia 10 a Selic do mês que acabou ainda não é cobrada (sai no começo do mês
        # seguinte e chega no pacote semanal)
        (date(2027, 1, 2), (2026, 11), ""),
        (date(2027, 1, 10), (2026, 11), ""),
        (date(2027, 1, 11), (2026, 11), "Falta a Selic de 12/2026"),
        (date(2027, 2, 2), (2026, 11), "Falta a Selic de 12/2026"),
        (date(2027, 2, 11), (2026, 11), "Falta a Selic de 12/2026 a 01/2027"),
    ],
)
def test_selic_que_falta_de_mes_encerrado(hoje: date, ultimo: tuple[int, int], aviso: str) -> None:
    assert em_dia.publicas(hoje, {(2026, 1), ultimo}).aviso == aviso


def test_tabelas_novas_da_cvm_aparecem_no_selo_e_nao_no_sino() -> None:
    novas = em_dia.publicas(HOJE, {(2026, 11)}, date(2026, 12, 22))
    assert (novas.selo, novas.ok, novas.aviso) == ("Tabelas novas", False, "")
    assert not em_dia.publicas(HOJE, set()).ok


def _situacao(data: date | None, semente: str = "") -> Situacao:
    return Situacao(data=data, emissores=0, falhas=(), anterior=None, semente=semente)


def test_tabelas_da_bolsa_velhas_com_a_data_e_os_dias() -> None:
    assert em_dia.bolsa(HOJE, _situacao(date(2026, 11, 23))).ok
    assert em_dia.bolsa(HOJE, _situacao(date(2026, 11, 12))).aviso == (
        "Tabelas da B3 de 12/11/2026, há 41 dias"
    )
    da_versao_anterior = em_dia.bolsa(HOJE, _situacao(None, "pacote de 11/11/2026"))
    assert da_versao_anterior.aviso == "Tabelas da B3 de 11/11/2026, há 42 dias"
    assert "ainda não coletadas" in em_dia.bolsa(HOJE, _situacao(None)).aviso


def test_historico_que_falta_avisa_ate_o_usuario_dispensar() -> None:
    assert em_dia.historico("", dispensado=False).aviso == "Falta o histórico antigo da B3"
    assert em_dia.historico("", dispensado=True) == em_dia.EmDia("Dispensado", True, neutro=True)
    assert em_dia.historico("pacote de 11/11/2026", dispensado=False).ok
