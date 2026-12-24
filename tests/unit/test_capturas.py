"""A demonstração das capturas do manual e do site mostra o COIR em dia, sem consultar a B3."""

from pathlib import Path

import pytest

from coir import referencias
from coir.fontes.provedores import b3
from coir.servicos import coleta_b3, em_dia
from tools import capturas

HOJE = capturas.AGORA.date()


def test_coleta_ficticia_serve_e_esta_em_dia(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    # o conftest troca a pasta da bolsa pela sintética: aqui vale a de verdade, na temporária
    monkeypatch.setattr(
        referencias, "pasta_b3_local", lambda dados: dados / referencias.PASTA_B3_LOCAL
    )
    capturas.coleta_ficticia(tmp_path)
    atual = tmp_path / referencias.PASTA_B3_LOCAL
    b3.validar(atual)  # tabela fora do formato falha aqui, não na captura
    assert "BBAS,ON,JRS CAP PROPRIO" in (atual / "proventos_historico_b3.csv").read_text("utf-8")
    situacao = coleta_b3.situacao(tmp_path)
    assert em_dia.bolsa(HOJE, situacao).ok and not situacao.falhas
    assert not coleta_b3.precisa_coletar(tmp_path, HOJE)  # não tenta coletar ao abrir


def test_a_demonstracao_nao_consulta_a_internet() -> None:
    with pytest.raises(OSError, match="não consulta a internet"):
        capturas._sem_rede("https://exemplo.test")  # pyright: ignore[reportPrivateUsage]
