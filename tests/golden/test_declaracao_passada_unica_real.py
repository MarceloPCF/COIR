"""Declaração (fichas do IRPF dos exercícios 2025 a 2027) com o banco real: a tela, que usa a
passada única do motor e a apuração e os proventos guardados no Estado, dá os mesmos dados e os
mesmos arquivos, byte a byte, que o cálculo de antes (uma passada do motor por data, apuração e
proventos refeitos). Pendência 8 da 3.1.7. Roda na cópia do banco (nunca no real)."""

from collections.abc import Iterable
from datetime import date, datetime
from pathlib import Path

import pytest

from coir.domain.fiscal import AtivoIsolado, Evento, NotaMotor, PosicaoAtivo, Visao
from coir.domain.parametros import ParametrosFiscais
from coir.engine.movimentos import carteira
from coir.engine.movimentos.passadas import Passadas
from coir.servicos import relatorios
from coir.servicos.estado import Estado

pytestmark = pytest.mark.golden
AGORA = datetime(2026, 12, 11, 12, 0, 0)


def _uma_passada_por_data(
    notas: Iterable[NotaMotor], eventos: Iterable[Evento], parametros: ParametrosFiscais,
    datas: Iterable[date], visao: Visao = Visao.TITULAR,
    isolados: list[AtivoIsolado] | None = None, passadas: Passadas | None = None,
) -> dict[date, list[PosicaoAtivo]]:  # fmt: skip
    """Como ``dados_banco`` calculava antes: uma passada do motor para cada data, sem
    aproveitar as guardadas (``passadas`` é ignorado de propósito)."""
    notas, eventos = list(notas), list(eventos)
    return {d: carteira(notas, eventos, parametros, d, visao, isolados)
            for d in dict.fromkeys(datas)}  # fmt: skip


def _arquivos(pasta: Path) -> dict[str, bytes]:
    return {p.name: p.read_bytes() for p in sorted(pasta.iterdir())}


@pytest.mark.parametrize("ano", [2024, 2025, 2026])
def test_declaracao_igual_ao_calculo_de_antes(
    copia: Path, tmp_path: Path, monkeypatch: pytest.MonkeyPatch, ano: int
) -> None:
    estado = Estado(copia)
    estado.agora = lambda: AGORA
    estado.titular, estado.ano = estado.titulares()[0].id, ano
    novo = estado.dados_relatorio()
    fichas, _ = estado.fichas_irpf()
    assert fichas is not None

    monkeypatch.setattr(relatorios, "carteiras", _uma_passada_por_data)
    antes = relatorios.dados_banco(
        copia, estado.refs, estado.fiscais, ano, AGORA, estado.titular,
        pasta_refs=estado.pasta_refs, base=estado.entradas(),
    )  # fmt: skip
    assert novo == antes

    relatorios.exportar(novo, tmp_path / "novo")
    relatorios.exportar(antes, tmp_path / "antes")
    gerados = _arquivos(tmp_path / "novo")
    assert any(nome.endswith("declaracao-irpf.pdf") for nome in gerados)
    assert gerados == _arquivos(tmp_path / "antes")
