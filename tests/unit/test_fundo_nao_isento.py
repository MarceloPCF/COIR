"""Marcação de FII ou Fiagro sem a isenção dos rendimentos (serviço; banco temporário)."""

from datetime import date, datetime
from pathlib import Path

import pytest

from coir.db.sessao import migrar
from coir.domain.fiscal import TipoAtivo
from coir.domain.parametros import TiposAtivo
from coir.domain.proventos import MotivoNaoIsento
from coir.erros import ImportacaoError
from coir.servicos import cadastros
from coir.servicos.proventos import (
    apagar_fundo_nao_isento,
    fundos_nao_isentos,
    marcar_fundo_nao_isento,
)
from tests.apoio import cpf_de_teste
from tests.fiscal_cases.apoio import REFS

AGORA = datetime(2026, 12, 1, 10, 0)
TIPOS = TiposAtivo(tabela={**REFS.tipos.tabela, "XFII11": TipoAtivo.FII})
DEZ = MotivoNaoIsento.DEZ_POR_CENTO


@pytest.fixture
def banco(tmp_path: Path) -> tuple[Path, int]:
    caminho = tmp_path / "coir.db"
    migrar(caminho, AGORA)
    return caminho, cadastros.adicionar_titular(caminho, cpf_de_teste(), "Titular de Teste")


def test_marca_lista_e_apaga(banco: tuple[Path, int]) -> None:
    caminho, titular = banco
    marcar_fundo_nao_isento(caminho, TIPOS, titular, " xfii11 ", date(2025, 1, 1),
                            date(2025, 6, 30), DEZ, AGORA)  # fmt: skip
    marcar_fundo_nao_isento(caminho, TIPOS, titular, "XFII11", date(2025, 7, 1), None,
                            MotivoNaoIsento.COTISTAS, AGORA)  # fmt: skip
    marcados = fundos_nao_isentos(caminho, titular)
    assert [(f.codigo, f.desde, f.ate, f.motivo) for f in marcados] == [
        ("XFII11", date(2025, 1, 1), date(2025, 6, 30), DEZ),
        ("XFII11", date(2025, 7, 1), None, MotivoNaoIsento.COTISTAS),
    ]
    apagar_fundo_nao_isento(caminho, titular, "XFII11", date(2025, 1, 1))
    assert [f.desde for f in fundos_nao_isentos(caminho, titular)] == [date(2025, 7, 1)]
    assert fundos_nao_isentos(caminho, titular + 1) == []


def test_recusa_periodo_que_cruza_outro_invertido_e_ativo_que_nao_e_fundo(
    banco: tuple[Path, int],
) -> None:
    caminho, titular = banco
    marcar_fundo_nao_isento(caminho, TIPOS, titular, "XFII11", date(2025, 7, 1), None, DEZ, AGORA)
    with pytest.raises(ImportacaoError, match="já está marcado"):
        marcar_fundo_nao_isento(caminho, TIPOS, titular, "XFII11", date(2024, 1, 1),
                                date(2025, 7, 1), DEZ, AGORA)  # fmt: skip
    with pytest.raises(ImportacaoError, match="antes do início"):
        marcar_fundo_nao_isento(caminho, TIPOS, titular, "XFII11", date(2024, 6, 1),
                                date(2024, 1, 1), DEZ, AGORA)  # fmt: skip
    with pytest.raises(ImportacaoError, match="não é FII"):
        marcar_fundo_nao_isento(caminho, TIPOS, titular, "PETR4", date(2024, 1, 1), None, DEZ,
                                AGORA)  # fmt: skip
    with pytest.raises(ImportacaoError, match="não encontrada"):
        apagar_fundo_nao_isento(caminho, titular, "XFII11", date(2020, 1, 1))
