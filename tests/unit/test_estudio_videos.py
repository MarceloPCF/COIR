"""Estúdio de vídeos (tools/videos/estudio.py): as etiquetas do roteiro no banco de demonstração."""

from pathlib import Path

import pytest

from coir.servicos.operacoes import livro
from tools import notas_ficticias
from tools.banco_demo import criar
from tools.videos import estudio


def test_etiquetas_do_roteiro(tmp_path: Path) -> None:
    banco = criar(tmp_path, roteiro=notas_ficticias.ROTEIRO_DEMONSTRACAO)
    estudio.etiquetar({"FIIs": [], "Giro": ["C BBAS3 D"], "Longo prazo": ["C BBAS3"]}, tmp_path)
    marcas = [(o.cv, o.day_trade, o.etiqueta) for o in livro(banco, 1, 2025) if o.ativo == "BBAS3"]
    assert marcas == [
        ("C", False, "Longo prazo"),
        ("V", False, ""),
        ("C", True, "Giro"),
        ("V", True, ""),
    ]
    with pytest.raises(estudio.ErroRoteiro, match="nenhuma operação 'C XXXX3'"):
        estudio.etiquetar({"Outra": ["C XXXX3"]}, tmp_path)
