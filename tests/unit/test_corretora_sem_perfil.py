"""Corretora sem perfil do PDF ao banco (pedido do usuário de 05/11/2026): a nota fictícia lida pelo
layout padrão é gravada com o código da B3 como corretora, e a importação avisa o cliente."""

from datetime import datetime
from pathlib import Path

from coir import referencias
from coir.parsing.extrair import extrair_pdf
from coir.servicos.importacao import importar_lista
from tests import notas_visuais
from tests.apoio import cpf_de_teste
from tools import notas_ficticias


def test_nota_de_corretora_sem_perfil_entra_com_aviso(tmp_path: Path) -> None:
    _, texto = notas_ficticias.textos(notas_ficticias.carregar())[0]
    nova = (
        texto.replace("XP INVESTIMENTOS", "CORRETORA NOVA")
        .replace("02.332.886/0001-04", "00.000.000/0001-91")
        .replace("3-5 ", "999-9 ")
    )
    assert nova != texto and "XP INVESTIMENTOS" not in nova
    pdf = notas_ficticias.pdf(nova, tmp_path / "nova.pdf")
    rel = importar_lista(tmp_path / "coir.db", [pdf], referencias.carregar(),
                         datetime(2026, 11, 5, 12))  # fmt: skip
    assert rel.notas_gravadas == 1 and not rel.rejeitadas
    assert any("nova.pdf" in a and "lida pelo layout padrão" in a for a in rel.avisos)


def test_nota_lida_pela_posicao_entra_uma_vez_so(tmp_path: Path) -> None:
    """Campos gravados fora de ordem: a nota entra com aviso, e a mesma nota gravada em outra ordem
    (outro arquivo, mesmo conteúdo) não entra de novo."""
    banco, refs = tmp_path / "coir.db", referencias.carregar()
    c = cpf_de_teste()
    folha = notas_visuais.trocar(
        notas_visuais.nota(), {"000.000.000-00": f"{c[:3]}.{c[3:6]}.{c[6:9]}-{c[9:]}"}
    )
    pdf = notas_visuais.gravar(tmp_path / "a.pdf", [folha], semente=1)
    rel = importar_lista(banco, [pdf], refs, datetime(2026, 11, 5, 12))
    assert rel.notas_gravadas == 1 and not rel.rejeitadas
    assert any("lida pelo layout padrão" in a for a in rel.avisos)
    outro = notas_visuais.gravar(tmp_path / "b.pdf", [folha], semente=2)
    de_novo = importar_lista(banco, [outro], refs, datetime(2026, 11, 5, 13))
    assert de_novo.notas_gravadas == 0 and not de_novo.rejeitadas


def test_pergunta_da_corretora_conta_todas_as_paginas_lidas(tmp_path: Path) -> None:
    """Na ordem do texto, a página pode nem parecer nota; a lida pela posição também conta."""
    folhas = [
        [*notas_visuais.cabecalho(str(n)), *notas_visuais.negocios(), *notas_visuais.resumo()]
        for n in range(1, 13)
    ]
    res = extrair_pdf(notas_visuais.gravar(tmp_path / "lote.pdf", folhas))
    assert len(res.notas) == 12 and [p.paginas for p in res.perguntar.values()] == [12]
