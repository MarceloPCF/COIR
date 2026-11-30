"""F3: todas as notas reais (COIR_DADOS) importadas no banco; reimportar não muda nada; o banco
reproduz exatamente a extração (mesmo candidato do gabarito). Critério de saída da F3 (PLANO §8).

O banco é temporário (tmp_path), nunca o coir.db do usuário.
"""

import time
from datetime import datetime
from pathlib import Path

import pytest
from sqlalchemy.orm import Session, sessionmaker

from coir import referencias
from coir.db import repositorio as repo
from coir.db.sessao import abrir, conectar, migrar
from coir.domain.nota import NotaExtraida, OperacaoExtraida
from coir.parsing.extrair import ResultadoExtracao, extrair_pdf
from coir.parsing.normalizar import classes_das_series, operacoes
from coir.servicos.importacao import RelatorioImportacao, arquivos_da_pasta, importar_arquivos
from tests.apoio import calibracao, em_calibracoes
from tests.golden.conftest import NOTAS_ANONIMIZADAS, SUFIXO_NOTAS, cpf_da_base

pytestmark = pytest.mark.golden
NOTAS = NOTAS_ANONIMIZADAS
AGORA = datetime(2026, 10, 14, 12, 0, 0)

# Limites de tempo em calibrações (tests.apoio.calibracao: trabalho fixo de Python + SQLite medido
# na hora), não em segundos: o limite antigo de 5 s falhava com a máquina ocupada sem regressão
# (gravar 500 notas deu 5,7 s com outra suíte rodando ao lado). Medido em 30/11/2026 no PC do
# mantenedor, livre e com a suíte em 8 processos ao lado: os segundos triplicam com a carga, a
# razão não sai da faixa. Os limites ficam em cerca de 2x o maior valor visto; a regressão do COIR
# (reler PDF já importado, gravação ou consulta por nota) pesa só no tempo medido e passa dele.
LIMITE_REIMPORTAR = 25  # medido: 8 a 10,5 (1,0 a 3,6 s)
LIMITE_GRAVAR_500 = 45  # medido: 14 a 22,6 (1,9 a 7,8 s)


@pytest.fixture(scope="module")
def fabrica(tmp_path_factory: pytest.TempPathFactory) -> sessionmaker[Session]:
    if not NOTAS.is_dir():
        pytest.skip("pasta de notas ausente")
    banco = tmp_path_factory.mktemp("banco") / "coir.db"
    migrar(banco, AGORA)
    f = abrir(banco)
    with f.begin() as s:
        repo.adicionar_titular(s, cpf_da_base(), "Titular de Teste")
    return f


@pytest.fixture(scope="module")
def arquivos() -> list[Path]:
    return arquivos_da_pasta(NOTAS, RelatorioImportacao(), SUFIXO_NOTAS)


@pytest.fixture(scope="module")
def primeira(fabrica: sessionmaker[Session], arquivos: list[Path]) -> RelatorioImportacao:
    with fabrica() as s:
        return importar_arquivos(s, arquivos, referencias.carregar(), AGORA)


def test_todas_as_notas_importadas(primeira: RelatorioImportacao) -> None:
    assert primeira.rejeitadas == []
    assert primeira.notas_gravadas == 2034


def test_reimportar_nao_muda_nada_e_e_rapido(
    fabrica: sessionmaker[Session], arquivos: list[Path], primeira: RelatorioImportacao
) -> None:
    """Reimportar a base inteira não muda nada e é rápido: só confere o SHA-256 dos arquivos
    (sem reler nenhum PDF). O tempo é medido em calibrações (ver LIMITE_REIMPORTAR)."""
    with fabrica() as s:
        antes = repo.contagens(s)
    cal_antes = calibracao()
    inicio = time.perf_counter()
    with fabrica() as s:
        rel = importar_arquivos(s, arquivos, referencias.carregar(), AGORA)
    segundos = time.perf_counter() - inicio
    cal_depois = calibracao()
    assert not rel.mudou and rel.arquivos_lidos == [] and rel.rejeitadas == []
    with fabrica() as s:
        assert repo.contagens(s) == antes
    razao = em_calibracoes(segundos, cal_antes, cal_depois)
    assert razao < LIMITE_REIMPORTAR, (
        f"reimportação levou {segundos:.1f} s = {razao:.0f} calibrações "
        f"(limite {LIMITE_REIMPORTAR}; calibração {cal_antes:.2f} s / {cal_depois:.2f} s)"
    )


def test_banco_reproduz_a_extracao(
    fabrica: sessionmaker[Session], arquivos: list[Path], primeira: RelatorioImportacao
) -> None:
    refs = referencias.carregar()
    resultados = [extrair_pdf(a) for a in arquivos]
    notas = [n for r in resultados for n in r.notas]
    clientes = {k for r in resultados for k in r.clientes}
    assert [n.arquivo for n in notas if n.chave not in clientes] == []  # CPF impresso em todas
    series = classes_das_series(notas, refs)
    esperado: dict[tuple[object, ...], tuple[NotaExtraida, list[OperacaoExtraida]]] = {}
    for n in notas:  # nota em dois PDFs: fica a do primeiro arquivo, como na importação
        esperado.setdefault(n.chave, (n, operacoes(n, refs, series)))
    with fabrica() as s:
        lidas: dict[tuple[object, ...], tuple[NotaExtraida, list[OperacaoExtraida]]] = {
            n.chave: (n, ops) for n, ops in repo.carregar_notas(s)
        }
    assert lidas.keys() == esperado.keys()
    assert [k for k in esperado if lidas[k] != esperado[k]] == []


def _gravar(
    pasta: Path, escolhidos: list[Path], extraidas: dict[str, ResultadoExtracao]
) -> tuple[RelatorioImportacao, float]:
    """Grava as notas já extraídas num banco novo e devolve o relatório e os segundos gastos."""
    banco = pasta / "coir.db"
    pasta.mkdir(parents=True)
    migrar(banco, AGORA)
    with conectar(banco) as f:
        with f.begin() as s:
            repo.adicionar_titular(s, cpf_da_base(), "Titular de Teste")
        inicio = time.perf_counter()
        with f() as s:
            rel = importar_arquivos(
                s, escolhidos, referencias.carregar(), AGORA, extrator=lambda p: extraidas[p.name]
            )
        return rel, time.perf_counter() - inicio


def test_gravar_500_notas_ja_extraidas_em_segundos(tmp_path: Path, arquivos: list[Path]) -> None:
    """Gravar 500 notas (já extraídas) leva segundos, não minutos. O tempo é medido em
    calibrações (ver LIMITE_GRAVAR_500)."""
    escolhidos: list[Path] = []
    extraidas: dict[str, ResultadoExtracao] = {}
    for a in arquivos:
        extraidas[a.name] = extrair_pdf(a)
        escolhidos.append(a)
        if sum(len(r.notas) for r in extraidas.values()) >= 500:
            break
    cal_antes = calibracao()
    rel, segundos = _gravar(tmp_path / "banco", escolhidos, extraidas)
    cal_depois = calibracao()
    assert rel.notas_gravadas >= 500 and rel.rejeitadas == []
    razao = em_calibracoes(segundos, cal_antes, cal_depois)
    assert razao < LIMITE_GRAVAR_500, (
        f"gravar {rel.notas_gravadas} notas levou {segundos:.1f} s = {razao:.0f} calibrações "
        f"(limite {LIMITE_GRAVAR_500}; calibração {cal_antes:.2f} s / {cal_depois:.2f} s)"
    )
