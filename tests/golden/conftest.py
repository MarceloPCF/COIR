"""Cópia do banco real (COIR_DADOS) com as planilhas da B3 importadas, para os golden do app e da
conciliação. Roda sempre na CÓPIA (tmp): nunca migra nem grava o banco real."""

import os
import shutil
import sqlite3
from datetime import datetime
from pathlib import Path

import pytest

from coir.config import VAR_SENHA, dados_dir
from coir.db import cofre, protecao
from coir.db.sessao import NOME_BANCO
from coir.servicos.b3 import importar_planilhas
from coir.servicos.estado import Estado
from coir.servicos.suporte import ARQUIVO_MAPA, carregar_mapa

REAL = dados_dir() / NOME_BANCO
# base de desenvolvimento: texto anonimizado das notas reais (coir notas anonimizar), fora do
# repositório; o mesmo texto que os PDFs originais dão, com os dados pessoais trocados no lugar
NOTAS_ANONIMIZADAS = dados_dir() / "_notas-anonimizadas"
SUFIXO_NOTAS = ".txt"


def cpf_da_base() -> str:
    """O CPF (fictício, válido) impresso nas notas da base anonimizada: o titular dos golden que
    importam a base (com outro CPF, a importação criaria um segundo titular)."""
    [cpf] = set(carregar_mapa(dados_dir() / ARQUIVO_MAPA).cpfs.values())
    return cpf


PLANILHAS_B3 = dados_dir() / "_relatorios-b3"
AGORA = datetime(2026, 10, 17, 12, 0, 0)


@pytest.fixture(scope="session")
def copia(tmp_path_factory: pytest.TempPathFactory) -> Path:
    if not REAL.is_file():
        pytest.skip("coir.db real ausente")
    destino = tmp_path_factory.mktemp("app") / NOME_BANCO
    if not cofre.em_claro(REAL):
        _copiar_com_senha(destino)
        return _preparada(destino)
    origem = sqlite3.connect(f"file:{REAL.as_posix()}?mode=ro", uri=True)
    alvo = sqlite3.connect(destino)
    try:
        with alvo:
            origem.backup(alvo)
    finally:
        alvo.close()
        origem.close()
    return _preparada(destino)


def _copiar_com_senha(destino: Path) -> None:
    """O banco real tem senha (ADR 0007): a cópia continua cifrada e abre com a da variável."""
    senha = os.environ.get(VAR_SENHA)
    if senha is None:
        pytest.skip(f"coir.db real com senha: defina {VAR_SENHA} para rodar os golden dele")
    shutil.copyfile(REAL, destino)
    chave = NOME_BANCO + cofre.SUFIXO
    shutil.copyfile(REAL.with_name(chave), destino.with_name(chave))
    protecao.desbloquear(destino, senha)


def _preparada(destino: Path) -> Path:
    estado = Estado(destino)
    estado.preparar(AGORA)  # migra a cópia (o banco real fica como está)
    planilhas = sorted(PLANILHAS_B3.glob("*.xlsx")) if PLANILHAS_B3.is_dir() else []
    titulares = estado.titulares()
    if planilhas and len(titulares) == 1:  # as planilhas da pasta são do titular único
        importar_planilhas(destino, planilhas, titulares[0].id, AGORA)
    return destino


@pytest.fixture
def copia_descartavel(copia: Path, tmp_path: Path) -> Path:
    """Cópia só deste teste, para quem grava no banco (abrir a tela Eventos lança os eventos
    automáticos; apagar eventos): a cópia da sessão fica igual para os demais golden, em qualquer
    ordem."""
    destino = tmp_path / NOME_BANCO
    shutil.copyfile(copia, destino)
    if (segredo := cofre.segredo(copia)) is not None:
        cofre.lembrar(destino, segredo)
    return destino
