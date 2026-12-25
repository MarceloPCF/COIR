"""Configuração do COIR.

A pasta de dados reais do usuário (notas, relatórios B3, gabarito, banco) fica FORA do repositório.
O caminho vem da variável de ambiente ``COIR_DADOS``; sem ela, da pasta escolhida na interface
(gravada em ``%APPDATA%/COIR/config.json``); sem nenhuma das duas, usa ``~/COIR-dados``.
"""

import json
import logging
import os
import re
from collections.abc import Mapping
from enum import StrEnum
from logging.handlers import RotatingFileHandler
from pathlib import Path

from coir import __version__, arquivos, auditoria
from coir.erros import ConfiguracaoError

VERSAO = __version__  # para as camadas que não importam o pacote raiz

VAR_DADOS = "COIR_DADOS"
VAR_CONFIG = "COIR_CONFIG"  # outro arquivo de configuração (testes, instalação portátil)
VAR_SENHA = "COIR_SENHA"  # senha do banco para a linha de comando sem terminal (nunca gravada)
PASTA_PADRAO = "COIR-dados"
RAIZ_REPOSITORIO = Path(__file__).resolve().parents[1]
SITE = "https://coir.com.br"  # site do COIR (novidades, manual e download)

log = logging.getLogger(__name__)


def dados_da_variavel(ambiente: Mapping[str, str] | None = None) -> Path | None:
    """A pasta apontada por ``COIR_DADOS`` (None sem a variável ou com ela em branco). Ela vale mais
    que a pasta escolhida na interface."""
    valor = (os.environ if ambiente is None else ambiente).get(VAR_DADOS, "").strip()
    return Path(valor).expanduser() if valor else None


def dados_escolhida(ambiente: Mapping[str, str] | None = None) -> Path | None:
    """A última pasta de dados escolhida no programa (None se nunca houve escolha). Com
    ``COIR_DADOS`` definida, não é ela que o COIR usa ao abrir."""
    valor = _ler_config(os.environ if ambiente is None else ambiente).get("dados", "")
    return Path(valor.strip()) if isinstance(valor, str) and valor.strip() else None


def mesma_pasta(a: Path, b: Path) -> bool:
    """Compara as pastas como o sistema as vê: barra no fim, ``..`` e, no Windows, maiúsculas não
    fazem diferença."""
    return a.resolve() == b.resolve()


def dados_dir(*, exigir: bool = False, ambiente: Mapping[str, str] | None = None) -> Path:
    """Retorna a pasta de dados do usuário.

    Args:
        exigir: se True, levanta ``ConfiguracaoError`` quando a pasta não existe.
        ambiente: variáveis de ambiente a consultar (padrão ``os.environ``); útil em testes.
    """
    env = os.environ if ambiente is None else ambiente
    da_variavel = dados_da_variavel(env)
    escolhida = None if da_variavel else dados_escolhida(env)  # a variável manda
    if da_variavel:
        pasta = da_variavel
        origem = VAR_DADOS
    elif escolhida:
        pasta = escolhida
        origem = "configuração"
    else:
        pasta = Path.home() / PASTA_PADRAO
        origem = "padrão"
    log.debug("pasta de dados (%s): %s", origem, pasta)
    if exigir and not pasta.is_dir():
        raise ConfiguracaoError(
            f"Pasta de dados não encontrada: {pasta} (origem: {origem}). "
            f"Defina a variável de ambiente {VAR_DADOS} com o caminho correto."
        )
    return pasta


def arquivo_config(ambiente: Mapping[str, str] | None = None) -> Path | None:
    """``COIR_CONFIG`` ou ``%APPDATA%/COIR/config.json``; sem nenhum dos dois, None."""
    env = os.environ if ambiente is None else ambiente
    if env.get(VAR_CONFIG, "").strip():
        return Path(env[VAR_CONFIG].strip()).expanduser()
    if env.get("APPDATA", "").strip():
        return Path(env["APPDATA"].strip()) / "COIR" / "config.json"
    return None


def _ler_config(ambiente: Mapping[str, str]) -> dict[str, object]:
    arquivo = arquivo_config(ambiente)
    if arquivo is None or not arquivo.is_file():
        return {}
    try:
        return _objeto(arquivo)
    except (OSError, ValueError) as erro:
        try:  # queda de energia no meio da gravação: a cópia traz a pasta de dados escolhida
            dados = _objeto(_copia(arquivo))
        except (OSError, ValueError):
            raise ConfiguracaoError(
                f"configuração ilegível: {arquivo} ({erro}). Apague esse arquivo e escolha a "
                "pasta de dados de novo"
            ) from erro
        log.warning("configuração ilegível (%s): vale a cópia", type(erro).__name__)
        return dados


def _copia(arquivo: Path) -> Path:
    return arquivo.with_name(arquivo.name + ".copia")


def _objeto(arquivo: Path) -> dict[str, object]:
    dados = json.loads(arquivo.read_text(encoding="utf-8"))
    if not isinstance(dados, dict):
        raise ValueError("esperado um objeto JSON")
    return dados  # type: ignore[return-value]


def _gravar_config(chave: str, valor: str, env: Mapping[str, str]) -> Path:
    """Grava uma chave na configuração (arquivo temporário + troca atômica)."""
    arquivo = arquivo_config(env)
    if arquivo is None:
        raise ConfiguracaoError(f"sem lugar para a configuração: defina {VAR_CONFIG}")
    dados = {**_ler_config(env), chave: valor}
    conteudo = json.dumps(dados, ensure_ascii=False, indent=2).encode()
    try:
        arquivos.gravar(arquivo, conteudo)
        arquivos.gravar(_copia(arquivo), conteudo)
    except OSError as erro:
        raise ConfiguracaoError(f"não foi possível gravar a configuração: {erro}") from erro
    return arquivo


def salvar_dados_dir(pasta: Path, ambiente: Mapping[str, str] | None = None) -> Path:
    """Grava a pasta de dados escolhida na interface (vale nas próximas aberturas)."""
    arquivo = _gravar_config("dados", str(pasta), os.environ if ambiente is None else ambiente)
    log.info("pasta de dados gravada na configuração: %s", arquivo)
    return arquivo


def dentro_do_repositorio(destino: Path) -> bool:
    """Saídas com dados pessoais (gabarito, relatórios) nunca vão para dentro do repositório: nem
    deste código-fonte nem de qualquer pasta versionada com git (outro clone, worktree)."""
    alvo = destino.resolve()
    if alvo == RAIZ_REPOSITORIO or RAIZ_REPOSITORIO in alvo.parents:
        return True
    return any((pasta / ".git").exists() for pasta in (alvo, *alvo.parents))


# ------------------------------------------------------------------------------- preferências
def ler_preferencia(chave: str, ambiente: Mapping[str, str] | None = None) -> str | None:
    """Preferência da interface gravada na configuração (ex.: tema)."""
    valor = _ler_config(os.environ if ambiente is None else ambiente).get(chave)
    return valor if isinstance(valor, str) else None


def salvar_preferencia(chave: str, valor: str, ambiente: Mapping[str, str] | None = None) -> None:
    _gravar_config(chave, valor, os.environ if ambiente is None else ambiente)


CHAVE_FONTE_B3 = "fontes.b3"
# coleta da bolsa ao abrir o app, em segundo plano, quando a última tem mais dias que o limite
CHAVE_COLETA_AO_ABRIR = "fontes.b3_coletar_ao_abrir"


# a escolha do usuário sobre consultar a bolsa; sem a chave, ainda não foi perguntado
CHAVE_AUTORIZACAO_B3 = "fontes.b3_autorizacao"


# dia da última consulta que respondeu se há versão nova do programa (AAAA-MM-DD)
CHAVE_VERSAO_VERIFICADA = "versao_verificada_em"
# "sim": o usuário disse que não tem versão anterior com o histórico antigo da bolsa
CHAVE_SEM_VERSAO_ANTERIOR = "b3_sem_versao_anterior"


class AutorizacaoB3(StrEnum):
    NAO_PERGUNTADO = ""
    AUTORIZADO = "sim"
    RECUSADO = "nao"


def autorizacao_b3(ambiente: Mapping[str, str] | None = None) -> AutorizacaoB3:
    """O que o usuário respondeu. Na dúvida (configuração ilegível, valor desconhecido), não
    perguntado: sem um "sim" gravado, nada é consultado."""
    try:
        return AutorizacaoB3(ler_preferencia(CHAVE_AUTORIZACAO_B3, ambiente) or "")
    except (ConfiguracaoError, ValueError):
        return AutorizacaoB3.NAO_PERGUNTADO


def salvar_autorizacao_b3(sim: bool, ambiente: Mapping[str, str] | None = None) -> None:
    escolha = AutorizacaoB3.AUTORIZADO if sim else AutorizacaoB3.RECUSADO
    salvar_preferencia(CHAVE_AUTORIZACAO_B3, escolha.value, ambiente)
    log.info("consulta à bolsa %s pelo usuário", "autorizada" if sim else "recusada")


def modo_fonte_b3(ambiente: Mapping[str, str] | None = None) -> str:
    """Modo da fonte da bolsa (``local`` ou ``desligada``; ``pacote``, de versão antiga, vale
    como ``local``); sem a chave, ``local``."""
    return ler_preferencia(CHAVE_FONTE_B3, ambiente) or "local"


def coletar_ao_abrir(ambiente: Mapping[str, str] | None = None) -> bool:
    """Se o app coleta as tabelas da bolsa ao abrir (padrão: sim; "nao" desliga)."""
    return ler_preferencia(CHAVE_COLETA_AO_ABRIR, ambiente) != "nao"


# ------------------------------------------------------------------- registro de atividades
ARQUIVO_REGISTRO = Path("logs") / "coir.log"
RE_CPF = re.compile(r"\d{3}\.?\d{3}\.?\d{3}[-.]?\d{2}")  # sem limite de palavra: mascara a mais
RE_PARAMETROS = re.compile(r"\[parameters: .*?\]", re.DOTALL)  # erros do SQLAlchemy


class _FormatoSemDados(logging.Formatter):
    """Última barreira: mascara o texto final (mensagem e traceback) antes de ir ao arquivo:
    números com cara de CPF e os parâmetros de SQL (que podem trazer CPF e nome)."""

    def format(self, record: logging.LogRecord) -> str:
        texto = RE_PARAMETROS.sub("[parameters: ***]", super().format(record))
        return RE_CPF.sub("***", texto)


class _RegistroCoir(RotatingFileHandler):
    """O ``coir.log`` que o COIR pôs no logger raiz: a marca o separa dos manipuladores de
    terceiros (pytest, NiceGUI) quando a pasta de dados muda."""


def configurar_registro(dados: Path) -> Path:
    """Registro de atividades em ``<dados>/logs/coir.log`` (rotativo, 1 MB x 5), que fica neste
    computador, e o de auditoria (``coir.auditoria``), que o usuário pode mandar ao suporte.
    Trocar a pasta com o programa aberto fecha o ``coir.log`` da anterior: cada linha vai só para
    a pasta em uso."""
    arquivo = dados / ARQUIVO_REGISTRO
    auditoria.configurar(dados, VERSAO)
    arquivo.parent.mkdir(parents=True, exist_ok=True)
    raiz = logging.getLogger()
    nossos = [h for h in raiz.handlers if isinstance(h, _RegistroCoir)]
    if any(mesma_pasta(Path(h.baseFilename), arquivo) for h in nossos):
        return arquivo
    for antigo in nossos:
        raiz.removeHandler(antigo)
        antigo.setLevel(logging.CRITICAL + 1)  # outra thread que já o pegou não reabre o arquivo
        antigo.close()
    manipulador = _RegistroCoir(arquivo, maxBytes=1_000_000, backupCount=5, encoding="utf-8")
    manipulador.setFormatter(_FormatoSemDados("%(asctime)s %(levelname)s %(name)s: %(message)s"))
    manipulador.setLevel(logging.INFO)
    raiz.addHandler(manipulador)
    logging.getLogger("alembic").setLevel(logging.WARNING)  # "Context impl" a cada conexão
    if raiz.level > logging.INFO or raiz.level == logging.NOTSET:
        raiz.setLevel(logging.INFO)
    return arquivo


def ler_registro(dados: Path, linhas: int = 300) -> list[str]:
    """As últimas linhas do registro de atividades (vazio se ainda não há registro)."""
    arquivo = dados / ARQUIVO_REGISTRO
    if not arquivo.is_file():
        return []
    return arquivo.read_text(encoding="utf-8", errors="replace").splitlines()[-linhas:]
