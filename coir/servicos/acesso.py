"""A senha do banco para a interface e a linha de comando (ADR 0007): em que situação o banco está,
criar a senha, usar sem senha, desbloquear, trocar ou tirar a senha e recuperar o acesso.

A senha é opcional: a escolha de usar sem ela fica na configuração deste computador, por pasta de
dados. A senha só passa por aqui: não é guardada, nem vai para o registro de atividades.
"""

import logging
from dataclasses import dataclass, field
from datetime import datetime
from enum import StrEnum
from pathlib import Path

from coir.config import ler_preferencia, mesma_pasta, salvar_preferencia
from coir.db import cofre, protecao, sessao
from coir.db.cofre import MINIMO_SENHA, conferir_senha_nova
from coir.erros import ConfiguracaoError, SenhaError

__all__ = [
    "MINIMO_SENHA",
    "NAO_COBERTO",
    "SEM_CHAVE",
    "ChaveNova",
    "Situacao",
    "bloquear",
    "chave_de_recuperacao",
    "conferir_senha_nova",
    "desbloquear",
    "limpar_sobras",
    "proteger",
    "proteger_copias",
    "recuperar",
    "sem_chave",
    "sem_protecao",
    "sem_senha_por_escolha",
    "situacao",
    "tinha_senha",
    "tirar_senha",
    "trocar_senha",
    "usar_sem_senha",
]

log = logging.getLogger(__name__)
CHAVE_SEM_SENHA = "pastas_sem_senha"  # uma por linha: o usuário quis o banco delas sem senha

NAO_COBERTO = (
    "A senha protege o banco e os backups dele. Ela não protege os PDFs das notas, as planilhas "
    "da B3, os comprovantes, os relatórios que você exporta e o registro de atividades: esses "
    "arquivos continuam abrindo sem senha. O mesmo vale para as versões antigas do banco que um "
    "serviço de nuvem ou outro programa de backup já tenha guardado."
)

SEM_CHAVE = (
    "O banco parece ter senha, mas o arquivo da chave (coir.db.chave) não está na pasta. Devolva "
    "esse arquivo, se tiver uma cópia, ou use a chave de recuperação. Se o banco nunca teve senha, "
    "ele está danificado: restaure um backup."
)


class Situacao(StrEnum):
    SEM_BANCO = "sem banco"
    SEM_SENHA = "sem senha"
    BLOQUEADO = "bloqueado"
    ILEGIVEL = "ilegível"  # cifrado sem o arquivo da chave (só a de recuperação), ou danificado
    ABERTO = "aberto"  # tem senha, e ela já foi informada neste processo


def situacao(banco: Path) -> Situacao:
    if cofre.bloqueado(banco):  # também sem o arquivo do banco: os backups dele pedem a senha
        return Situacao.BLOQUEADO
    if not banco.is_file():
        return Situacao.SEM_BANCO
    if cofre.em_claro(banco):
        return Situacao.SEM_SENHA
    if cofre.segredo(banco) is None and banco.stat().st_size:
        return Situacao.ILEGIVEL
    return Situacao.ABERTO


def tinha_senha(banco: Path) -> bool:
    """O banco está sem senha, mas a chave de um banco com senha está na pasta."""
    return cofre.em_claro(banco) and cofre.tem_cofre(banco)


# ----------------------------------------------------------------------- a escolha de não ter senha
def _pastas_sem_senha() -> list[Path]:
    return [Path(p) for p in (ler_preferencia(CHAVE_SEM_SENHA) or "").splitlines() if p.strip()]


def _anotar(banco: Path, sem_senha: bool) -> None:
    pastas = _pastas_sem_senha()
    outras = [p for p in pastas if not mesma_pasta(p, banco.parent)]
    novas = [*outras, banco.parent.resolve()] if sem_senha else outras
    if novas != pastas:
        salvar_preferencia(CHAVE_SEM_SENHA, "\n".join(map(str, novas)))


def sem_senha_por_escolha(banco: Path) -> bool:
    """O usuário já disse que quer este banco sem senha: não se pergunta de novo. A chave na pasta
    desmente a escolha: o banco teve senha depois, e o que está aqui pode ser uma versão antiga."""
    try:
        pastas = _pastas_sem_senha()
    except ConfiguracaoError:
        return False
    return any(mesma_pasta(p, banco.parent) for p in pastas) and not cofre.tem_cofre(banco)


def usar_sem_senha(banco: Path, agora: datetime) -> None:
    """Grava a escolha. Se havia a chave de um banco com senha, ela e os backups que só ela abre
    vão para uma pasta à parte, sem apagar nada."""
    protecao.separar_chave(banco, agora)
    _anotar(banco, True)
    log.info("o usuário escolheu usar o banco sem senha")


def tirar_senha(banco: Path, senha: str, agora: datetime) -> list[Path]:
    """Volta o banco e os backups a arquivos sem criptografia. Devolve os que continuam com ela."""
    if not senha:
        raise SenhaError("Informe a senha.")
    restam = protecao.tirar_senha(banco, senha, agora)
    try:
        _anotar(banco, True)
    except ConfiguracaoError as erro:  # a senha já saiu: só pergunta de novo na próxima abertura
        log.warning("a escolha de usar sem senha não foi gravada: %s", erro)
    return restam


def sem_chave(banco: Path) -> bool:
    """O banco parece cifrado e não há arquivo da chave: só a de recuperação o abre."""
    return situacao(banco) is Situacao.ILEGIVEL and cofre.parece_cifrado(banco)


@dataclass(frozen=True)
class ChaveNova:
    """A chave que vai cifrar o banco, sorteada antes da conversão para o usuário guardar o texto
    dela primeiro. ``repr`` sem o conteúdo: não pode aparecer num registro de erro."""

    valor: bytes = field(default_factory=cofre.sortear, repr=False)

    @property
    def texto(self) -> str:
        return cofre.para_texto(self.valor)


def proteger(banco: Path, senha: str, chave: ChaveNova, agora: datetime) -> list[Path]:
    """Põe a senha no banco e nos backups. Devolve os arquivos que continuam sem ela."""
    abertos = protecao.proteger(banco, senha, chave.valor, agora)
    try:
        _anotar(banco, False)
    except ConfiguracaoError as erro:  # a chave na pasta já desmente a escolha antiga
        log.warning("a escolha de usar sem senha não foi desfeita: %s", erro)
    return abertos


def desbloquear(banco: Path, senha: str) -> None:
    if not senha:
        raise SenhaError("Informe a senha.")
    protecao.desbloquear(banco, senha)


def limpar_sobras(banco: Path) -> None:
    """Apaga a cópia sem senha de uma retirada interrompida; não depende de o banco abrir."""
    sessao.limpar_sobras(banco, (sessao.ABRINDO,))


def bloquear(banco: Path) -> None:
    cofre.esquecer(banco)


def recuperar(banco: Path, chave: str, nova: str) -> None:
    protecao.recuperar(banco, chave, nova)


def trocar_senha(banco: Path, atual: str, nova: str) -> None:
    protecao.trocar_senha(banco, atual, nova)


def chave_de_recuperacao(banco: Path, senha: str) -> str:
    return protecao.chave_de_recuperacao(banco, senha)


def proteger_copias(banco: Path) -> list[Path]:
    """Põe a senha nos backups que ainda não a têm. Devolve o que continuou sem ela."""
    return protecao.proteger_copias(banco)


def sem_protecao(banco: Path) -> list[Path]:
    """Arquivos do banco na pasta de dados que se leem sem senha, com o banco já protegido."""
    return protecao.em_claro(banco) if protecao.protegido(banco) else []
