"""A senha do banco para a interface e a linha de comando (ADR 0007): em que situação o banco está,
criar a senha, desbloquear, trocar a senha e recuperar o acesso.

A senha só passa por aqui: não é guardada, nem vai para o registro de atividades.
"""

from dataclasses import dataclass, field
from datetime import datetime
from enum import StrEnum
from pathlib import Path

from coir.db import cofre, protecao
from coir.db.cofre import MINIMO_SENHA, conferir_senha_nova
from coir.erros import SenhaError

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
    "proteger",
    "proteger_copias",
    "recuperar",
    "sem_chave",
    "sem_protecao",
    "situacao",
    "trocar_senha",
]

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
    return protecao.proteger(banco, senha, chave.valor, agora)


def desbloquear(banco: Path, senha: str) -> None:
    if not senha:
        raise SenhaError("Informe a senha.")
    protecao.desbloquear(banco, senha)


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
