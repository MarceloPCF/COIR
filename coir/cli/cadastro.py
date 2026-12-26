"""Comandos do banco (migrar e senha) e dos titulares."""

from pathlib import Path
from typing import TYPE_CHECKING

import typer

if TYPE_CHECKING:
    pass
from coir.cli.comum import OpcaoBanco, _agora, _banco, _caminho_do_banco, app

# ------------------------------------------------------------------------------- banco (F3)
banco_app = typer.Typer(
    help="Banco de dados local (coir.db na pasta de dados).", no_args_is_help=True
)
app.add_typer(banco_app, name="banco")


titular_app = typer.Typer(help="Titulares (CPF) do banco.", no_args_is_help=True)
app.add_typer(titular_app, name="titular")


@banco_app.command("migrar")
def banco_migrar(banco: Path | None = OpcaoBanco) -> None:
    """Cria o banco ou o leva à última versão do esquema (backup antes)."""
    from coir.db.sessao import migrar

    caminho = _banco(banco)
    migrar(caminho, _agora())
    print(f"Banco atualizado: {caminho}")


def _avisar_abertos(arquivos: list[Path]) -> None:
    if arquivos:
        print("Continuam sem senha (apague-os ou guarde-os em lugar seguro):")
        for arquivo in arquivos:
            print(f"  {arquivo.parent.name}/{arquivo.name}")


@banco_app.command("proteger")
def banco_proteger(banco: Path | None = OpcaoBanco) -> None:
    """Põe senha no banco e nos backups (criptografia). Mostra a chave de recuperação antes."""
    from coir.cli import senha
    from coir.erros import BancoError
    from coir.servicos import acesso

    caminho = _caminho_do_banco(banco)
    if acesso.situacao(caminho) is not acesso.Situacao.SEM_SENHA:
        raise BancoError("não há banco aqui, ou ele já tem senha (coir banco trocar-senha)")
    nova, chave = senha.nova_senha(), acesso.ChaveNova()
    senha.confirmar_que_guardou(chave.texto)
    abertos = acesso.proteger(caminho, nova, chave, _agora())
    print(f"Banco protegido por senha: {caminho}")
    _avisar_abertos(abertos)
    print(acesso.NAO_COBERTO)


@banco_app.command("trocar-senha")
def banco_trocar_senha(banco: Path | None = OpcaoBanco) -> None:
    """Troca a senha. A chave de recuperação e os backups continuam valendo."""
    from coir.cli import senha
    from coir.servicos import acesso

    caminho = _caminho_do_banco(banco)
    _exigir_com_senha(caminho)
    atual = senha.perguntar("Senha atual")
    acesso.desbloquear(caminho, atual)  # confere antes de pedir a nova
    acesso.trocar_senha(caminho, atual, senha.nova_senha())
    print("Senha trocada.")


@banco_app.command("tirar-senha")
def banco_tirar_senha(banco: Path | None = OpcaoBanco) -> None:
    """Tira a senha: o banco e os backups voltam a ser arquivos sem criptografia."""
    from coir.cli import senha
    from coir.servicos import acesso

    caminho = _caminho_do_banco(banco)
    _exigir_com_senha(caminho)
    restam = acesso.tirar_senha(caminho, senha.perguntar("Senha atual"), _agora())
    print("O banco está sem senha: quem tiver o arquivo lê os dados.")
    if restam:
        print("Backups que continuam com a senha (guarde-a, ou a chave de recuperação):")
        for arquivo in restam:
            print(f"  {arquivo.parent.name}/{arquivo.name}")


@banco_app.command("recuperar")
def banco_recuperar(banco: Path | None = OpcaoBanco) -> None:
    """Cria uma senha nova com a chave de recuperação (senha esquecida ou arquivo dela perdido)."""
    from coir.cli import senha
    from coir.servicos import acesso

    caminho = _caminho_do_banco(banco)
    if acesso.situacao(caminho) is not acesso.Situacao.ILEGIVEL:  # o arquivo da chave sumiu
        _exigir_com_senha(caminho)
    chave = senha.perguntar("Chave de recuperação")
    acesso.recuperar(caminho, chave, senha.nova_senha())
    print("Senha nova criada. A chave de recuperação continua a mesma.")


def _exigir_com_senha(caminho: Path) -> None:
    from coir.erros import BancoError
    from coir.servicos import acesso

    if acesso.situacao(caminho) is not acesso.Situacao.BLOQUEADO:
        raise BancoError("não há banco aqui, ou ele não tem senha (coir banco proteger)")


@titular_app.command("adicionar")
def titular_adicionar(
    cpf: str = typer.Argument(..., help="CPF do titular (com ou sem máscara)."),
    nome: str = typer.Option(..., help="Nome do titular."),
    banco: Path | None = OpcaoBanco,
) -> None:
    """Cadastra um titular (CPF) no banco."""
    from coir.db import repositorio as repo
    from coir.db.sessao import conectar, migrar

    caminho = _banco(banco)
    migrar(caminho, _agora())
    with conectar(caminho) as fabrica, fabrica.begin() as sessao:
        titular = repo.adicionar_titular(sessao, cpf, nome)
        print(f"Titular cadastrado: {titular.nome} (id {titular.id})")


@titular_app.command("listar")
def titular_listar(banco: Path | None = OpcaoBanco) -> None:
    """Lista os titulares do banco."""
    from coir.db import repositorio as repo
    from coir.db.sessao import conectar

    with conectar(_banco(banco)) as fabrica, fabrica() as sessao:
        for t in repo.titulares(sessao):
            print(f"{t.id}: {t.nome}")


@titular_app.command("renomear")
def titular_renomear(
    id_titular: int = typer.Argument(..., help="Id do titular (coir titular listar)."),
    nome: str = typer.Option(..., help="Novo nome."),
    banco: Path | None = OpcaoBanco,
) -> None:
    """Troca o nome de um titular (o criado na importação usa o nome impresso na nota)."""
    from coir.db import repositorio as repo
    from coir.db.sessao import conectar

    with conectar(_banco(banco)) as fabrica, fabrica.begin() as sessao:
        titular = repo.renomear_titular(sessao, id_titular, nome)
        print(f"Titular {titular.id}: {titular.nome}")
