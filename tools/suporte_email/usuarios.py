"""Cadastro local dos usuários que escrevem ao suporte (``usuarios.json``, fora do repositório).

Guarda o endereço real (necessário para o aviso de versões), mas o agente só vê a visão
mascarada: um id estável, o primeiro nome, o domínio, contagens, versão do COIR e corretoras
citadas, e a situação do aviso de versões.

Aviso de versões é **opt-in** (LGPD, art. 7º, I): só recebe quem pediu. Situações:
``nao_perguntado`` -> ``oferecido`` (a resposta do suporte ofereceu) -> ``sim``/``nao`` (a pessoa
pediu ou pediu para sair; "SAIR" em qualquer resposta vira ``nao``).
"""

from __future__ import annotations

import hashlib
from pathlib import Path
from typing import Literal

from pydantic import BaseModel, Field

from tools.suporte_email.mascara import mascarar, mascarar_endereco

Aviso = Literal["nao_perguntado", "oferecido", "sim", "nao"]


def id_de(email: str) -> str:
    return "u" + hashlib.sha256(email.strip().lower().encode()).hexdigest()[:10]


class Usuario(BaseModel):
    id: str
    email: str
    primeiro_nome: str = ""
    primeiro_contato: str
    ultimo_contato: str
    mensagens: int = 0
    categorias: dict[str, int] = Field(default_factory=dict)
    versao_coir: str | None = None
    corretoras: list[str] = Field(default_factory=list)
    aviso_versoes: Aviso = "nao_perguntado"
    aviso_alterado_em: str | None = None

    def visao(self) -> dict[str, object]:
        """O que o agente pode ver (sem o endereço)."""
        return {
            "id": self.id,
            "primeiro_nome": self.primeiro_nome,
            "remetente": mascarar_endereco(self.email),
            "contatos": self.mensagens,
            "primeiro_contato": self.primeiro_contato[:10],
            "ultimo_contato": self.ultimo_contato[:10],
            "categorias": self.categorias,
            "versao_coir": self.versao_coir,
            "corretoras": self.corretoras,
            "aviso_versoes": self.aviso_versoes,
        }


class Cadastro(BaseModel):
    usuarios: dict[str, Usuario] = Field(default_factory=dict)  # chave: endereço em minúsculas

    @classmethod
    def carregar(cls, pasta: Path) -> Cadastro:
        arquivo = pasta / "usuarios.json"
        if not arquivo.exists():
            return cls()
        return cls.model_validate_json(arquivo.read_text(encoding="utf-8"))

    def salvar(self, pasta: Path) -> None:
        arquivo = pasta / "usuarios.json"
        temporario = arquivo.with_suffix(".tmp")
        temporario.write_text(self.model_dump_json(indent=1), encoding="utf-8")
        temporario.replace(arquivo)

    def buscar(self, email: str) -> Usuario | None:
        return self.usuarios.get(email.strip().lower())

    def por_id(self, id_usuario: str) -> Usuario | None:
        return next((u for u in self.usuarios.values() if u.id == id_usuario), None)

    def registrar_contato(
        self, email: str, primeiro_nome: str, quando: str, categoria: str | None
    ) -> Usuario:
        chave = email.strip().lower()
        usuario = self.usuarios.get(chave)
        if usuario is None:
            usuario = Usuario(
                id=id_de(chave), email=chave, primeiro_contato=quando, ultimo_contato=quando
            )
            self.usuarios[chave] = usuario
        usuario.mensagens += 1
        usuario.ultimo_contato = max(usuario.ultimo_contato, quando)
        if primeiro_nome:
            usuario.primeiro_nome = primeiro_nome
        if categoria:
            usuario.categorias[categoria] = usuario.categorias.get(categoria, 0) + 1
        return usuario

    def inscritos(self) -> list[Usuario]:
        return sorted(
            (u for u in self.usuarios.values() if u.aviso_versoes == "sim"), key=lambda u: u.email
        )

    def resumo(self) -> dict[str, object]:
        versoes: dict[str, int] = {}
        categorias: dict[str, int] = {}
        avisos: dict[str, int] = {}
        for u in self.usuarios.values():
            versoes[u.versao_coir or "?"] = versoes.get(u.versao_coir or "?", 0) + 1
            avisos[u.aviso_versoes] = avisos.get(u.aviso_versoes, 0) + 1
            for cat, n in u.categorias.items():
                categorias[cat] = categorias.get(cat, 0) + n
        return {
            "total": len(self.usuarios),
            "por_versao_do_coir": versoes,
            "mensagens_por_categoria": categorias,
            "aviso_de_versoes": avisos,
        }


def atualizar(
    usuario: Usuario,
    *,
    versao: str | None,
    corretoras: list[str],
    aviso: Literal["oferecido", "sim", "nao"] | None,
    quando: str,
) -> None:
    if versao:
        usuario.versao_coir = versao
    for corretora in corretoras:
        nome = mascarar(corretora).strip()[:40]
        if nome and nome not in usuario.corretoras:
            usuario.corretoras.append(nome)
    if aviso == "oferecido":
        if usuario.aviso_versoes == "nao_perguntado":
            usuario.aviso_versoes = "oferecido"
            usuario.aviso_alterado_em = quando
    elif aviso is not None and aviso != usuario.aviso_versoes:
        usuario.aviso_versoes = aviso
        usuario.aviso_alterado_em = quando
