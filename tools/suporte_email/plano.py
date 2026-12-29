"""Estado local e o plano de ações que o agente propõe para cada mensagem.

O agente nunca mexe no Gmail diretamente: ele escreve um plano (JSON) e ``aplicar`` valida
TUDO antes de executar qualquer coisa. Travas:

- só mensagens do último ``novos`` (o agente não age sobre o que não viu);
- categorias da lista fechada de ``regras.CATEGORIAS``;
- ``inscricao`` só para o formulário do site ou para quem pede, por e-mail, para receber os avisos
  de versão (``aviso_versoes`` "sim") ou para sair deles ("nao");
- spam nunca para remetente protegido; lixeira para remetente protegido só quando o próprio
  Gmail pôs a mensagem na aba Promoções (newsletter/propaganda da plataforma); lixeira/spam
  nunca com rascunho e nunca para quem está "para você";
- rascunho nunca em resposta automática/lista de envio e nunca com marcas da máscara
  ("[CPF]", "[E-MAIL]"...): o agente não viu esses dados e não pode inventá-los;
- mensagem com rascunho ou "para você" fica na caixa de entrada.

O estado (``estado.json``) guarda só identificadores do Gmail, categoria, situação e o resumo
(mascarado); nenhum conteúdo de e-mail vai para o disco.
"""

from __future__ import annotations

import json
from datetime import datetime
from pathlib import Path
from typing import Literal

from pydantic import BaseModel, ConfigDict, Field, ValidationError

from tools.suporte_email.config import ErroSuporteEmail
from tools.suporte_email.mascara import contem_marca, mascarar
from tools.suporte_email.regras import CATEGORIAS, CATEGORIAS_DE_USUARIO

Situacao = Literal["rascunho", "para_voce", "ok", "lixeira", "spam", "respondido", "concluido"]


class ItemLote(BaseModel):
    """Mensagem mostrada no último ``novos`` (o que o plano pode referenciar)."""

    thrid: str
    data: str
    protegido: bool
    automatica: bool
    #: Só o cabeçalho foi lido (mensagem grande): o agente não viu o texto, não pode responder.
    grande: bool = False
    #: Inscrição no aviso de versões vinda do formulário do site.
    inscricao_site: bool = False
    #: Envio do site pelo script do Google (a resposta vai para quem escreveu).
    formulario_site: bool = False
    #: O Gmail pôs a mensagem na aba Promoções (libera a lixeira mesmo de remetente protegido).
    promocao: bool = False


class Registro(BaseModel):
    thrid: str
    data: str
    categoria: str | None
    situacao: Situacao
    resumo: str
    nota_interna: str | None = None
    processado_em: str


class Estado(BaseModel):
    mensagens: dict[str, Registro] = Field(default_factory=dict)
    ultimo_lote: dict[str, ItemLote] = Field(default_factory=dict)

    @classmethod
    def carregar(cls, pasta: Path) -> Estado:
        arquivo = pasta / "estado.json"
        if not arquivo.exists():
            return cls()
        return cls.model_validate_json(arquivo.read_text(encoding="utf-8"))

    def salvar(self, pasta: Path) -> None:
        arquivo = pasta / "estado.json"
        temporario = arquivo.with_suffix(".tmp")
        temporario.write_text(self.model_dump_json(indent=1), encoding="utf-8")
        temporario.replace(arquivo)


class DadosUsuario(BaseModel):
    """O que a mensagem revela do usuário (vai para o cadastro local)."""

    model_config = ConfigDict(extra="forbid")

    versao: str | None = Field(default=None, pattern=r"^\d{1,2}\.\d{1,2}(\.\d{1,2})?$")
    corretoras: list[str] = Field(default_factory=list, max_length=5)
    #: "oferecido" quando o rascunho oferece o aviso; "sim"/"nao" só se a pessoa pediu/SAIR.
    aviso_versoes: Literal["oferecido", "sim", "nao"] | None = None


class DuvidaPlano(BaseModel):
    """Dúvida em forma geral, para a memória de dúvidas e o site."""

    model_config = ConfigDict(extra="forbid")

    tema: str = Field(pattern=r"^[a-z0-9]+(?:-[a-z0-9]+){0,6}$")
    pergunta: str = Field(min_length=5, max_length=200)
    resposta: str = Field(min_length=5, max_length=600)
    tela: str | None = Field(default=None, max_length=60)
    fonte: str | None = Field(default=None, max_length=120)


class Acao(BaseModel):
    model_config = ConfigDict(extra="forbid")

    id: str = Field(description="X-GM-MSGID mostrado pelo comando novos")
    destino: Literal["manter", "arquivar", "lixeira", "spam"]
    categoria: str | None = None
    resumo: str = Field(max_length=240)
    rascunho: str | None = Field(default=None, max_length=8000)
    para_voce: bool = False
    marcar_lida: bool = False
    nota_interna: str | None = Field(default=None, max_length=800)
    roteiro: str | None = Field(default=None, max_length=400)
    usuario: DadosUsuario | None = None
    duvida: DuvidaPlano | None = None


class Plano(BaseModel):
    model_config = ConfigDict(extra="forbid")

    acoes: list[Acao]


def ler_plano(texto: str) -> Plano:
    try:
        return Plano.model_validate_json(texto)
    except ValidationError as erro:
        # Sem ecoar o conteúdo recebido (input_value) de volta ao agente.
        detalhes = "; ".join(
            f"{'.'.join(str(p) for p in e['loc'])}: {e['msg']}"
            for e in erro.errors(include_input=False, include_url=False)
        )
        raise ErroSuporteEmail(f"Plano inválido: {detalhes}") from erro


def pedido_de_aviso(acao: Acao) -> Literal["sim", "nao"] | None:
    """O pedido, por e-mail, de receber os avisos de versão ("sim") ou de sair deles ("nao")."""
    aviso = acao.usuario.aviso_versoes if acao.usuario else None
    return aviso if aviso in ("sim", "nao") else None


def _problemas_de_usuario(acao: Acao, item: ItemLote) -> list[str]:
    """Onde cabem a inscrição, os dados do usuário e a dúvida."""
    # Descartada nunca vale como inscrição nem leva dados do usuário.
    if acao.destino in ("lixeira", "spam") and (acao.usuario or acao.duvida):
        return ["usuario/duvida só em mensagem de usuário"]
    pedido = pedido_de_aviso(acao)
    if acao.categoria == "inscricao":
        if item.inscricao_site:
            if acao.usuario or acao.duvida:
                return ["o formulário do site não leva usuario/duvida (o script cadastra)"]
            return []
        if pedido is None:
            return [
                "categoria 'inscricao' só para o formulário do site ou com "
                "usuario.aviso_versoes 'sim' ou 'nao'"
            ]
        if acao.duvida:
            return ["mensagem com dúvida leva a categoria da dúvida, não 'inscricao'"]
    elif (acao.usuario or acao.duvida) and acao.categoria not in CATEGORIAS_DE_USUARIO:
        return ["usuario/duvida só em mensagem de usuário"]
    # A página diz que o e-mail serve só para a resposta: quem escreve por ela não é cadastrado.
    if item.formulario_site and acao.usuario and pedido is None:
        return ["mensagem do site só leva usuario com aviso_versoes 'sim' ou 'nao'"]
    if pedido == "sim" and item.automatica:  # sair pode sempre; entrar, só uma pessoa
        return ["mensagem automática não inscreve ninguém nos avisos"]
    return []


def validar(plano: Plano, estado: Estado) -> None:
    """Confere o plano inteiro; qualquer problema recusa tudo (nada é executado)."""
    problemas: list[str] = []
    vistos: set[str] = set()
    for acao in plano.acoes:
        rotulo = f"mensagem {acao.id}"
        if acao.id in vistos:
            problemas.append(f"{rotulo}: aparece duas vezes no plano")
        vistos.add(acao.id)
        if acao.id in estado.mensagens:
            problemas.append(f"{rotulo}: já foi tratada numa aplicação anterior")
            continue
        item = estado.ultimo_lote.get(acao.id)
        if item is None:
            problemas.append(f"{rotulo}: não está no último 'novos' (rode 'novos' de novo)")
            continue
        descartar = acao.destino in ("lixeira", "spam")
        if descartar:
            if item.protegido and (acao.destino == "spam" or not item.promocao):
                problemas.append(
                    f"{rotulo}: remetente protegido não vai para {acao.destino}"
                    + ("" if acao.destino == "spam" else " (só propaganda da aba Promoções)")
                )
            if acao.rascunho or acao.para_voce:
                problemas.append(f"{rotulo}: {acao.destino} não combina com rascunho/para você")
        else:
            if acao.categoria not in CATEGORIAS:
                problemas.append(
                    f"{rotulo}: categoria {acao.categoria!r} fora da lista {sorted(CATEGORIAS)}"
                )
            if (acao.rascunho or acao.para_voce) and acao.destino != "manter":
                problemas.append(f"{rotulo}: com rascunho ou para você o destino deve ser 'manter'")
        problemas += [f"{rotulo}: {p}" for p in _problemas_de_usuario(acao, item)]
        if acao.rascunho is not None:
            if item.automatica:
                problemas.append(f"{rotulo}: não se responde mensagem automática/lista de envio")
            if item.grande:
                problemas.append(f"{rotulo}: só o cabeçalho foi lido; use para_voce, sem rascunho")
            if not acao.rascunho.strip():
                problemas.append(f"{rotulo}: rascunho vazio")
            marca = contem_marca(acao.rascunho)
            if marca:
                problemas.append(f"{rotulo}: rascunho contém a marca {marca} (dado mascarado)")
    if problemas:
        raise ErroSuporteEmail("Plano recusado, nada foi feito:\n- " + "\n- ".join(problemas))


def situacao_de(acao: Acao) -> Situacao:
    if acao.destino in ("lixeira", "spam"):
        return "lixeira" if acao.destino == "lixeira" else "spam"
    if acao.rascunho:
        return "rascunho"
    if acao.para_voce:
        return "para_voce"
    return "ok"


def registrar(estado: Estado, acao: Acao, agora: datetime) -> Registro:
    item = estado.ultimo_lote[acao.id]
    registro = Registro(
        thrid=item.thrid,
        data=item.data,
        categoria=acao.categoria,
        situacao=situacao_de(acao),
        resumo=mascarar(acao.resumo),
        nota_interna=mascarar(acao.nota_interna) if acao.nota_interna else None,
        processado_em=agora.isoformat(timespec="seconds"),
    )
    estado.mensagens[acao.id] = registro
    estado.ultimo_lote.pop(acao.id, None)
    return registro


def anotar_acao(pasta: Path, dados: dict[str, object]) -> None:
    with (pasta / "acoes.jsonl").open("a", encoding="utf-8") as arquivo:
        arquivo.write(json.dumps(dados, ensure_ascii=False) + "\n")
