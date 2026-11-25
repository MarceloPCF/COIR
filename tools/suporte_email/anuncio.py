"""Aviso de versão nova: rascunhos no Gmail para os usuários inscritos (opt-in).

A última versão vem da API pública do GitHub (sem autenticação, sem dado pessoal na consulta).
Para cada versão nova é gravado um rascunho por grupo de até ``POR_RASCUNHO`` inscritos, com
os endereços em **cópia oculta** (ninguém vê o endereço dos outros) e ``Para`` a própria conta do
suporte. O mantenedor revisa e envia; nada sai sozinho. A primeira execução só marca a versão
atual como referência (não anuncia versões antigas).
"""

from __future__ import annotations

import json
import re
import urllib.request
from email import policy
from email.message import EmailMessage
from email.utils import formatdate, make_msgid
from pathlib import Path

from pydantic import BaseModel, Field

from tools.suporte_email.config import ErroSuporteEmail
from tools.suporte_email.mensagens import Assinatura, paragrafos_html

API_ULTIMA = "https://api.github.com/repos/MarceloPCF/COIR/releases/latest"
SITE = "https://coir.com.br/"
NOVIDADES = "https://coir.com.br/novidades.html"
POR_RASCUNHO = 90  # destinatários por rascunho (folga no limite diário do Gmail)
LIMITE_NOTAS = 3500


class Versao(BaseModel):
    tag: str
    nome: str
    publicada_em: str
    url: str
    notas: str


class RegistroAnuncio(BaseModel):
    criado_em: str
    destinatarios: int
    rascunhos: int


class Anuncios(BaseModel):
    referencia: str | None = None  # versão vigente quando a ferramenta começou a anunciar
    anunciadas: dict[str, RegistroAnuncio] = Field(default_factory=dict)

    @classmethod
    def carregar(cls, pasta: Path) -> Anuncios:
        arquivo = pasta / "anuncios.json"
        if not arquivo.exists():
            return cls()
        return cls.model_validate_json(arquivo.read_text(encoding="utf-8"))

    def salvar(self, pasta: Path) -> None:
        arquivo = pasta / "anuncios.json"
        temporario = arquivo.with_suffix(".tmp")
        temporario.write_text(self.model_dump_json(indent=1), encoding="utf-8")
        temporario.replace(arquivo)

    def ja_tratada(self, tag: str) -> bool:
        return tag == self.referencia or tag in self.anunciadas


def ultima_versao(url: str = API_ULTIMA) -> Versao:
    pedido = urllib.request.Request(
        url, headers={"Accept": "application/vnd.github+json", "User-Agent": "COIR-suporte"}
    )
    try:
        with urllib.request.urlopen(pedido, timeout=20) as resposta:
            dados = json.loads(resposta.read().decode("utf-8"))
    except OSError as erro:
        raise ErroSuporteEmail(
            f"Não consegui consultar a última versão no GitHub: {erro}"
        ) from erro
    if not isinstance(dados, dict) or "tag_name" not in dados:
        raise ErroSuporteEmail("Resposta inesperada da API de versões do GitHub.")
    return Versao(
        tag=str(dados["tag_name"]),
        nome=str(dados.get("name") or dados["tag_name"]),
        publicada_em=str(dados.get("published_at") or ""),
        url=str(dados.get("html_url") or SITE),
        notas=str(dados.get("body") or ""),
    )


def _notas_em_texto(markdown: str) -> str:
    texto = re.sub(r"<!--.*?-->", "", markdown, flags=re.DOTALL)
    texto = re.sub(r"!\[[^\]]*\]\([^)]*\)", "", texto)  # imagens
    texto = re.sub(r"\[([^\]]+)\]\(([^)]+)\)", r"\1 (\2)", texto)  # links
    texto = re.sub(r"^#{1,6}\s*", "", texto, flags=re.MULTILINE)
    texto = texto.replace("**", "").replace("`", "")
    texto = re.sub(r"\n{3,}", "\n\n", texto).strip()
    if len(texto) > LIMITE_NOTAS:
        texto = texto[:LIMITE_NOTAS].rsplit("\n", 1)[0] + f"\n\n(continua em {NOVIDADES})"
    return texto


def corpo_anuncio(versao: Versao) -> str:
    numero = versao.tag.lstrip("vV")
    return (
        "Olá!\n\n"
        f"Saiu a versão {numero} do COIR. Para atualizar, baixe o .zip em {SITE} e siga o passo "
        "a passo do manual (Atualizar para uma versão nova): os seus dados ficam na pasta de "
        "dados e não se perdem.\n\n"
        f"O que mudou:\n\n{_notas_em_texto(versao.notas) or NOVIDADES}\n\n"
        f"Todas as novidades: {NOVIDADES}\n\n"
        "Você recebe este aviso porque pediu. Para não receber mais, responda este e-mail com a "
        "palavra SAIR."
    )


def montar_rascunhos(
    versao: Versao, destinatarios: list[str], *, conta: str, assinatura: Assinatura
) -> list[bytes]:
    numero = versao.tag.lstrip("vV")
    corpo = corpo_anuncio(versao)
    saida: list[bytes] = []
    for inicio in range(0, len(destinatarios), POR_RASCUNHO):
        msg = EmailMessage()
        msg["From"] = f"COIR <{conta}>"
        msg["To"] = conta
        msg["Bcc"] = ", ".join(destinatarios[inicio : inicio + POR_RASCUNHO])
        msg["Subject"] = f"COIR {numero} disponível"
        msg["Date"] = formatdate(localtime=True)
        msg["Message-ID"] = make_msgid(domain=conta.rsplit("@", 1)[-1])
        msg.set_content(f"{corpo}\n\n{assinatura.em_texto()}\n")
        msg.add_alternative(
            f"<div>{paragrafos_html(corpo)}{assinatura.em_html()}</div>", subtype="html"
        )
        saida.append(msg.as_bytes(policy=policy.SMTP))
    return saida
