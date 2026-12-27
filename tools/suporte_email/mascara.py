"""Máscara de dados pessoais no texto dos e-mails antes de o Claude ler.

A ordem importa: links e e-mails primeiro (têm dígitos e podem carregar tokens), depois os
identificadores mais longos (CNPJ antes de CPF) e, por último, qualquer sequência longa de dígitos
que tenha sobrado. Valores em reais ("R$ 1.234,56"), datas, anos ("2025-2026") e versões
("3.1.1") ficam como estão, para não atrapalhar dúvidas fiscais e de uso.

Limite conhecido: nomes de pessoas e endereços no corpo não são mascarados (regex não resolve).
O agente vê no máximo o primeiro nome do remetente, para a saudação.
"""

from __future__ import annotations

import re
from urllib.parse import urlsplit

#: Marcas que a máscara põe no texto; um rascunho que contenha alguma delas é recusado.
MARCAS = (
    "[LINK",
    "[E-MAIL]",
    "[CNPJ]",
    "[CPF]",
    "[RG]",
    "[CONTA]",
    "[CEP]",
    "[TELEFONE]",
    "[CHAVE]",
    "[NÚMERO]",
)

_URL = re.compile(r"\b(?:https?://|www\.)[^\s<>\"')\]]+", re.IGNORECASE)
_EMAIL = re.compile(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+", re.UNICODE)
_EMAIL_DISFARCADO = re.compile(
    r"[\w.+-]+\s*(?:\(at\)|\[at\]|\(arroba\)|\[arroba\]|\sat\s|\sarroba\s)\s*[\w-]+"
    r"(?:\s*(?:\.|\(dot\)|\[dot\]|\(ponto\)|\sdot\s|\sponto\s)\s*[\w-]+)+",
    re.IGNORECASE,
)
_CHAVE = re.compile(
    r"\b[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}\b"
)
_CNPJ = re.compile(r"(?<!\d)\d{2}[.\s]?\d{3}[.\s]?\d{3}[/\s]?\d{4}[-.\s]?\d{2}(?!\d)")
# CPF com traço ou barra antes do dígito final: é CPF, venha o que vier depois.
_CPF_COM_TRACO = re.compile(
    r"(?<!\d)\d{3}[.\s,-]?\d{3}[.\s,-]?\d{3}\s?[-\u2010-\u2014/]\s?\d{2}(?!\d)"
)
# CPF sem o traço: só pontos, espaços, vírgulas entre os grupos ou nada. Vírgula seguida de 1 ou 2
# dígitos é valor em reais e fica como está; qualquer outra vírgula é da frase.
_CPF = re.compile(r"(?<!\d)\d{3}[.\s,]?\d{3}[.\s,]?\d{3}[.\s]?\d{2}(?!\d|,\d{1,2}(?!\d))")
_RG = re.compile(r"(?<!\d)\d{1,2}\.\d{3}\.\d{3}-[\dxX](?![\dxX])")
# Conta no padrão das notas ("85-0 000000000") e conta/agência com dígito ("12345-6").
_CONTA_NOTA = re.compile(r"(?<!\d)\d{1,4}-\d\s+\d{4,12}(?!\d)")
_CONTA_DIGITO = re.compile(r"(?<![\d.,/-])\d{4,12}-[\dxX](?![\dxX/-])")
_CEP = re.compile(r"(?<!\d)\d{5}-\d{3}(?!\d)")
_TELEFONE = re.compile(r"(?:\+?55[\s.-]?)?\(?(?<!\d)\d{2}\)?[\s.-]?9?\d{4}[\s.-]?\d{4}(?!\d)")
_CELULAR_LOCAL = re.compile(r"(?<!\d)9\s?\d{4}[-\s]\d{4}(?!\d)")
_NUMERO_LONGO = re.compile(r"(?<!\d)\d{7,}(?!\d)")
_NOME = re.compile(r"^[A-Za-zÀ-ÖØ-öø-ÿ]{2,20}$")


def _link(m: re.Match[str]) -> str:
    url = m.group(0)
    host = urlsplit(url if "://" in url else "http://" + url).hostname or "?"
    return f"[LINK {host.lower()}]"


def mascarar(texto: str, *, manter_emails: frozenset[str] = frozenset()) -> str:
    """Troca dados pessoais por marcas. ``manter_emails`` (minúsculas) ficam como estão."""

    def _email(m: re.Match[str]) -> str:
        return m.group(0) if m.group(0).lower() in manter_emails else "[E-MAIL]"

    texto = _URL.sub(_link, texto)
    texto = _EMAIL.sub(_email, texto)
    texto = _EMAIL_DISFARCADO.sub("[E-MAIL]", texto)
    texto = _CHAVE.sub("[CHAVE]", texto)
    texto = _CNPJ.sub("[CNPJ]", texto)
    texto = _CPF_COM_TRACO.sub("[CPF]", texto)
    texto = _CPF.sub("[CPF]", texto)
    texto = _RG.sub("[RG]", texto)
    texto = _CONTA_NOTA.sub("[CONTA]", texto)
    texto = _CEP.sub("[CEP]", texto)
    texto = _TELEFONE.sub("[TELEFONE]", texto)
    texto = _CELULAR_LOCAL.sub("[TELEFONE]", texto)
    texto = _CONTA_DIGITO.sub("[CONTA]", texto)
    return _NUMERO_LONGO.sub("[NÚMERO]", texto)


def mascarar_endereco(endereco: str) -> str:
    """``fulano.tal@gmail.com`` -> ``f***@gmail.com`` (o domínio ajuda a classificar)."""
    if "@" not in endereco:
        return "***"
    local, dominio = endereco.rsplit("@", 1)
    return f"{local[:1]}***@{dominio.lower()}"


def primeiro_nome(nome_exibicao: str) -> str:
    """Só o primeiro nome do remetente, para a saudação; vazio se não parecer um nome."""
    partes = nome_exibicao.strip().strip('"').split()
    if not partes:
        return ""
    nome = partes[0].strip(",.;")
    return nome.capitalize() if _NOME.match(nome) else ""


def contem_marca(texto: str) -> str | None:
    """Devolve a primeira marca de máscara encontrada no texto, se houver."""
    for marca in MARCAS:
        if marca in texto:
            return marca
    return None
