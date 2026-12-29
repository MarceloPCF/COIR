"""Leitura de uma mensagem (visão mascarada para o agente) e montagem do rascunho de resposta."""

from __future__ import annotations

import hashlib
import html
import re
from dataclasses import dataclass, replace
from email import message_from_bytes, policy
from email.message import EmailMessage
from email.utils import formatdate, getaddresses, make_msgid, parseaddr, parsedate_to_datetime

from tools.suporte_email.mascara import mascarar, mascarar_endereco, primeiro_nome

LIMITE_TEXTO = 4000  # caracteres do corpo mostrados ao agente
LIMITE_ASSUNTO = 200
LIMITE_CITACAO = 3000  # caracteres do original citados no rascunho
_REMETENTE_AUTOMATICO = re.compile(
    r"^(no-?reply|do-?not-?reply|nao-?responda|mailer-daemon|postmaster|bounce)", re.IGNORECASE
)


@dataclass(frozen=True)
class Anexo:
    nome: str
    tipo: str
    tamanho: int


@dataclass(frozen=True)
class Mensagem:
    """Mensagem lida do Gmail. Os campos ``real_*`` nunca saem da máquina."""

    real_remetente: str
    #: Reply-To diferente do From (golpe comum); a resposta vai sempre ao From.
    responder_para_difere: bool
    #: Reply-To; só vale nos envios do site (ver ``do_visitante``).
    real_responder_para: str
    real_nome: str
    real_assunto: str
    real_texto: str
    message_id: str
    referencias: str
    data_iso: str
    descadastrar: bool
    envio_em_massa: bool
    resposta_automatica: bool
    anexos: tuple[Anexo, ...]


def _html_para_texto(conteudo: str) -> str:
    conteudo = re.sub(r"(?is)<(script|style|head|template).*?</\1>", " ", conteudo)
    # Texto escondido (display:none, hidden) é um caminho conhecido de instrução disfarçada.
    conteudo = re.sub(
        r"(?is)<(\w+)[^>]*(?:display\s*:\s*none|visibility\s*:\s*hidden|\shidden[\s>])[^>]*>"
        r".*?</\1>",
        " ",
        conteudo,
    )
    conteudo = re.sub(r"(?i)<br\s*/?>|</p>|</div>|</li>|</tr>", "\n", conteudo)
    conteudo = re.sub(r"<[^>]+>", " ", conteudo)
    return html.unescape(conteudo)


def _sem_citacao(texto: str) -> str:
    """Corta o histórico citado ("Em ..., Fulano escreveu:" e linhas com ">")."""
    linhas: list[str] = []
    for linha in texto.splitlines():
        if re.match(r"^\s*(Em .+ escreveu:|On .+ wrote:|-----\s*Original Message)", linha):
            break
        if linha.lstrip().startswith(">"):
            continue
        linhas.append(linha.rstrip())
    return re.sub(r"\n{3,}", "\n\n", "\n".join(linhas)).strip()


def _conteudo(parte: EmailMessage) -> str:
    """Texto da parte; charset desconhecido ou bytes inválidos não derrubam a rodada."""
    try:
        return str(parte.get_content())
    except (LookupError, UnicodeError, ValueError, KeyError):
        carga = parte.get_payload(decode=True)
        return carga.decode("utf-8", "replace") if isinstance(carga, bytes) else ""


def _cabecalho(msg: EmailMessage, nome: str) -> str:
    try:
        return str(msg.get(nome, "") or "")
    except (ValueError, TypeError, IndexError):
        return ""


def ler(bruto: bytes) -> Mensagem:
    msg = message_from_bytes(bruto, policy=policy.default)
    if not isinstance(msg, EmailMessage):
        raise TypeError("message_from_bytes com policy.default devolve EmailMessage")
    nome, remetente = parseaddr(_cabecalho(msg, "From"))
    responder = getaddresses([_cabecalho(msg, "Reply-To")])
    responder_para = responder[0][1].lower() if responder and responder[0][1] else ""

    texto = ""
    corpo = msg.get_body(preferencelist=("plain", "html"))
    if isinstance(corpo, EmailMessage):
        conteudo = _conteudo(corpo)
        texto = conteudo if corpo.get_content_subtype() == "plain" else _html_para_texto(conteudo)

    anexos: list[Anexo] = []
    for parte in msg.iter_attachments():
        if not isinstance(parte, EmailMessage):
            continue
        try:
            carga = parte.get_payload(decode=True)
        except (ValueError, LookupError):
            carga = None
        anexos.append(
            Anexo(
                nome=str(parte.get_filename() or "(sem nome)"),
                tipo=parte.get_content_type(),
                tamanho=len(carga) if isinstance(carga, bytes) else 0,
            )
        )

    data = _cabecalho(msg, "Date")
    try:
        data_iso = parsedate_to_datetime(data).isoformat() if data else ""
    except (TypeError, ValueError, IndexError):
        data_iso = ""

    precedencia = _cabecalho(msg, "Precedence").lower()
    auto = (_cabecalho(msg, "Auto-Submitted") or "no").lower()
    automatica = (
        auto != "no"
        or bool(_cabecalho(msg, "X-Autoreply") or _cabecalho(msg, "X-Autorespond"))
        or bool(_cabecalho(msg, "X-Auto-Response-Suppress"))
        or bool(_REMETENTE_AUTOMATICO.match(remetente))
    )
    remetente = remetente.lower()
    return Mensagem(
        real_remetente=remetente,
        responder_para_difere=bool(responder_para) and responder_para != remetente,
        real_responder_para=responder_para,
        real_nome=nome,
        real_assunto=_cabecalho(msg, "Subject"),
        real_texto=texto,
        message_id=_cabecalho(msg, "Message-ID").strip(),
        referencias=_cabecalho(msg, "References").strip(),
        data_iso=data_iso,
        descadastrar=msg.get("List-Unsubscribe") is not None,
        envio_em_massa=precedencia in ("bulk", "list", "junk"),
        resposta_automatica=automatica,
        anexos=tuple(anexos),
    )


def do_visitante(m: Mensagem) -> Mensagem:
    """Envio do site como se a pessoa tivesse escrito direto: o remetente passa a ser ela.

    Só para mensagem que ``regras.eh_formulario_site`` confirmou. Sem e-mail no formulário não há
    a quem responder, e a mensagem fica como automática.
    """
    pessoa = m.real_responder_para
    return replace(
        m,
        real_remetente=pessoa,
        real_nome="",
        responder_para_difere=False,
        descadastrar=False,
        envio_em_massa=False,
        resposta_automatica=not pessoa,
    )


def visao_mascarada(m: Mensagem, *, conta: str, limite: int = LIMITE_TEXTO) -> dict[str, object]:
    """O que o agente pode ver da mensagem."""
    manter = frozenset({conta.lower()})
    texto = mascarar(_sem_citacao(m.real_texto), manter_emails=manter)
    cortado = len(texto) > limite
    return {
        "remetente": mascarar_endereco(m.real_remetente),
        "primeiro_nome": primeiro_nome(m.real_nome),
        "assunto": mascarar(m.real_assunto, manter_emails=manter)[:LIMITE_ASSUNTO],
        "data": m.data_iso,
        "texto": texto[:limite] + ("\n[... texto cortado ...]" if cortado else ""),
        "anexos": [
            {"nome": mascarar(a.nome), "tipo": a.tipo, "kb": round(a.tamanho / 1024)}
            for a in m.anexos
        ],
        "resposta_automatica": m.resposta_automatica,
        "responder_para_difere": m.responder_para_difere,
    }


@dataclass(frozen=True)
class Assinatura:
    """Texto (versão sem HTML) e, opcionalmente, a imagem da assinatura em HTML."""

    texto: str
    logo_url: str = ""
    largura: int = 96
    altura: int = 25

    def em_texto(self) -> str:
        return f"-- \n{self.texto.strip()}"

    def em_html(self) -> str:
        if not self.logo_url.startswith("https://"):
            return _assinatura_texto_html(self.texto)
        return (
            f'<div>-- <br><img src="{html.escape(self.logo_url, quote=True)}" '
            f'width="{self.largura}" height="{self.altura}" alt="COIR"></div>'
        )


COR_NOME = "#102A43"  # marinho do COIR (coir/ui/tema.py, lateral/topo)
COR_LINHA = "#52606D"  # cinza-azulado (tinta_suave)


def _assinatura_texto_html(texto: str) -> str:
    """Assinatura só de texto: 1ª linha (o nome) em negrito marinho; as demais menores, em
    cinza-azulado, com o site como link curto ("coir.com.br")."""
    linhas = [linha.strip() for linha in texto.strip().splitlines() if linha.strip()]
    if not linhas:
        return ""
    nome = f'<span style="font-weight:bold;color:{COR_NOME}">{html.escape(linhas[0])}</span>'
    partes = [nome]
    for linha in linhas[1:]:
        if re.fullmatch(r"https?://\S+", linha):
            curto = re.sub(r"^https?://(www\.)?", "", linha).rstrip("/")
            conteudo = (
                f'<a href="{html.escape(linha, quote=True)}" '
                f'style="color:{COR_LINHA};text-decoration:none">{html.escape(curto)}</a>'
            )
        else:
            conteudo = html.escape(linha)
        partes.append(f'<span style="font-size:13px;color:{COR_LINHA}">{conteudo}</span>')
    return f"<div>-- <br>{'<br>'.join(partes)}</div>"


def paragrafos_html(texto: str) -> str:
    """Texto simples -> HTML: parágrafos por linha em branco, <br> nas quebras, links clicáveis."""

    def _linha(linha: str) -> str:
        # O endereço não leva a pontuação do fim: "(https://x.html)." abriria outra página.
        partes = re.split(r"(https?://[^\s<>\"]*[^\s<>\".,;:!?)\]])", linha)
        return "".join(
            f'<a href="{html.escape(parte)}">{html.escape(parte)}</a>'
            if i % 2
            else html.escape(parte)
            for i, parte in enumerate(partes)
        )

    blocos = [b for b in re.split(r"\n\s*\n", texto.strip()) if b.strip()]
    return "".join(
        "<p>" + "<br>".join(_linha(linha) for linha in bloco.splitlines()) + "</p>"
        for bloco in blocos
    )


def montar_rascunho(original: Mensagem, *, conta: str, texto: str, assinatura: Assinatura) -> bytes:
    """Resposta no mesmo fio (In-Reply-To/References), com o original citado no fim.

    Vai sempre para o From: um Reply-To diferente (que o remetente controla) não é seguido.
    """
    resposta = EmailMessage()
    resposta["From"] = f"COIR <{conta}>"
    resposta["To"] = original.real_remetente
    assunto = original.real_assunto.strip()
    if not re.match(r"(?i)^(re|res|resp)\s*:", assunto):
        assunto = f"Re: {assunto}"
    resposta["Subject"] = assunto
    resposta["Date"] = formatdate(localtime=True)
    resposta["Message-ID"] = make_msgid(domain=conta.rsplit("@", 1)[-1])
    if original.message_id:
        resposta["In-Reply-To"] = original.message_id
        resposta["References"] = f"{original.referencias} {original.message_id}".strip()

    trecho = _sem_citacao(original.real_texto)
    if len(trecho) > LIMITE_CITACAO:
        trecho = trecho[:LIMITE_CITACAO] + "\n[...]"
    citado = "\n".join(f"> {linha}" for linha in trecho.splitlines())
    cabecalho = f"{original.real_nome or original.real_remetente} escreveu:"
    corpo = f"{texto.strip()}\n\n{assinatura.em_texto()}\n\n{cabecalho}\n{citado}\n"
    resposta.set_content(corpo)
    resposta.add_alternative(
        f"<div>{paragrafos_html(texto)}{assinatura.em_html()}<br>"
        f"<div>{html.escape(cabecalho)}</div>"
        '<blockquote style="margin:0 0 0 .8ex;border-left:1px solid #ccc;padding-left:1ex">'
        f"{paragrafos_html(trecho)}</blockquote></div>",
        subtype="html",
    )
    return resposta.as_bytes(policy=policy.SMTP)


def montar_aviso_interno(*, conta: str, assunto: str, texto: str) -> tuple[str, bytes]:
    """(Message-ID, mensagem) da conta para ela mesma; o mesmo conteúdo dá o mesmo Message-ID."""
    resumo = hashlib.sha256(f"{assunto}\n{texto}".encode()).hexdigest()[:32]
    message_id = f"<redes-{resumo}@{conta.rsplit('@', 1)[-1]}>"
    aviso = EmailMessage()
    aviso["From"] = f"COIR <{conta}>"
    aviso["To"] = conta
    aviso["Subject"] = assunto
    aviso["Date"] = formatdate(localtime=True)
    aviso["Message-ID"] = message_id
    aviso.set_content(texto.strip() + "\n")
    aviso.add_alternative(f"<div>{paragrafos_html(texto)}</div>", subtype="html")
    return message_id, aviso.as_bytes(policy=policy.SMTP)
