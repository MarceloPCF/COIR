"""Cliente IMAP mínimo do Gmail (biblioteca padrão), com as extensões X-GM-*.

Trabalha na pasta "Todos os e-mails" (atributo ``\\All``), onde cada mensagem aparece uma vez
e os rótulos são a extensão ``X-GM-LABELS``. Pastas especiais (lixeira, spam, rascunhos) são
descobertas pelos atributos SPECIAL-USE, porque o nome muda com o idioma da conta.

Nada aqui apaga definitivamente nem envia: "lixeira" é mover para ``\\Trash`` (o Gmail guarda
30 dias) e a resposta é um rascunho gravado com APPEND na pasta ``\\Drafts``.
"""

from __future__ import annotations

import base64
import imaplib
import logging
import re
import time
from collections.abc import Callable
from dataclasses import dataclass
from datetime import UTC, datetime, timedelta, timezone
from types import TracebackType

from tools.suporte_email.config import ErroSuporteEmail

_log = logging.getLogger(__name__)

SERVIDOR = "imap.gmail.com"
LIMITE_CORPO = 10 * 1024 * 1024  # acima disso, só o cabeçalho é lido
LOTE_UIDS = 200  # UIDs por FETCH (limite de linha de comando do Gmail)
_MESES = ("Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec")


# ------------------------------------------------------------ UTF-7 modificado (RFC 3501)


def codificar_mutf7(texto: str) -> str:
    saida: list[str] = []
    pendente: list[str] = []

    def _descarregar() -> None:
        if pendente:
            bruto = "".join(pendente).encode("utf-16-be")
            b64 = base64.b64encode(bruto).decode("ascii").rstrip("=").replace("/", ",")
            saida.append(f"&{b64}-")
            pendente.clear()

    for ch in texto:
        if 0x20 <= ord(ch) <= 0x7E:
            _descarregar()
            saida.append("&-" if ch == "&" else ch)
        else:
            pendente.append(ch)
    _descarregar()
    return "".join(saida)


def decodificar_mutf7(texto: str) -> str:
    def _trecho(m: re.Match[str]) -> str:
        corpo = m.group(1)
        if not corpo:
            return "&"
        b64 = corpo.replace(",", "/") + "=" * (-len(corpo) % 4)
        return base64.b64decode(b64).decode("utf-16-be")

    return re.sub(r"&([^-]*)-", _trecho, texto)


def citar(texto: str) -> str:
    """String IMAP entre aspas (já em UTF-7 modificado quando é nome de pasta/rótulo)."""
    return '"' + texto.replace("\\", "\\\\").replace('"', '\\"') + '"'


def citar_rotulo(rotulo: str) -> str:
    if rotulo.startswith("\\"):  # rótulo de sistema (\Inbox, \Important...)
        return rotulo
    return citar(codificar_mutf7(rotulo))


def data_interna_iso(valor: str) -> str:
    """``13-Nov-2026 10:00:00 -0300`` -> ISO em UTC (sem depender do locale do Windows)."""
    m = re.fullmatch(
        r"\s*(\d{1,2})-(\w{3})-(\d{4}) (\d{2}):(\d{2}):(\d{2}) ([+-])(\d{2})(\d{2})", valor
    )
    if not m or m.group(2) not in _MESES:
        raise ErroSuporteEmail(f"INTERNALDATE inesperada: {valor!r}")
    dia, mes, ano, hh, mi, ss, sinal, fh, fm = m.groups()
    deslocamento = timedelta(hours=int(fh), minutes=int(fm)) * (1 if sinal == "+" else -1)
    local = datetime(
        int(ano),
        _MESES.index(mes) + 1,
        int(dia),
        int(hh),
        int(mi),
        int(ss),
        tzinfo=timezone(deslocamento),
    )
    return local.astimezone(UTC).isoformat()


# ------------------------------------------------------------ análise das respostas


@dataclass(frozen=True)
class Metadados:
    uid: str
    msgid: str
    thrid: str
    rotulos: tuple[str, ...]
    flags: tuple[str, ...]
    tamanho: int
    #: Quando o Gmail recebeu a mensagem (INTERNALDATE), ISO em UTC; "" se não veio.
    recebido: str = ""


def _achatar(dados: list[object]) -> list[str]:
    """Junta as partes de cada resposta FETCH, trocando literais ``{n}`` por strings citadas."""
    linhas: list[str] = []
    atual = ""
    for item in dados:
        if isinstance(item, tuple):
            cabeca = bytes(item[0]).decode("utf-8", "replace")  # type: ignore[arg-type]
            literal = bytes(item[1]).decode("utf-8", "replace")  # type: ignore[arg-type]
            if re.match(r"^\d+ \(", cabeca) and atual:
                linhas.append(atual)
                atual = ""
            atual += re.sub(r"\{\d+\}$", "", cabeca) + citar(literal)
        elif isinstance(item, bytes):
            texto = item.decode("utf-8", "replace")
            if re.match(r"^\d+ \(", texto):
                if atual:
                    linhas.append(atual)
                atual = texto
            else:
                atual += texto
    if atual:
        linhas.append(atual)
    return linhas


def _lista_entre_parenteses(texto: str, chave: str) -> list[str]:
    """Itens da lista ``CHAVE (a "b c" \\d)``, respeitando aspas."""
    inicio = texto.find(chave + " (")
    if inicio < 0:
        return []
    i = inicio + len(chave) + 2
    itens: list[str] = []
    while i < len(texto):
        ch = texto[i]
        if ch == ")":
            return itens
        if ch == " ":
            i += 1
        elif ch == '"':
            j = i + 1
            buf: list[str] = []
            while j < len(texto) and texto[j] != '"':
                if texto[j] == "\\" and j + 1 < len(texto):
                    j += 1
                buf.append(texto[j])
                j += 1
            itens.append("".join(buf))
            i = j + 1
        else:
            m = re.match(r"[^\s()]+", texto[i:])
            if not m:
                break
            itens.append(m.group(0))
            i += len(m.group(0))
    raise ErroSuporteEmail(f"Resposta IMAP inesperada em {chave}: {texto[:120]!r}")


def analisar_metadados(dados: list[object]) -> list[Metadados]:
    saida: list[Metadados] = []
    for linha in _achatar(dados):
        data = re.search(r'\bINTERNALDATE "([^"]*)"', linha)
        # Campos escalares procurados fora das strings citadas (um rótulo "UID 5" não engana).
        escalares = re.sub(r'"(?:[^"\\]|\\.)*"', '""', linha)
        uid = re.search(r"\bUID (\d+)", escalares)
        msgid = re.search(r"\bX-GM-MSGID (\d+)", escalares)
        thrid = re.search(r"\bX-GM-THRID (\d+)", escalares)
        tamanho = re.search(r"\bRFC822\.SIZE (\d+)", escalares)
        if not msgid:
            continue  # FETCH não solicitado (ex.: só FLAGS de outra mensagem)
        if not (uid and thrid):
            raise ErroSuporteEmail(f"Resposta FETCH sem UID/X-GM-THRID: {linha[:120]!r}")
        rotulos = tuple(decodificar_mutf7(r) for r in _lista_entre_parenteses(linha, "X-GM-LABELS"))
        saida.append(
            Metadados(
                uid=uid.group(1),
                msgid=msgid.group(1),
                thrid=thrid.group(1),
                rotulos=rotulos,
                flags=tuple(_lista_entre_parenteses(linha, "FLAGS")),
                tamanho=int(tamanho.group(1)) if tamanho else 0,
                recebido=data_interna_iso(data.group(1)) if data else "",
            )
        )
    return saida


def analisar_lista(linha: bytes) -> tuple[tuple[str, ...], str]:
    """``(\\HasNoChildren \\Trash) "/" "[Gmail]/Lixeira"`` -> (atributos, nome decodificado)."""
    texto = linha.decode("utf-8", "replace")
    m = re.match(r'^\((?P<attrs>[^)]*)\)\s+(?:"[^"]*"|NIL)\s+(?P<nome>.+)$', texto)
    if not m:
        raise ErroSuporteEmail(f"Resposta LIST inesperada: {texto!r}")
    nome = m.group("nome").strip()
    if nome.startswith('"') and nome.endswith('"'):
        nome = nome[1:-1].replace('\\"', '"').replace("\\\\", "\\")
    return tuple(m.group("attrs").split()), decodificar_mutf7(nome)


# ------------------------------------------------------------ cliente


class Gmail:
    def __init__(self, conta: str, senha: str) -> None:
        self.conta = conta
        self._selecionada = ""
        try:
            self._imap = imaplib.IMAP4_SSL(SERVIDOR, 993, timeout=60)
            self._imap.login(conta, senha)
        except imaplib.IMAP4.error as erro:
            raise ErroSuporteEmail(
                f"Falha no login IMAP de {conta}: {erro}. Confira a senha de app "
                "(uv run python -m tools.suporte_email configurar) e se o IMAP está ativo."
            ) from erro
        try:
            self.pastas = self._pastas_especiais()
            for chave in ("\\All", "\\Trash", "\\Junk", "\\Drafts"):
                if chave not in self.pastas:
                    raise ErroSuporteEmail(f"Pasta especial {chave} não encontrada no Gmail.")
        except BaseException:
            self.fechar()
            raise

    def __enter__(self) -> Gmail:
        return self

    def __exit__(
        self,
        tipo: type[BaseException] | None,
        valor: BaseException | None,
        rastro: TracebackType | None,
    ) -> None:
        self.fechar()

    def fechar(self) -> None:
        """Encerra a sessão sem esconder um erro anterior (falha ao fechar só é registrada)."""
        comandos: list[Callable[[], object]] = []
        if self._selecionada:
            comandos.append(self._imap.close)
        comandos.append(self._imap.logout)
        for comando in comandos:
            try:
                comando()
            except (imaplib.IMAP4.error, OSError) as erro:
                _log.warning("IMAP: falha ao encerrar a sessão: %s", erro)
        self._selecionada = ""

    # ---------------- comandos básicos

    def _ok(self, resposta: tuple[str, list[object]], contexto: str) -> list[object]:
        tipo, dados = resposta
        if tipo != "OK":
            raise ErroSuporteEmail(f"IMAP recusou {contexto}: {dados!r}")
        return dados

    def _pastas_especiais(self) -> dict[str, str]:
        dados = self._ok(self._imap.list(), "LIST")  # type: ignore[arg-type]
        pastas: dict[str, str] = {}
        for linha in dados:
            if not isinstance(linha, bytes):
                continue
            atributos, nome = analisar_lista(linha)
            for atributo in atributos:
                if atributo in ("\\All", "\\Trash", "\\Junk", "\\Drafts", "\\Sent"):
                    pastas[atributo] = nome
        return pastas

    def selecionar(self, especial: str = "\\All") -> None:
        nome = "INBOX" if especial == "INBOX" else self.pastas[especial]
        if self._selecionada == nome:
            return
        self._ok(
            self._imap.select(citar(codificar_mutf7(nome))),  # type: ignore[arg-type]
            f"SELECT {nome}",
        )
        self._selecionada = nome

    def contar(self, especial: str) -> int:
        self.selecionar(especial)
        return len(self.buscar_bruto("ALL"))

    def buscar_bruto(self, *criterios: str) -> list[str]:
        dados = self._ok(
            self._imap.uid("SEARCH", *criterios),  # type: ignore[arg-type]
            f"SEARCH {criterios}",
        )
        primeiro = dados[0] if dados else b""
        return bytes(primeiro or b"").decode().split()  # type: ignore[arg-type]

    def buscar(self, consulta_gmail: str) -> list[str]:
        """UIDs (na pasta selecionada) da busca no idioma do Gmail (somente ASCII)."""
        if not consulta_gmail.isascii():
            raise ErroSuporteEmail("Busca X-GM-RAW só com caracteres ASCII.")
        return self.buscar_bruto("X-GM-RAW", citar(consulta_gmail))

    def uid_do_msgid(self, msgid: str) -> str | None:
        if not msgid.isdigit():
            raise ErroSuporteEmail(f"Identificador de mensagem inválido: {msgid!r}")
        uids = self.buscar_bruto("X-GM-MSGID", msgid)
        return uids[0] if uids else None

    def uids_do_fio(self, thrid: str) -> list[str]:
        if not thrid.isdigit():
            raise ErroSuporteEmail(f"Identificador de fio inválido: {thrid!r}")
        return self.buscar_bruto("X-GM-THRID", thrid)

    def metadados(self, uids: list[str]) -> list[Metadados]:
        saida: list[Metadados] = []
        for inicio in range(0, len(uids), LOTE_UIDS):
            dados = self._ok(
                self._imap.uid(  # type: ignore[arg-type]
                    "FETCH",
                    ",".join(uids[inicio : inicio + LOTE_UIDS]),
                    "(UID X-GM-MSGID X-GM-THRID X-GM-LABELS FLAGS RFC822.SIZE INTERNALDATE)",
                ),
                "FETCH metadados",
            )
            saida += analisar_metadados(dados)
        return saida

    def conteudo(self, uid: str, *, so_cabecalho: bool = False) -> bytes:
        parte = "BODY.PEEK[HEADER]" if so_cabecalho else "BODY.PEEK[]"
        dados = self._ok(
            self._imap.uid("FETCH", uid, f"({parte})"),  # type: ignore[arg-type]
            f"FETCH {parte}",
        )
        for item in dados:
            if isinstance(item, tuple):
                return bytes(item[1])  # type: ignore[arg-type]
        raise ErroSuporteEmail(f"Mensagem UID {uid} sem conteúdo na resposta.")

    # ---------------- alterações

    def rotular(self, uid: str, incluir: list[str], remover: list[str] | None = None) -> None:
        for sinal, rotulos in (("+", incluir), ("-", remover or [])):
            if rotulos:
                lista = " ".join(citar_rotulo(r) for r in rotulos)
                self._ok(
                    self._imap.uid("STORE", uid, f"{sinal}X-GM-LABELS", f"({lista})"),  # type: ignore[arg-type]
                    f"STORE {sinal}rótulo",
                )

    def arquivar(self, uid: str) -> None:
        self.rotular(uid, [], ["\\Inbox"])

    def marcar_lida(self, uid: str) -> None:
        self._ok(
            self._imap.uid("STORE", uid, "+FLAGS", "(\\Seen)"),  # type: ignore[arg-type]
            "STORE \\Seen",
        )

    def mover(self, uid: str, especial: str) -> None:
        destino = "INBOX" if especial == "INBOX" else self.pastas[especial]
        self._ok(
            self._imap.uid("MOVE", uid, citar(codificar_mutf7(destino))),  # type: ignore[arg-type]
            f"MOVE para {destino}",
        )

    def criar_rotulo(self, rotulo: str) -> None:
        tipo, dados = self._imap.create(citar(codificar_mutf7(rotulo)))
        if tipo != "OK" and "[ALREADYEXISTS]" not in repr(dados).upper():
            raise ErroSuporteEmail(f"Não consegui criar o rótulo {rotulo!r}: {dados!r}")

    def uid_do_message_id(self, message_id: str) -> str | None:
        """UID (na pasta selecionada) da mensagem com este cabeçalho Message-ID."""
        uids = self.buscar_bruto("HEADER", "Message-ID", citar(message_id))
        return uids[0] if uids else None

    def gravar_no_rotulo(self, rotulo: str, mensagem: bytes) -> None:
        """Guarda a mensagem, não lida, só no rótulo (fora da caixa de entrada). Não envia."""
        self._ok(
            self._imap.append(  # type: ignore[arg-type]
                citar(codificar_mutf7(rotulo)), "", time.time(), mensagem
            ),
            f"APPEND no rótulo {rotulo}",
        )

    def gravar_rascunho(self, mensagem: bytes) -> None:
        self._ok(
            self._imap.append(  # type: ignore[arg-type]
                citar(codificar_mutf7(self.pastas["\\Drafts"])), "(\\Draft)", time.time(), mensagem
            ),
            "APPEND rascunho",
        )
