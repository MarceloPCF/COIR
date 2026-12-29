"""Fluxo da ferramenta da caixa do suporte contra um IMAP falso, e o hook do agente.

Todos os dados são fictícios.
"""

from __future__ import annotations

import imaplib
import json
import re
from email.message import EmailMessage
from pathlib import Path
from typing import Any

import pytest
from typer.testing import CliRunner

from tools.suporte_email import __main__ as cli
from tools.suporte_email import config as cfg
from tools.suporte_email.gmail import codificar_mutf7, decodificar_mutf7
from tools.suporte_email.guarda import RAIZ, decidir, motivo_bash

CONTA = "suporte.coir@gmail.com"
PASTAS = {
    "\\All": "[Gmail]/Todos os e-mails",
    "\\Trash": "[Gmail]/Lixeira",
    "\\Junk": "[Gmail]/Spam",
    "\\Drafts": "[Gmail]/Rascunhos",
    "\\Sent": "[Gmail]/E-mails enviados",
}


def _email(de: str, assunto: str, corpo: str, **cabecalhos: str) -> bytes:
    msg = EmailMessage()
    msg["From"] = de
    msg["To"] = CONTA
    msg["Subject"] = assunto
    msg["Message-ID"] = f"<{abs(hash(assunto))}@exemplo.com>"
    for chave, valor in cabecalhos.items():
        msg[chave.replace("_", "-")] = valor
    msg.set_content(corpo)
    return msg.as_bytes()


class FakeImap:
    """O suficiente do Gmail IMAP para os comandos da ferramenta."""

    falhar_store_no_uid: str | None = None

    def __init__(self) -> None:
        self.msgs: dict[str, dict[str, Any]] = {}
        self.rascunhos: list[bytes] = []
        self.selecionada = ""
        self.comandos: list[tuple[str, ...]] = []

    def __call__(self, *_: object, **__: object) -> FakeImap:  # imaplib.IMAP4_SSL(...)
        return self

    def adicionar(self, uid: str, msgid: str, raw: bytes, *rotulos: str) -> None:
        self.msgs[uid] = {
            "msgid": msgid,
            "thrid": msgid,
            "rotulos": {"\\Inbox", *rotulos},
            "raw": raw,
            "pasta": "\\All",
        }

    # ---- protocolo
    def login(self, conta: str, senha: str) -> tuple[str, list[bytes]]:
        return "OK", [b"ok"]

    def list(self) -> tuple[str, list[bytes]]:
        linhas = [f'(\\HasNoChildren {k}) "/" "{v}"'.encode() for k, v in PASTAS.items()]
        return "OK", [b'(\\HasNoChildren) "/" "INBOX"', *linhas]

    def select(self, nome: str) -> tuple[str, list[bytes]]:
        nome = decodificar_mutf7(nome.strip('"'))
        self.selecionada = next((k for k, v in PASTAS.items() if v == nome), nome)
        return "OK", [b"1"]

    def close(self) -> tuple[str, list[bytes]]:
        return "OK", [b""]

    def logout(self) -> tuple[str, list[bytes]]:
        return "BYE", [b""]

    def create(self, nome: str) -> tuple[str, list[bytes]]:
        return "OK", [b""]

    def append(self, pasta: str, flags: str, data: float, msg: bytes) -> tuple[str, list[bytes]]:
        destino = decodificar_mutf7(pasta.strip('"'))
        if destino == "Redes sociais":
            assert flags == ""  # não lida e não é rascunho
            uid = str(9000 + len(self.msgs))
            self.adicionar(uid, uid, msg, destino)
            self.msgs[uid]["rotulos"].discard("\\Inbox")
            return "OK", [b""]
        assert destino == PASTAS["\\Drafts"]
        assert flags == "(\\Draft)"
        self.rascunhos.append(msg)
        return "OK", [b""]

    def _visiveis(self) -> dict[str, dict[str, Any]]:
        return {u: m for u, m in self.msgs.items() if m["pasta"] == self.selecionada}

    def uid(self, comando: str, *args: str) -> tuple[str, list[object]]:
        self.comandos.append((comando, *args))
        vis = self._visiveis()
        if comando == "SEARCH":
            if args[0] == "X-GM-RAW":
                consulta = args[1].strip('"')
                aba = re.search(r"category:(\w+)", consulta)
                if aba:
                    achados = [
                        u
                        for u, m in vis.items()
                        if m.get("aba") == aba.group(1)
                        and ("in:inbox" not in consulta or r"\Inbox" in m["rotulos"])
                    ]
                    return "OK", [" ".join(achados).encode()]
                achados = [u for u, m in vis.items() if "\\Inbox" in m["rotulos"]]
            elif args[0] == "X-GM-MSGID":
                achados = [u for u, m in vis.items() if m["msgid"] == args[1]]
            elif args[0] == "X-GM-THRID":
                achados = [u for u, m in vis.items() if m["thrid"] == args[1]]
            elif args[0] == "HEADER":
                alvo = f"{args[1]}: {args[2].strip(chr(34))}".encode()
                achados = [u for u, m in vis.items() if alvo in m["raw"]]
            else:
                achados = list(vis)
            return "OK", [" ".join(achados).encode()]
        if comando == "FETCH":
            uids, partes = args[0].split(","), args[1]
            saida: list[object] = []
            for i, u in enumerate(uids, 1):
                m = self.msgs[u]
                if "X-GM-MSGID" in partes:
                    rot = " ".join(
                        r if r.startswith("\\") else f'"{codificar_mutf7(r)}"'
                        for r in sorted(m["rotulos"])
                    )
                    saida.append(
                        f"{i} (X-GM-THRID {m['thrid']} X-GM-MSGID {m['msgid']} "
                        f"X-GM-LABELS ({rot}) UID {u} FLAGS () RFC822.SIZE {len(m['raw'])} "
                        f'INTERNALDATE "12-Nov-2026 10:00:00 -0300")'.encode()
                    )
                else:
                    saida += [(f"{i} (UID {u} BODY[] {{{len(m['raw'])}}}".encode(), m["raw"]), b")"]
            return "OK", saida
        if comando == "STORE":
            u, op, valor = args
            if u == self.falhar_store_no_uid:
                return "NO", [b"falha simulada"]
            if "X-GM-LABELS" in op:
                nomes = re.findall(r'"((?:[^"\\]|\\.)*)"|(\\\w+)', valor[1:-1])
                rotulos = {decodificar_mutf7(a) if a else b for a, b in nomes}
                if op.startswith("+"):
                    self.msgs[u]["rotulos"] |= rotulos
                else:
                    self.msgs[u]["rotulos"] -= rotulos
            return "OK", [b""]
        if comando == "MOVE":
            u, destino = args
            nome = decodificar_mutf7(destino.strip('"'))
            self.msgs[u]["pasta"] = next(k for k, v in PASTAS.items() if v == nome)
            self.msgs[u]["rotulos"].discard("\\Inbox")
            return "OK", [b""]
        raise AssertionError(f"comando inesperado {comando}")


@pytest.fixture
def ambiente(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> FakeImap:
    fake = FakeImap()
    monkeypatch.setattr(imaplib, "IMAP4_SSL", fake)
    monkeypatch.setenv(cfg.VAR_PASTA, str(tmp_path))
    monkeypatch.setattr(cfg, "ler_senha", lambda conta: "senha-de-teste")
    fake.adicionar(
        "11",
        "1001",
        _email(
            '"Maria Silva" <maria.silva@exemplo.com>',
            "Dúvida sobre o DARF",
            "Olá, meu CPF é 123.456.789-09. Como emito o DARF?",  # dados-pessoais: ok
            Reply_To="outra.pessoa@exemplo.com",
        ),
    )
    fake.adicionar(
        "12",
        "1002",
        _email(
            "ofertas@loja-exemplo.com",
            "Promoção imperdível",
            "Compre já",
            List_Unsubscribe="<mailto:sair@loja-exemplo.com>",
        ),
    )
    fake.adicionar(
        "13",
        "1003",
        _email("no-reply@accounts.google.com", "Alerta de segurança", "Novo login"),
    )
    return fake


def _rodar(*args: str, entrada: str | None = None) -> tuple[int, str, str]:
    resultado = CliRunner().invoke(cli.app, list(args), input=entrada)
    erro = str(resultado.exception) if resultado.exception else ""
    return resultado.exit_code, resultado.stdout, erro


PLANO = {
    "acoes": [
        {
            "id": "1001",
            "destino": "manter",
            "categoria": "uso",
            "resumo": "Como emitir o DARF",
            "rascunho": "Olá, Maria!\n\nNa tela DARF, use Emitir.",
        },
        {"id": "1002", "destino": "lixeira", "resumo": "Propaganda de loja"},
        {
            "id": "1003",
            "destino": "arquivar",
            "categoria": "conta",
            "resumo": "Alerta de login",
            "marcar_lida": True,
        },
    ]
}


def test_novos_mascarado_e_aplicar(ambiente: FakeImap) -> None:
    codigo, saida, erro = _rodar("novos")
    assert codigo == 0, erro
    novos = json.loads(saida)["novos"]
    assert [n["id"] for n in novos] == ["1001", "1002", "1003"]
    assert "123.456" not in saida and "maria.silva" not in saida
    assert novos[0]["responder_para_difere"] is True
    assert novos[1]["pode_responder"] is False
    assert novos[2]["remetente_protegido"] is True
    assert novos[0]["recebido"] == "2026-11-12T13:00:00+00:00"

    codigo, saida, erro = _rodar("aplicar", "-", entrada=json.dumps(PLANO))
    assert codigo == 0, erro
    resumo = json.loads(saida)
    assert (resumo["rascunho"], resumo["lixeira"], resumo["ok"]) == (1, 1, 1)

    assert len(ambiente.rascunhos) == 1
    rascunho = ambiente.rascunhos[0].decode()
    assert "To: maria.silva@exemplo.com" in rascunho  # o From, nunca o Reply-To
    assert "outra.pessoa" not in rascunho
    assert "Suporte/Dúvida de uso" in ambiente.msgs["11"]["rotulos"]
    assert "Agente/Rascunho pronto" in ambiente.msgs["11"]["rotulos"]
    assert ambiente.msgs["12"]["pasta"] == "\\Trash"
    assert "\\Inbox" not in ambiente.msgs["13"]["rotulos"]

    # Reaplicar o mesmo plano é recusado inteiro: nenhum rascunho duplicado.
    codigo, _, erro = _rodar("aplicar", "-", entrada=json.dumps(PLANO))
    assert codigo != 0 and "já foi tratada" in erro
    assert len(ambiente.rascunhos) == 1

    # O próximo 'novos' não mostra o que já foi tratado.
    codigo, saida, _ = _rodar("novos")
    assert json.loads(saida)["novos"] == []


def test_remetente_protegido_nao_vai_para_lixeira(ambiente: FakeImap) -> None:
    _rodar("novos")
    plano = {"acoes": [{"id": "1003", "destino": "spam", "resumo": "x"}]}
    codigo, _, erro = _rodar("aplicar", "-", entrada=json.dumps(plano))
    assert codigo != 0 and "protegido" in erro
    assert ambiente.msgs["13"]["pasta"] == "\\All"


def test_propaganda_de_plataforma_na_aba_promocoes_vai_para_a_lixeira(ambiente: FakeImap) -> None:
    ambiente.adicionar(
        "14",
        "1004",
        _email(
            "news@formspree.io",
            "Novidades do mês",
            "Conheça o plano Pro",
            List_Unsubscribe="<mailto:sair@formspree.io>",
        ),
    )
    ambiente.msgs["14"]["aba"] = "promotions"
    codigo, saida, erro = _rodar("novos")
    assert codigo == 0, erro
    vistos = {n["id"]: n for n in json.loads(saida)["novos"]}
    assert vistos["1004"]["remetente_protegido"] is True
    assert vistos["1004"]["aba_promocoes"] is True
    assert vistos["1003"]["aba_promocoes"] is False

    # Protegido fora da aba Promoções continua sem poder ir para a lixeira.
    plano = {"acoes": [{"id": "1003", "destino": "lixeira", "resumo": "x"}]}
    codigo, _, erro = _rodar("aplicar", "-", entrada=json.dumps(plano))
    assert codigo != 0 and "protegido" in erro
    # Nem propaganda de plataforma vai para o spam.
    plano = {"acoes": [{"id": "1004", "destino": "spam", "resumo": "x"}]}
    codigo, _, erro = _rodar("aplicar", "-", entrada=json.dumps(plano))
    assert codigo != 0 and "protegido" in erro

    plano = {"acoes": [{"id": "1004", "destino": "lixeira", "resumo": "Newsletter"}]}
    codigo, _, erro = _rodar("aplicar", "-", entrada=json.dumps(plano))
    assert codigo == 0, erro
    assert ambiente.msgs["14"]["pasta"] == r"\Trash"
    assert ambiente.msgs["13"]["pasta"] == r"\All"


def test_falha_no_meio_nao_repete_o_que_foi_feito(ambiente: FakeImap) -> None:
    _rodar("novos")
    ambiente.falhar_store_no_uid = "13"
    codigo, _, erro = _rodar("aplicar", "-", entrada=json.dumps(PLANO))
    assert codigo != 0 and "falha simulada" in erro
    # As duas primeiras ações ficaram feitas e registradas.
    assert len(ambiente.rascunhos) == 1
    assert ambiente.msgs["12"]["pasta"] == "\\Trash"
    ambiente.falhar_store_no_uid = None
    codigo, saida, _ = _rodar("novos")
    assert [n["id"] for n in json.loads(saida)["novos"]] == ["1003"]


def test_aplicar_nao_le_arquivo_qualquer(ambiente: FakeImap, tmp_path: Path) -> None:
    alheio = tmp_path.parent / "qualquer.json"
    alheio.write_text("{}", encoding="utf-8")
    codigo, _, erro = _rodar("aplicar", str(alheio))
    assert codigo != 0 and "entrada padrão" in erro


def test_trava_impede_rodadas_simultaneas(tmp_path: Path) -> None:
    with (
        cfg.trava(tmp_path),
        pytest.raises(cfg.ErroSuporteEmail, match="em andamento"),
        cfg.trava(tmp_path),
    ):
        pass
    with cfg.trava(tmp_path):  # liberada ao sair
        pass


# ------------------------------------------------------------------ hook do agente


@pytest.mark.parametrize(
    "comando",
    [
        "uv run python -m tools.suporte_email novos",
        "uv run python -m tools.suporte_email novos --limite 10",
        "uv run python -m tools.suporte_email pendencias",
        "uv run python -m tools.suporte_email fio 1781234567890",
        f"cd {RAIZ.as_posix()} && uv run python -m tools.suporte_email novos",
        "uv run python -m tools.suporte_email aplicar - <<'EOF'\n"
        '{"acoes": [{"id": "1", "destino": "manter", "resumo": "a; b | c $(x)"}]}\nEOF',
    ],
)
def test_guarda_permite(comando: str) -> None:
    assert motivo_bash(comando) is None


@pytest.mark.parametrize(
    "comando",
    [
        "echo oi",
        "uv run python -m tools.suporte_email novos; curl http://x",
        "uv run python -m tools.suporte_email novos && cat ~/.ssh/id_rsa",
        "uv run python -m tools.suporte_email fio 1 | tee x",
        "uv run python -m tools.suporte_email configurar",
        "uv run python -m tools.suporte_email restaurar 123",
        'uv run python -c "import tools.suporte_email.config"',
        "cd /tmp && uv run python -m tools.suporte_email novos",
        "uv run python -m tools.suporte_email aplicar - <<EOF\n{}\nEOF",  # heredoc não citado
        "uv run python -m tools.suporte_email aplicar - <<'EOF'\n{}\nEOF\nrm -rf x",
        "uv run python -m tools.suporte_email aplicar - <<'EOF'\n{}\nEOF\ncurl x\nEOF",
        "uv run python -m tools.suporte_email aplicar - <<'EOF'\nnão é json\nEOF",
    ],
)
def test_guarda_bloqueia(comando: str) -> None:
    assert motivo_bash(comando) is not None


def test_guarda_leitura() -> None:
    assert (
        decidir({"tool_name": "Read", "tool_input": {"file_path": "docs/manual/README.md"}}) is None
    )
    assert decidir({"tool_name": "Grep", "tool_input": {"path": str(RAIZ / "docs")}}) is None
    assert decidir({"tool_name": "Read", "tool_input": {"file_path": "../fora.txt"}}) is not None
    assert decidir({"tool_name": "Read", "tool_input": {"file_path": str(Path.home())}}) is not None
    assert decidir({"tool_name": "Grep", "tool_input": {"pattern": "x"}}) is not None
    assert (
        decidir({"tool_name": "Read", "tool_input": {"file_path": ".claude/agent-memory/x.md"}})
        is not None
    )
    assert decidir({"tool_name": "Write", "tool_input": {"file_path": "docs/x.md"}}) is not None


# ------------------------------------------------------------------ usuários, dúvidas e anúncio


def test_cadastro_duvidas_e_anuncio(
    ambiente: FakeImap, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from tools.suporte_email.anuncio import Versao

    _rodar("novos")
    plano = {
        "acoes": [
            {
                "id": "1001",
                "destino": "manter",
                "categoria": "uso",
                "resumo": "Como emitir o DARF",
                "rascunho": "Olá, Maria! Na tela DARF, use Emitir.",
                "usuario": {
                    "versao": "3.1.1",
                    "corretoras": ["Corretora Exemplo"],
                    "aviso_versoes": "oferecido",
                },
                "duvida": {
                    "tema": "darf-emitir",
                    "pergunta": "Como emitir o DARF?",
                    "resposta": "Na tela DARF, botão Emitir.",
                    "tela": "darf",
                },
            }
        ]
    }
    codigo, saida, erro = _rodar("aplicar", "-", entrada=json.dumps(plano))
    assert codigo == 0, erro
    assert json.loads(saida)["duvidas"] == 1

    codigo, saida, _ = _rodar("usuarios")
    dados = json.loads(saida)
    assert "maria.silva" not in saida
    (usuario,) = dados["usuarios"]
    assert usuario["remetente"] == "m***@exemplo.com"
    assert (usuario["versao_coir"], usuario["aviso_versoes"]) == ("3.1.1", "oferecido")
    assert dados["resumo"]["total"] == 1

    codigo, saida, _ = _rodar("duvidas")
    (duvida,) = json.loads(saida)["duvidas"]
    assert (duvida["tema"], duvida["vezes"], duvida["telas"]) == ("darf-emitir", 1, ["darf"])

    # Nova mensagem do mesmo remetente: o 'novos' mostra o histórico do usuário.
    ambiente.adicionar(
        "14", "1004", _email('"Maria Silva" <maria.silva@exemplo.com>', "Outra dúvida", "Oi")
    )
    codigo, saida, _ = _rodar("novos")
    (nova,) = [n for n in json.loads(saida)["novos"] if n["id"] == "1004"]
    assert nova["usuario"]["contatos"] == 1 and nova["usuario"]["aviso_versoes"] == "oferecido"

    # Anúncio: a 1ª consulta só grava a referência; versão nova vira rascunho em cópia oculta.
    versao = Versao(tag="v3.1.1", nome="3.1.1", publicada_em="", url="", notas="- Correções")
    monkeypatch.setattr(cli, "ultima_versao", lambda: versao)
    codigo, saida, _ = _rodar("anunciar-versao")
    assert json.loads(saida)["nova"] is False
    _rodar("usuario-aviso", usuario["id"], "sim")
    monkeypatch.setattr(cli, "ultima_versao", lambda: versao.model_copy(update={"tag": "v3.1.2"}))
    rascunhos_antes = len(ambiente.rascunhos)
    codigo, saida, erro = _rodar("anunciar-versao")
    assert codigo == 0, erro
    assert json.loads(saida) == {
        "versao": "v3.1.2",
        "nova": True,
        "inscritos": 1,
        "rascunhos": 1,
        "sem_resumo": True,
    }
    (relatorio,) = (tmp_path / "relatorios").glob("????-??-??.md")
    assert 'não têm um bloco "Em resumo"' in relatorio.read_text(encoding="utf-8")
    anuncio = ambiente.rascunhos[rascunhos_antes].decode()
    assert "Bcc: maria.silva@exemplo.com" in anuncio
    assert f"To: {CONTA}" in anuncio
    assert "Subject: COIR 3.1.2" in anuncio and "SAIR" in anuncio
    # Idempotente: a mesma versão não gera outro rascunho.
    _rodar("anunciar-versao")
    assert len(ambiente.rascunhos) == rascunhos_antes + 1


def test_usuario_e_duvida_so_em_mensagem_de_usuario(ambiente: FakeImap) -> None:
    _rodar("novos")
    plano = {
        "acoes": [
            {
                "id": "1003",
                "destino": "arquivar",
                "categoria": "conta",
                "resumo": "x",
                "usuario": {"aviso_versoes": "sim"},
            }
        ]
    }
    codigo, _, erro = _rodar("aplicar", "-", entrada=json.dumps(plano))
    assert codigo != 0 and "só em mensagem de usuário" in erro


def test_sugestoes_para_o_site() -> None:
    from tools.suporte_email.duvidas import Memoria, perguntas_do_site, sugestoes_para_o_site

    html = (
        '<section id="duvidas"><h3>O COIR é gratuito?</h3><p>Sim.</p>'
        "<h3>Como atualizo para uma versão nova?</h3></section>"
    )
    publicadas = perguntas_do_site(html)
    assert publicadas == ["O COIR é gratuito?", "Como atualizo para uma versão nova?"]
    memoria = Memoria()
    for _ in range(2):
        memoria.registrar(
            tema="atualizar",
            pergunta="Como atualizo o COIR para a versão nova?",
            resposta="Baixe o zip.",
            tela=None,
            fonte=None,
            quando="2026-11-13",
        )
    memoria.registrar(
        tema="raro",
        pergunta="Pergunta rara?",
        resposta="Resposta.",
        tela=None,
        fonte=None,
        quando="2026-11-13",
    )
    texto = sugestoes_para_o_site(memoria, publicadas)
    assert "2 vezes" in texto and "já tem algo parecido" in texto
    assert "Pergunta rara" not in texto


def test_janela_de_tentativas(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    from datetime import datetime

    monkeypatch.setenv(cfg.VAR_PASTA, str(tmp_path))
    inicio = cli._inicio_da_janela  # pyright: ignore[reportPrivateUsage]
    assert inicio(datetime(2026, 11, 13, 8, 4), (8, 18)) == datetime(2026, 11, 13, 8)
    assert inicio(datetime(2026, 11, 13, 7, 0), (8, 18)) == datetime(2026, 11, 12, 18)
    assert inicio(datetime(2026, 11, 13, 23, 0), (8, 18)) == datetime(2026, 11, 13, 18)
    assert _rodar("precisa-rodar")[1].strip() == "sim"
    _rodar("rodada-concluida")
    assert _rodar("precisa-rodar")[1].strip() == "nao"


@pytest.mark.parametrize(
    "comando",
    [
        "uv run python -m tools.suporte_email usuarios",
        "uv run python -m tools.suporte_email duvidas --tema darf-emitir",
        "uv run python -m tools.suporte_email duvidas-site",
        "uv run python -m tools.suporte_email anunciar-versao",
        "uv run python -m tools.suporte_email rodada-concluida",
    ],
)
def test_guarda_permite_comandos_novos(comando: str) -> None:
    assert motivo_bash(comando) is None


def test_guarda_bloqueia_aviso_manual() -> None:
    assert motivo_bash("uv run python -m tools.suporte_email usuario-aviso u123 sim") is not None
    assert decidir({"tool_name": "Read", "tool_input": {"file_path": "coir/cli.py"}}) is None
    assert (
        decidir({"tool_name": "Read", "tool_input": {"file_path": "tests/conftest.py"}}) is not None
    )


def test_inscricao_pelo_formulario_do_site(ambiente: FakeImap, tmp_path: Path) -> None:
    ambiente.adicionar(
        "15",
        "1005",
        _email(
            "Formspree <noreply@formspree.io>",
            "COIR: aviso de versão nova",
            "Nova inscrição\nemail: pessoa.inscrita@exemplo.com\n",
        ),
    )
    codigo, saida, _ = _rodar("novos")
    (item,) = [n for n in json.loads(saida)["novos"] if n["id"] == "1005"]
    assert item["inscricao_site"] is True and item["remetente_protegido"] is True
    assert "pessoa.inscrita" not in saida
    plano = {
        "acoes": [
            {
                "id": "1005",
                "destino": "arquivar",
                "categoria": "inscricao",
                "resumo": "Inscrição no aviso",
                "marcar_lida": True,
            }
        ]
    }
    codigo, saida, erro = _rodar("aplicar", "-", entrada=json.dumps(plano))
    assert codigo == 0, erro
    assert json.loads(saida)["inscritos"] == 1
    from tools.suporte_email.usuarios import Cadastro

    cadastro = Cadastro.carregar(tmp_path)
    inscrito = cadastro.buscar("pessoa.inscrita@exemplo.com")
    assert inscrito is not None and inscrito.aviso_versoes == "sim"

    # 'inscricao' só vale para o formulário do site.
    plano["acoes"][0].update({"id": "1001", "categoria": "inscricao"})
    codigo, _, erro = _rodar("aplicar", "-", entrada=json.dumps(plano))
    assert codigo != 0 and "formulário do site" in erro


def _envio_do_site(
    ambiente: FakeImap, uid: str, assunto: str, corpo: str, *rotulos: str, **cabecalhos: str
) -> dict[str, Any]:
    raw = _email(f"Site do COIR <{CONTA}>", assunto, corpo, **cabecalhos)
    ambiente.adicionar(uid, f"30{uid}", raw, *rotulos)
    codigo, saida, erro = _rodar("novos")
    assert codigo == 0, erro
    assert "ana.lima" not in saida
    (item,) = [n for n in json.loads(saida)["novos"] if n["id"] == f"30{uid}"]
    resultado: dict[str, Any] = item
    return resultado


ENVIO = (
    "Assunto: Dúvida\nNome: Ana\nE-mail: ana.lima@exemplo.com\n\nMensagem:\nComo emito o DARF?\n"
)


def test_resposta_ao_envio_do_site_vai_para_quem_escreveu(
    ambiente: FakeImap, tmp_path: Path
) -> None:
    from tools.suporte_email.usuarios import Cadastro

    item = _envio_do_site(
        ambiente, "31", "COIR: mensagem do site [ABCDEFGH]", ENVIO, "\\Sent",
        Reply_To="ana.lima@exemplo.com", Auto_Submitted="auto-generated",
    )  # fmt: skip
    assert item["formulario_site"] is True and item["pode_responder"] is True
    assert item["responder_para_difere"] is False and "usuario" not in item
    acao = {"id": "3031", "destino": "manter", "categoria": "uso", "resumo": "DARF"}

    for destino in ("lixeira", "spam"):  # é a nossa própria mensagem
        plano = {"acoes": [{"id": "3031", "destino": destino, "resumo": "x"}]}
        codigo, _, erro = _rodar("aplicar", "-", entrada=json.dumps(plano))
        assert codigo != 0 and "protegido" in erro
    plano = {"acoes": [{**acao, "usuario": {"aviso_versoes": "oferecido"}}]}
    codigo, _, erro = _rodar("aplicar", "-", entrada=json.dumps(plano))
    assert codigo != 0 and "mensagem do site" in erro

    plano = {"acoes": [{**acao, "rascunho": "Olá, Ana!\n\nNa tela DARF, use Emitir."}]}
    codigo, _, erro = _rodar("aplicar", "-", entrada=json.dumps(plano))
    assert codigo == 0, erro
    (rascunho,) = ambiente.rascunhos
    assert b"To: ana.lima@exemplo.com" in rascunho
    # A página promete usar o e-mail só para a resposta: não entra no cadastro.
    assert Cadastro.carregar(tmp_path).buscar("ana.lima@exemplo.com") is None


@pytest.mark.parametrize(
    ("assunto", "rotulos"),
    [
        ("COIR: mensagem do site [ABCDEFGH]", ()),  # From forjado: não saiu da nossa conta
        ("COIR: mensagem do site", ("\\Sent",)),
        ("Re: COIR: mensagem do site [ABCDEFGH]", ("\\Sent",)),
    ],
)
def test_reply_to_so_vale_no_envio_do_site(
    ambiente: FakeImap, assunto: str, rotulos: tuple[str, ...]
) -> None:
    item = _envio_do_site(ambiente, "32", assunto, ENVIO, *rotulos, Reply_To="ana.lima@exemplo.com")
    assert "formulario_site" not in item and item["responder_para_difere"] is True


def test_envio_do_site_sem_email_nao_tem_resposta(ambiente: FakeImap) -> None:
    item = _envio_do_site(
        ambiente, "33", "COIR: pedido de corretora [ABCDEFGH]", "Corretora: Nova\n", "\\Sent"
    )
    assert item["formulario_site"] is True and item["pode_responder"] is False
    acao = {"id": "3033", "destino": "manter", "categoria": "nota", "resumo": "Nova"}
    plano = {"acoes": [{**acao, "rascunho": "Olá!"}]}
    codigo, _, erro = _rodar("aplicar", "-", entrada=json.dumps(plano))
    assert codigo != 0 and ambiente.rascunhos == []
    codigo, _, erro = _rodar("aplicar", "-", entrada=json.dumps({"acoes": [acao]}))
    assert codigo == 0, erro


def test_inscricao_pelo_script_do_google(ambiente: FakeImap, tmp_path: Path) -> None:
    from tools.suporte_email.usuarios import Cadastro

    item = _envio_do_site(
        ambiente, "34", "COIR: aviso de versão nova [ABCDEFGH]", "E-mail: ana.lima@exemplo.com\n",
        "\\Sent", Reply_To="ana.lima@exemplo.com",
    )  # fmt: skip
    assert item["inscricao_site"] is True
    acao = {"id": "3034", "destino": "arquivar", "categoria": "inscricao", "resumo": "Inscrição"}
    codigo, saida, erro = _rodar("aplicar", "-", entrada=json.dumps({"acoes": [acao]}))
    assert codigo == 0, erro
    assert json.loads(saida)["inscritos"] == 1
    inscrito = Cadastro.carregar(tmp_path).buscar("ana.lima@exemplo.com")
    assert inscrito is not None and inscrito.aviso_versoes == "sim"


def _pedir_aviso(
    ambiente: FakeImap, uid: str, de: str, aviso: str, categoria: str = "inscricao"
) -> dict[str, Any]:
    msgid = f"20{uid}"
    ambiente.adicionar(uid, msgid, _email(de, f"Re: COIR disponível {uid}", "SAIR"))
    _rodar("novos")
    acao = {
        "id": msgid,
        "destino": "manter",
        "categoria": categoria,
        "resumo": "Pedido sobre os avisos",
        "rascunho": "Pronto.",
        "usuario": {"aviso_versoes": aviso},
    }
    codigo, saida, erro = _rodar("aplicar", "-", entrada=json.dumps({"acoes": [acao]}))
    assert codigo == 0, erro
    dados: dict[str, Any] = json.loads(saida)
    assert "Contatos/Aviso de versões" in ambiente.msgs[uid]["rotulos"] or categoria != "inscricao"
    return dados


def test_entrar_e_sair_dos_avisos_por_email(ambiente: FakeImap, tmp_path: Path) -> None:
    from tools.suporte_email.usuarios import Cadastro

    ana = '"Ana Exemplo" <ana@exemplo.com>'
    dados = _pedir_aviso(ambiente, "21", ana, "sim")
    assert (dados["inscritos"], dados["saidas"], dados["para_voce"]) == (1, 0, 0)
    assert [u.email for u in Cadastro.carregar(tmp_path).inscritos()] == ["ana@exemplo.com"]

    dados = _pedir_aviso(ambiente, "22", ana, "nao")
    assert (dados["inscritos"], dados["saidas"], dados["para_voce"]) == (0, 1, 0)
    cadastro = Cadastro.carregar(tmp_path)
    assert cadastro.inscritos() == []
    usuario = cadastro.buscar("ana@exemplo.com")
    assert usuario is not None and usuario.mensagens == 2
    relatorio = Path(dados["relatorio"]).read_text(encoding="utf-8")
    assert "Saíram do aviso de versões" in relatorio and "ana@" not in relatorio


def test_sair_junto_com_uma_pergunta(ambiente: FakeImap, tmp_path: Path) -> None:
    from tools.suporte_email.usuarios import Cadastro

    ana = "ana@exemplo.com"
    _pedir_aviso(ambiente, "21", ana, "sim")
    dados = _pedir_aviso(ambiente, "22", ana, "nao", categoria="uso")
    assert dados["saidas"] == 1
    assert Cadastro.carregar(tmp_path).inscritos() == []


def test_sair_de_endereco_nao_inscrito_avisa_o_mantenedor(
    ambiente: FakeImap, tmp_path: Path
) -> None:
    from tools.suporte_email.usuarios import Cadastro

    dados = _pedir_aviso(ambiente, "21", "outro.endereco@exemplo.com", "nao")
    assert (dados["saidas"], dados["para_voce"]) == (0, 1)
    relatorio = Path(dados["relatorio"]).read_text(encoding="utf-8")
    assert "outro e-mail" in relatorio and "outro.endereco" not in relatorio
    # Fica marcado como "nao": uma lista importada depois não o inscreve.
    usuario = Cadastro.carregar(tmp_path).buscar("outro.endereco@exemplo.com")
    assert usuario is not None and usuario.aviso_versoes == "nao"


def test_importar_inscritos_respeita_quem_saiu(ambiente: FakeImap, tmp_path: Path) -> None:
    from tools.suporte_email.usuarios import Cadastro

    cadastro = Cadastro()
    saiu = cadastro.registrar_contato("saiu@exemplo.com", "", "2026-11-01", "uso")
    saiu.aviso_versoes = "nao"
    cadastro.salvar(tmp_path)
    csv = tmp_path / "inscritos.csv"
    csv.write_text("Email,data\nnovo@exemplo.com,x\nsaiu@exemplo.com,x\nlixo,x\n", "utf-8")
    codigo, saida, erro = _rodar("importar-inscritos", str(csv))
    assert codigo == 0, erro
    assert "1 inscrito" in saida
    cadastro = Cadastro.carregar(tmp_path)
    assert [u.email for u in cadastro.inscritos()] == ["novo@exemplo.com"]
    assert motivo_bash(f"uv run python -m tools.suporte_email importar-inscritos {csv}") is not None


def test_guarda_le_o_site_na_pasta_atual() -> None:
    for arquivo in ("site/index.html", "site/novidades.html"):
        assert (RAIZ / arquivo).is_file()
        assert decidir({"tool_name": "Read", "tool_input": {"file_path": arquivo}}) is None
    fora = {"tool_name": "Read", "tool_input": {"file_path": "site/../.claude/settings.json"}}
    assert decidir(fora) is not None


def test_perguntas_do_site_na_pagina_publicada() -> None:
    from tools.suporte_email.duvidas import perguntas_do_site

    publicadas = perguntas_do_site((RAIZ / "site" / "index.html").read_text(encoding="utf-8"))
    assert "O COIR é gratuito?" in publicadas


def test_fontes_da_base_de_conhecimento_existem() -> None:
    """O agente só afirma o que tem fonte: arquivo citado que mudou de lugar tem de aparecer."""
    base = RAIZ / "tools" / "suporte_email" / "conhecimento.md"
    citados = set(
        re.findall(r"(?<![\w/])(?:docs|coir|data|site)/[\w./-]+\.\w+", base.read_text("utf-8"))
    )
    assert len(citados) > 20
    assert sorted(c for c in citados if not (RAIZ / c).is_file()) == []


def test_redes_sociais_fora_da_entrada_e_sem_duplicar(ambiente: FakeImap, tmp_path: Path) -> None:
    texto = tmp_path / "semana.md"
    texto.write_text("# Redes: semana de teste\n\nStory: prazo da DARF ⏰\n", encoding="utf-8")
    codigo, saida, erro = _rodar("redes-sociais", str(texto))
    assert codigo == 0, erro
    assert "Guardado" in saida
    codigo, saida, erro = _rodar("redes-sociais", str(texto))
    assert codigo == 0, erro
    assert "Já estava" in saida

    guardadas = [m for m in ambiente.msgs.values() if "Redes sociais" in m["rotulos"]]
    assert len(guardadas) == 1
    assert "\\Inbox" not in guardadas[0]["rotulos"]
    assert ambiente.rascunhos == []
    # O agente do suporte continua vendo só o que está na caixa de entrada.
    _, saida, _ = _rodar("novos")
    assert [n["id"] for n in json.loads(saida)["novos"]] == ["1001", "1002", "1003"]


@pytest.mark.parametrize(("nome", "conteudo"), [("a.md", "# Só o assunto\n"), ("a.exe", "x\ny")])
def test_redes_sociais_recusa_arquivo_invalido(
    ambiente: FakeImap, tmp_path: Path, nome: str, conteudo: str
) -> None:
    arquivo = tmp_path / nome
    arquivo.write_text(conteudo, encoding="utf-8")
    codigo, _, erro = _rodar("redes-sociais", str(arquivo))
    assert codigo != 0 and "rquivo" in erro
    assert not any("Redes sociais" in m["rotulos"] for m in ambiente.msgs.values())


def test_agente_do_suporte_nao_roda_redes_sociais() -> None:
    assert motivo_bash("uv run python -m tools.suporte_email redes-sociais x.md") is not None
