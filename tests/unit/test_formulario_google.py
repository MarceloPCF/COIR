"""O script do Google que recebe os formulários do site (tools/site/formulario/Codigo.gs).

Roda no Node com os serviços do Google simulados; confere também se ele combina com a página e com
o agente do suporte.

Todos os dados são fictícios.
"""

from __future__ import annotations

import json
import re
import shutil
import subprocess
from pathlib import Path
from typing import Any

import pytest

from tools.site import gerar_sites
from tools.suporte_email.regras import eh_formulario_site, eh_inscricao_site

RAIZ = Path(__file__).parents[2]
CODIGO = RAIZ / "tools/site/formulario/Codigo.gs"
SIMULADO = Path(__file__).with_name("apps_script_simulado.js")
CONTA = "suporte.coir@gmail.com"
NODE = shutil.which("node")
precisa_do_node = pytest.mark.skipif(NODE is None, reason="Node não instalado")

MENSAGEM = {
    "_subject": "COIR: mensagem do site",
    "assunto": "Dúvida",
    "mensagem": "Como emito o DARF?\r\nObrigada.",
    "nome": "Ana",
    "email": "ana@exemplo.com",
    "autoriza_publicar": "sim",
    "_gotcha": "",
}
AVISO = {"_subject": "COIR: aviso de versão nova", "email": "bia@exemplo.com", "_gotcha": ""}
PEDIDO = {"_subject": "COIR: pedido de corretora", "corretora": "Nova", "segmento": "01/2024"}


def _rodar(*passos: dict[str, Any], preparar: bool = True) -> dict[str, Any]:
    assert NODE is not None
    todos = [{"funcao": "preparar"}, *passos] if preparar else list(passos)
    saida = subprocess.run(
        [NODE, str(SIMULADO), str(CODIGO)],
        input=json.dumps({"passos": todos}),
        capture_output=True,
        text=True,
        encoding="utf-8",
        check=False,
    )
    assert saida.returncode == 0, saida.stderr
    dados: dict[str, Any] = json.loads(saida.stdout)
    assert dados["travado"] is False  # a fila é sempre liberada
    return dados


def _codigo(resposta: dict[str, Any]) -> str:
    assert resposta["ok"] is False
    return str(resposta["errors"][0]["code"])


@precisa_do_node
def test_mensagem_vai_para_a_planilha_para_o_suporte_e_para_quem_escreveu() -> None:
    r = _rodar({"post": MENSAGEM})
    assert r["respostas"] == [{"ok": True}]
    cabecalho, linha = r["linhas"]
    dados = dict(zip(cabecalho, linha, strict=True))
    assert dados["E-mail"] == "ana@exemplo.com" and dados["Autoriza publicar"] == "sim"
    assert dados["Mensagem"] == "Como emito o DARF?\nObrigada."
    assert dados["Aviso ao suporte"].startswith("2026-12-28")

    aviso, confirmacao = r["emails"]
    assert aviso["to"] == CONTA and aviso["replyTo"] == "ana@exemplo.com"
    assert aviso["subject"] == f"COIR: mensagem do site [{dados['Protocolo']}]"
    assert "Nome: Ana\n" in aviso["body"] and "Mensagem:\nComo emito o DARF?" in aviso["body"]
    # O endereço pode ser de um terceiro: nada do que foi digitado segue para ele.
    assert confirmacao["to"] == "ana@exemplo.com" and confirmacao["replyTo"] == CONTA
    assert dados["Protocolo"] in confirmacao["subject"]
    assert "DARF" not in confirmacao["body"] and "Ana" not in confirmacao["body"]


@precisa_do_node
def test_assunto_e_reconhecido_pelo_agente_e_nao_se_repete() -> None:
    r = _rodar({"post": MENSAGEM}, {"post": AVISO}, {"post": PEDIDO})
    assuntos = [e["subject"] for e in r["emails"] if e["to"] == CONTA]
    assert len(set(assuntos)) == 3
    for assunto in assuntos:
        assert eh_formulario_site(CONTA, assunto, {"\\Sent", "\\Inbox"}, conta=CONTA)
    assert [eh_inscricao_site("", a, formulario=True) for a in assuntos] == [False, True, False]


@precisa_do_node
def test_sem_email_nao_ha_confirmacao_e_a_planilha_guarda_texto() -> None:
    formula = {**PEDIDO, "corretora": '=IMPORTXML("http://x")', "mensagem": "+55 e -1"}
    r = _rodar({"post": PEDIDO}, {"post": formula})
    assert [e["to"] for e in r["emails"]] == [CONTA, CONTA]
    assert "replyTo" not in r["emails"][0]
    dados = dict(zip(r["linhas"][0], r["linhas"][2], strict=True))
    assert dados["Corretora"] == '=IMPORTXML("http://x")' and dados["Segmento"] == "01/2024"


@precisa_do_node
@pytest.mark.parametrize(
    ("envio", "codigo"),
    [
        ({**MENSAGEM, "email": "ana@exemplo"}, "TYPE_EMAIL"),
        ({**MENSAGEM, "email": "ana@exemplo.com,leo@exemplo.com"}, "TYPE_EMAIL"),
        ({**MENSAGEM, "email": "ana@exemplo.com\r\nBcc: leo@exemplo.com"}, "TYPE_EMAIL"),
        ({**MENSAGEM, "mensagem": "   "}, "REQUIRED_FIELD_MISSING"),
        ({**AVISO, "email": ""}, "REQUIRED_FIELD_MISSING"),
        ({**MENSAGEM, "mensagem": "a" * 3001}, "TAMANHO"),
        ({**MENSAGEM, "_subject": "Outro"}, "FORMULARIO"),
        ({**MENSAGEM, "_subject": "toString"}, "FORMULARIO"),
        ({"email": "ana@exemplo.com"}, "FORMULARIO"),
    ],
)
def test_envio_errado_e_recusado_sem_gravar(envio: dict[str, str], codigo: str) -> None:
    r = _rodar({"post": envio})
    assert _codigo(r["respostas"][0]) == codigo
    assert len(r["linhas"]) == 1 and r["emails"] == []


@precisa_do_node
def test_robo_recebe_ok_e_e_descartado() -> None:
    r = _rodar({"post": {**MENSAGEM, "_gotcha": "x"}})
    assert r["respostas"] == [{"ok": True}] and len(r["linhas"]) == 1 and r["emails"] == []


@precisa_do_node
@pytest.mark.parametrize("problema", [{"cota": 0}, {"falhaEmail": True}])
def test_email_que_nao_sai_fica_pendente_e_vai_depois(problema: dict[str, Any]) -> None:
    r = _rodar({**problema}, {"post": MENSAGEM})
    assert r["respostas"] == [{"ok": True}]
    assert r["linhas"][1][-1] == "pendente" and r["emails"] == []

    volta = ({"cota": 100, "falhaEmail": False}, {"funcao": "enviarPendentes"})
    r = _rodar({**problema}, {"post": MENSAGEM}, *volta, {"funcao": "enviarPendentes"})
    (aviso,) = r["emails"]  # a segunda passada não repete
    assert aviso["replyTo"] == "ana@exemplo.com" and "Como emito o DARF?" in aviso["body"]
    assert r["linhas"][1][-1] != "pendente"


@precisa_do_node
def test_planilha_fora_do_ar_diz_que_falhou() -> None:
    """Sem a linha gravada não há garantia de nada: a página pede para tentar de novo."""
    r = _rodar({"falhaPlanilha": True}, {"post": MENSAGEM})
    assert _codigo(r["respostas"][0]) == "FALHA" and r["emails"] == []
    r = _rodar({"post": MENSAGEM}, preparar=False)
    assert _codigo(r["respostas"][0]) == "FALHA"
    r = _rodar({"preso": True}, {"post": MENSAGEM})
    assert _codigo(r["respostas"][0]) == "OCUPADO"


@precisa_do_node
def test_limites_e_reserva_da_cota() -> None:
    dez = [{"post": {**MENSAGEM, "email": f"p{i}@exemplo.com"}} for i in range(11)]
    r = _rodar(*dez, {"avancaMin": 1}, {"post": MENSAGEM})
    assert [x["ok"] for x in r["respostas"]] == [True] * 10 + [False, True]
    assert _codigo(r["respostas"][10]) == "LIMITE"
    # As confirmações param antes de gastar o que o aviso ao suporte precisa.
    r = _rodar({"cota": 41}, {"post": MENSAGEM})
    assert [e["to"] for e in r["emails"]] == [CONTA]
    # O mesmo endereço não recebe uma confirmação atrás da outra.
    r = _rodar({"post": MENSAGEM}, {"post": {**MENSAGEM, "email": "ANA@exemplo.com"}})
    assert [e["to"] for e in r["emails"]] == [CONTA, "ana@exemplo.com", CONTA]


def test_script_e_pagina_tem_os_mesmos_campos_e_limites() -> None:
    codigo = CODIGO.read_text(encoding="utf-8")
    bloco = codigo[codigo.index("var FORMULARIOS") : codigo.index("/** [campo do formulário")]
    do_script = {
        nome: {k: int(v) for k, v in re.findall(r"(\w+): (\d+)", limites)}
        for nome, limites in re.findall(r"'(COIR: [^']+)': \{.*?limites: \{([^}]+)\}", bloco, re.S)
    }
    da_pagina: dict[str, dict[str, str | None]] = {}
    pagina = gerar_sites.pagina_inicial()
    for form in re.findall(r'<form id="form-.*?</form>', pagina, re.S):
        campos: dict[str, str | None] = {}
        for tag in re.findall(r"<(?:input|select|textarea)[^>]*>", form):
            nome = re.search(r'name="(\w+)"', tag)
            limite = re.search(r'maxlength="(\d+)"', tag)
            assert nome is not None
            if not nome[1].startswith("_"):
                campos[nome[1]] = limite[1] if limite else None
        assunto = re.search(r'name="_subject" value="([^"]+)"', form)
        assert assunto is not None
        da_pagina[assunto[1]] = campos
    assert {n: set(c) for n, c in da_pagina.items()} == {n: set(c) for n, c in do_script.items()}
    for nome, campos in da_pagina.items():
        for campo, limite in campos.items():
            assert limite is None or int(limite) == do_script[nome][campo], (nome, campo)
    assert max(map(len, gerar_sites.ASSUNTOS)) <= do_script["COIR: mensagem do site"]["assunto"]


def test_permissoes_do_script() -> None:
    """Só enviar e-mail e abrir planilhas: nunca ler a caixa do suporte."""
    manifesto = json.loads(CODIGO.with_name("appsscript.json").read_text(encoding="utf-8"))
    assert [e.rsplit("/", 1)[-1] for e in manifesto["oauthScopes"]] == [
        "script.send_mail",
        "spreadsheets",
    ]
    assert "GmailApp" not in CODIGO.read_text(encoding="utf-8")
