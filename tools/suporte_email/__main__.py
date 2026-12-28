"""Comandos da caixa do suporte. Ver ``tools/suporte_email/LEIAME.md``."""

from __future__ import annotations

import json
import sys
from datetime import UTC, datetime, timedelta
from email.errors import MessageError
from pathlib import Path

import typer

from tools.suporte_email import config as cfg
from tools.suporte_email.anuncio import (
    Anuncios,
    RegistroAnuncio,
    montar_rascunhos,
    resumo_das_notas,
    ultima_versao,
)
from tools.suporte_email.config import ErroSuporteEmail
from tools.suporte_email.duvidas import Memoria, perguntas_do_site, sugestoes_para_o_site
from tools.suporte_email.gmail import LIMITE_CORPO, Gmail, Metadados
from tools.suporte_email.mascara import mascarar, primeiro_nome
from tools.suporte_email.mensagens import (
    Assinatura,
    Mensagem,
    do_visitante,
    ler,
    montar_aviso_interno,
    montar_rascunho,
    visao_mascarada,
)
from tools.suporte_email.plano import (
    Estado,
    ItemLote,
    anotar_acao,
    ler_plano,
    pedido_de_aviso,
    registrar,
    validar,
)
from tools.suporte_email.regras import (
    CATEGORIAS,
    CATEGORIAS_DE_USUARIO,
    ROTULO_PARA_VOCE,
    ROTULO_RASCUNHO,
    ROTULO_REDES,
    ROTULO_RESPONDIDO,
    ROTULOS_ESTADO,
    dicas,
    eh_formulario_site,
    eh_inscricao_site,
    extrair_inscrito,
    protegido,
)
from tools.suporte_email.usuarios import Cadastro
from tools.suporte_email.usuarios import atualizar as atualizar_usuario

app = typer.Typer(help="Caixa suporte.coir@gmail.com: ler, organizar e preparar rascunhos.")

ABAS_GMAIL = ("promotions", "social", "updates", "forums")
#: Erros de uma mensagem malformada que não podem derrubar a rodada inteira.
ERROS_DE_MENSAGEM = (MessageError, LookupError, UnicodeError, ValueError, TypeError, IndexError)


def _json(dados: object) -> None:
    typer.echo(json.dumps(dados, ensure_ascii=False, indent=1))


def _assinatura(config: cfg.Config) -> Assinatura:
    largura, altura = config.assinatura_logo_tamanho
    return Assinatura(config.assinatura, config.assinatura_logo_url, largura, altura)


def _conectar(config: cfg.Config) -> Gmail:
    senha = cfg.ler_senha(config.conta)
    if not senha:
        raise ErroSuporteEmail(
            "Senha de app não configurada. Rode no terminal: "
            "uv run python -m tools.suporte_email configurar"
        )
    return Gmail(config.conta, senha)


def _dias(data_iso: str, agora: datetime) -> int:
    """Dias desde a data (ISO); data sem fuso é tratada como UTC; inválida ou futura dá 0."""
    try:
        data = datetime.fromisoformat(data_iso)
    except ValueError:
        return 0
    if data.tzinfo is None:
        data = data.replace(tzinfo=UTC)
    return max(0, (agora - data) // timedelta(days=1))


def _ler_seguro(gmail: Gmail, meta: Metadados) -> tuple[Mensagem | None, bool]:
    """(mensagem, grande); ``None`` se a mensagem não puder ser interpretada."""
    grande = meta.tamanho > LIMITE_CORPO
    try:
        return ler(gmail.conteudo(meta.uid, so_cabecalho=grande)), grande
    except ERROS_DE_MENSAGEM:
        return None, grande


def _separar_formulario(
    msg: Mensagem, meta: Metadados, config: cfg.Config
) -> tuple[Mensagem, bool]:
    """(mensagem, é do site); a do site volta com quem escreveu no lugar do remetente."""
    if not eh_formulario_site(
        msg.real_remetente, msg.real_assunto, meta.rotulos, conta=config.conta
    ):
        return msg, False
    return do_visitante(msg), True


@app.command()
def configurar() -> None:
    """Grava a senha de app do Gmail no Gerenciador de Credenciais do Windows e testa."""
    pasta = cfg.pasta_suporte()
    config = cfg.carregar_config(pasta)
    typer.echo(f"Conta: {config.conta}  (pasta local: {pasta})")
    senha = typer.prompt("Senha de app (16 letras, sem espaços)", hide_input=True)
    senha = senha.replace(" ", "")
    with Gmail(config.conta, senha) as gmail:
        typer.echo(f"Login ok. Pastas: {gmail.pastas}")
    cfg.gravar_senha(config.conta, senha)
    typer.echo("Senha gravada no Gerenciador de Credenciais do Windows.")


@app.command()
def testar() -> None:
    """Confere o acesso e mostra quantas mensagens há na entrada e no spam."""
    pasta = cfg.pasta_suporte()
    config = cfg.carregar_config(pasta)
    with _conectar(config) as gmail:
        _json(
            {
                "conta": config.conta,
                "pasta_local": str(pasta),
                "pastas_especiais": gmail.pastas,
                "caixa_de_entrada": gmail.contar("INBOX"),
                "spam": gmail.contar("\\Junk"),
            }
        )


@app.command()
def rotulos() -> None:
    """Cria (se faltarem) todos os rótulos do agente no Gmail."""
    config = cfg.carregar_config(cfg.pasta_suporte())
    with _conectar(config) as gmail:
        for rotulo in (*CATEGORIAS.values(), *ROTULOS_ESTADO, ROTULO_REDES):
            gmail.criar_rotulo(rotulo)
    typer.echo("Rótulos conferidos.")


@app.command()
def novos(
    dias: int = typer.Option(60, help="Só mensagens da caixa de entrada destes últimos dias."),
    limite: int = typer.Option(25, help="Máximo por rodada (as mais antigas primeiro)."),
) -> None:
    """Mensagens novas da caixa de entrada, mascaradas, em JSON (o agente lê isto)."""
    pasta = cfg.pasta_suporte()
    config = cfg.carregar_config(pasta)
    with cfg.trava(pasta):
        estado = Estado.carregar(pasta)
        cadastro = Cadastro.carregar(pasta)
        saida: list[dict[str, object]] = []
        lote: dict[str, ItemLote] = {}
        with _conectar(config) as gmail:
            gmail.selecionar("\\All")
            uids = gmail.buscar(f"in:inbox newer_than:{dias}d")
            aba_de: dict[str, str] = {}
            for aba in ABAS_GMAIL:
                for uid in gmail.buscar(f"in:inbox category:{aba} newer_than:{dias}d"):
                    aba_de[uid] = aba
            metas = [m for m in gmail.metadados(uids) if m.msgid not in estado.mensagens]
            metas.sort(key=lambda m: int(m.msgid))
            restantes = max(0, len(metas) - limite)
            for meta in metas[:limite]:
                fio = gmail.metadados(gmail.uids_do_fio(meta.thrid))
                ja_respondemos = any(
                    "\\Sent" in m.rotulos and int(m.msgid) < int(meta.msgid) for m in fio
                )
                msg, grande = _ler_seguro(gmail, meta)
                if msg is None:
                    # Não derruba a rodada: o agente vê o aviso e passa para o mantenedor.
                    saida.append(
                        {
                            "id": meta.msgid,
                            "erro": "mensagem malformada; não foi possível ler",
                            "pode_responder": False,
                            "remetente_protegido": True,
                        }
                    )
                    lote[meta.msgid] = ItemLote(
                        thrid=meta.thrid,
                        data=meta.recebido,
                        protegido=True,
                        automatica=True,
                        grande=True,
                    )
                    continue
                msg, formulario = _separar_formulario(msg, meta, config)
                # O envio do site saiu da nossa conta: nunca vai para a lixeira nem para o spam.
                eh_protegido = formulario or protegido(
                    msg.real_remetente, config.remetentes_protegidos
                )
                automatica = msg.resposta_automatica or msg.envio_em_massa or msg.descadastrar
                visao = visao_mascarada(msg, conta=config.conta)
                visao.update(
                    {
                        "id": meta.msgid,
                        "recebido": meta.recebido,
                        "lida": "\\Seen" in meta.flags,
                        "mensagens_no_fio": len(fio),
                        "ja_respondemos_neste_fio": ja_respondemos,
                        "remetente_protegido": eh_protegido,
                        "aba_promocoes": aba_de.get(meta.uid) == "promotions",
                        "pode_responder": not automatica and not grande,
                        "dicas": dicas(
                            msg.real_remetente,
                            msg.real_assunto,
                            descadastrar=msg.descadastrar,
                            envio_em_massa=msg.envio_em_massa,
                            categoria_gmail=aba_de.get(meta.uid),
                        ),
                    }
                )
                if grande:
                    visao["texto"] = "[mensagem grande: só o cabeçalho foi lido]"
                if formulario:
                    visao["formulario_site"] = True
                    visao["dicas"] = [  # type: ignore[index]
                        "envio do site com e-mail: a resposta vai para quem escreveu"
                        if msg.real_remetente
                        else "envio do site sem e-mail: não há a quem responder"
                    ]
                inscricao = eh_inscricao_site(
                    msg.real_remetente, msg.real_assunto, formulario=formulario
                )
                if inscricao:
                    visao["inscricao_site"] = True
                    visao["dicas"] = [  # type: ignore[index]
                        "inscrição no aviso de versões pelo formulário do site: categoria "
                        "'inscricao', arquivar, marcar_lida (o script cadastra o inscrito)"
                    ]
                if formulario:
                    if conhecido := cadastro.buscar(msg.real_remetente):
                        visao["usuario"] = conhecido.visao()
                elif not eh_protegido and not automatica:
                    conhecido = cadastro.buscar(msg.real_remetente)
                    visao["usuario"] = conhecido.visao() if conhecido else {"novo": True}
                saida.append(visao)
                lote[meta.msgid] = ItemLote(
                    thrid=meta.thrid,
                    data=meta.recebido or msg.data_iso,
                    protegido=eh_protegido,
                    automatica=automatica,
                    grande=grande,
                    inscricao_site=inscricao,
                    formulario_site=formulario,
                    promocao=aba_de.get(meta.uid) == "promotions",
                )
        estado.ultimo_lote = lote
        estado.salvar(pasta)
    _json({"novos": saida, "restantes_para_a_proxima_rodada": restantes})


@app.command()
def fio(msgid: str) -> None:
    """Todas as mensagens do fio de uma mensagem, mascaradas (contexto para responder)."""
    config = cfg.carregar_config(cfg.pasta_suporte())
    saida: list[dict[str, object]] = []
    with _conectar(config) as gmail:
        gmail.selecionar("\\All")
        uid = gmail.uid_do_msgid(msgid)
        if uid is None:
            raise ErroSuporteEmail(f"Mensagem {msgid} não encontrada.")
        meta = gmail.metadados([uid])[0]
        mensagens = gmail.metadados(gmail.uids_do_fio(meta.thrid))
        for m in sorted(mensagens, key=lambda x: int(x.msgid)):
            msg, _ = _ler_seguro(gmail, m)
            if msg is None:
                saida.append({"id": m.msgid, "erro": "mensagem malformada"})
                continue
            msg, formulario = _separar_formulario(msg, m, config)
            visao = visao_mascarada(msg, conta=config.conta, limite=2500)
            visao["id"] = m.msgid
            visao["enviada_pelo_suporte"] = msg.real_remetente == config.conta.lower()
            visao["formulario_site"] = formulario
            visao["rascunho"] = "\\Draft" in m.rotulos
            saida.append(visao)
    _json({"fio": saida})


def _relatorio(pasta: Path, agora: datetime, linhas: list[str]) -> Path:
    arquivo = pasta / "relatorios" / f"{agora:%Y-%m-%d}.md"
    novo = not arquivo.exists()
    with arquivo.open("a", encoding="utf-8") as saida:
        if novo:
            saida.write(f"# Caixa do suporte — {agora:%d/%m/%Y}\n")
        saida.write(f"\n## Rodada das {agora:%H:%M}\n\n" + "\n".join(linhas) + "\n")
    return arquivo


@app.command()
def aplicar(
    arquivo: str = typer.Argument(
        ..., help="'-' lê o plano da entrada padrão; ou um .json dentro de <pasta>/planos."
    ),
    simular: bool = typer.Option(False, help="Só valida e mostra o que faria."),
) -> None:
    """Valida o plano do agente e executa: rótulos, arquivo, lixeira, spam, rascunhos.

    Ordem por mensagem: mover/rotular, registrar no estado e só então gravar o rascunho. Se algo
    falhar no meio, o que já foi feito fica registrado e um novo plano não repete essas mensagens.
    """
    pasta = cfg.pasta_suporte()
    config = cfg.carregar_config(pasta)
    if arquivo == "-":
        texto = sys.stdin.read()
    else:
        caminho = Path(arquivo).resolve()
        planos = (pasta / "planos").resolve()
        if caminho.parent != planos or caminho.suffix != ".json":
            raise ErroSuporteEmail(f"O plano deve vir por '-' (entrada padrão) ou de {planos}.")
        texto = caminho.read_text(encoding="utf-8")
    plano = ler_plano(texto)

    with cfg.trava(pasta):
        estado = Estado.carregar(pasta)
        cadastro = Cadastro.carregar(pasta)
        memoria = Memoria.carregar(pasta)
        validar(plano, estado)
        if simular:
            _json({"valido": True, "acoes": len(plano.acoes)})
            return

        agora = datetime.now()
        (pasta / "planos").mkdir(exist_ok=True)
        (pasta / "planos" / f"{agora:%Y-%m-%d_%H%M%S}.json").write_text(texto, encoding="utf-8")

        feitos: dict[str, list[str]] = {
            chave: []
            for chave in (
                "rascunho",
                "para_voce",
                "ok",
                "lixeira",
                "spam",
                "roteiro",
                "duvidas",
                "inscritos",
                "saidas",
            )
        }
        with _conectar(config) as gmail:
            gmail.selecionar("\\All")
            # 1) Confere tudo antes de mexer em qualquer mensagem.
            alvos: dict[str, tuple[str, Mensagem, bool]] = {}
            promocoes: set[str] | None = None  # uids da aba Promoções, buscados só se preciso
            for acao in plano.acoes:
                uid = gmail.uid_do_msgid(acao.id)
                if uid is None:
                    raise ErroSuporteEmail(f"Mensagem {acao.id} sumiu da caixa; rode 'novos'.")
                meta = gmail.metadados([uid])[0]
                msg, grande = _ler_seguro(gmail, meta)
                formulario = False
                if msg is not None:
                    msg, formulario = _separar_formulario(msg, meta, config)
                descartar = acao.destino in ("lixeira", "spam")
                if msg is None:
                    if descartar or acao.rascunho:
                        raise ErroSuporteEmail(f"Mensagem {acao.id} ilegível: só rotular/manter.")
                elif descartar and (
                    formulario or protegido(msg.real_remetente, config.remetentes_protegidos)
                ):
                    # Segunda trava: o remetente real e a aba Promoções são conferidos de novo,
                    # não só o que ficou no lote. Propaganda de plataforma pode ir à lixeira.
                    if acao.destino == "lixeira" and promocoes is None:
                        promocoes = set(gmail.buscar("category:promotions"))
                    if acao.destino == "spam" or uid not in (promocoes or set()):
                        raise ErroSuporteEmail(f"Mensagem {acao.id}: remetente protegido.")
                if acao.rascunho and grande:
                    raise ErroSuporteEmail(f"Mensagem {acao.id}: só o cabeçalho foi lido.")
                if acao.rascunho and msg is not None and not msg.real_remetente:
                    raise ErroSuporteEmail(f"Mensagem {acao.id}: não há a quem responder.")
                alvos[acao.id] = (uid, msg or _vazia(), formulario)

            # 2) Executa.
            for acao in plano.acoes:
                uid, original, formulario = alvos[acao.id]
                if acao.destino == "lixeira":
                    gmail.mover(uid, "\\Trash")
                elif acao.destino == "spam":
                    gmail.mover(uid, "\\Junk")
                else:
                    incluir = [CATEGORIAS[acao.categoria or "outros"]]
                    if acao.rascunho:
                        incluir.append(ROTULO_RASCUNHO)
                    elif acao.para_voce:
                        incluir.append(ROTULO_PARA_VOCE)
                    gmail.rotular(uid, incluir)
                    if acao.marcar_lida:
                        gmail.marcar_lida(uid)
                    if acao.destino == "arquivar":
                        gmail.arquivar(uid)
                registro = registrar(estado, acao, agora)
                estado.salvar(pasta)
                remetente = original.real_remetente
                pedido = pedido_de_aviso(acao)
                if (
                    ((acao.categoria in CATEGORIAS_DE_USUARIO and not formulario) or pedido)
                    and acao.destino not in ("lixeira", "spam")
                    and remetente
                    and remetente != config.conta.lower()
                ):
                    quando = registro.data or agora.isoformat(timespec="seconds")
                    anterior = cadastro.buscar(remetente)
                    inscrito_antes = anterior is not None and anterior.aviso_versoes == "sim"
                    usuario = cadastro.registrar_contato(
                        remetente, primeiro_nome(original.real_nome), quando, acao.categoria
                    )
                    if acao.usuario:
                        atualizar_usuario(
                            usuario,
                            versao=acao.usuario.versao,
                            corretoras=acao.usuario.corretoras,
                            aviso=acao.usuario.aviso_versoes,
                            quando=agora.isoformat(timespec="seconds"),
                        )
                    cadastro.salvar(pasta)
                    if pedido:
                        chave, linha_pedido = _linha_do_pedido(
                            usuario.id, pedido, inscrito_antes=inscrito_antes
                        )
                        feitos[chave].append(linha_pedido)
                elif pedido:
                    feitos["para_voce"].append(
                        f"- Pedido sobre os avisos de versão sem um remetente claro ({acao.id})"
                    )
                if acao.categoria == "inscricao" and pedido is None:  # formulário do site
                    inscrito = extrair_inscrito(
                        original.real_texto, frozenset({config.conta.lower()})
                    )
                    if inscrito:
                        usuario = cadastro.registrar_contato(
                            inscrito, "", registro.data or agora.isoformat(), "inscricao"
                        )
                        atualizar_usuario(
                            usuario,
                            versao=None,
                            corretoras=[],
                            aviso="sim",
                            quando=agora.isoformat(timespec="seconds"),
                        )
                        cadastro.salvar(pasta)
                        feitos["inscritos"].append(f"- {usuario.id} (formulário do site)")
                    else:
                        feitos["para_voce"].append(
                            f"- Inscrição do site sem um e-mail claro no texto ({acao.id})"
                        )
                if acao.duvida:
                    memoria.registrar(
                        tema=acao.duvida.tema,
                        pergunta=acao.duvida.pergunta,
                        resposta=acao.duvida.resposta,
                        tela=acao.duvida.tela,
                        fonte=acao.duvida.fonte,
                        quando=agora.isoformat(timespec="seconds"),
                    )
                    memoria.salvar(pasta)
                    feitos["duvidas"].append(
                        f"- `{acao.duvida.tema}`: {mascarar(acao.duvida.pergunta)}"
                    )
                if acao.rascunho:
                    gmail.gravar_rascunho(
                        montar_rascunho(
                            original,
                            conta=config.conta,
                            texto=acao.rascunho,
                            assinatura=_assinatura(config),
                        )
                    )
                anotar_acao(
                    pasta,
                    {
                        "quando": agora.isoformat(timespec="seconds"),
                        "id": acao.id,
                        "destino": acao.destino,
                        "categoria": acao.categoria,
                        "situacao": registro.situacao,
                    },
                )
                nome_cat = CATEGORIAS.get(acao.categoria or "", acao.destino)
                linha = f"- **{nome_cat}** — {registro.resumo}"
                if registro.nota_interna:
                    linha += f"\n  - Nota: {registro.nota_interna}"
                feitos[registro.situacao if registro.situacao in feitos else "ok"].append(linha)
                if acao.roteiro:
                    feitos["roteiro"].append(f"- {mascarar(acao.roteiro)}")

    titulos = {
        "rascunho": "Rascunhos prontos para revisar e enviar no Gmail",
        "para_voce": "Precisam de você (sem rascunho)",
        "ok": "Organizados",
        "roteiro": "Sugestões para o roteiro",
        "duvidas": "Dúvidas registradas na memória",
        "inscritos": "Inscritos no aviso de versões",
        "saidas": "Saíram do aviso de versões (tire do Cco de aviso ainda não enviado)",
        "spam": "Movidos para o Spam",
        "lixeira": "Movidos para a lixeira (recuperáveis por 30 dias)",
    }
    linhas: list[str] = []
    for chave, titulo in titulos.items():
        if feitos[chave]:
            linhas += [f"### {titulo} ({len(feitos[chave])})", "", *feitos[chave], ""]
    caminho_relatorio = _relatorio(pasta, agora, linhas or ["Nenhuma ação."])
    _json(
        {
            "relatorio": str(caminho_relatorio),
            **{chave: len(valor) for chave, valor in feitos.items()},
        }
    )


def _linha_do_pedido(id_usuario: str, pedido: str, *, inscrito_antes: bool) -> tuple[str, str]:
    """Seção do relatório e linha (sem o endereço) de quem pediu para entrar ou sair dos avisos."""
    if pedido == "sim":
        return "inscritos", f"- {id_usuario} (por e-mail)"
    if inscrito_antes:
        return "saidas", f"- {id_usuario}"
    return "para_voce", (
        f"- {id_usuario} pediu para sair dos avisos, mas este endereço não estava inscrito: "
        "a pessoa pode ter se inscrito com outro e-mail"
    )


def _vazia() -> Mensagem:
    """Marcador para mensagem ilegível (nunca recebe rascunho; ver a conferência do aplicar)."""
    return Mensagem(
        real_remetente="",
        responder_para_difere=False,
        real_responder_para="",
        real_nome="",
        real_assunto="",
        real_texto="",
        message_id="",
        referencias="",
        data_iso="",
        descadastrar=False,
        envio_em_massa=False,
        resposta_automatica=True,
        anexos=(),
    )


@app.command()
def pendencias() -> None:
    """Atualiza o que já foi respondido e lista rascunhos, 'para você' e atrasados."""
    pasta = cfg.pasta_suporte()
    config = cfg.carregar_config(pasta)
    agora = datetime.now(UTC)
    respondidos: list[str] = []
    rascunho_sumiu: list[str] = []
    with cfg.trava(pasta):
        estado = Estado.carregar(pasta)
        abertos = {
            k: r
            for k, r in estado.mensagens.items()
            if r.situacao in ("rascunho", "para_voce")
            or (
                r.situacao == "ok"
                and r.categoria in CATEGORIAS_DE_USUARIO
                and _dias(r.data, agora) <= 60
            )
        }
        if abertos:
            with _conectar(config) as gmail:
                gmail.selecionar("\\All")
                for msgid, registro in abertos.items():
                    mensagens = gmail.metadados(gmail.uids_do_fio(registro.thrid))
                    if not mensagens:
                        continue
                    respondida = any(
                        "\\Sent" in m.rotulos and int(m.msgid) > int(msgid) for m in mensagens
                    )
                    if respondida:
                        uid = gmail.uid_do_msgid(msgid)
                        if uid is not None:
                            gmail.rotular(
                                uid, [ROTULO_RESPONDIDO], [ROTULO_RASCUNHO, ROTULO_PARA_VOCE]
                            )
                        registro.situacao = "respondido"
                        respondidos.append(registro.resumo)
                    elif registro.situacao == "rascunho" and not any(
                        "\\Draft" in m.rotulos for m in mensagens
                    ):
                        rascunho_sumiu.append(registro.resumo)
            estado.salvar(pasta)

    pend = [r for r in estado.mensagens.values() if r.situacao in ("rascunho", "para_voce")]
    atrasados = [
        r
        for r in estado.mensagens.values()
        if r.situacao in ("rascunho", "para_voce", "ok")
        and r.categoria in CATEGORIAS_DE_USUARIO
        and r.categoria != "agradecimento"
        and _dias(r.data, agora) >= config.dias_atraso
    ]
    _json(
        {
            "respondidos_desde_a_ultima_vez": respondidos,
            "rascunho_apagado_sem_envio": rascunho_sumiu,
            "rascunhos_prontos": [
                {"resumo": r.resumo, "dias": _dias(r.data, agora)}
                for r in pend
                if r.situacao == "rascunho"
            ],
            "para_voce": [
                {"resumo": r.resumo, "nota": r.nota_interna, "dias": _dias(r.data, agora)}
                for r in pend
                if r.situacao == "para_voce"
            ],
            f"sem_resposta_ha_{config.dias_atraso}_dias_ou_mais": [
                {"resumo": r.resumo, "dias": _dias(r.data, agora)} for r in atrasados
            ],
        }
    )


@app.command()
def concluir(msgid: str) -> None:
    """Dá por resolvida, sem resposta por e-mail, uma mensagem 'para você' ou com rascunho."""
    pasta = cfg.pasta_suporte()
    config = cfg.carregar_config(pasta)
    with cfg.trava(pasta):
        estado = Estado.carregar(pasta)
        registro = estado.mensagens.get(msgid)
        if registro is None:
            raise ErroSuporteEmail(f"Mensagem {msgid} não está no estado do agente.")
        with _conectar(config) as gmail:
            gmail.selecionar("\\All")
            uid = gmail.uid_do_msgid(msgid)
            if uid is not None:
                gmail.rotular(uid, [], [ROTULO_RASCUNHO, ROTULO_PARA_VOCE])
        registro.situacao = "concluido"
        estado.salvar(pasta)
    typer.echo(f"Mensagem {msgid} concluída.")


@app.command()
def restaurar(msgid: str) -> None:
    """Tira da lixeira ou do spam e devolve à caixa de entrada (o 'novos' a mostra de novo)."""
    pasta = cfg.pasta_suporte()
    config = cfg.carregar_config(pasta)
    with cfg.trava(pasta):
        estado = Estado.carregar(pasta)
        with _conectar(config) as gmail:
            for pasta_especial in ("\\Trash", "\\Junk"):
                gmail.selecionar(pasta_especial)
                uid = gmail.uid_do_msgid(msgid)
                if uid is not None:
                    gmail.mover(uid, "INBOX")
                    estado.mensagens.pop(msgid, None)
                    estado.salvar(pasta)
                    typer.echo(f"Mensagem {msgid} devolvida à caixa de entrada.")
                    return
    raise ErroSuporteEmail(f"Mensagem {msgid} não está na lixeira nem no spam.")


@app.command()
def usuarios() -> None:
    """Cadastro dos usuários (mascarado): resumo e lista, do contato mais recente ao mais antigo."""
    cadastro = Cadastro.carregar(cfg.pasta_suporte())
    lista = sorted(cadastro.usuarios.values(), key=lambda u: u.ultimo_contato, reverse=True)
    _json({"resumo": cadastro.resumo(), "usuarios": [u.visao() for u in lista]})


@app.command("usuario-aviso")
def usuario_aviso(id_usuario: str, situacao: str = typer.Argument(..., help="sim ou nao")) -> None:
    """Liga ou desliga, à mão, o aviso de versões de um usuário (id do comando 'usuarios')."""
    if situacao not in ("sim", "nao"):
        raise ErroSuporteEmail("Situação deve ser 'sim' ou 'nao'.")
    pasta = cfg.pasta_suporte()
    with cfg.trava(pasta):
        cadastro = Cadastro.carregar(pasta)
        usuario = cadastro.por_id(id_usuario)
        if usuario is None:
            raise ErroSuporteEmail(f"Usuário {id_usuario} não encontrado.")
        atualizar_usuario(
            usuario,
            versao=None,
            corretoras=[],
            aviso="sim" if situacao == "sim" else "nao",
            quando=datetime.now().isoformat(timespec="seconds"),
        )
        cadastro.salvar(pasta)
    typer.echo(f"Aviso de versões de {id_usuario}: {situacao}.")


@app.command("importar-inscritos")
def importar_inscritos(arquivo: Path) -> None:
    """Importa inscritos do aviso de versões de um CSV com coluna 'email' (ex.: exportado do
    serviço do formulário do site). Quem já pediu SAIR (aviso 'nao') não é reinscrito."""
    import csv

    pasta = cfg.pasta_suporte()
    agora = datetime.now().isoformat(timespec="seconds")
    novos_inscritos = 0
    with cfg.trava(pasta):
        cadastro = Cadastro.carregar(pasta)
        with arquivo.open(encoding="utf-8-sig", newline="") as entrada:
            leitor = csv.DictReader(entrada)
            coluna = next(
                (c for c in leitor.fieldnames or [] if c.strip().lower() == "email"), None
            )
            if coluna is None:
                raise ErroSuporteEmail("O CSV precisa de uma coluna 'email'.")
            for linha in leitor:
                email = (linha.get(coluna) or "").strip().lower()
                if "@" not in email:
                    continue
                existente = cadastro.buscar(email)
                if existente and existente.aviso_versoes in ("sim", "nao"):
                    continue
                usuario = existente or cadastro.registrar_contato(email, "", agora, "inscricao")
                atualizar_usuario(usuario, versao=None, corretoras=[], aviso="sim", quando=agora)
                novos_inscritos += 1
        cadastro.salvar(pasta)
    typer.echo(f"{novos_inscritos} inscrito(s) importado(s).")


@app.command()
def duvidas(tema: str = typer.Option("", help="Só este tema.")) -> None:
    """Memória de dúvidas (temas, pergunta geral, última resposta, vezes) para consulta."""
    memoria = Memoria.carregar(cfg.pasta_suporte())
    lista = [d for d in memoria.ordenadas() if not tema or d.tema == tema]
    _json({"duvidas": [d.model_dump() for d in lista]})


@app.command("duvidas-site")
def duvidas_site(minimo: int = typer.Option(2, help="Ocorrências mínimas do tema.")) -> None:
    """Gera <pasta>/relatorios/duvidas-para-o-site.md com os temas recorrentes."""
    pasta = cfg.pasta_suporte()
    raiz = Path(__file__).resolve().parents[2]
    index = raiz / "site" / "index.html"
    if not index.exists():
        raise cfg.ErroSuporteEmail(f"Página do site não encontrada: {index}")
    publicadas = perguntas_do_site(index.read_text(encoding="utf-8"))
    texto = sugestoes_para_o_site(Memoria.carregar(pasta), publicadas, minimo)
    destino = pasta / "relatorios" / "duvidas-para-o-site.md"
    destino.write_text(texto + "\n", encoding="utf-8")
    _json({"arquivo": str(destino), "perguntas_ja_no_site": len(publicadas)})


AVISO_SEM_RESUMO = (
    '- As notas da versão não têm um bloco "Em resumo" que caiba no e-mail: escreva até três '
    "frases no rascunho, depois da primeira linha, antes de enviar."
)


@app.command("anunciar-versao")
def anunciar_versao() -> None:
    """Se saiu versão nova no GitHub, grava rascunho(s) do aviso aos inscritos (cópia oculta)."""
    pasta = cfg.pasta_suporte()
    config = cfg.carregar_config(pasta)
    versao = ultima_versao()
    with cfg.trava(pasta):
        anuncios = Anuncios.carregar(pasta)
        agora = datetime.now()
        if anuncios.referencia is None and not anuncios.anunciadas:
            anuncios.referencia = versao.tag
            anuncios.salvar(pasta)
            _json({"versao": versao.tag, "nova": False, "obs": "versão de referência gravada"})
            return
        if anuncios.ja_tratada(versao.tag):
            _json({"versao": versao.tag, "nova": False})
            return
        inscritos = [u.email for u in Cadastro.carregar(pasta).inscritos()]
        rascunhos = montar_rascunhos(
            versao, inscritos, conta=config.conta, assinatura=_assinatura(config)
        )
        if rascunhos:
            with _conectar(config) as gmail:
                for rascunho in rascunhos:
                    gmail.gravar_rascunho(rascunho)
        anuncios.anunciadas[versao.tag] = RegistroAnuncio(
            criado_em=agora.isoformat(timespec="seconds"),
            destinatarios=len(inscritos),
            rascunhos=len(rascunhos),
        )
        anuncios.salvar(pasta)
        sem_resumo = bool(rascunhos) and not resumo_das_notas(versao.notas)
        if rascunhos:
            _relatorio(
                pasta,
                agora,
                [
                    f"### Aviso da versão {versao.tag} ({len(rascunhos)} rascunho(s))",
                    "",
                    f"- {len(inscritos)} inscrito(s) em cópia oculta; revise e envie no Gmail.",
                    *([AVISO_SEM_RESUMO] if sem_resumo else []),
                    "",
                ],
            )
    _json(
        {
            "versao": versao.tag,
            "nova": True,
            "inscritos": len(inscritos),
            "rascunhos": len(rascunhos),
            "sem_resumo": sem_resumo,
        }
    )


def _inicio_da_janela(agora: datetime, horarios: tuple[int, ...]) -> datetime:
    """Início do último horário de rodada já alcançado (hoje ou ontem)."""
    candidatos = [
        (agora - timedelta(days=dias)).replace(hour=h, minute=0, second=0, microsecond=0)
        for dias in (0, 1)
        for h in horarios
    ]
    return max(c for c in candidatos if c <= agora)


@app.command("precisa-rodar")
def precisa_rodar() -> None:
    """Imprime 'sim' se a rodada do horário atual ainda não foi concluída; senão 'nao'."""
    pasta = cfg.pasta_suporte()
    config = cfg.carregar_config(pasta)
    arquivo = pasta / "rodada.json"
    agora = datetime.now()
    inicio = _inicio_da_janela(agora, config.horarios_rodada)
    if arquivo.exists():
        ultima = datetime.fromisoformat(json.loads(arquivo.read_text("utf-8"))["concluida_em"])
        if ultima >= inicio:
            typer.echo("nao")
            return
    typer.echo("sim")


@app.command("rodada-concluida")
def rodada_concluida() -> None:
    """Marca a rodada do horário atual como concluída (as tentativas seguintes não rodam)."""
    pasta = cfg.pasta_suporte()
    agora = datetime.now().isoformat(timespec="seconds")
    (pasta / "rodada.json").write_text(json.dumps({"concluida_em": agora}), encoding="utf-8")
    typer.echo(f"Rodada concluída em {agora}.")


@app.command("redes-sociais")
def redes_sociais(
    arquivo: Path = typer.Argument(..., help="Texto (.md ou .txt); a 1ª linha é o assunto."),
) -> None:
    """Guarda os rascunhos das redes no marcador "Redes sociais" do Gmail (não envia nada).

    Fica fora da caixa de entrada, então ``novos`` não a vê. Repetir o mesmo texto não duplica.
    """
    if arquivo.suffix.lower() not in (".md", ".txt") or not arquivo.is_file():
        raise ErroSuporteEmail(f"Arquivo .md ou .txt não encontrado: {arquivo}")
    primeira, _, texto = arquivo.read_text(encoding="utf-8-sig").strip().partition("\n")
    assunto = primeira.lstrip("# ").strip()
    if not assunto or not texto.strip():
        raise ErroSuporteEmail("O arquivo precisa do assunto na 1ª linha e do texto depois.")
    config = cfg.carregar_config(cfg.pasta_suporte())
    message_id, mensagem = montar_aviso_interno(conta=config.conta, assunto=assunto, texto=texto)
    with _conectar(config) as gmail:
        gmail.selecionar("\\All")
        if gmail.uid_do_message_id(message_id):
            typer.echo(f"Já estava em {ROTULO_REDES!r}: {assunto}")
            return
        gmail.criar_rotulo(ROTULO_REDES)
        gmail.gravar_no_rotulo(ROTULO_REDES, mensagem)
    typer.echo(f"Guardado em {ROTULO_REDES!r}: {assunto}")


def _saida_utf8() -> None:
    """O console do Windows usa cp1252; e-mails trazem emoji e outros caracteres fora dele."""
    for fluxo in (sys.stdout, sys.stderr):
        reconfigurar = getattr(fluxo, "reconfigure", None)
        if callable(reconfigurar):
            reconfigurar(encoding="utf-8", errors="replace")


def main() -> None:
    _saida_utf8()
    try:
        app()
    except ErroSuporteEmail as erro:
        typer.echo(f"ERRO: {erro}", err=True)
        raise SystemExit(2) from erro


if __name__ == "__main__":
    main()
