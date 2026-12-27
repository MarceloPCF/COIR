"""Comandos de importação: notas, eventos e planilhas da B3."""

import sys
from collections.abc import Sequence
from enum import StrEnum
from pathlib import Path
from typing import TYPE_CHECKING

import typer

from coir.config import dados_dir

if TYPE_CHECKING:
    from datetime import datetime

    from coir.parsing.extrair import Rejeitada
    from coir.servicos.lote import LoteLido, TitularNovo
    from coir.servicos.repetidas import Repetidas
from coir.cli.comum import ARQUIVO_EVENTOS, OpcaoBanco, _agora, _banco, _refs, app


class TitularNovoOpcao(StrEnum):
    PERGUNTAR = "perguntar"
    CRIAR = "criar"
    RECUSAR = "recusar"


class NotaRepetidaOpcao(StrEnum):
    PERGUNTAR = "perguntar"
    IMPORTAR = "importar"
    RECUSAR = "recusar"


def _sim(pergunta: str) -> bool:
    """Só "s" ou "sim" confirma; Enter vale não."""
    resposta = typer.prompt(f"{pergunta} [s/N]", default="n", show_default=False)
    return str(resposta).strip().lower() in ("s", "sim")


def _recusados(lote: "LoteLido", opcao: TitularNovoOpcao | None) -> Sequence["TitularNovo"]:
    """Quem a importação não deve criar. Sem a opção: pergunta no terminal; num script (entrada que
    não é terminal) nunca espera resposta e recusa."""
    if not lote.perguntar or opcao is TitularNovoOpcao.CRIAR:
        return ()
    if opcao is None:
        terminal = sys.stdin.isatty()
        opcao = TitularNovoOpcao.PERGUNTAR if terminal else TitularNovoOpcao.RECUSAR
    recusados: list[TitularNovo] = []
    for t in lote.novos:
        quem = (f"{t.nome or 'sem nome na nota'}, CPF {t.cpf}: {t.notas} nota(s) em "
                f"{t.arquivos} arquivo(s)")  # fmt: skip
        if opcao is TitularNovoOpcao.PERGUNTAR and _sim(
            f"Titular não cadastrado: {quem}. Criar e importar as notas dele?"
        ):
            continue
        recusados.append(t)
        print(f"Titular não cadastrado, notas deixadas de fora: {quem}")
    return recusados


def _aceitas(
    lote: "LoteLido", recusados: Sequence["TitularNovo"], opcao: NotaRepetidaOpcao | None
) -> "tuple[list[Repetidas], int]":
    """As notas já gravadas em outra conta que entram mesmo assim, e quantas ficam de fora. Sem a
    opção: pergunta no terminal; num script nunca espera resposta e recusa."""
    if opcao is None:
        terminal = sys.stdin.isatty()
        opcao = NotaRepetidaOpcao.PERGUNTAR if terminal else NotaRepetidaOpcao.RECUSAR
    aceitas: list[Repetidas] = []
    de_fora = 0
    for r in lote.repetidas_sem(recusados):
        onde = f"já na conta {r.conta}{'' if r.no_banco else ' (neste lote)'}"
        if r.lida_como:
            gravada = "já gravada(s)" if r.no_banco else "neste lote também"
            onde = f"{gravada} como {r.lida_como}, conta {r.conta}"
        quais = (f"{r.notas} nota(s) da {r.corretora} de {r.de:%d/%m/%Y} a {r.ate:%d/%m/%Y}, "
                 f"{onde}, entrariam na conta {r.conta_nova} com as mesmas operações")  # fmt: skip
        if opcao is NotaRepetidaOpcao.IMPORTAR or (
            opcao is NotaRepetidaOpcao.PERGUNTAR
            and _sim(f"Nota repetida em outra conta: {quais}. Importar mesmo assim?")
        ):
            aceitas.append(r)
            continue
        de_fora += r.notas
        print(f"Nota repetida em outra conta, não importada: {quais}")
    return aceitas, de_fora


def _chave_corretora(texto: str) -> str:
    """ "308" -> "codigo:308"; um CNPJ, com ou sem pontuação -> "cnpj:<14 dígitos>". O código
    fica como foi digitado, zeros à esquerda inclusive: é como a nota o imprime e como a pergunta
    o mostra ("0088" e "88" seriam chaves diferentes)."""
    digitos = "".join(c for c in texto if c.isdigit())
    if digitos and len(digitos) <= 4 and digitos == texto.strip():
        return f"codigo:{digitos}"
    if len(digitos) == 14:
        return f"cnpj:{digitos}"
    raise typer.BadParameter(
        f"{texto!r}: use o código da corretora na B3 (até 4 dígitos) ou o CNPJ (14 dígitos)"
    )


def _gravar_corretoras(caminho: Path, opcoes: Sequence[str], agora: "datetime") -> None:
    """``--corretora 308=XP``: guarda a escolha antes de ler, como a resposta à pergunta."""
    from coir.servicos.importacao import escolher_corretora

    for opcao in opcoes:
        chave, sinal, nome = opcao.partition("=")
        if not sinal or not nome.strip():
            raise typer.BadParameter(f"{opcao!r}: use CHAVE=CORRETORA (ex.: 308=XP ou 308=OUTRA)")
        escolher_corretora(caminho, _chave_corretora(chave), nome.strip().upper(), agora)


def _perguntar_corretoras(caminho: Path, lote: "LoteLido", agora: "datetime") -> None:
    """Depois de gravar, a corretora que o COIR não identificou: no terminal, pergunta qual é e
    guarda para as próximas leituras; num script só avisa como responder."""
    from coir.erros import ImportacaoError
    from coir.parsing.paginas import OUTRA
    from coir.servicos.importacao import corretoras_conhecidas, escolher_corretora

    conhecidas = corretoras_conhecidas()
    for c in lote.corretoras:
        quem = f"{c.impresso}: {c.paginas} página(s) em {c.arquivos} arquivo(s)"
        valor = c.chave.split(":", 1)[1]
        print(f"Corretora não identificada ({quem}). Notas lidas pelo layout padrão entram como "
              f"{c.nome}.")  # fmt: skip
        if not sys.stdin.isatty():
            print(f"  Para dizer qual é (vale nas próximas leituras): coir importar "
                  f"--corretora {valor}=<{'|'.join(conhecidas)}|OUTRA>")  # fmt: skip
            continue
        opcoes = "  ".join(f"[{i}] {n}" for i, n in enumerate(conhecidas, start=1))
        print(f"Qual é? (vale nas próximas leituras)\n  {opcoes}  [0] outra")
        resposta = str(typer.prompt("Número (Enter: decidir depois)", default="",
                                    show_default=False)).strip()  # fmt: skip
        if not resposta:
            continue
        if not resposta.isdecimal() or int(resposta) > len(conhecidas):
            print("Resposta não reconhecida: nada gravado para esta corretora")
            continue
        numero = int(resposta)  # "00" é zero: nunca o índice -1 da lista
        escolha = OUTRA if numero == 0 else conhecidas[numero - 1]
        try:
            escolher_corretora(caminho, c.chave, escolha, agora)
        except ImportacaoError as erro:
            print(f"Não guardado: {erro}")
            continue
        print(f"Guardado: {c.impresso} = {escolha}")


def _grupos(rejeitadas: Sequence["Rejeitada"]) -> None:
    """As notas não lidas por corretora e layout: a primeira de cada grupo campo a campo e, das
    outras, só o que muda."""
    from coir.servicos import diagnostico

    grupos = diagnostico.grupos(rejeitadas)
    if not grupos:
        return
    print("Notas não lidas, por corretora e layout:")
    for g in grupos:
        print(f"  {g.titulo()}")
        for c in g.primeiro.problemas:
            print(f"    - {diagnostico.detalhe(c)}")
        for r, d in g.itens[1:]:
            novos = [c for c in g.novidades(d) if c.problema]
            if novos:
                print(f"    {r.arquivo} p. {list(r.paginas)}: "
                      + "; ".join(diagnostico.detalhe(c) for c in novos))  # fmt: skip


@app.command("importar")
def importar(
    pasta: Path | None = typer.Argument(None, help="Pasta dos PDFs (padrão: _notas-corretagens)."),
    titular: str | None = typer.Option(
        None,
        help="CPF do titular (opcional: cada nota vai para o CPF impresso nela; só confere "
        "e cobre notas sem CPF válido).",
    ),
    banco: Path | None = OpcaoBanco,
    explicacoes: Path | None = typer.Option(
        None, help="CSV de divergências conhecidas (padrão: na pasta do gabarito)."
    ),
    senha: list[str] | None = typer.Option(
        None,
        help="Senha dos PDFs protegidos (repita a opção para várias); o começo do CPF dos "
        "titulares cadastrados é tentado sem precisar informar.",
    ),
    reprocessar: bool = typer.Option(
        False,
        "--reprocessar",
        help="Relê também as notas já importadas: a releitura vale sobre o que está gravado. "
        "Faz backup antes; nota que a releitura não confirma continua gravada.",
    ),
    corretora: list[str] | None = typer.Option(
        None,
        help="Corretora de notas que o COIR não identifica, pelo código da B3 ou pelo CNPJ "
        "impresso: 308=XP, 24933830000130=BTG ou 308=OUTRA (nenhuma das conhecidas). Fica "
        "guardada; repita a opção para várias. Sem ela, pergunta no terminal.",
    ),
    titular_novo: TitularNovoOpcao | None = typer.Option(
        None,
        "--titular-novo",
        help="Nota de CPF que não está cadastrado: criar o titular, recusar (deixa essas notas de "
        "fora) ou perguntar. Sem a opção, pergunta no terminal e, num script, recusa e sai com "
        "código 1. Banco sem titular e notas de um CPF só: cria sem perguntar.",
    ),
    coletar: bool = typer.Option(
        True,
        "--coletar/--sem-coletar",
        help="Consulta as tabelas públicas da B3 antes de ler (se a última coleta não é de hoje) e "
        "depois de gravar (emissores novos e nomes de pregão desconhecidos). Só com a sua "
        "autorização: 'coir tabelas-b3 autorizar' diz o que é enviado. Sem internet, segue com as "
        "tabelas em uso.",
    ),
    nota_repetida: NotaRepetidaOpcao | None = typer.Option(
        None,
        "--nota-repetida",
        help="Nota que já está no banco em outra conta do mesmo titular (mesma corretora, número, "
        "data e operações): importar mesmo assim (as operações contam duas vezes), recusar ou "
        "perguntar. Sem a opção, pergunta no terminal e, num script, recusa, sai com código 1 e "
        "volta a conferir na próxima importação.",
    ),
) -> None:
    """Importa as notas da pasta para o banco, numa transação e sem duplicar.

    Sai com código 1 se alguma nota for rejeitada sem estar no CSV de divergências conhecidas, ou
    se, num script, ficarem de fora notas de titular não cadastrado sem --titular-novo recusar ou
    notas repetidas em outra conta sem --nota-repetida recusar.
    """
    from coir.config import AutorizacaoB3, autorizacao_b3
    from coir.gabarito.comparar import carregar_explicacoes
    from coir.servicos import coleta_b3
    from coir.servicos import lote as servico

    dados = dados_dir(exigir=True)
    caminho, agora = _banco(banco), _agora()
    if coletar:  # antes de ler: tabelas da bolsa do dia (ADR 0006)
        _coletar_b3(dados, caminho, agora, antes=True,
                    perguntar=autorizacao_b3() is AutorizacaoB3.NAO_PERGUNTADO)  # fmt: skip
    refs = _refs()
    _gravar_corretoras(caminho, corretora or (), agora)
    lote = servico.ler_pasta(caminho, pasta or dados / "_notas-corretagens", refs, agora, titular,
                             senhas=senha or (), reprocessar=reprocessar)  # fmt: skip
    recusados = _recusados(lote, titular_novo)
    aceitas, repetidas_fora = _aceitas(lote, recusados, nota_repetida)
    sem_resposta = nota_repetida is None and not sys.stdin.isatty()
    rel = servico.importar(caminho, lote, refs, agora, recusados, aceitas, not sem_resposta)
    print(
        f"Arquivos lidos: {len(rel.arquivos_lidos)}; já importados: {len(rel.arquivos_ignorados)}"
    )
    print(f"Notas gravadas: {rel.notas_gravadas} ({rel.operacoes_gravadas} operações); "
          f"já no banco: {rel.notas_ja_no_banco}; rejeitadas: {len(rel.rejeitadas)}")  # fmt: skip
    if rel.notas_renormalizadas:
        print(f"Notas já gravadas com operações regravadas: {rel.notas_renormalizadas}")
    if reprocessar:
        print(f"Reprocessamento: {rel.notas_substituidas} substituída(s), "
              f"{rel.notas_removidas} removida(s)")  # fmt: skip
    for criado in rel.titulares_criados:
        print(f"Titular criado: {criado} (coir titular listar / renomear)")
    arquivo_exp = explicacoes or dados / "gabarito" / "divergencias-conhecidas.csv"
    conhecidas = {(e.nota, e.data) for e in carregar_explicacoes(arquivo_exp) if e.explica_rejeicao}
    novas = [r for r in rel.rejeitadas if (r.nota, r.data) not in conhecidas]
    for r in rel.rejeitadas:
        marca = "" if r in novas else " (conhecida)"
        print(f"  rejeitada{marca}: {r.arquivo} p. {list(r.paginas)}: {r.motivo}")
    _grupos(rel.rejeitadas)
    for aviso in rel.avisos:
        print(f"  aviso: {aviso}")
    if recusados:
        print(f"Notas deixadas de fora: {rel.notas_fora} (para criar o titular: coir importar "
              "--titular-novo criar)")  # fmt: skip
    if repetidas_fora:
        depois = "--nota-repetida importar" + ("" if sem_resposta else " --reprocessar")
        print(f"Notas já em outra conta, não importadas: {repetidas_fora} (para importar mesmo "
              f"assim: coir importar {depois})")  # fmt: skip
    if lote.corretoras:
        _perguntar_corretoras(caminho, lote, agora)
    # depois de gravar: emissores novos (eventos e proventos deles) e os nomes de pregão dos anos
    # das notas recusadas por nome desconhecido
    anos = coleta_b3.anos_sem_nome(rel.rejeitadas)
    coletar = coletar and autorizacao_b3() is AutorizacaoB3.AUTORIZADO  # sem ela, já foi dito
    if coletar and (rel.mudou or anos) and _coletar_b3(dados, caminho, agora, anos=anos) and anos:
        print(f"Nomes de pregão de {', '.join(map(str, anos))} baixados da B3: rode "
              "'coir importar' de novo para ler as notas recusadas por nome")  # fmt: skip
    if (
        novas
        or (recusados and titular_novo is None and not sys.stdin.isatty())
        or (repetidas_fora and sem_resposta)
    ):
        raise typer.Exit(1)


def _autorizada_b3(perguntar: bool) -> bool:
    """A consulta à bolsa está autorizada? Com ``perguntar``, num terminal, faz a pergunta; Enter
    deixa para depois. Sem terminal (script, tarefa agendada), só diz por que não consultou. Nada
    aqui derruba a importação."""
    from coir.config import AutorizacaoB3, autorizacao_b3

    escolha = autorizacao_b3()
    if escolha is AutorizacaoB3.AUTORIZADO:
        return True
    if perguntar and sys.stdin.isatty():
        _explicar_b3()
        try:
            resposta = input("Autorizar? (s = sim, n = não, Enter = decidir depois): ")
        except EOFError:  # entrada vazia (NUL no Windows se diz terminal): ninguém respondeu
            resposta = ""
            print()
        resposta = resposta.strip().lower()
        if resposta in ("s", "sim", "n", "nao", "não") and _gravar_autorizacao(resposta[0] == "s"):
            return resposta[0] == "s"
    motivo = ("você não autorizou" if escolha is AutorizacaoB3.RECUSADO
              else "falta a sua autorização")  # fmt: skip
    print(f"B3 não consultada: {motivo}. Seguem as tabelas que o COIR já tem (para autorizar: "
          "coir tabelas-b3 autorizar)")  # fmt: skip
    return False


def _explicar_b3() -> None:
    from coir.servicos import coleta_b3

    print(coleta_b3.PERGUNTA)
    for rotulo, texto in coleta_b3.EXPLICACAO:
        print(f"  {rotulo}: {texto}")


def _gravar_autorizacao(sim: bool) -> bool:
    from coir.config import salvar_autorizacao_b3
    from coir.erros import CoirError

    try:
        salvar_autorizacao_b3(sim)
    except (CoirError, OSError) as erro:
        print(f"A escolha não foi gravada: {erro}")
        return False
    print("Consulta à B3 autorizada (para retirar: coir tabelas-b3 autorizar --retirar)" if sim
          else "O COIR não consulta a B3 e continua com os dados que já tem")  # fmt: skip
    return True


def _coletar_b3(dados: Path, banco: Path, agora: "datetime", anos: Sequence[int] = (),
                antes: bool = False, perguntar: bool = False) -> bool:  # fmt: skip
    """Uma coleta da bolsa com o progresso no terminal; sem internet ou com resposta ruim, avisa e
    segue com as tabelas em uso. Devolve se terminou."""
    from coir import referencias
    from coir.config import modo_fonte_b3
    from coir.servicos import coleta_b3

    if not referencias.definir_fonte_b3(modo_fonte_b3(), referencias.pasta_b3_local(dados)):
        return False  # fonte da bolsa desligada (fontes.b3)
    if not _autorizada_b3(perguntar):
        return False
    if antes and coleta_b3.situacao(dados).data == agora.date():
        return True  # já coletou hoje
    try:
        r = coleta_b3.coletar(dados, banco, agora, anos_nomes=anos,
                              avisar=lambda texto: print(f"  {texto}", flush=True))  # fmt: skip
    except coleta_b3.ColetaB3Error as erro:
        print(f"Tabelas da B3 não atualizadas (seguem as de antes): {erro}")
        return False
    faltam = f"; sem resposta: {', '.join(r.falhas)}" if r.falhas else ""
    print(f"Tabelas da B3 de {r.data:%d/%m/%Y}: {r.emissores} emissor(es), "
          f"{r.eventos_novos} evento(s) novo(s){faltam}")  # fmt: skip
    if r.fontes:
        print(f"Não vieram (seguem os dados de antes): {coleta_b3.aviso_fontes(r.fontes)}")
    return coleta_b3.serviu(r, anos)


tabelas_b3_app = typer.Typer(help="Tabelas públicas da B3 coletadas neste computador.",
                             no_args_is_help=True)  # fmt: skip
app.add_typer(tabelas_b3_app, name="tabelas-b3")


@tabelas_b3_app.command("coletar")
def tabelas_b3_coletar(
    banco: Path | None = OpcaoBanco,
    ano: list[int] | None = typer.Option(
        None, help="Baixa também os nomes de pregão deste ano (COTAHIST, arquivo grande)."
    ),
) -> None:
    """Consulta a B3 agora: listas gerais e os emissores das notas de todos os titulares."""
    if not _coletar_b3(dados_dir(exigir=True), _banco(banco), _agora(), anos=ano or (),
                       perguntar=True):  # fmt: skip
        raise typer.Exit(1)


@tabelas_b3_app.command("autorizar")
def tabelas_b3_autorizar(
    retirar: bool = typer.Option(False, "--retirar", help="Retira a autorização."),
) -> None:
    """Autoriza a consulta à B3 (ou retira a autorização) e diz o que é enviado."""
    if not retirar:
        _explicar_b3()
    if not _gravar_autorizacao(not retirar):
        raise typer.Exit(1)


@tabelas_b3_app.command("situacao")
def tabelas_b3_situacao(banco: Path | None = OpcaoBanco) -> None:
    """De quando são as tabelas da B3 em uso e quem ficou sem resposta."""
    from coir.servicos import coleta_b3

    s = coleta_b3.situacao(dados_dir(exigir=True))
    if s.data is None:
        print("Nenhuma coleta da B3 neste computador ainda (coir tabelas-b3 coletar).")
        _situacao_do_cadastro(_banco(banco))
        return
    print(f"Tabelas da B3 de {s.data:%d/%m/%Y}: {s.emissores} emissor(es) consultado(s)")
    if s.falhas:
        print(f"Sem resposta na última coleta: {', '.join(s.falhas)}")
    if s.fontes:
        print(f"Não vieram na última tentativa: {coleta_b3.aviso_fontes(s.fontes)}")
    if s.anterior is not None:
        print(f"Coleta anterior guardada: {s.anterior:%d/%m/%Y} (coir tabelas-b3 voltar)")
    if s.semente:
        print(f"Histórico inicial: {s.semente}")
    _situacao_do_cadastro(_banco(banco))


def _situacao_do_cadastro(banco: Path) -> None:
    from coir.servicos import coleta_b3

    c = coleta_b3.cadastro(dados_dir(exigir=True), banco)
    print(f"Cadastro de instrumentos: {f'{c.data:%d/%m/%Y}' if c.data else 'nenhum'}")
    if c.faltam:
        print(f"Ativos das notas fora do cadastro: {', '.join(c.faltam)} (eventos deles podem "
              "faltar; importe um mais novo: coir tabelas-b3 importar-cadastro)")  # fmt: skip


@tabelas_b3_app.command("importar-cadastro")
def tabelas_b3_importar_cadastro(
    arquivo: Path = typer.Argument(
        exists=True, dir_okay=False,
        help="O CSV da tabela Cadastro de instrumentos (Boletim Diário do Mercado > Renda "
        "variável > Resumo de ações), com o nome que a B3 dá."
    ),
) -> None:  # fmt: skip
    """Importa o Cadastro de Instrumentos que você baixou do site da B3 pelo navegador."""
    from coir.servicos import coleta_b3

    r = coleta_b3.importar_cadastro(dados_dir(exigir=True), arquivo.read_bytes(), _agora().date(),
                                    arquivo.name)  # fmt: skip
    if not r.mudou:
        print(f"O cadastro de {r.data:%d/%m/%Y} já estava em uso; nada mudou.")
        return
    print(f"Cadastro de instrumentos de {r.data:%d/%m/%Y} em uso: {r.novos} ativo(s) novo(s).")


@tabelas_b3_app.command("voltar")
def tabelas_b3_voltar() -> None:
    """Volta às tabelas da B3 da coleta anterior (de novo: desfaz a volta)."""
    from coir.servicos import coleta_b3

    coleta_b3.voltar(dados_dir(exigir=True))
    print("Tabelas da B3 da coleta anterior em uso.")


@tabelas_b3_app.command("refazer")
def tabelas_b3_refazer() -> None:
    """Refaz as tabelas da B3 sem internet, pelas respostas guardadas de todas as coletas."""
    from coir.servicos import coleta_b3

    r = coleta_b3.refazer(dados_dir(exigir=True), _agora().date())
    print(f"Tabelas da B3 refeitas até a coleta de {r.data:%d/%m/%Y}.")


eventos_app = typer.Typer(help="Eventos corporativos e de custódia.", no_args_is_help=True)
app.add_typer(eventos_app, name="eventos")


@eventos_app.command("importar")
def eventos_importar(
    arquivo: Path | None = typer.Argument(
        None, help="CSV (padrão: eventos.csv na pasta de dados)."
    ),
    banco: Path | None = OpcaoBanco,
    substituir: bool = typer.Option(
        False, help="Remove do banco os eventos que não estão mais no CSV."
    ),
) -> None:
    """Grava no banco os eventos novos do CSV (reimportar não duplica)."""
    from coir import referencias
    from coir.db.sessao import conectar, fazer_backup, migrar
    from coir.servicos.eventos import importar_eventos, ler_csv

    caminho = _banco(banco)
    agora = _agora()
    migrar(caminho, agora)
    linhas = ler_csv(arquivo or dados_dir(exigir=True) / ARQUIVO_EVENTOS)
    fazer_backup(caminho, agora)  # regra 8: backup antes de importar
    with conectar(caminho) as fabrica, fabrica() as sessao:
        rel = importar_eventos(sessao, linhas, referencias.carregar(),
                               referencias.carregar_fiscais(), substituir)  # fmt: skip
    print(f"Eventos novos: {rel.novos}; já no banco: {rel.ja_no_banco}; removidos: {rel.removidos}")
    if rel.fora_do_csv:
        print(
            f"Aviso: {rel.fora_do_csv} evento(s) no banco que não estão no CSV "
            "(linha corrigida ou apagada); use --substituir para o banco seguir o CSV"
        )


b3_app = typer.Typer(help="Planilhas da Área do Investidor da B3.", no_args_is_help=True)
app.add_typer(b3_app, name="b3")


PASTA_B3 = "_relatorios-b3"


@b3_app.command("importar")
def b3_importar(
    pasta: Path | None = typer.Argument(None, help="Pasta dos xlsx (padrão: _relatorios-b3)."),
    titular: int | None = typer.Option(None, help="Id do titular (coir titular listar)."),
    banco: Path | None = OpcaoBanco,
) -> None:
    """Grava movimentação, negociação e posição (consolidado) da B3; reimportar não duplica."""
    from coir.db import repositorio as repo
    from coir.db.sessao import conectar, migrar
    from coir.servicos.b3 import importar_planilhas

    caminho, agora = _banco(banco), _agora()
    origem = pasta or dados_dir(exigir=True) / PASTA_B3
    arquivos = sorted(p for p in origem.glob("*.xlsx") if not p.name.startswith("~$"))
    migrar(caminho, agora)
    if titular is None:
        with conectar(caminho) as fabrica, fabrica() as s:
            ids = [t.id for t in repo.titulares(s)]
        if len(ids) != 1:
            raise typer.BadParameter(f"escolha o titular com --titular ({ids or 'nenhum'})")
        titular = ids[0]
    rel = importar_planilhas(caminho, arquivos, titular, agora)
    for a in rel.arquivos:
        tipo = a.tipo.value if a.tipo else "RECUSADA" if a.recusada else "ignorado"
        print(f"  {a.arquivo}: {tipo}, {a.novas} nova(s) de {a.linhas} ({a.detalhe})")
    print(f"Linhas novas: {rel.novas}")
    if rel.recusadas:
        raise typer.Exit(1)
