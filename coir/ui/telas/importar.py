"""Tela 3 — Importar notas: escolher PDFs (ou a pasta das notas), progresso e o resultado
arquivo a arquivo. Os PDFs escolhidos são guardados na pasta das notas (para a conferência).
"""

from collections.abc import Awaitable, Callable, Sequence
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from nicegui import events, run, ui

from coir.config import AutorizacaoB3
from coir.config import autorizacao_b3 as escolha_b3
from coir.domain.formato import quantos
from coir.erros import CoirError, NomeSemCadastroError
from coir.servicos import coleta_b3, lote, manutencao
from coir.servicos.estado import Estado
from coir.servicos.importacao import (
    NomeAmbiguo,
    RelatorioImportacao,
    ResultadoArquivo,
    divergencias_conhecidas,
    escolher_codigo,
    por_arquivo,
)
from coir.servicos.repetidas import Repetidas
from coir.ui import autorizacao_b3, clique, mascara, ocupado, pastas, perguntas_importacao
from coir.ui.aviso import aviso
from coir.ui.telas import importar_b3, importar_recusas

RENORMALIZADAS = ("nota já gravada teve", "notas já gravadas tiveram")

ICONES = {
    "gravado": ("check_circle", "coir-positivo"),
    "repetido": ("drag_handle", ""),
    "rejeitado": ("cancel", "coir-negativo"),
    "aviso": ("warning", "coir-carimbo"),
    "nao_se_aplica": ("do_not_disturb_on", ""),
    "fora": ("person_off", "coir-carimbo"),
    "outra_conta": ("content_copy", "coir-carimbo"),
}
ROTULOS = {
    "gravado": "gravado",
    "repetido": "já importado",
    "rejeitado": "rejeitado",
    "aviso": "gravado com aviso",
    "nao_se_aplica": "não se aplica",
    "fora": "deixado de fora",
    "outra_conta": "já está em outra conta",
}


@dataclass
class _Andamento:
    feitos: int = 0
    total: int = 0
    arquivo: str = ""
    ativo: bool = False
    erros: list[str] = field(default_factory=list[str])

    def __call__(self, feitos: int, total: int, arquivo: str) -> None:  # chamado na thread
        self.feitos, self.total, self.arquivo = feitos, total, arquivo
        ocupado.detalhar(f"{feitos} de {total} arquivos" + ("" if arquivo else ": gravando"))


def _pdfs(pasta: Path) -> list[Path]:
    if not pasta.is_dir():
        return []
    return sorted(p for p in pasta.iterdir() if p.is_file() and p.suffix.lower() == ".pdf")


@dataclass
class _Controles:
    envio: ui.upload
    pasta: ui.button
    senha: ui.input
    reprocessar: ui.checkbox
    barra: ui.linear_progress
    texto: ui.label
    trocar_pasta: Callable[[], Awaitable[None]]


def _controles(
    estado: Estado,
    ao_enviar: Callable[[events.MultiUploadEventArguments], Awaitable[None]],
    importar_pasta: Callable[[], Awaitable[None]],
) -> _Controles:
    """Envio dos PDFs, pasta das notas, senha, reprocessar e a barra de andamento."""
    with ui.column().classes("coir-folha w-full gap-3"):
        with ui.row().classes("w-full items-center gap-3"):
            envio = (
                ui.upload(
                    multiple=True,
                    auto_upload=True,
                    on_multi_upload=ao_enviar,
                    label="Escolher PDFs ou arrastar para cá",
                )
                .props('accept=".pdf,application/pdf" flat')
                .classes("coir-envio min-w-[340px]")
                .mark("enviar-pdfs")
            )
            qtd = len(_pdfs(estado.pasta_notas))
            pasta = (
                ui.button(
                    f"Importar a pasta das notas ({qtd} PDFs)",
                    icon="folder_open",
                    on_click=importar_pasta,
                )
                .props("outline")
                .mark("importar-pasta")
            )
        senha = (
            ui.input(
                "Senha dos PDFs (se houver)",
                password=True,
                password_toggle_button=True,
            )
            .props("outlined dense")
            .classes("min-w-[340px]")
            .tooltip(
                "O COIR já tenta o começo do CPF dos titulares cadastrados. A senha vale para "
                "todos os PDFs do lote e fica só na memória até fechar o programa."
            )
            .mark("senha-pdfs")
        )
        reprocessar = (
            ui.checkbox("Reprocessar notas já importadas")
            .tooltip(
                "Lê de novo os PDFs escolhidos e fica com a releitura, útil se o COIR leu algo "
                "errado ou se a corretora corrigiu a nota. Faz backup antes; nota que a "
                "releitura não confirma continua como está."
            )
            .mark("reprocessar")
        )
        trocar = pastas.seletor(estado, "pasta_notas", "Pasta das notas", estado.pasta_notas,
                                ui.navigate.reload)  # fmt: skip
        barra = ui.linear_progress(value=0, show_value=False).props("rounded size=8px")
        texto = ui.label("").classes("coir-subtitulo text-sm")
    return _Controles(envio, pasta, senha, reprocessar, barra, texto, trocar)


@clique.longo
async def _eventos_automaticos(estado: Estado) -> int:
    """Depois de importar: lança os eventos seguros que as notas novas tornaram aplicáveis.
    Devolve quantos."""
    try:
        with ocupado.processando("Conferindo os eventos das notas importadas"):
            automaticos = await run.io_bound(estado.lancar_eventos_automaticos, True)
    except CoirError as erro:
        ui.notify(f"Eventos não lançados: {erro}", type="warning", multi_line=True)
        return 0
    lancados = len(automaticos.ids) if automaticos else 0
    if lancados:
        ui.notify(f"{quantos(lancados, 'evento lançado', 'eventos lançados')} automaticamente. "
                  "Veja na tela Eventos.", type="positive", multi_line=True)  # fmt: skip
    return lancados


def area(estado: Estado, ao_mudar: Callable[[], object]) -> None:
    """Escolha dos arquivos, andamento e resultado (também usada no assistente)."""
    andamento = _Andamento()
    lidos: list[Path] = []  # os arquivos da última importação (para importar de novo os recusados)

    @clique.unico
    async def gravar_escolhas(escolhas: dict[NomeAmbiguo, str], arquivos: set[str]) -> None:
        try:
            for a, ticker in escolhas.items():
                await run.io_bound(escolher_codigo, estado.banco, a.corretora, a.conta, a.nome,
                                   a.data, ticker, estado.agora())  # fmt: skip
        except CoirError as erro:
            ui.notify(f"Escolha não gravada: {erro}", type="negative", multi_line=True)
            return
        await importar([p for p in lidos if p.name in arquivos])

    def desfeito(erro: CoirError) -> None:  # lote desfeito: nada gravado
        ui.notify(
            f"Importação cancelada, nada foi gravado: {erro}",
            type="negative",
            multi_line=True,
            timeout=0,
            close_button="OK",
        )

    def comecar(total: int, primeiro: str) -> None:
        andamento.ativo, andamento.erros = True, []
        andamento(0, total, primeiro)
        travar(True)

    def terminar() -> None:
        andamento.ativo = False
        travar(False)
        mostrar_andamento()

    @clique.longo
    async def importar(
        arquivos: Sequence[Path], enviados: Sequence[tuple[str, bytes]] = ()
    ) -> None:
        """Lê os arquivos (os da pasta ou os enviados) sem gravar nada, pergunta se algum é de
        titular que não existe ou tem nota que já está em outra conta, e só então grava."""
        if andamento.ativo:
            return
        if not arquivos and not enviados:
            ui.notify("Nenhum PDF para importar.", type="warning")
            return
        digitada = str(c.senha.value or "").strip()
        if digitada and digitada not in estado.senhas_informadas:
            estado.senhas_informadas.append(digitada)  # vale até fechar o COIR; nunca gravada
        opcoes = (estado.extrator, andamento, list(estado.senhas_informadas),
                  bool(c.reprocessar.value))  # fmt: skip
        await _coletar_b3_antes(estado)
        comecar(len(arquivos) or len(enviados), arquivos[0].name if arquivos else enviados[0][0])
        try:
            with ocupado.processando("Lendo as notas"):
                if enviados:
                    lido = await run.io_bound(lote.ler_enviados, estado.banco, enviados,
                                              estado.pasta_notas, estado.refs, estado.agora(),
                                              *opcoes)  # fmt: skip
                else:
                    lido = await run.io_bound(lote.ler, estado.banco, arquivos, estado.refs,
                                              estado.agora(), None, *opcoes)  # fmt: skip
        except CoirError as erro:
            desfeito(erro)
            return
        finally:
            terminar()
        if lido.perguntar:
            perguntas_importacao.titulares_novos(
                lido.novos, lido.primeiro_uso, lambda recusados: conferir_contas(lido, recusados)
            )
        else:
            await conferir_contas(lido, ())

    async def conferir_contas(lido: lote.LoteLido, recusados: tuple[lote.TitularNovo, ...]) -> None:
        if repetidas := lido.repetidas_sem(recusados):
            perguntas_importacao.notas_repetidas(
                repetidas, lambda aceitas: gravar(lido, recusados, aceitas)
            )
        else:
            await gravar(lido, recusados, ())

    @clique.unico
    async def gravar(
        lido: lote.LoteLido, recusados: tuple[lote.TitularNovo, ...], aceitas: tuple[Repetidas, ...]
    ) -> None:
        if andamento.ativo:
            return
        comecar(len(lido.arquivos), "")
        try:
            with ocupado.processando("Gravando as notas"):
                rel = await run.io_bound(lote.importar, estado.banco, lido, estado.refs,
                                         estado.agora(), recusados, aceitas)  # fmt: skip
        except CoirError as erro:
            desfeito(erro)
            return
        finally:
            terminar()
        lidos[:] = lido.arquivos
        estado.invalidar()
        mostrar(rel, lido.corretoras)
        if rel.mudou:  # emissores novos: os eventos e proventos deles vêm da B3 antes
            await _coletar_b3_depois(estado)
        eventos_lancados = 0
        if rel.mudou:  # as notas novas podem pôr ativos em carteira na data de um evento
            eventos_lancados = await _eventos_automaticos(estado)
            await run.io_bound(
                estado.importou, rel.backup, "notas", rel.o_que_entrou(eventos_lancados)
            )
        mostrar_desfazer()
        if rel.mudou or rel.titulares_criados:
            ao_mudar()
        if rel.mudou:  # as notas já entraram: a pergunta não segura a importação
            feita = estado.importacao
            autorizacao_b3.perguntar_uma_vez(
                estado, lambda: completar(rel, feita, eventos_lancados)
            )

    @clique.longo
    async def completar(
        rel: RelatorioImportacao, feita: manutencao.ImportacaoFeita | None, eventos_lancados: int
    ) -> None:
        """Autorizou depois de importar: o que a coleta teria trazido antes. Os eventos lançados
        aqui são da mesma importação, e o Desfazer continua valendo para ela."""
        if not await _coletar_b3_depois(estado):
            return
        desfazia = (
            feita is not None and estado.importacao is feita
            and await run.io_bound(manutencao.por_que_nao_desfaz, estado.banco, feita) is None
        )  # fmt: skip
        novos = await _eventos_automaticos(estado)
        if feita is not None and desfazia and novos:
            await run.io_bound(
                estado.importou, feita.backup, "notas", rel.o_que_entrou(eventos_lancados + novos)
            )
        mostrar_desfazer()
        ao_mudar()

    @clique.longo
    async def ao_enviar(e: events.MultiUploadEventArguments) -> None:
        recebidos = [(f.name, await f.read()) for f in e.files]
        if not c.envio.is_deleted:  # a tela pode ter sido refeita durante o envio
            c.envio.reset()
        await importar([], recebidos)

    @clique.unico
    async def importar_pasta() -> None:
        """Nunca importa direto: mostra qual é a pasta e o que há de novo nela."""
        pasta = estado.pasta_notas
        arquivos = _pdfs(pasta)
        try:
            with ocupado.processando("Conferindo a pasta das notas"):
                conferencia = await run.io_bound(lote.conferir_pdfs, estado.banco, arquivos)
        except CoirError as erro:
            ui.notify(str(erro), type="negative", multi_line=True)
            return
        perguntas_importacao.confirmar_pasta(
            pasta, conferencia, lambda: importar(arquivos), c.trocar_pasta,
            reprocessar=bool(c.reprocessar.value),
        )  # fmt: skip

    c = _controles(estado, ao_enviar, importar_pasta)

    def travar(sim: bool) -> None:
        if c.envio.is_deleted:
            return  # a importação continua, mas o usuário saiu da tela (ou ela foi refeita)
        c.envio.set_enabled(not sim)
        c.pasta.set_enabled(not sim)

    def mostrar_andamento() -> None:
        if c.barra.is_deleted:
            return
        visivel = andamento.ativo and andamento.total > 0
        c.barra.set_visibility(visivel)
        c.texto.set_visibility(visivel)
        if visivel:
            c.barra.set_value(andamento.feitos / andamento.total)
            lendo = f": {andamento.arquivo}" if andamento.arquivo else ": gravando"
            c.texto.set_text(f"{andamento.feitos} de {andamento.total} arquivos{lendo}")

    mostrar_andamento()
    ui.timer(0.25, mostrar_andamento)

    def desfez() -> None:
        if not resultado.is_deleted:
            resultado.clear()
        ao_mudar()

    mostrar_desfazer = perguntas_importacao.faixa_desfazer(
        estado, "notas", estado.pasta_notas, desfez
    )
    resultado = ui.column().classes("w-full gap-2")

    def mostrar(rel: RelatorioImportacao, corretoras: Sequence[lote.CorretoraAPerguntar]) -> None:
        if resultado.is_deleted:
            return  # o usuário saiu da tela (ou ela foi refeita) durante a importação
        linhas = por_arquivo(rel, divergencias_conhecidas(estado.dados))
        resultado.clear()
        with resultado:
            _nomes_b3(estado, rel, lambda nomes: importar([p for p in lidos if p.name in nomes]))
            _resultado(rel, linhas, gravar_escolhas)
            importar_recusas.corretoras(estado, corretoras)
            importar_recusas.grupos(estado, rel.rejeitadas)


def _consulta_b3(estado: Estado) -> bool:
    return estado.fonte_b3 and escolha_b3() is AutorizacaoB3.AUTORIZADO


@clique.longo
async def _coletar_b3_antes(estado: Estado) -> None:
    """Antes de ler as notas: as tabelas da B3 do dia (ADR 0006). Sem internet ou com resposta
    ruim, avisa e lê com as de antes; sem a autorização, lê com as que tem."""
    if not _consulta_b3(estado) or coleta_b3.situacao(estado.dados).data == estado.agora().date():
        return
    try:
        with ocupado.processando("Atualizando as tabelas públicas da B3"):
            r = await run.io_bound(estado.coletar_b3, (), ocupado.detalhar)
        if r is not None and r.fontes:
            ui.notify(f"A B3 não respondeu a tudo; no que faltou, valem os dados de antes: "
                      f"{coleta_b3.aviso_fontes(r.fontes)}",
                      type="warning", multi_line=True)  # fmt: skip
    except CoirError as erro:
        ui.notify(f"Tabelas da B3 não atualizadas; as notas são lidas com as de antes: {erro}",
                  type="warning", multi_line=True)  # fmt: skip


@clique.longo
async def _coletar_b3_depois(estado: Estado, anos: Sequence[int] = ()) -> bool:
    """Depois de gravar: os emissores novos das notas (eventos e proventos deles) e, com
    ``anos``, os nomes de pregão desses anos. Devolve se terminou."""
    if not _consulta_b3(estado):
        return False
    texto = ("Baixando os nomes de pregão da B3 (arquivo grande, alguns minutos)" if anos
             else "Consultando a B3 pelos eventos das empresas novas")  # fmt: skip
    try:
        with ocupado.processando(texto):
            r = await run.io_bound(estado.coletar_b3, anos, ocupado.detalhar)
    except CoirError as erro:
        ui.notify(f"Tabelas da B3 não atualizadas (seguem as de antes): {erro}",
                  type="warning", multi_line=True)  # fmt: skip
        return False
    if r is None or not anos:
        return r is not None  # fonte que faltou: já avisado antes de ler as notas
    if not coleta_b3.serviu(r, anos):
        ui.notify(f"Nomes de pregão não baixados: {coleta_b3.aviso_fontes(r.fontes)}",
                  type="warning", multi_line=True)  # fmt: skip
        return False
    return True


def _nomes_b3(
    estado: Estado,
    rel: RelatorioImportacao,
    importar_de_novo: Callable[[set[str]], Awaitable[None]],
) -> None:
    """Notas recusadas por nome de pregão desconhecido: oferece baixar os nomes daqueles anos
    (COTAHIST, só os anos que faltam) e importar de novo esses arquivos."""
    anos = coleta_b3.anos_sem_nome(rel.rejeitadas)
    if not anos or not estado.fonte_b3:
        return
    arquivos = {r.arquivo for r in rel.rejeitadas if isinstance(r.erro, NomeSemCadastroError)}
    rotulo = ", ".join(map(str, anos))

    @clique.unico
    async def baixar() -> None:
        if await _coletar_b3_depois(estado, anos):
            await importar_de_novo(arquivos)

    async def pedir() -> None:
        if _consulta_b3(estado):
            await baixar()
        else:
            autorizacao_b3.perguntar(estado, baixar)

    with ui.row().classes("w-full items-center gap-3").mark("nomes-b3"):
        texto = (f"{quantos(len(arquivos), 'arquivo', 'arquivos')} com nome de pregão que as "
                 "tabelas não conhecem. A B3 publica os nomes de cada ano num arquivo de "
                 "cotações.")  # fmt: skip
        ui.label(texto).classes("text-sm")
        ui.button(f"Baixar nomes de {rotulo} e tentar de novo", icon="download",
                  on_click=pedir).props("unelevated").mark("baixar-nomes-b3")  # fmt: skip


def _resultado(
    rel: RelatorioImportacao, linhas: list[ResultadoArquivo],
    gravar_escolhas: Callable[[dict[NomeAmbiguo, str], set[str]], Awaitable[None]],
) -> None:  # fmt: skip
    """O resultado da importação: resumo, códigos a escolher, cada arquivo e os avisos."""
    _resumo(rel, linhas)
    if rel.ambiguos:
        _perguntar_codigos(rel.ambiguos, gravar_escolhas)
    with ui.column().classes("coir-folha w-full gap-0 p-0"):
        for linha in linhas:
            _linha(linha)
    avisos = [a for a in rel.avisos if not any(x.arquivo in a for x in linhas)]
    for texto in (a for a in avisos if "já importada" not in a):
        aviso(f"Aviso: {mascara.texto(texto)}")
    repetidas = [a for a in avisos if "já importada" in a]
    if rel.arquivos_ignorados or rel.notas_ja_no_banco or repetidas:
        ui.label(
            "Notas que já estavam no banco não são gravadas de novo (cada nota entra uma "
            'vez só). Para ler de novo, marque "Reprocessar notas já importadas". Os '
            "PDFs continuam na pasta onde estão; a tela Notas abre o original de lá."
        ).classes("coir-subtitulo text-sm").mark("info-repetidas")
        for texto in repetidas:
            ui.label(mascara.texto(texto)).classes("coir-subtitulo text-xs")


def _resumo(rel: RelatorioImportacao, linhas: list[ResultadoArquivo]) -> None:
    rejeitados = sum(1 for x in linhas if x.situacao == "rejeitado")
    with ui.row().classes("items-baseline gap-6"):
        for rotulo, valor, classe in (
            ("arquivos", len(linhas), ""),
            ("notas gravadas", rel.notas_gravadas, "coir-positivo"),
            *(
                [("notas substituídas", rel.notas_substituidas, "coir-carimbo")]
                if rel.notas_substituidas
                else []
            ),
            *(
                [("registros antigos removidos", rel.notas_removidas, "coir-carimbo")]
                if rel.notas_removidas
                else []
            ),
            ("notas que já estavam no banco", rel.notas_ja_no_banco, ""),
            ("arquivos já importados", len(rel.arquivos_ignorados), ""),
            *(
                [("notas deixadas de fora", rel.notas_fora, "coir-carimbo")]
                if rel.notas_fora
                else []
            ),
            *(
                [("notas já em outra conta", rel.notas_outra_conta, "coir-carimbo")]
                if rel.notas_outra_conta
                else []
            ),
            ("notas rejeitadas", len(rel.rejeitadas), "coir-negativo" if rejeitados else ""),
        ):
            with ui.column().classes("gap-0"):
                ui.label(str(valor)).classes(f"coir-numero text-2xl {classe}")
                ui.label(rotulo).classes("coir-campo-rotulo")
    if rel.notas_fora:
        ui.label(
            "As notas do titular que você não quis criar não entraram no banco. Se esses arquivos "
            "forem importados de novo, o COIR pergunta outra vez."
        ).classes("coir-subtitulo text-sm").mark("info-fora")
    if rel.notas_outra_conta:
        ui.label(
            "As notas que já estão em outra conta não foram importadas, e o COIR lembra dessa "
            'escolha. Para importá-las, marque "Reprocessar notas já importadas" e importe de novo.'
        ).classes("coir-subtitulo text-sm").mark("info-outra-conta")
    if rel.titulares_criados:
        ui.label("Titular criado pela nota: confira o nome em Cadastros.").classes("coir-carimbo")
    if rel.notas_renormalizadas:
        ui.label(
            f"{quantos(rel.notas_renormalizadas, *RENORMALIZADAS)} as operações regravadas "
            "(tabelas de referência mudaram)."
        ).classes("coir-subtitulo")


def _perguntar_codigos(
    ambiguos: Sequence[NomeAmbiguo],
    gravar: Callable[[dict[NomeAmbiguo, str], set[str]], Awaitable[None]],
) -> None:
    """Nome de pregão que valia para mais de um código na data: pergunta qual é, uma vez por
    conta, nome e pregão (os dois códigos podem ter sido negociados em dias diferentes), e
    importa de novo as notas recusadas por isso."""
    perguntas: dict[tuple[str, str, str, date], NomeAmbiguo] = {}
    for a in ambiguos:
        perguntas.setdefault((a.corretora, a.conta, a.nome, a.data), a)
    escolhas: dict[NomeAmbiguo, ui.radio] = {}
    with ui.column().classes("coir-folha w-full gap-2").mark("codigos-em-duvida"):
        ui.label("Qual é o código do ativo?").classes("coir-titulo text-base")
        ui.label(
            "A nota traz só o nome de pregão, e na data ele valia para mais de um código. O COIR "
            "não escolhe no palpite. Confira no extrato da corretora ou na Área do Investidor "
            "da B3 e marque o código negociado em cada pregão; a escolha fica guardada para "
            "as notas dessa conta naquele dia. Se preferir, importe antes a planilha de "
            "negociação da B3 do período: com ela o COIR acha o código sozinho."
        ).classes("coir-subtitulo text-sm")
        for a in perguntas.values():
            with ui.row().classes("items-center gap-4"):
                ui.label(
                    f"{a.especificacao}, nota de {a.data:%d/%m/%Y} ({a.corretora}, conta {a.conta})"
                ).classes("font-medium")
                escolhas[a] = (
                    ui.radio(list(a.codigos))
                    .props("inline dense")
                    .mark(f"codigo-{a.nome}-{a.data:%Y%m%d}")
                )

        async def confirmar() -> None:
            marcadas = {a: str(r.value) for a, r in escolhas.items() if r.value}
            if not marcadas:
                ui.notify("Marque o código de pelo menos um ativo.", type="warning")
                return
            chaves = {(a.corretora, a.conta, a.nome, a.data) for a in marcadas}
            arquivos = {a.arquivo for a in ambiguos
                        if (a.corretora, a.conta, a.nome, a.data) in chaves}  # fmt: skip
            await gravar(marcadas, arquivos)

        ui.button("Gravar a escolha e importar de novo", icon="check", on_click=confirmar).mark(
            "gravar-codigos"
        )


def _linha(x: ResultadoArquivo) -> None:
    icone, classe = ICONES[x.situacao]
    with ui.row().classes("coir-item-lista w-full items-start gap-3 px-4 py-2"):
        ui.icon(icone, size="20px").classes(classe)
        with ui.column().classes("gap-0 grow min-w-0"):
            ui.label(x.arquivo).classes("font-medium break-all")
            for d in x.detalhes:
                ui.label(d).classes("coir-subtitulo text-sm")
        situacao = ROTULOS[x.situacao] + (" (divergência conhecida)" if x.conhecida else "")
        if x.notas:
            situacao = (f"{quantos(x.notas, 'nota gravada', 'notas gravadas')}; outras recusadas"
                        if x.situacao == "rejeitado"
                        else f"{quantos(x.notas, 'nota', 'notas')} · {situacao}")  # fmt: skip
        ui.label(situacao).classes(f"text-sm whitespace-nowrap {classe}")


def montar(estado: Estado, ao_mudar: Callable[[], object]) -> None:
    ui.label("Importar").classes("coir-titulo-pagina")
    with ui.tabs().props("no-caps align=left").classes("w-full") as abas:
        t_notas = ui.tab("Notas de corretagem (PDF)").mark("aba-notas")
        t_b3 = ui.tab("Planilhas da B3 (xlsx)").mark("aba-b3")
    with ui.tab_panels(abas, value=t_notas).classes("w-full bg-transparent"):
        with ui.tab_panel(t_notas).classes("p-0 pt-3 gap-3"):
            ui.label(
                "Escolha os PDFs das notas de corretagem. A nota que não fecha não entra, e o "
                "motivo aparece abaixo. Importar de novo o mesmo arquivo não duplica nada.",
            ).classes("coir-subtitulo")
            area(estado, ao_mudar)
        with ui.tab_panel(t_b3).classes("p-0 pt-3"):
            importar_b3.area(estado, ao_mudar)
