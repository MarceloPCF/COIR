"""Banco + motor -> dados dos relatórios de um titular e ano -> arquivos (xlsx, csv, pdf).

A apuração vai até o fim do ano ou até a data de geração, o que vier antes: uma opção que
vence depois de hoje não pode virar pó num relatório do ano em curso.
"""

from collections.abc import Callable, Iterable
from datetime import date, datetime
from pathlib import Path

from sqlalchemy import select

from coir import fontes, referencias
from coir.config import dentro_do_repositorio
from coir.db import repositorio as repo
from coir.db.modelos import Conta
from coir.db.sessao import conectar
from coir.domain.fiscal import Apuracao, AtivoIsolado, Visao
from coir.domain.parametros import ReferenciasFiscais
from coir.domain.proventos import Provento
from coir.domain.referencias import RE_SERIE_OPCAO, Referencias
from coir.domain.relatorio import DadosRelatorio, InfoAtivo, NotaDoLivro
from coir.engine.apuracao import apurar
from coir.engine.fiagro import avisos_fii_fiagro
from coir.engine.movimentos import carteira, carteiras
from coir.engine.obrigatoriedade import aviso_irpf_minimo, aviso_obrigatoriedade
from coir.erros import ConfiguracaoError, ExportacaoError, MotorError
from coir.reports.fiscais import TODOS, relatorios
from coir.reports.saida_csv import escrever_csv
from coir.servicos import carne_leao as servico_carne_leao
from coir.servicos import darf as servico_darf
from coir.servicos import outros_custos, saldos_iniciais
from coir.servicos.apuracao import Entradas, entradas
from coir.servicos.proventos import proventos_banco

FORMATOS = ("xlsx", "csv", "pdf")


def info_ativos(
    tickers: Iterable[str], refs: Referencias, fiscais: ReferenciasFiscais, pasta: Path,
) -> dict[str, InfoAtivo]:  # fmt: skip
    """Cadastro público de cada ticker para a declaração: emissor e especificação pelo cadastro de
    instrumentos da B3, CNPJ pelo pacote (emissores.csv por cima; o do FCA quando o código foi
    reaproveitado); opção pelo ativo-objeto."""
    instrumentos = fontes.instrumentos(pasta)
    emissores = fontes.emissores(pasta)
    por_ticker = fontes.correcoes_por_ticker(pasta)
    saida: dict[str, InfoAtivo] = {}
    for ticker in sorted(set(tickers)):
        objeto = None
        base = ticker
        if RE_SERIE_OPCAO.match(ticker) and fiscais.tipos.tabela.get(ticker) is None:
            objeto = refs.opcoes_raiz.get(ticker[:4])
            base = objeto or ticker
        emissor, especificacao, nome = instrumentos.get(base, (base[:4], "", ""))
        cnpj, razao, tipo = por_ticker.get(base) or emissores.get(emissor, (None, nome, ""))
        saida[ticker] = InfoAtivo(
            emissor=emissor, cnpj=cnpj, razao_social=razao or nome,
            especificacao=especificacao, tipo_b3=tipo, objeto=objeto,
        )  # fmt: skip
    return saida


def dados_banco(
    banco: Path, refs: Referencias, fiscais: ReferenciasFiscais, ano: int, gerado_em: datetime,
    titular: int | None = None, data: date | None = None, visao: Visao = Visao.TITULAR,
    pasta_refs: Path | None = None, base: Entradas | None = None,
    apuracao_ate: Callable[[date], Apuracao] | None = None,
    proventos_de: Callable[[int], tuple[list[Provento], list[str]]] | None = None,
) -> DadosRelatorio:  # fmt: skip
    """``pasta_refs``: as tabelas em uso (o pacote baixado, se mais novo), para o CNPJ e o
    cadastro dos ativos na declaração. ``apuracao_ate`` e ``proventos_de``: quem já os tem
    calculados (o ``Estado`` guarda os das telas) dá a apuração até a data e os proventos do
    titular, os mesmos de ``apurar_banco`` (com estas entradas) e de ``proventos_banco`` (com
    estas tabelas); sem eles, calculados aqui."""
    ate = min(date(ano, 12, 31), gerado_em.date())
    if ate.year != ano:
        raise ExportacaoError(f"ano {ano} ainda não começou")
    dia = data or ate
    with conectar(banco) as fabrica, fabrica() as sessao:
        todos = repo.titulares(sessao)
        if titular is None:
            if len(todos) != 1:
                ids = ", ".join(str(t.id) for t in todos) or "nenhum"
                raise ExportacaoError(f"escolha o titular com --titular (cadastrados: {ids})")
            escolhido = todos[0]
        else:
            escolhido = next((t for t in todos if t.id == titular), None)
            if escolhido is None:
                raise ExportacaoError(f"titular {titular} não cadastrado")
        base = base if base is not None else entradas(sessao, refs, fiscais)
        notas, eventos = base
        custos = outros_custos.do_banco(sessao) if apuracao_ate is None else ()
        saldos = saldos_iniciais.do_banco(sessao) if apuracao_ate is None else ()
        livro = tuple(NotaDoLivro(nota=n, operacoes=tuple(ops))
                      for n, ops in repo.carregar_notas(sessao, escolhido.id, ano))  # fmt: skip
        do_titular = select(Conta).where(Conta.titular_id == escolhido.id)
        contas = {c.id: c.numero for c in sessao.scalars(do_titular)}
        nome, cpf, tid = escolhido.nome, escolhido.cpf, escolhido.id
    if proventos_de is not None:
        lista_proventos, avisos_proventos = proventos_de(tid)
    else:
        lista_proventos, avisos_proventos = proventos_banco(banco, fiscais, tid, pasta_refs)
    params = fiscais.parametros
    isolados: list[AtivoIsolado] = []
    fim_anterior = date(ano - 1, 12, 31)
    # uma passada do motor por visão para as duas datas (a fotografia de 31/12 do ano anterior)
    por_titular = carteiras(notas, eventos, params, (ate, fim_anterior), Visao.TITULAR, isolados,
                             base.passadas)  # fmt: skip
    fiscal, anterior = por_titular[ate], por_titular[fim_anterior]
    na_data = fiscal if (visao, dia) == (Visao.TITULAR, ate) else carteira(
        notas, eventos, params, dia, visao, [], base.passadas)  # fmt: skip
    # custódia por corretora: só a discriminação dos bens; se a visão operacional falhar, os
    # relatórios seguem e a declaração avisa (o custo dos bens é o fiscal, por titular)
    avisos_irpf: list[str] = [
        f"{i.ticker}: fora dos bens e direitos (pendência desde {i.desde:%d/%m/%Y}: {i.motivo}). "
        "Resolva na tela Eventos antes de declarar"
        for i in {(x.ativo, x.desde): x for x in isolados if x.titular == tid}.values()
    ]
    try:
        por_corretora = carteiras(notas, eventos, params, (ate, fim_anterior), Visao.CORRETORA,
                                  [], base.passadas)  # fmt: skip
        custodia, custodia_anterior = por_corretora[ate], por_corretora[fim_anterior]
    except MotorError as erro:
        custodia, custodia_anterior = [], []
        avisos_irpf.append(f"Custódia por corretora indisponível ({erro}): a discriminação dos "
                           "bens sai sem a quantidade em cada corretora")  # fmt: skip
    apuracao = (
        apuracao_ate(ate)
        if apuracao_ate is not None
        else apurar(notas, eventos, params, fiscais.calendario, ate, custos, saldos, base.passadas)
    )
    try:
        irpf = referencias.carregar_irpf(ano)
    except ConfiguracaoError:
        irpf = None  # ano sem mapeamento: o relatório da declaração avisa
    tickers = {p.ticker for p in (*fiscal, *anterior) if p.titular == tid}
    tickers |= {p.codigo for p in lista_proventos}
    tickers |= {m.ticker for m in apuracao.movimentos if m.titular == tid and m.data.year == ano}
    tickers |= {e.ticker for e in apuracao.exclusiva if e.titular == tid}
    info = info_ativos(tickers, refs, fiscais, pasta_refs or referencias.pasta_efetiva(None))
    fiagro = {t for t, i in info.items() if i.tipo_b3 == "FIAGRO"}
    avisos_irpf += avisos_fii_fiagro(tid, ano, apuracao.movimentos, lista_proventos, fiagro,
                                     params)  # fmt: skip
    obrigatoria = aviso_obrigatoriedade(
        tid,
        ano,
        [n for n in notas if n.data <= ate],
        [e for e in eventos if e.data <= ate],
        apuracao.meses,
        params,
    )
    if obrigatoria:
        avisos_irpf.append(obrigatoria)
    minimo = aviso_irpf_minimo(tid, ano, apuracao.meses, params)
    if minimo:
        avisos_irpf.append(minimo)
    meses_carne_leao = servico_carne_leao.calcular(banco, tid, lista_proventos, fiscais)
    pagos_0190 = servico_darf.pagamentos(banco, tid, servico_darf.CARNE_LEAO) if any(
        m.ano == ano for m in meses_carne_leao) else {}  # fmt: skip
    return DadosRelatorio(
        titular=tid, nome=nome, cpf=cpf, ano=ano, gerado_em=gerado_em,
        codigo_darf=params.texto("darf_codigo", date(ano, 1, 1)),
        apuracao=apuracao, ate=ate,
        data_carteira=dia,
        visao=visao, carteira=tuple(na_data), carteira_fiscal=tuple(fiscal),
        carteira_fiscal_anterior=tuple(anterior), contas=contas,
        notas=livro, proventos=tuple(lista_proventos), avisos_proventos=tuple(avisos_proventos),
        irpf=irpf, info_ativos=info, custodia=tuple(custodia),
        custodia_anterior=tuple(custodia_anterior), avisos_irpf=tuple(avisos_irpf),
        carne_leao=tuple(meses_carne_leao), carne_leao_pagos=tuple(sorted(pagos_0190)),
    )  # fmt: skip


ANO_MINIMO, ANO_MAXIMO = 1900, 2999  # datas digitadas aceitas (não é parâmetro fiscal)


def validar(destino: Path, formatos: tuple[str, ...], chaves: tuple[str, ...] | None) -> None:
    """Destino e opções conferidos antes de carregar o banco e rodar o motor."""
    if dentro_do_repositorio(destino):
        raise ExportacaoError(f"destino dentro do repositório ({destino.resolve()}): os "
                              "relatórios têm dados pessoais; use a pasta de dados")  # fmt: skip
    if not formatos or (chaves is not None and not chaves):
        raise ExportacaoError("escolha ao menos um "
                              f"{'relatório' if formatos else 'formato'}")  # fmt: skip
    errados = [f for f in formatos if f not in FORMATOS]
    if errados:
        raise ExportacaoError(f"formato desconhecido: {', '.join(errados)} (use {FORMATOS})")
    desconhecidos = [c for c in chaves or () if c not in TODOS]
    if desconhecidos:
        raise ExportacaoError(f"relatório desconhecido: {', '.join(desconhecidos)} "
                              f"(disponíveis: {', '.join(TODOS)})")  # fmt: skip


def exportar(
    dados: DadosRelatorio, destino: Path, formatos: tuple[str, ...] = FORMATOS,
    chaves: tuple[str, ...] | None = None, prefixo: str | None = None,
) -> list[Path]:  # fmt: skip
    """Grava os relatórios; o nome dos arquivos não leva CPF (só o cabeçalho, dentro deles)."""
    validar(destino, formatos, chaves)
    try:
        destino.mkdir(parents=True, exist_ok=True)
    except OSError as erro:  # unidade inexistente, caminho que é um arquivo, sem permissão
        raise ExportacaoError(
            f"não foi possível usar a pasta {destino}: {erro.strerror or erro}"
        ) from erro
    prefixo = prefixo or f"coir-{dados.ano}-titular{dados.titular}"
    rels = relatorios(dados, chaves)
    saida: list[Path] = []
    try:
        if "xlsx" in formatos:
            from coir.reports.saida_xlsx import escrever_xlsx  # pesado: só ao exportar

            saida.append(escrever_xlsx(rels, destino / f"{prefixo}.xlsx", dados.gerado_em))
        if "csv" in formatos:
            for r in rels:
                saida += escrever_csv(r, destino, prefixo)
        if "pdf" in formatos:
            from coir.reports.saida_pdf import escrever_pdf  # pesado: só ao exportar

            saida += [escrever_pdf(r, destino / f"{prefixo}-{r.chave}.pdf") for r in rels
                      if r.pdf]  # fmt: skip
    except OSError as erro:  # o xlsx, o csv e o pdf chegam aqui como OSError
        nome = Path(erro.filename).name if erro.filename else "um dos arquivos"
        if isinstance(erro, PermissionError):  # aberto no Excel ou no leitor de PDF
            raise ExportacaoError(
                f"{nome} está aberto em outro programa (Excel, leitor de PDF) ou a pasta não "
                "permite gravar; feche o arquivo e exporte de novo"
            ) from erro
        raise ExportacaoError(f"não foi possível gravar {nome}: {erro.strerror or erro}") from erro
    return saida


def exportar_carteira(
    banco: Path, refs: Referencias, fiscais: ReferenciasFiscais, titular: int, dia: date,
    visao: Visao, agora: datetime, destino: Path, formatos: tuple[str, ...] = FORMATOS,
) -> list[Path]:  # fmt: skip
    """A carteira de uma data e visão (tela Carteira), em arquivos próprios: não sobrescreve os
    relatórios do ano."""
    validar(destino, formatos, ("carteira",))
    if not ANO_MINIMO <= dia.year <= ANO_MAXIMO:  # ex.: ano 1: o ano anterior nem existe
        raise ExportacaoError(f"data fora do intervalo: {dia:%d/%m/%Y} (use um ano entre "
                              f"{ANO_MINIMO} e {ANO_MAXIMO})")  # fmt: skip
    dados = dados_banco(banco, refs, fiscais, dia.year, agora, titular, dia, visao)
    prefixo = f"coir-carteira-{dia:%Y-%m-%d}-por-{visao.value}-titular{titular}"
    return exportar(dados, destino, formatos, ("carteira",), prefixo)
