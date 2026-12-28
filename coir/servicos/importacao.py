"""Importação em lote de notas de corretagem para o banco (regra 8).

Um lote = uma transação: qualquer erro inesperado desfaz tudo. Idempotente:
- arquivo com SHA-256 já importado por completo é ignorado sem reextrair;
- nota com chave (corretora, conta, número, data, segmento) já gravada: conteúdo igual é ignorado,
  diferente é rejeitado com o motivo;
- arquivo com nota rejeitada fica incompleto e é relido na próxima importação (ex.: depois de
  cadastrar o ativo em data/ativos.csv); as notas dele já gravadas são ignoradas.

A tela Importar e a CLI passam por ``coir.servicos.lote``: ele lê o lote antes, sem gravar, para
perguntar sobre o titular que ainda não existe e sobre a nota que já está no banco em outra conta
(``coir.servicos.repetidas``), e chama ``importar_lista`` com a leitura pronta.
"""

import csv
import hashlib
import logging
import re
from collections import Counter
from collections.abc import Callable, Collection, Iterable, Iterator, Mapping, Sequence
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

from sqlalchemy import select
from sqlalchemy.orm import Session

from coir import auditoria
from coir.arquivos import gravar as gravar_arquivo
from coir.config import VERSAO
from coir.db import repositorio as repo
from coir.db.modelos import (
    ArquivoImportado,
    CodigoEscolhido,
    Conta,
    Corretora,
    CorretoraEscolhida,
    NegociacaoB3,
    NotaCorretagem,
    Titular,
)
from coir.db.sessao import (
    conectar,
    fazer_backup,
    marca_do_banco,
    migrar,
    reservar_gravacao,
    vigiar,
)
from coir.domain.cpf import cpf_valido
from coir.domain.formato import quantos
from coir.domain.nota import Cliente, NegocioBovespa, NotaExtraida, OperacaoExtraida
from coir.domain.referencias import Referencias
from coir.erros import ExtracaoError, ImportacaoError, NomeAmbiguoError
from coir.parsing.extrair import PerguntaCorretora, Rejeitada, ResultadoExtracao, sem_duplicadas
from coir.parsing.normalizar import Desempate, classes_das_series, operacoes, operacoes_novas
from coir.parsing.paginas import OUTRA, TESOURO_DIRETO, carregar_perfis, nome_da_chave
from coir.parsing.texto_pdf import senhas_do_cpf
from coir.servicos import extracao, trilha

log = logging.getLogger(__name__)
Extrator = Callable[[Path], ResultadoExtracao]  # outro leitor (textos nos testes); None: o PDF
Progresso = Callable[[int, int, str], None]  # (feitos, total, arquivo em leitura)
Chave = tuple[object, ...]  # NotaExtraida.chave
Lidos = Mapping[tuple[str, str], ResultadoExtracao]  # (nome, SHA-256) -> leitura já feita


@dataclass(frozen=True)
class NomeAmbiguo:
    """Nota recusada porque o nome de pregão valia para mais de um código na data e nada
    desempatou: a tela Importar pergunta qual é e guarda a escolha para a conta."""

    arquivo: str
    corretora: str
    conta: str
    data: date
    especificacao: str  # como impresso na nota
    nome: str  # nome compacto em dúvida (chave da escolha)
    codigos: tuple[str, ...]


@dataclass
class RelatorioImportacao:
    arquivos_lidos: list[str] = field(default_factory=list)
    arquivos_ignorados: list[str] = field(default_factory=list)  # já importados por completo
    notas_gravadas: int = 0
    operacoes_gravadas: int = 0
    notas_ja_no_banco: int = 0
    notas_renormalizadas: int = 0  # gravadas antes, com operações regravadas (data/ mudou)
    notas_substituidas: int = 0  # reprocessamento: a releitura mudou o conteúdo da nota
    notas_removidas: int = 0  # reprocessamento: a releitura deu outra chave à nota do arquivo
    alteradas_desde: dict[int, date] = field(default_factory=dict[int, date])  # por titular
    rejeitadas: list[Rejeitada] = field(default_factory=list)
    ambiguos: list[NomeAmbiguo] = field(default_factory=list[NomeAmbiguo])  # a perguntar
    avisos: list[str] = field(default_factory=list)
    titulares_criados: list[str] = field(default_factory=list)  # "nome (id N)", nunca o CPF
    gravadas_por_arquivo: Counter[str] = field(default_factory=Counter[str])
    repetidas_por_arquivo: Counter[str] = field(default_factory=Counter[str])  # já no banco
    # titular novo que o usuário não quis criar: notas de arquivo com outras notas, e os
    # arquivos só com notas dele (que nem entram no banco)
    fora_por_arquivo: Counter[str] = field(default_factory=Counter[str])
    arquivos_fora: list[str] = field(default_factory=list[str])
    notas_fora: int = 0  # o total, nos dois casos
    # notas que o usuário não quis importar porque já estão em outra conta
    outra_conta_por_arquivo: Counter[str] = field(default_factory=Counter[str])
    notas_outra_conta: int = 0
    backup: Path | None = None  # o feito logo antes de gravar (None: nada estava pendente)

    @property
    def mudou(self) -> bool:
        return (
            self.notas_gravadas > 0
            or self.notas_renormalizadas > 0
            or self.notas_substituidas > 0
            or self.notas_removidas > 0
        )

    def o_que_entrou(self, eventos: int = 0) -> str:
        """Numa frase, o que esta importação gravou (com os eventos que ela lançou)."""
        partes = [
            f"{quantos} {um if quantos == 1 else varios}"
            for quantos, um, varios in (
                (self.notas_gravadas, "nota gravada", "notas gravadas"),
                (self.notas_substituidas, "nota substituída", "notas substituídas"),
                (self.notas_removidas, "registro antigo removido", "registros antigos removidos"),
                (self.notas_renormalizadas, "nota com operações regravadas",
                 "notas com operações regravadas"),
                (len(self.titulares_criados), "titular criado", "titulares criados"),
                (eventos, "evento automático", "eventos automáticos"),
            )
            if quantos
        ]  # fmt: skip
        return " e ".join([", ".join(partes[:-1]), partes[-1]] if len(partes) > 1 else partes)


def _titular(sessao: Session, cpf: str | None) -> Titular | None:
    if cpf is not None:
        titular = repo.titular_por_cpf(sessao, cpf)
        if titular is None:
            raise ImportacaoError("titular não cadastrado (coir titular adicionar)")
        return titular
    todos = repo.titulares(sessao)
    return todos[0] if len(todos) == 1 else None


@auditoria.operacao("importacao")
def importar_arquivos(
    sessao: Session,
    arquivos: Sequence[Path],
    refs: Referencias,
    agora: datetime,
    titular: str | None = None,
    extrator: Extrator | None = None,
    progresso: Progresso | None = None,
    senhas: Sequence[str] = (),
    reprocessar: bool = False,
    lidos: Lidos | None = None,
    fora: Collection[Chave] = frozenset(),
    repetidas: Collection[Chave] = frozenset(),
    ao_reservar: Callable[[], None] | None = None,
) -> RelatorioImportacao:
    """Importa os arquivos numa transação da sessão (que não pode ter uma transação aberta).
    PDF protegido: tenta as ``senhas`` informadas e depois as do CPF dos titulares cadastrados.

    ``reprocessar``: relê também os arquivos já importados e a releitura vale sobre o que está
    gravado (o leitor pode ter errado, ou a corretora pode ter corrigido a nota). Nota que a
    releitura não confirma continua gravada, com aviso.

    ``lidos``: a leitura já feita dos arquivos (``coir.servicos.lote``); o arquivo que mudou depois
    dela cancela o lote. ``fora``: notas que o usuário deixou de fora (titular que não quis criar);
    o arquivo delas fica incompleto e volta a ser lido na próxima importação. ``repetidas``: notas
    que já estão em outra conta e que o usuário não quis gravar de novo; o arquivo fica completo,
    como o da nota idêntica a uma já gravada, e só volta a ser lido reprocessando.
    ``ao_reservar``: chamada quando a vez chega, antes de gravar."""
    rel = RelatorioImportacao()
    with sessao.begin():
        reservar_gravacao(sessao)  # antes de conferir o que já entrou
        if ao_reservar is not None:
            ao_reservar()
        tentar = [*senhas, *senhas_do_cpf(t.cpf for t in repo.titulares(sessao))]
        contas = repo.Contas(sessao, _titular(sessao, titular), explicito=titular is not None)
        ativos = repo.Ativos(sessao)
        ativos.sincronizar_trocas(refs.trocas)

        registros: dict[str, ArquivoImportado] = {}
        a_ler: list[Path] = []
        prontos: list[ResultadoExtracao] = []
        for caminho in arquivos:
            try:
                dados = caminho.read_bytes()
            except OSError as erro:
                raise ImportacaoError(f"não foi possível ler {caminho.name}: {erro}") from erro
            sha = hashlib.sha256(dados).hexdigest()  # mesmo cálculo de sha256_do_arquivo
            registro = repo.arquivo_por_sha(sessao, sha)
            repetido = registro is not None and registro.completo and not reprocessar
            auditoria.evento("importacao.arquivo", arquivo=caminho.name, tamanho=len(dados),
                             situacao="repetido" if repetido else "lendo")  # fmt: skip
            if repetido:
                rel.arquivos_ignorados.append(caminho.name)
                continue
            if caminho.name in registros:
                raise ImportacaoError(f"dois arquivos diferentes com o nome {caminho.name} no lote")
            if registro is None:
                registro = ArquivoImportado(sha256=sha, nome=caminho.name, tamanho=len(dados),
                                            importado_em=agora, completo=False)  # fmt: skip
                sessao.add(registro)
            elif reprocessar:
                registro.nome = caminho.name  # o PDF pode ter sido renomeado na pasta
            registros[caminho.name] = registro
            rel.arquivos_lidos.append(caminho.name)
            a_ler.append(caminho)
            if lidos is not None:
                if (caminho.name, sha) not in lidos:
                    raise _mudou(caminho)
                prontos.append(lidos[caminho.name, sha])
        # a leitura (PDF -> notas) em vários processos quando o lote é grande; os resultados
        # voltam na ordem dos arquivos e a gravação continua aqui, nesta transação
        leitura = (iter(prontos) if lidos is not None
                   else map(extrator, a_ler) if extrator is not None
                   else extracao.extrair_lote(a_ler, tentar,
                                              escolhas=repo.corretoras_escolhidas(sessao))
                   )  # fmt: skip
        lote = ResultadoExtracao()
        try:
            for i, caminho in enumerate(a_ler):  # andamento: só os arquivos que serão lidos
                if progresso is not None:
                    progresso(i, len(a_ler), caminho.name)
                lote.juntar(next(leitura))
        finally:  # a leitura em processos para e libera os processos, com erro ou sem
            fechar = getattr(leitura, "close", None)
            if fechar is not None:
                fechar()
        lote = sem_duplicadas(lote)
        rel.avisos += lote.avisos
        rel.rejeitadas += lote.rejeitadas
        for rejeitada in lote.rejeitadas:
            trilha.rejeicao(rejeitada)
        clientes = {k: c for k, c in lote.clientes.items() if cpf_valido(c.cpf)}
        invalidos = sum(1 for n in lote.notas if n.chave in lote.clientes) - len(clientes)
        if invalidos:
            rel.avisos.append(f"{quantos(invalidos, 'nota', 'notas')} com CPF impresso inválido "
                              "(ex.: anonimizado): "
                              "o titular sai pela conta ou pelo titular escolhido (--titular na "
                              "linha de comando)")  # fmt: skip
        sem_cpf = [n for n in lote.notas if n.chave not in lote.clientes]
        if sem_cpf:
            rel.avisos.append(f"{quantos(len(sem_cpf), 'nota', 'notas')} sem CPF do cliente "
                              "reconhecido (ex.: nota "
                              f"{sem_cpf[0].numero} de {sem_cpf[0].arquivo}): titular pela conta "
                              "ou pelo titular escolhido (--titular na linha de comando); confira "
                              "se o layout mudou")  # fmt: skip

        ficam = [n for n in lote.notas if n.chave not in fora and n.chave not in repetidas]
        conhecidas = repo.series(sessao)
        repo.gravar_series(sessao, {s: c for s, c in classes_das_series(ficam, refs).items()
                                    if s not in conhecidas})  # fmt: skip
        series = {**classes_das_series(lote.notas, refs), **conhecidas}
        # antes de gravar o lote: só as notas antigas podem ter normalização desatualizada
        rel.notas_renormalizadas = len(_renormalizar(sessao, refs, series, ativos))

        padrao = _titular(sessao, titular)
        for nota in lote.notas:
            dono = _titular_da_nota(sessao, nota, clientes.get(nota.chave), padrao)
            ops = _normalizar(nota, refs, series, rel, desempate(sessao, nota, dono))
            if ops is not None and nota.chave in fora:
                rel.fora_por_arquivo[nota.arquivo] += 1
                trilha.nota(nota, "deixada_de_fora")
            elif ops is not None and nota.chave in repetidas:
                rel.outra_conta_por_arquivo[nota.arquivo] += 1
                trilha.nota(nota, "ja_em_outra_conta")
            elif ops is not None:
                _gravar(sessao, nota, ops, registros[nota.arquivo], contas, ativos, rel,
                        clientes.get(nota.chave), agora, reprocessar)  # fmt: skip
        _marcar_escolhas_usadas(sessao, lote.escolhas_usadas, rel, agora)
        if reprocessar:
            _remover_sem_releitura(sessao, registros, ficam, rel, agora)
            _avisar_darf_paga(sessao, rel)
        # série de opção gravada agora com a raiz antiga: segue a troca do ativo-objeto
        ativos.sincronizar_trocas(refs.trocas)
        rel.titulares_criados = [f"id {t.id}" for t in contas.criados]  # nome: titular listar
        incompletos = {r.arquivo for r in rel.rejeitadas} | set(rel.fora_por_arquivo)
        for registro in registros.values():
            registro.completo = True
        for nome in incompletos & registros.keys():  # cópias idênticas têm o mesmo registro: basta
            registros[nome].completo = False  # uma nota de fora por qualquer um dos nomes
        if progresso is not None:
            progresso(len(a_ler), len(a_ler), "")
    log.info(
        "importação: %d arquivos lidos, %d ignorados, %d notas gravadas, %d já no banco, "
        "%d rejeitadas",
        len(rel.arquivos_lidos), len(rel.arquivos_ignorados), rel.notas_gravadas,
        rel.notas_ja_no_banco, len(rel.rejeitadas),
    )  # fmt: skip
    auditoria.evento(
        "importacao.resumo", lidos=len(rel.arquivos_lidos), ignoradas=len(rel.arquivos_ignorados),
        gravadas=rel.notas_gravadas, operacoes=rel.operacoes_gravadas,
        ja_no_banco=rel.notas_ja_no_banco, renormalizadas=rel.notas_renormalizadas,
        substituidas=rel.notas_substituidas, removidas=rel.notas_removidas,
        rejeitadas=len(rel.rejeitadas), avisos=len(rel.avisos),
    )  # fmt: skip
    return rel


def _renormalizar(
    sessao: Session, refs: Referencias, series: dict[str, str], ativos: repo.Ativos,
    notas: Collection[int] | None = None,
) -> list[int]:  # fmt: skip
    """As operações são derivadas da nota gravada (json_nota) e de data/: quando a normalização
    ou as tabelas mudam, as operações das notas antigas são regravadas. O livro não muda. Devolve
    as notas regravadas; com ``notas``, só essas são conferidas."""
    mudadas: list[int] = []
    for registro, novas in _desatualizadas(sessao, refs, series, notas):
        repo.substituir_operacoes(sessao, registro, novas, ativos)
        mudadas.append(registro.id)
    if mudadas:
        log.info("%d nota(s) com operações renormalizadas", len(mudadas))
    return mudadas


def _desatualizadas(
    sessao: Session, refs: Referencias, series: dict[str, str],
    notas: Collection[int] | None = None,
) -> Iterator[tuple[NotaCorretagem, list[OperacaoExtraida]]]:  # fmt: skip
    """Notas gravadas cujas operações mudam com a normalização e as tabelas atuais."""
    for registro in repo.notas_gravadas(sessao):
        if notas is not None and registro.id not in notas:
            continue
        nota = NotaExtraida.model_validate_json(registro.json_nota)
        gravadas = repo.operacoes_gravadas(registro)
        try:
            decidir = desempate(sessao, nota, registro.conta.titular_id, gravadas)
            novas = operacoes(nota, refs, series, decidir)
        except ExtracaoError as erro:
            raise ImportacaoError(
                f"nota {registro.numero} de {registro.data_pregao} (já no banco) não normaliza "
                f"com as tabelas atuais: {erro}"
            ) from erro
        if novas != gravadas:
            yield registro, novas


def _titular_da_nota(
    sessao: Session, nota: NotaExtraida, cliente: Cliente | None, padrao: Titular | None
) -> int | None:
    """De quem é a nota, só para consultar a planilha da B3 (nada é criado aqui): o dono da conta
    já cadastrada; senão o CPF impresso; senão o titular escolhido ou o único do banco."""
    conta = sessao.scalar(
        select(Conta).join(Corretora).where(Corretora.nome == nota.corretora,
                                            Conta.numero == nota.conta)
    )  # fmt: skip
    if conta is not None:
        return conta.titular_id
    dono = repo.titular_por_cpf(sessao, cliente.cpf) if cliente is not None else padrao
    return None if dono is None else dono.id


def desempate(
    sessao: Session,
    nota: NotaExtraida,
    titular: int | None,
    gravadas: Sequence[OperacaoExtraida] = (),
) -> Desempate:
    """Quem decide o código de um nome de pregão que valia para mais de um na data, nesta ordem:
    a planilha de negociação da B3 do titular; na nota já gravada, o código com que ela entrou (a
    planilha pode não estar mais lá, e uma escolha nova não troca o código em silêncio); a escolha
    guardada para a conta e a data do pregão."""

    def escolher(n: NegocioBovespa, i: int, nome: str, codigos: tuple[str, ...]) -> str | None:
        return (
            _pela_negociacao_b3(sessao, nota, titular, n, codigos)
            or _ja_gravado(gravadas, i, codigos)
            or _codigo_escolhido(sessao, nota, nome, codigos)
        )

    return escolher


def _pela_negociacao_b3(
    sessao: Session,
    nota: NotaExtraida,
    titular: int | None,
    n: NegocioBovespa,
    codigos: tuple[str, ...],
) -> str | None:
    """O código, entre os candidatos, que a planilha de negociação da B3 mostra para o mesmo
    titular, dia, C/V e preço, com a mesma quantidade (a do negócio, ou a soma do dia naquele
    preço: a planilha e a nota nem sempre repartem igual). Nenhum, ou mais de um: None."""
    if titular is None:
        return None
    na_nota = sum(
        (x.quantidade for x in nota.negocios_bovespa
         if (x.especificacao, x.cv, x.preco) == (n.especificacao, n.cv, n.preco)),
        start=Decimal(0),
    )  # fmt: skip
    linhas: dict[str, list[NegociacaoB3]] = {}
    for linha in sessao.scalars(
        select(NegociacaoB3).where(NegociacaoB3.titular_id == titular,
                                   NegociacaoB3.data == nota.data_pregao,
                                   NegociacaoB3.cv == n.cv)
    ):  # fmt: skip
        # fracionário (final F) é o mesmo ativo; preço comparado como número, não como texto
        codigo = linha.codigo.removesuffix("F")
        if codigo in codigos and linha.preco == n.preco:
            linhas.setdefault(codigo, []).append(linha)
    batem = [
        codigo
        for codigo, do_codigo in linhas.items()
        if any(x.quantidade == n.quantidade for x in do_codigo)
        or sum((x.quantidade for x in do_codigo), start=Decimal(0)) == na_nota
    ]
    return batem[0] if len(batem) == 1 else None


def _codigo_escolhido(
    sessao: Session, nota: NotaExtraida, nome: str, codigos: tuple[str, ...]
) -> str | None:
    escolhido = sessao.scalar(
        select(CodigoEscolhido.ticker).where(CodigoEscolhido.corretora == nota.corretora,
                                             CodigoEscolhido.conta == nota.conta,
                                             CodigoEscolhido.nome == nome,
                                             CodigoEscolhido.data == nota.data_pregao)
    )  # fmt: skip
    return escolhido if escolhido in codigos else None


def _ja_gravado(
    gravadas: Sequence[OperacaoExtraida], i: int, codigos: tuple[str, ...]
) -> str | None:
    if i >= len(gravadas):
        return None
    codigo = gravadas[i].ticker_impresso or gravadas[i].papel
    return codigo if codigo in codigos else None


def escolher_codigo(
    banco: Path, corretora: str, conta: str, nome: str, dia: date, ticker: str, agora: datetime
) -> None:
    """Guarda o código que o usuário escolheu para o nome de pregão em dúvida nas notas da conta
    naquele pregão (os dois códigos podem ter sido negociados em dias diferentes; escolher de
    novo troca). Vale para nota ainda não gravada: a já gravada fica com o seu código."""
    migrar(banco, agora)
    with conectar(banco) as fabrica, fabrica.begin() as sessao:
        registro = sessao.scalar(
            select(CodigoEscolhido).where(CodigoEscolhido.corretora == corretora,
                                          CodigoEscolhido.conta == conta,
                                          CodigoEscolhido.nome == nome,
                                          CodigoEscolhido.data == dia)
        )  # fmt: skip
        if registro is None:
            sessao.add(CodigoEscolhido(corretora=corretora, conta=conta, nome=nome, data=dia,
                                       ticker=ticker, registrado_em=agora))  # fmt: skip
        else:
            registro.ticker, registro.registrado_em = ticker, agora


RE_CHAVE_CORRETORA = re.compile(r"codigo:\d{1,4}|cnpj:\d{14}")


def corretoras_conhecidas() -> list[str]:
    """As corretoras que o COIR lê (os perfis), para a pergunta da corretora não identificada."""
    return sorted({p.corretora for p in carregar_perfis()})


def escolher_corretora(banco: Path, chave: str, corretora: str, agora: datetime) -> None:
    """Guarda a corretora que o usuário disse ser a das notas com esta ``chave`` (código da B3 ou
    CNPJ, como em ``paginas.chave_corretora``). ``OUTRA``: nenhuma das conhecidas; a nota segue
    pelos layouts padrão e a pergunta não volta. Escolher de novo troca. Vale para as próximas
    leituras: nota já gravada fica como entrou.

    Com notas já gravadas pelo nome genérico ("CORRETORA 308"), uma corretora conhecida é
    recusada: o arquivo delas lido de novo (o que tem nota recusada é lido em toda importação)
    daria outra conta às mesmas notas, e elas ficariam em dobro. Pelo mesmo motivo, a escolha
    que já gravou notas (``usada_em``) não pode ser trocada: só desfazendo a importação."""
    if not RE_CHAVE_CORRETORA.fullmatch(chave):
        raise ImportacaoError(f"chave de corretora inválida: {chave!r}")
    if corretora != OUTRA and corretora not in corretoras_conhecidas():
        raise ImportacaoError(f"corretora desconhecida: {corretora!r}")
    migrar(banco, agora)
    with conectar(banco) as fabrica, fabrica.begin() as sessao:
        generico = nome_da_chave(chave)
        gravadas = repo.notas_da_corretora(sessao, generico)
        if corretora != OUTRA and gravadas:
            raise ImportacaoError(
                f"há {quantos(gravadas, 'nota gravada', 'notas gravadas')} como {generico}. "
                f"Uma nova leitura como {corretora} gravaria tudo em dobro. Desfaça a importação "
                f"que {'a' if gravadas == 1 else 'as'} gravou e escolha de novo, ou "
                "deixe como está (outra corretora)"
            )
        registro = sessao.scalar(
            select(CorretoraEscolhida).where(CorretoraEscolhida.chave == chave)
        )
        if registro is None:
            sessao.add(CorretoraEscolhida(chave=chave, corretora=corretora, registrado_em=agora))
        elif registro.corretora != corretora:
            _recusar_se_usada(registro, "trocá-la")
            registro.corretora, registro.registrado_em = corretora, agora
    auditoria.evento("importacao.corretora_escolhida",
                     corretora=corretora, origem=chave.split(":", 1)[0])  # fmt: skip


def esquecer_corretora(banco: Path, chave: str) -> None:
    """Apaga a escolha guardada: a próxima importação pergunta de novo. Notas já gravadas com ela
    ficam como entraram."""
    with conectar(banco) as fabrica, fabrica.begin() as sessao:
        registro = sessao.scalar(
            select(CorretoraEscolhida).where(CorretoraEscolhida.chave == chave)
        )
        if registro is None:
            raise ImportacaoError(f"nenhuma escolha guardada para {chave!r}")
        _recusar_se_usada(registro, "esquecê-la")
        sessao.delete(registro)
    auditoria.evento("importacao.corretora_esquecida", origem=chave.split(":", 1)[0])


def _recusar_se_usada(registro: CorretoraEscolhida, acao: str) -> None:
    """A escolha de corretora conhecida que já gravou notas: relidas por outro nome, as notas do
    arquivo que ainda tem página recusada entrariam em dobro."""
    if registro.usada_em is not None and registro.corretora != OUTRA:
        raise ImportacaoError(
            f"a escolha {registro.corretora} já gravou notas em {registro.usada_em:%d/%m/%Y}; "
            f"{acao} faria essas notas entrarem em dobro na próxima leitura. Desfaça antes a "
            "importação que as gravou"
        )


def _marcar_escolhas_usadas(
    sessao: Session, usadas: Mapping[str, set[str]], rel: RelatorioImportacao, agora: datetime
) -> None:
    """A escolha que leu notas gravadas nesta importação fica marcada como usada."""
    chaves = [
        c for c, arquivos in usadas.items() if any(rel.gravadas_por_arquivo[a] for a in arquivos)
    ]
    for registro in sessao.scalars(
        select(CorretoraEscolhida).where(CorretoraEscolhida.chave.in_(chaves))
    ):
        if registro.usada_em is None:
            registro.usada_em = agora


@dataclass(frozen=True)
class EscolhaCorretora:
    chave: str
    impresso: str  # "código 308 na B3" ou "CNPJ 00.000.000/0000-00"
    corretora: str  # o perfil ou OUTRA
    usada: bool  # já gravou notas: não pode ser trocada nem esquecida


def escolhas_de_corretora(banco: Path) -> list[EscolhaCorretora]:
    """As escolhas guardadas, para a lista de Configurações."""
    if not banco.is_file():
        return []
    with conectar(banco) as fabrica, fabrica() as sessao:
        registros = sessao.scalars(select(CorretoraEscolhida).order_by(CorretoraEscolhida.chave))
        return [EscolhaCorretora(r.chave, PerguntaCorretora(r.chave).impresso, r.corretora,
                                 r.usada_em is not None and r.corretora != OUTRA)
                for r in registros]  # fmt: skip


def corretoras_escolhidas(banco: Path) -> dict[str, str]:
    """As escolhas guardadas (vazio se o banco ainda não existe)."""
    if not banco.is_file():
        return {}
    with conectar(banco) as fabrica, fabrica() as sessao:
        return repo.corretoras_escolhidas(sessao)


def _normalizar(
    nota: NotaExtraida,
    refs: Referencias,
    series: dict[str, str],
    rel: RelatorioImportacao,
    decidir: Desempate | None = None,
) -> list[OperacaoExtraida] | None:
    try:
        return operacoes_novas(nota, refs, series, decidir)
    except ExtracaoError as erro:
        if isinstance(erro, NomeAmbiguoError):
            rel.ambiguos.append(NomeAmbiguo(nota.arquivo, nota.corretora, nota.conta,
                                            nota.data_pregao, erro.especificacao, erro.nome,
                                            erro.codigos))  # fmt: skip
        rel.rejeitadas.append(Rejeitada(nota.arquivo, nota.paginas, f"nota {nota.numero}: {erro}",
                                        nota.numero, nota.data_pregao, erro))  # fmt: skip
        trilha.rejeicao(rel.rejeitadas[-1])
        return None


def _gravar(
    sessao: Session,
    nota: NotaExtraida,
    ops: list[OperacaoExtraida],
    arquivo: ArquivoImportado,
    contas: repo.Contas,
    ativos: repo.Ativos,
    rel: RelatorioImportacao,
    cliente: Cliente | None,
    agora: datetime,
    reprocessar: bool = False,
) -> None:
    try:  # antes de tudo: titular errado recusa a nota
        conta = contas.conta_da_nota(nota.corretora, nota.conta, cliente)
    except repo.ContaRecusada as erro:
        rel.rejeitadas.append(Rejeitada(nota.arquivo, nota.paginas, f"nota {nota.numero}: {erro}",
                                        nota.numero, nota.data_pregao, erro))  # fmt: skip
        trilha.rejeicao(rel.rejeitadas[-1])
        return
    existente = repo.nota_por_chave(sessao, nota.chave)
    if existente is None:
        gravada = repo.gravar_nota(sessao, nota, ops, arquivo, conta, ativos)
        if not repo.nota_manual(arquivo.nome):
            manuais = repo.manuais_no_dia(sessao, conta.id, nota.data_pregao, gravada.segmento)
            if manuais:
                rel.avisos.append(
                    f"nota {nota.numero} de {nota.arquivo}: há nota manual ({', '.join(manuais)}) "
                    f"na mesma conta em {nota.data_pregao:%d/%m/%Y}. Se for a mesma, remova a "
                    "manual na tela Notas, senão as operações contam duas vezes"
                )  # fmt: skip
        rel.notas_gravadas += 1
        rel.operacoes_gravadas += len(ops)
        rel.gravadas_por_arquivo[nota.arquivo] += 1
        trilha.nota(nota, "gravada", len(ops))
    elif existente.hash_conteudo == repo.hash_conteudo(nota):
        rel.notas_ja_no_banco += 1
        rel.repetidas_por_arquivo[nota.arquivo] += 1
        trilha.nota(nota, "ja_no_banco")
        if existente.arquivo.nome != nota.arquivo:
            rel.avisos.append(f"nota {nota.numero} de {nota.arquivo} já importada de "
                              f"{existente.arquivo.nome} (idêntica); ignorada")  # fmt: skip
    elif repo.mesmo_conteudo(NotaExtraida.model_validate_json(existente.json_nota), nota):
        rel.notas_ja_no_banco += 1  # o livro fica com a nota gravada primeiro (regra 7)
        rel.repetidas_por_arquivo[nota.arquivo] += 1
        trilha.nota(nota, "ja_no_banco")
        rel.avisos.append(f"nota {nota.numero} de {nota.arquivo}: mesmos negócios e valores da "
                          f"já importada de {existente.arquivo.nome}, em outro layout; "
                          "ignorada")  # fmt: skip
    elif reprocessar:
        mudou = _o_que_mudou(NotaExtraida.model_validate_json(existente.json_nota), nota)
        _marcar_alteracao(rel, existente.conta.titular_id, existente.data_pregao)
        etiquetas = repo.remover_nota(sessao, existente, "substituida", mudou, agora)
        nova = repo.gravar_nota(sessao, nota, ops, arquivo, conta, ativos)
        repo.levar_etiquetas(sessao, etiquetas, [nova])
        rel.notas_substituidas += 1
        rel.operacoes_gravadas += len(ops)
        rel.gravadas_por_arquivo[nota.arquivo] += 1
        trilha.nota(nota, "substituida", len(ops))
        rel.avisos.append(f"nota {nota.numero} de {nota.arquivo}: substituída pela releitura "
                          f"(mudou: {mudou}); confira a apuração de "
                          f"{nota.data_pregao:%m/%Y}")  # fmt: skip
    else:
        motivo = (f"nota {nota.numero}: já importada de {existente.arquivo.nome} com conteúdo "
                  "diferente. Para ficar com esta, importe de novo com \"Reprocessar notas já "
                  "importadas\" marcado (coir importar --reprocessar)")  # fmt: skip
        rel.rejeitadas.append(
            Rejeitada(nota.arquivo, nota.paginas, motivo, nota.numero, nota.data_pregao)
        )
        trilha.rejeicao(rel.rejeitadas[-1])


def _o_que_mudou(antiga: NotaExtraida, nova: NotaExtraida) -> str:
    nomes = {"negocios_bovespa": "negócios", "negocios_bmf": "negócios",
             "resumo_bovespa": "resumo financeiro", "resumo_bmf": "resumo financeiro"}  # fmt: skip
    a, b = antiga.model_dump(), nova.model_dump()
    return ", ".join(sorted({nomes[c] for c in nomes if a[c] != b[c]})) or "conteúdo"


def _marcar_alteracao(rel: RelatorioImportacao, titular: int, data: date) -> None:
    rel.alteradas_desde[titular] = min(data, rel.alteradas_desde.get(titular, data))


def _avisar_darf_paga(sessao: Session, rel: RelatorioImportacao) -> None:
    """Nota alterada muda o mês dela e pode mudar os seguintes (preço médio e prejuízo)."""
    for titular, desde in rel.alteradas_desde.items():
        pagas = repo.darfs_pagas_desde(sessao, titular, desde.year, desde.month)
        if pagas:
            rel.avisos.append(f"{quantos(pagas, 'DARF paga', 'DARFs pagas')} de {desde:%m/%Y} "
                              "em diante: a nota "
                              "alterada pode mudar o imposto desses meses, pelo preço médio "
                              "e pelo prejuízo. Veja cada mês na tela DARF")  # fmt: skip


def _remover_sem_releitura(
    sessao: Session,
    registros: dict[str, ArquivoImportado],
    novas: Sequence[NotaExtraida],
    rel: RelatorioImportacao,
    agora: datetime,
) -> None:
    """Nota gravada deste arquivo que a releitura não trouxe: se outra nota nova ocupa as páginas
    dela, tinha lido errado um dado da chave (conta, número, data) e, sem remover, ficaria em
    dobro. Se nenhuma ocupa (página pulada) ou a página foi rejeitada agora, ela fica, com aviso."""
    chaves = {n.chave for n in novas}
    # cópias idênticas têm o mesmo registro, e a nota relida leva o nome de uma só
    copias: dict[str, list[str]] = {}
    for nome, registro in registros.items():
        copias.setdefault(registro.sha256, []).append(nome)
    for nomes in copias.values():
        nome, registro = nomes[0], registros[nomes[0]]
        rejeitadas = {p for r in rel.rejeitadas if r.arquivo in nomes for p in r.paginas}
        for gravada in repo.notas_do_arquivo(sessao, registro):
            antiga = NotaExtraida.model_validate_json(gravada.json_nota)
            if antiga.chave in chaves:
                continue
            paginas = set(antiga.paginas)
            certas = [n for n in novas if n.arquivo in nomes and paginas & set(n.paginas)]
            if not certas or rejeitadas & paginas:
                rel.avisos.append(f"nota {antiga.numero} de {nome}: a releitura não a confirmou e "
                                  "a gravada foi mantida; veja o motivo na lista")  # fmt: skip
                continue
            _marcar_alteracao(rel, gravada.conta.titular_id, gravada.data_pregao)
            # a certa pode ser de outro mês ou de outra conta
            no_banco = [c for n in certas if (c := repo.nota_por_chave(sessao, n.chave))]
            for certa in no_banco:
                _marcar_alteracao(rel, certa.conta.titular_id, certa.data_pregao)
            etiquetas = repo.remover_nota(
                sessao, gravada, "removida", "conta, número ou data", agora
            )
            repo.levar_etiquetas(sessao, etiquetas, no_banco)
            rel.notas_removidas += 1
            trilha.nota(antiga, "removida")
            rel.avisos.append(f"nota {antiga.numero} de {nome}: registro antigo removido, a "
                              "releitura leu outra conta, número ou data; confira a apuração "
                              f"de {antiga.data_pregao:%m/%Y}")  # fmt: skip


def arquivos_da_pasta(pasta: Path, rel: RelatorioImportacao, sufixo: str = ".pdf") -> list[Path]:
    arquivos: list[Path] = []
    for caminho in sorted(pasta.iterdir()):
        if caminho.is_file() and caminho.suffix.lower() == sufixo:
            arquivos.append(caminho)
        else:
            rel.avisos.append(f"ignorado (não é PDF de nota): {caminho.name}")
    return arquivos


def _mudou(caminho: Path) -> ImportacaoError:
    return ImportacaoError(f"{caminho.name} mudou depois de lido; importe de novo")


def importar_lista(
    banco: Path,
    arquivos: Sequence[Path],
    refs: Referencias,
    agora: datetime,
    titular: str | None = None,
    extrator: Extrator | None = None,
    progresso: Progresso | None = None,
    senhas: Sequence[str] = (),
    reprocessar: bool = False,
    lidos: Lidos | None = None,
    fora: Collection[Chave] = frozenset(),
    repetidas: Collection[Chave] = frozenset(),
) -> RelatorioImportacao:
    """Migração (com backup, se houver o que migrar) e importação dos arquivos num lote.
    Backup antes de importar só quando há arquivo novo ou incompleto ou operações a regravar:
    reimportar sem mudança não gira os backups. O backup feito vai no relatório, para a tela poder
    desfazer esta importação. ``lidos``, ``fora`` e ``repetidas``: ver ``importar_arquivos``."""
    migrar(banco, agora)
    outra = False  # outra importação gravou entre o backup e a nossa vez?

    def ao_reservar() -> None:
        nonlocal outra
        outra = gravaram()

    with conectar(banco) as fabrica, vigiar(fabrica) as gravaram:
        with fabrica() as sessao:
            novo = False
            for caminho in arquivos:
                registro = repo.arquivo_por_sha(sessao, sha := sha256_do_arquivo(caminho))
                if registro is None or not registro.completo or reprocessar:
                    novo = True
                    if lidos is not None and (caminho.name, sha) not in lidos:
                        raise _mudou(caminho)  # antes do backup, para não gastar um à toa
            pendente = (
                novo
                or reprocessar
                or any(True for _ in _desatualizadas(sessao, refs, repo.series(sessao)))
            )
            # (data/ mudou: as operações de notas antigas vão ser regravadas, regra 8)
        copia = fazer_backup(banco, agora) if pendente else None
        with fabrica() as sessao:
            rel = importar_arquivos(sessao, arquivos, refs, agora, titular, extrator, progresso,
                                    senhas, reprocessar, lidos, fora, repetidas,
                                    ao_reservar)  # fmt: skip
    # voltar a esse backup apagaria também o que a outra gravou; sem ele, a tela não oferece isso
    rel.backup = None if outra else copia
    if outra and rel.mudou:
        rel.avisos.append("outra janela ou a linha de comando gravou no banco enquanto esta "
                          "importação esperava: não dá para desfazer só esta")  # fmt: skip
    return rel


def marca_das_tabelas(refs: Referencias) -> int:
    """Resumo de data/ e da versão do COIR (o que muda a normalização), em 31 bits: fica no
    ``PRAGMA user_version`` do banco, que o Alembic não usa."""
    # o dólar só confere a nota que entra: cotação nova não muda as operações gravadas
    texto = f"{VERSAO}|{refs.model_dump_json(exclude={'dolar'})}"
    return int(hashlib.sha256(texto.encode()).hexdigest()[:7], 16)


def aplicar_tabelas(banco: Path, refs: Referencias, agora: datetime) -> bool:
    """data/ mudou depois da importação (troca de ticker acrescentada, normalização nova): aplica
    ao banco já importado, sem esperar a próxima importação de notas. Backup antes de gravar
    (regra 8); sem mudança, não grava nem gira os backups. Só confere quando data/ ou a versão
    mudaram desde a última conferência (marca no banco). Devolve se o banco mudou."""
    if not banco.is_file():
        return False
    marca = marca_das_tabelas(refs)
    if marca_do_banco(banco) == marca:
        return False
    mudou = _aplicar_no_banco(banco, refs, agora)
    marca_do_banco(banco, marca)
    return mudou


def _aplicar_no_banco(banco: Path, refs: Referencias, agora: datetime) -> bool:
    with conectar(banco) as fabrica:
        with fabrica() as sessao:
            transacao = sessao.begin()
            try:
                trocou, notas = _aplicar_tabelas(sessao, refs)
            finally:
                transacao.rollback()  # só a verificação: grava depois do backup
        if not trocou and not notas:
            return False
        fazer_backup(banco, agora)
        with fabrica() as sessao, sessao.begin():
            _aplicar_tabelas(sessao, refs, notas)
    log.info("tabelas de data/ aplicadas ao banco já importado")
    return True


def _aplicar_tabelas(
    sessao: Session, refs: Referencias, notas: Collection[int] | None = None
) -> tuple[bool, list[int]]:
    """Se alguma troca de ticker entrou e as notas que mudaram. ``notas``: as que a verificação já
    achou, para não normalizar o livro inteiro duas vezes."""
    if sessao.scalar(select(NotaCorretagem.id).limit(1)) is None:
        return False, []  # banco sem notas: a primeira importação sincroniza as trocas
    ativos = repo.Ativos(sessao)
    trocou = ativos.sincronizar_trocas(refs.trocas)
    return trocou, _renormalizar(sessao, refs, repo.series(sessao), ativos, notas)


def destinos_na_pasta(
    arquivos: Sequence[tuple[str, bytes]], pasta: Path, extensao: str = ".pdf"
) -> list[tuple[Path, bytes]]:
    """Onde cada arquivo escolhido na tela ficaria na pasta, sem gravar nada. Arquivo igual já na
    pasta fica com o nome dele; nome repetido com conteúdo diferente ganha sufixo (-2, -3...)."""
    destinos: dict[Path, bytes] = {}

    def ocupado(destino: Path, sha: str) -> bool:
        if destino in destinos:
            return hashlib.sha256(destinos[destino]).hexdigest() != sha
        return destino.exists() and sha256_do_arquivo(destino) != sha

    for nome, dados in arquivos:
        base = Path(Path(nome).name)  # nunca sai da pasta (nome vindo do navegador)
        if base.suffix.lower() != extensao or base.stem in ("", ".", ".."):
            tipo = "PDF" if extensao == ".pdf" else f"arquivo {extensao}"
            raise ImportacaoError(f"não é {tipo}: {nome}")
        sha = hashlib.sha256(dados).hexdigest()
        destino, n = pasta / base.name, 1
        while ocupado(destino, sha):
            n += 1
            destino = pasta / f"{base.stem}-{n}{base.suffix}"
        destinos.setdefault(destino, dados)
    return list(destinos.items())


def copiar_para_pasta(
    arquivos: Sequence[tuple[str, bytes]], pasta: Path, extensao: str = ".pdf"
) -> list[Path]:
    """Guarda os arquivos escolhidos na tela numa pasta de dados (PDFs das notas, para a
    conferência; planilhas da B3). Arquivo igual já na pasta não é copiado de novo, e nenhum é
    sobrescrito (``destinos_na_pasta``)."""
    pasta.mkdir(parents=True, exist_ok=True)
    destinos = destinos_na_pasta(arquivos, pasta, extensao)
    for destino, dados in destinos:
        if not destino.exists():
            try:
                gravar_arquivo(destino, dados)
            except OSError as erro:
                raise ImportacaoError(f"não foi possível guardar {destino.name}: {erro}") from erro
            log.info("PDF guardado na pasta das notas: %s", destino.name)
    return [destino for destino, _ in destinos]


def sha256_do_arquivo(caminho: Path) -> str:
    """A identidade do arquivo no banco (o nome pode mudar)."""
    try:
        return hashlib.sha256(caminho.read_bytes()).hexdigest()
    except OSError as erro:
        raise ImportacaoError(f"não foi possível ler {caminho.name}: {erro}") from erro


@dataclass(frozen=True)
class ResultadoArquivo:
    """Uma linha da tela de importação."""

    arquivo: str
    situacao: str  # gravado, repetido, rejeitado, aviso, nao_se_aplica, fora, outra_conta
    notas: int  # notas gravadas deste arquivo
    detalhes: tuple[str, ...]  # motivos (com as páginas) e avisos
    conhecida: bool = False  # todas as rejeições já explicadas (divergências conhecidas)


def _citados(aviso: str, nomes: Iterable[str]) -> set[str]:
    """Os arquivos de que o aviso fala. Do nome mais longo ao mais curto: "1.pdf" também está dentro
    de "nota 11.pdf", e o aviso é só deste."""
    citados: set[str] = set()
    for nome in sorted(set(nomes), key=len, reverse=True):
        if nome in aviso:
            citados.add(nome)
            aviso = aviso.replace(nome, "\0")
    return citados


def por_arquivo(
    rel: RelatorioImportacao, conhecidas: frozenset[tuple[str, object]] = frozenset()
) -> list[ResultadoArquivo]:
    """O relatório do lote arquivo a arquivo, na ordem em que foram escolhidos."""
    linhas: list[ResultadoArquivo] = []
    nomes = [*rel.arquivos_lidos, *rel.arquivos_ignorados]
    citados = [(a, _citados(a, nomes)) for a in rel.avisos]
    for nome in nomes:
        rejeitadas = [r for r in rel.rejeitadas if r.arquivo == nome]
        avisos = tuple(a for a, arquivos in citados if nome in arquivos)
        gravadas = rel.gravadas_por_arquivo[nome]
        detalhes = (
            tuple(f"pág. {', '.join(map(str, r.paginas)) or '?'}: {r.motivo}" for r in rejeitadas)
            + avisos
        )
        if fora := rel.fora_por_arquivo[nome]:
            detalhes += (
                f"{quantos(fora, 'nota', 'notas')} de titular não cadastrado, fora da importação",
            )
        if outra := rel.outra_conta_por_arquivo[nome]:
            detalhes += (
                f"{quantos(outra, 'nota que já está', 'notas que já estão')} no banco em outra "
                f"conta, {'não importada' if outra == 1 else 'não importadas'}",
            )
        if rejeitadas:
            situacao = "rejeitado"
        elif fora and not gravadas:
            situacao = "fora"
        elif outra and not gravadas:
            situacao = "outra_conta"
        elif not gravadas and avisos and all(TESOURO_DIRETO in a for a in avisos):
            situacao = "nao_se_aplica"  # só Tesouro Direto: nada a importar
        elif nome in rel.arquivos_ignorados or (not gravadas and rel.repetidas_por_arquivo[nome]):
            situacao = "repetido"
        elif avisos or fora or outra:
            situacao = "aviso"
        else:
            situacao = "gravado"
        conhecida = bool(rejeitadas) and all((r.nota, r.data) in conhecidas for r in rejeitadas)
        linhas.append(ResultadoArquivo(nome, situacao, gravadas, detalhes, conhecida))
    linhas += [ResultadoArquivo(nome, "fora", 0, ("só tem notas de titular não cadastrado",))
               for nome in rel.arquivos_fora]  # fmt: skip
    return linhas


def divergencias_conhecidas(dados: Path) -> frozenset[tuple[str, object]]:
    """(nota, data) das rejeições já analisadas (gabarito/divergencias-conhecidas.csv, colunas
    nota e data AAAA-MM-DD); sem o arquivo, nenhuma. A linha com a coluna ``campo`` preenchida
    explica só um campo da comparação com o gabarito, não a rejeição."""
    arquivo = dados / "gabarito" / "divergencias-conhecidas.csv"
    if not arquivo.is_file():
        return frozenset()
    with arquivo.open(encoding="utf-8", newline="") as entrada:
        try:
            return frozenset((x["nota"].strip(), date.fromisoformat(x["data"].strip()))
                             for x in csv.DictReader(entrada)
                             if not (x.get("campo") or "").strip())  # fmt: skip
        except (KeyError, ValueError) as erro:
            raise ImportacaoError(f"{arquivo.name} ilegível: {erro}") from erro
