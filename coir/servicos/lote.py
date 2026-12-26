"""O lote de notas antes de entrar no banco: o que a pasta tem de novo, a leitura dos PDFs sem
gravar nada e as perguntas sobre o titular que ainda não existe e sobre a nota que já está no banco
em outra conta.

O CPF e a conta só são conhecidos depois de ler o PDF. Por isso a importação tem dois passos:
``ler`` (ou ``ler_enviados``) lê tudo uma vez e diz o que precisa de resposta; ``importar`` grava
com a mesma leitura, numa transação só, sem as notas que o usuário não quis. Desistir entre os dois
não deixa nada: nem no banco, nem backup, nem o PDF enviado copiado para a pasta das notas.

Página que nenhum perfil reconhece e cuja corretora o usuário ainda não disse qual é entra em
``LoteLido.corretoras``. Depois de gravar, a tela e o CLI avisam e perguntam qual é; a resposta
(``importacao.escolher_corretora``) vale a partir da próxima leitura.
"""

from collections.abc import Collection, Sequence
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from shutil import rmtree
from tempfile import TemporaryDirectory

from sqlalchemy import select
from sqlalchemy.orm import Session

from coir import auditoria
from coir.db import repositorio as repo
from coir.db.modelos import ArquivoImportado, Conta, Corretora
from coir.db.sessao import conectar, migrar
from coir.domain.cpf import cpf_valido
from coir.domain.formato import quantos
from coir.domain.nota import NotaExtraida
from coir.domain.referencias import Referencias
from coir.erros import ExtracaoError, ImportacaoError
from coir.parsing.extrair import PerguntaCorretora, ResultadoExtracao, sem_duplicadas
from coir.parsing.normalizar import classes_das_series, operacoes_novas
from coir.parsing.paginas import nome_da_chave
from coir.parsing.texto_pdf import senhas_do_cpf
from coir.servicos import extracao, repetidas
from coir.servicos.cadastros import mascarar_cpf
from coir.servicos.importacao import (
    Chave,
    Extrator,
    Progresso,
    RelatorioImportacao,
    arquivos_da_pasta,
    copiar_para_pasta,
    desempate,
    destinos_na_pasta,
    importar_lista,
    sha256_do_arquivo,
)
from coir.servicos.repetidas import Repetidas

TEMPORARIA = "_lendo-"  # começo do nome da pasta com as cópias dos PDFs enviados
UM_DIA = 24 * 60 * 60


# ------------------------------------------------------------------------- antes de importar
@dataclass(frozen=True)
class Conferencia:
    """O que a importação de uma pasta faria, sem ler o conteúdo dos arquivos."""

    novos: int
    importados: int  # já importados por completo (só entram de novo reprocessando)
    incompletos: int = 0  # com nota recusada ou deixada de fora antes: são lidos de novo
    estranhos: int = 0  # planilhas: não são da B3 (ou estão corrompidas)

    @property
    def total(self) -> int:
        return self.novos + self.importados + self.incompletos + self.estranhos

    @property
    def a_importar(self) -> int:
        return self.novos + self.incompletos


def conferir_pdfs(banco: Path, arquivos: Sequence[Path]) -> Conferencia:
    """Quantos dos PDFs são novos e quantos já foram importados, pelo SHA-256 guardado."""
    completos: dict[str, bool] = {}
    if banco.is_file():
        with conectar(banco) as fabrica, fabrica() as s:
            completos = {
                sha: completo
                for sha, completo in s.execute(
                    select(ArquivoImportado.sha256, ArquivoImportado.completo)
                )
            }
    situacoes = [completos.get(sha256_do_arquivo(a)) for a in arquivos]
    return Conferencia(
        novos=situacoes.count(None),
        importados=situacoes.count(True),
        incompletos=situacoes.count(False),
    )


# ------------------------------------------------------------------------------ a leitura
@dataclass(frozen=True)
class TitularNovo:
    """Titular que não existe no banco e que a importação do lote criaria."""

    nome: str  # como impresso na nota; vazio se ela não traz
    cpf: str  # mascarado
    arquivos: int
    notas: int
    chaves: frozenset[Chave] = field(repr=False)


@dataclass(frozen=True)
class CorretoraAPerguntar:
    """Corretora que o COIR não identificou, com as páginas e os arquivos do lote em que aparece."""

    chave: str  # codigo:308 ou cnpj:<dígitos>
    impresso: str  # "código 308 na B3" ou "CNPJ 00.000.000/0000-00"
    paginas: int
    arquivos: int

    @property
    def nome(self) -> str:
        """O nome com que as notas lidas pelo layout padrão foram gravadas ("CORRETORA 308")."""
        return nome_da_chave(self.chave)


@dataclass(eq=False)
class LoteLido:
    """Os arquivos do lote já lidos, à espera de ``importar``."""

    banco: Path  # o conferido na leitura: as perguntas só valem para ele
    arquivos: list[Path]  # onde estão ou, dos enviados, onde vão ficar
    lidos: dict[tuple[str, str], ResultadoExtracao] = field(repr=False)
    novos: list[TitularNovo]
    primeiro_uso: bool  # nenhum titular no banco
    titular: str | None = field(repr=False)
    reprocessar: bool
    enviados: dict[Path, bytes] | None = field(default=None, repr=False)
    avisos: list[str] = field(default_factory=list[str])
    # notas que já estão em outra conta do titular: só entram se o usuário pedir
    repetidas: list[Repetidas] = field(default_factory=list[Repetidas])

    @property
    def corretoras(self) -> list[CorretoraAPerguntar]:
        """As corretoras não identificadas do lote, a perguntar depois de gravar."""
        paginas: dict[str, int] = {}
        arquivos: dict[str, int] = {}
        exemplos: dict[str, PerguntaCorretora] = {}
        for lido in self.lidos.values():
            for chave, p in lido.perguntar.items():
                paginas[chave] = paginas.get(chave, 0) + p.paginas
                arquivos[chave] = arquivos.get(chave, 0) + 1
                exemplos[chave] = p
        return [CorretoraAPerguntar(c, exemplos[c].impresso, paginas[c], arquivos[c])
                for c in sorted(paginas)]  # fmt: skip

    @property
    def perguntar(self) -> bool:
        """Titular novo só entra com confirmação. Exceção: banco sem nenhum titular e um CPF só no
        lote (é o próprio usuário começando). Vários CPFs no primeiro lote: pergunta."""
        return bool(self.novos) and not (self.primeiro_uso and len(self.novos) == 1)

    def repetidas_sem(self, recusados: Collection[TitularNovo]) -> list[Repetidas]:
        """As repetidas a perguntar, sem as dos titulares que já ficaram de fora."""
        fora = _chaves(recusados)
        return [r for r in self.repetidas if not r.chaves <= fora]

    def so_com(self, fora: Collection[Chave]) -> set[str]:
        """Os arquivos que só têm notas em ``fora`` (nada deles entraria no banco)."""
        nomes: set[str] = set()
        for (nome, _), lido in self.lidos.items():
            if lido.notas and not lido.rejeitadas and all(n.chave in fora for n in lido.notas):
                nomes.add(nome)
        return nomes


@auditoria.operacao("leitura_do_lote")
def ler(
    banco: Path,
    arquivos: Sequence[Path],
    refs: Referencias,
    agora: datetime,
    titular: str | None = None,
    extrator: Extrator | None = None,
    progresso: Progresso | None = None,
    senhas: Sequence[str] = (),
    reprocessar: bool = False,
) -> LoteLido:
    """Lê os arquivos que seriam importados, sem gravar nada. Os já importados por completo não são
    lidos, a não ser reprocessando. Com ``titular`` (CPF), a nota de outro CPF é recusada na
    importação, e ninguém é criado."""
    migrar(banco, agora)
    with conectar(banco) as fabrica:
        a_ler: list[tuple[str, Path]] = []
        with fabrica() as s:
            tentar = [*senhas, *senhas_do_cpf(t.cpf for t in repo.titulares(s))]
            for caminho in arquivos:
                registro = repo.arquivo_por_sha(s, sha := sha256_do_arquivo(caminho))
                if registro is None or not registro.completo or reprocessar:
                    a_ler.append((sha, caminho))
            escolhas = repo.corretoras_escolhidas(s)
        lidos = _ler_arquivos(a_ler, tentar, extrator, progresso, escolhas)
        with fabrica() as s:
            junto = ResultadoExtracao()
            for lido in lidos.values():
                junto.juntar(lido)
            junto = sem_duplicadas(junto)
            novos = [] if titular is not None else _titulares_novos(
                s, junto, list(lidos.values()), refs)  # fmt: skip
            primeiro_uso = not repo.titulares(s)
            ja_gravadas = repetidas.procurar(
                s, junto, refs, titular, dict(lidos.keys()) if reprocessar else None
            )
    return LoteLido(banco, list(arquivos), lidos, novos, primeiro_uso, titular, reprocessar,
                    repetidas=ja_gravadas)  # fmt: skip


def ler_pasta(
    banco: Path,
    pasta: Path,
    refs: Referencias,
    agora: datetime,
    titular: str | None = None,
    extrator: Extrator | None = None,
    senhas: Sequence[str] = (),
    reprocessar: bool = False,
) -> LoteLido:
    """``ler`` de todos os PDFs da pasta; os outros arquivos viram aviso."""
    if not pasta.is_dir():
        raise ImportacaoError(f"pasta de notas não encontrada: {pasta}")
    previos = RelatorioImportacao()
    arquivos = arquivos_da_pasta(pasta, previos)
    lote = ler(banco, arquivos, refs, agora, titular, extrator, None, senhas, reprocessar)
    lote.avisos = previos.avisos
    return lote


def ler_enviados(
    banco: Path,
    arquivos: Sequence[tuple[str, bytes]],
    pasta: Path,
    refs: Referencias,
    agora: datetime,
    extrator: Extrator | None = None,
    progresso: Progresso | None = None,
    senhas: Sequence[str] = (),
    reprocessar: bool = False,
) -> LoteLido:
    """Como ``ler``, para os PDFs escolhidos ou arrastados na tela. A leitura usa uma cópia
    temporária na pasta de dados; a cópia definitiva, na pasta das notas, só é feita ao importar.
    """
    destinos = destinos_na_pasta(arquivos, pasta)
    banco.parent.mkdir(parents=True, exist_ok=True)
    _apagar_copias_esquecidas(banco.parent, agora)
    try:
        with TemporaryDirectory(
            dir=banco.parent, prefix=TEMPORARIA, ignore_cleanup_errors=True
        ) as temporaria:
            copias: list[Path] = []
            for destino, dados in destinos:
                copias.append(Path(temporaria) / destino.name)
                copias[-1].write_bytes(dados)
            lote = ler(banco, copias, refs, agora, None, extrator, progresso, senhas,
                       reprocessar)  # fmt: skip
    except OSError as erro:
        raise ImportacaoError(f"não foi possível ler os arquivos enviados: {erro}") from erro
    lote.arquivos = [destino for destino, _ in destinos]
    lote.enviados = dict(destinos)
    return lote


def _apagar_copias_esquecidas(dados: Path, agora: datetime) -> None:
    """As cópias temporárias (nunca os PDFs do usuário) que ficaram de um COIR encerrado no meio da
    leitura. As recentes podem ser de outra janela que está lendo agora."""
    for esquecida in dados.glob(f"{TEMPORARIA}*"):
        try:
            if agora.timestamp() - esquecida.stat().st_mtime > UM_DIA:
                rmtree(esquecida, ignore_errors=True)
        except OSError:
            continue


def _ler_arquivos(
    a_ler: Sequence[tuple[str, Path]],
    senhas: Sequence[str],
    extrator: Extrator | None,
    progresso: Progresso | None,
    escolhas: dict[str, str] | None = None,
) -> dict[tuple[str, str], ResultadoExtracao]:
    caminhos = [caminho for _, caminho in a_ler]
    leitura = (
        map(extrator, caminhos)
        if extrator is not None
        else extracao.extrair_lote(caminhos, senhas, escolhas=escolhas)
    )
    lidos: dict[tuple[str, str], ResultadoExtracao] = {}
    try:
        for i, (sha, caminho) in enumerate(a_ler):
            if progresso is not None:
                progresso(i, len(a_ler), caminho.name)
            lidos[caminho.name, sha] = next(leitura)
    finally:  # a leitura em processos para e libera os processos, com erro ou sem
        fechar = getattr(leitura, "close", None)
        if fechar is not None:
            fechar()
    if progresso is not None:
        progresso(len(a_ler), len(a_ler), "")
    return lidos


def _titulares_novos(
    s: Session, lote: ResultadoExtracao, lidos: Sequence[ResultadoExtracao], refs: Referencias
) -> list[TitularNovo]:
    """Quem a importação criaria: CPF válido impresso na nota, que não está no banco, numa conta que
    também não está (conta de outro titular é recusada), em nota que entraria (a que tem ativo sem
    cadastro é recusada antes). A nota sem CPF da mesma conta segue junto. ``lote``: os ``lidos``
    juntos, sem as duplicadas."""
    contas = {
        (corretora, numero)
        for corretora, numero in s.execute(select(Corretora.nome, Conta.numero).join(Conta))
    }
    series = {**classes_das_series(lote.notas, refs), **repo.series(s)}

    def entraria(nota: NotaExtraida) -> bool:
        if (nota.corretora, nota.conta) in contas:
            return False
        try:
            operacoes_novas(nota, refs, series, desempate(s, nota, None))
        except ExtracaoError:
            return False
        return True

    candidatas = [n for n in lote.notas if entraria(n)]
    por_cpf: dict[str, list[NotaExtraida]] = {}
    sem_cpf: list[NotaExtraida] = []
    nomes: dict[str, str] = {}
    for nota in candidatas:
        cliente = lote.clientes.get(nota.chave)
        if cliente is None or not cpf_valido(cliente.cpf):
            sem_cpf.append(nota)
        elif repo.titular_por_cpf(s, cliente.cpf) is None:
            por_cpf.setdefault(cliente.cpf, []).append(nota)
            nomes[cliente.cpf] = nomes.get(cliente.cpf) or cliente.nome or ""
    novos: list[TitularNovo] = []
    for cpf, notas in por_cpf.items():
        dele = {(n.corretora, n.conta) for n in notas}
        notas = [*notas, *(n for n in sem_cpf if (n.corretora, n.conta) in dele)]
        chaves = frozenset[Chave](n.chave for n in notas)
        arquivos = sum(1 for lido in lidos if any(n.chave in chaves for n in lido.notas))
        novos.append(TitularNovo(nomes[cpf], mascarar_cpf(cpf), arquivos, len(chaves), chaves))
    return novos


# ------------------------------------------------------------------------------ a gravação
def _chaves(grupos: Collection[TitularNovo] | Collection[Repetidas]) -> frozenset[Chave]:
    return frozenset[Chave](chave for g in grupos for chave in g.chaves)


def importar(
    banco: Path,
    lote: LoteLido,
    refs: Referencias,
    agora: datetime,
    recusados: Collection[TitularNovo] = (),
    aceitas: Collection[Repetidas] = (),
    lembrar: bool = True,
) -> RelatorioImportacao:
    """Grava o lote já lido, numa transação, com backup antes. ``recusados``: os titulares de
    ``lote.novos`` que o usuário não quis criar; as notas deles ficam de fora, e o arquivo que só
    tem notas deles não é registrado nem copiado para a pasta das notas.

    ``aceitas``: as de ``lote.repetidas`` que o usuário quer gravar mesmo assim; as outras não
    entram. O COIR lembra dessa resposta: o arquivo fica como já importado, e só reprocessando a
    pergunta volta. ``lembrar=False``: ninguém respondeu (script), e a próxima importação pergunta
    de novo."""
    if banco != lote.banco:
        raise ImportacaoError("a pasta de dados mudou depois da leitura; importe de novo")
    fora = _chaves(recusados)
    dobradas = _chaves(lote.repetidas) - _chaves(aceitas) - fora
    quantas_fora, quantas_dobradas = len(fora), len(dobradas)
    if not lembrar:
        fora, dobradas = fora | dobradas, frozenset[Chave]()
    so_fora = lote.so_com(fora)
    entram = [a for a in lote.arquivos if a.name not in so_fora]
    if so_fora and not entram:
        return RelatorioImportacao(
            avisos=lote.avisos, arquivos_fora=sorted(so_fora), notas_fora=quantas_fora,
            notas_outra_conta=quantas_dobradas,
        )  # fmt: skip
    if lote.enviados is not None:
        enviados, pasta = [(a.name, lote.enviados[a]) for a in entram], entram[0].parent
        if [destino for destino, _ in destinos_na_pasta(enviados, pasta)] != entram:
            # a pasta mudou entre a leitura e a resposta: nada é copiado
            raise ImportacaoError("a pasta das notas mudou depois da leitura; importe de novo")
        copiar_para_pasta(enviados, pasta)
    rel = importar_lista(banco, entram, refs, agora, lote.titular, reprocessar=lote.reprocessar,
                         lidos=lote.lidos, fora=fora, repetidas=dobradas)  # fmt: skip
    rel.avisos = [*lote.avisos, *(_aviso_em_dobro(r) for r in aceitas), *rel.avisos]
    rel.arquivos_fora = sorted(so_fora)
    rel.notas_fora, rel.notas_outra_conta = quantas_fora, quantas_dobradas
    return rel


def _aviso_em_dobro(r: Repetidas) -> str:
    gravada, elas = ("gravada", "ela conta") if r.notas == 1 else ("gravadas", "elas contam")
    return (f"{quantos(r.notas, 'nota', 'notas')} da {r.corretora} {gravada} na conta "
            f"{r.conta_nova} a seu pedido, com as mesmas operações da conta {r.conta}: {elas} duas "
            "vezes na carteira e no imposto")  # fmt: skip
