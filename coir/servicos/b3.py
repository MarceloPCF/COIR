"""Importação das planilhas da Área do Investidor da B3 para o banco (fatos, regra 7).

As planilhas não trazem o CPF: o titular é o escolhido na importação. Exportações que se
sobrepõem (a B3 exporta períodos) não duplicam: cada linha tem chave = hash dos campos + a
ocorrência daquela linha igual no arquivo (duas linhas idênticas legítimas, como dois créditos de
dividendo iguais no mesmo dia, continuam duas). A posição de uma data é substituída pela do
arquivo mais recente. Backup do banco antes de gravar (regra 8).
"""

import hashlib
import logging
from collections import Counter
from collections.abc import Callable, Sequence
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

from pydantic import BaseModel
from sqlalchemy import delete, select
from sqlalchemy.orm import Session

from coir import auditoria
from coir.db.modelos import ArquivoB3, MovimentacaoB3, NegociacaoB3, PosicaoB3, Titular
from coir.db.sessao import conectar, fazer_backup, migrar, reservar_gravacao, vigiar
from coir.domain.b3 import LinhaPosicao, TipoPlanilha
from coir.erros import ImportacaoError
from coir.importers import b3
from coir.servicos.importacao import sha256_do_arquivo
from coir.servicos.lote import Conferencia

log = logging.getLogger(__name__)
PASTA_B3 = "_relatorios-b3"  # padrão das planilhas da B3 dentro da pasta de dados


@dataclass(frozen=True)
class ResultadoPlanilha:
    arquivo: str
    tipo: TipoPlanilha | None  # None: não é planilha da B3 reconhecida
    linhas: int = 0
    novas: int = 0
    detalhe: str = ""
    recusada: bool = False  # é da B3, mas tem um valor ilegível: nada dela foi gravado
    completada: bool = False  # posição já importada que ganhou o que uma versão anterior não lia


@dataclass
class RelatorioB3:
    arquivos: list[ResultadoPlanilha] = field(default_factory=list[ResultadoPlanilha])
    backup: Path | None = None  # o feito logo antes de gravar (None: nenhum arquivo novo)

    @property
    def novas(self) -> int:
        return sum(a.novas for a in self.arquivos)

    @property
    def mudou(self) -> bool:
        """Algo foi gravado: linha nova, ou posição completada (há o que desfazer)."""
        return self.novas > 0 or any(a.completada for a in self.arquivos)

    @property
    def recusadas(self) -> int:
        return sum(a.recusada for a in self.arquivos)


def _chaves(titular: int, tipo: TipoPlanilha, linhas: Sequence[BaseModel]) -> list[str]:
    vistas: Counter[str] = Counter()
    chaves: list[str] = []
    for linha in linhas:
        base = f"{titular}|{tipo}|{linha.model_dump_json()}"
        vistas[base] += 1
        chaves.append(hashlib.sha256(f"{base}|{vistas[base]}".encode()).hexdigest())
    return chaves


@auditoria.operacao("planilhas_b3")
def importar_planilhas(
    banco: Path, arquivos: Sequence[Path], titular: int, agora: datetime,
    progresso: Callable[[int, int, str], None] | None = None,
) -> RelatorioB3:  # fmt: skip
    """Importa as planilhas numa transação; arquivo já importado (mesmo SHA-256) é ignorado. Backup
    antes de gravar só quando há planilha nova: reimportar sem mudança não gira os backups. A
    planilha com um valor ilegível é recusada inteira, com o motivo, e as outras entram."""
    migrar(banco, agora)
    with conectar(banco) as fabrica, fabrica() as s:
        if s.get(Titular, titular) is None:
            raise ImportacaoError(f"titular {titular} não cadastrado")
    rel = RelatorioB3()
    with conectar(banco) as fabrica, vigiar(fabrica) as gravaram, fabrica() as s, s.begin():
        if conferir_planilhas(banco, arquivos, titular).novos:
            rel.backup = fazer_backup(banco, agora)
        # o sqlite3 do Python não abre a transação antes de um SAVEPOINT, e soltar o primeiro
        # gravaria a planilha dele de vez, mesmo que o resto do lote falhasse (regra 8)
        reservar_gravacao(s)
        if gravaram():  # voltar ao backup apagaria também o que a outra importação gravou
            rel.backup = None
        for feitos, caminho in enumerate(arquivos):
            if progresso is not None:
                progresso(feitos, len(arquivos), caminho.name)
            try:
                with s.begin_nested():
                    r = _importar(s, caminho, titular, agora)
            except ImportacaoError as erro:
                r = ResultadoPlanilha(caminho.name, None, detalhe=str(erro), recusada=True)
            rel.arquivos.append(r)
            auditoria.evento("b3.planilha", arquivo=r.arquivo, linhas=r.linhas, novas=r.novas,
                             tipo=r.tipo.value if r.tipo else None)  # fmt: skip
        if progresso is not None:
            progresso(len(arquivos), len(arquivos), "")
    log.info("planilhas B3: %d arquivo(s), %d linha(s) nova(s), %d recusada(s)", len(arquivos),
             rel.novas, rel.recusadas)  # fmt: skip
    return rel


def _incompletas(s: Session, registro: ArquivoB3, caminho: Path) -> list[LinhaPosicao]:
    """As posições de um consolidado já importado por uma versão que não lia tudo (até a 3.2.2, as
    abas de BDR, ETF e fundos, o preço e o valor): reimportar o mesmo arquivo completa. Vazio se
    nada falta ou se a posição da data já é a de outro arquivo, mais recente."""
    if registro.tipo != TipoPlanilha.POSICAO.value:
        return []
    # a data é a do nome com que ele entrou: o arquivo pode ter sido renomeado depois
    posicoes = b3.posicao(caminho, b3.data_do_consolidado(Path(registro.nome)))
    com_valor = select(PosicaoB3.id).where(PosicaoB3.arquivo_id == registro.id,
                                           PosicaoB3.valor.is_not(None))  # fmt: skip
    falta_valor = any(p.valor is not None for p in posicoes) and (
        s.scalar(com_valor.limit(1)) is None
    )
    if len(posicoes) <= registro.linhas and not falta_valor:
        return []
    dele = select(PosicaoB3.id).where(PosicaoB3.arquivo_id == registro.id)
    if registro.linhas and s.scalar(dele.limit(1)) is None:
        return []  # trocada pela de um arquivo mais recente, que pode não ter linha nenhuma
    de_outro = select(PosicaoB3.id).where(PosicaoB3.titular_id == registro.titular_id,
                                          PosicaoB3.data.in_({p.data for p in posicoes}),
                                          PosicaoB3.arquivo_id != registro.id)  # fmt: skip
    return [] if s.scalar(de_outro.limit(1)) is not None else posicoes


def _contar(arquivos: Sequence[Path], s: Session | None, titular: int | None) -> tuple[int, int]:
    """(planilhas que gravam algo, xlsx que não são da B3)."""
    novos = estranhos = 0
    for caminho in arquivos:
        sha = sha256_do_arquivo(caminho)
        registro = s and s.scalar(select(ArquivoB3).where(ArquivoB3.sha256 == sha))
        try:
            if s and registro:
                # a de outro titular não é completada: a importação só avisa
                deste = titular is None or registro.titular_id == titular
                novos += deste and bool(_incompletas(s, registro, caminho))
            else:
                b3.tipo(caminho)
                novos += 1
        except ImportacaoError:
            estranhos += not registro
    return novos, estranhos


def conferir_planilhas(
    banco: Path, arquivos: Sequence[Path], titular: int | None = None
) -> Conferencia:
    """Quantas das planilhas gravariam algo para o `titular` (None: para qualquer um) e quantas já
    foram importadas; xlsx que não é da B3 não é registrado na importação, e por isso sai contado à
    parte."""
    if banco.is_file():
        with conectar(banco) as fabrica, fabrica() as s:
            novos, estranhos = _contar(arquivos, s, titular)
    else:
        novos, estranhos = _contar(arquivos, None, titular)
    return Conferencia(novos, len(arquivos) - novos - estranhos, estranhos=estranhos)


def _gravar_posicao(
    s: Session, registro: ArquivoB3, caminho: Path, posicoes: list[LinhaPosicao],
    antes: int | None = None,
) -> ResultadoPlanilha:  # fmt: skip
    """A posição da data passa a ser a deste arquivo. `antes`: linhas que ele já tinha gravado
    (None: arquivo novo)."""
    abas = b3.abas_desconhecidas(caminho)
    if abas and not posicoes:  # gravar zero linhas apagaria a posição da data
        raise ImportacaoError(f"{caminho.name}: nenhuma posição lida, e há aba que o COIR não "
                              f"conhece: {', '.join(abas)} (avise pela tela Suporte)")  # fmt: skip
    datas = {p.data for p in posicoes} or {b3.data_do_consolidado(caminho)}
    s.execute(delete(PosicaoB3).where(PosicaoB3.titular_id == registro.titular_id,
                                      PosicaoB3.data.in_(datas)))  # fmt: skip
    s.add_all(PosicaoB3(arquivo_id=registro.id, titular_id=registro.titular_id, **p.model_dump())
              for p in posicoes)  # fmt: skip
    registro.linhas = len(posicoes)
    detalhe = "posição em " + ", ".join(f"{d:%d/%m/%Y}" for d in sorted(datas))
    if antes is not None:
        detalhe += "; completada com o que uma versão anterior do COIR não lia"
        detalhe += " (linhas e preços)" if len(posicoes) > antes else " (preços)"
    if abas:
        detalhe += (f"; aba que o COIR não conhece e não leu: {', '.join(abas)} (avise pela tela "
                    "Suporte)")  # fmt: skip
    return ResultadoPlanilha(caminho.name, TipoPlanilha.POSICAO, len(posicoes),
                             max(len(posicoes) - (antes or 0), 0), detalhe,
                             completada=antes is not None)  # fmt: skip


def _importar(s: Session, caminho: Path, titular: int, agora: datetime) -> ResultadoPlanilha:
    try:
        dados = caminho.read_bytes()
    except OSError as erro:
        raise ImportacaoError(f"não foi possível ler {caminho.name}: {erro}") from erro
    sha = hashlib.sha256(dados).hexdigest()
    registro = s.scalar(select(ArquivoB3).where(ArquivoB3.sha256 == sha))
    if registro is not None:
        if registro.titular_id != titular:  # não pode parecer que o titular escolhido já a tem
            return ResultadoPlanilha(caminho.name, None, detalhe="já importado em outro titular")
        if posicoes := _incompletas(s, registro, caminho):
            antes = registro.linhas
            return _gravar_posicao(s, registro, caminho, posicoes, antes)
        return ResultadoPlanilha(caminho.name, None, detalhe="já importado")
    try:
        tipo = b3.tipo(caminho)
    except ImportacaoError as erro:
        return ResultadoPlanilha(caminho.name, None, detalhe=str(erro))
    registro = ArquivoB3(sha256=sha, nome=caminho.name, tipo=tipo.value, titular_id=titular,
                         importado_em=agora, linhas=0)  # fmt: skip
    s.add(registro)
    s.flush()
    if tipo is TipoPlanilha.POSICAO:
        return _gravar_posicao(s, registro, caminho, b3.posicao(caminho))
    linhas = b3.movimentacao(caminho) if tipo is TipoPlanilha.MOVIMENTACAO else b3.negociacao(
        caminho)  # fmt: skip
    modelo = MovimentacaoB3 if tipo is TipoPlanilha.MOVIMENTACAO else NegociacaoB3
    chaves = _chaves(titular, tipo, linhas)
    existentes = set(s.scalars(select(modelo.chave).where(modelo.chave.in_(chaves))))
    novas = [(c, x) for c, x in zip(chaves, linhas, strict=True) if c not in existentes]
    s.add_all(modelo(chave=c, arquivo_id=registro.id, titular_id=titular, **x.model_dump())
              for c, x in novas)  # fmt: skip
    registro.linhas = len(linhas)
    datas = [x.data for x in linhas]
    periodo = f"{min(datas):%d/%m/%Y} a {max(datas):%d/%m/%Y}" if datas else "vazio"
    return ResultadoPlanilha(caminho.name, tipo, len(linhas), len(novas), periodo)
