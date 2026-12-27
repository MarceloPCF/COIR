"""Notas gravadas para a interface: a lista com filtros, o detalhe com a conciliação e a página
do PDF em imagem (para conferir a nota ao lado do original)."""

import json
from collections import defaultdict
from collections.abc import Callable, Iterable, Sequence
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal
from io import BytesIO
from pathlib import Path

from sqlalchemy import func, select
from sqlalchemy.orm import selectinload

from coir.db.modelos import ArquivoImportado, Conta, NotaAnterior, NotaCorretagem, Operacao
from coir.db.repositorio import operacoes_gravadas, versoes_anteriores
from coir.db.sessao import conectar
from coir.domain.nota import NotaExtraida, OperacaoExtraida, Segmento
from coir.erros import BancoError, ConciliacaoError, ExtracaoError
from coir.parsing.conciliar import conciliar
from coir.parsing.texto_pdf import TRAVA_PDFIUM, PdfError, PdfSenhaError, abrir

PASTA_NOTAS = "_notas-corretagens"


@dataclass(frozen=True)
class ResumoNota:
    id: int
    data: date
    corretora: str
    conta: str
    numero: str
    segmento: str
    valor_operacoes: Decimal
    custos: Decimal
    irrf: Decimal
    liquido: Decimal
    arquivo: str
    paginas: tuple[int, ...]
    # só em ``listar``: os códigos dos negócios (o da época e o atual; na opção, também o
    # ativo-objeto) e, em futuros, os contratos que só têm ajuste no dia
    ativos: frozenset[str] = frozenset()


@dataclass(frozen=True)
class Conferencia:
    rotulo: str
    impresso: Decimal
    calculado: Decimal | None = None  # None: só o valor impresso

    @property
    def confere(self) -> bool:
        return self.calculado is None or self.calculado == self.impresso


@dataclass(frozen=True)
class VersaoAnterior:
    """O que a nota dizia antes de um reprocessamento."""

    alterada_em: datetime
    mudou: str
    arquivo: str
    nota: NotaExtraida
    conferencias: tuple[Conferencia, ...]


@dataclass(frozen=True)
class DetalheNota:
    resumo: ResumoNota
    nota: NotaExtraida
    operacoes: tuple[OperacaoExtraida, ...]
    conferencias: tuple[Conferencia, ...]
    conciliada: bool
    motivo: str  # por que não concilia (vazio se concilia)
    pdf: Path | None  # o arquivo na pasta das notas, se estiver lá
    anteriores: tuple[VersaoAnterior, ...] = ()  # da mais recente à mais antiga


def _resumo(n: NotaCorretagem, ativos: Iterable[str] = ()) -> ResumoNota:
    return ResumoNota(
        id=n.id, data=n.data_pregao, corretora=n.conta.corretora.nome, conta=n.conta.numero,
        numero=n.numero, segmento=n.segmento, valor_operacoes=n.valor_operacoes,
        custos=n.custos_total, irrf=n.irrf + n.irrf_day_trade, liquido=n.liquido,
        arquivo=n.arquivo.nome, paginas=tuple(int(p) for p in n.paginas.split(",") if p),
        ativos=frozenset(ativos),
    )  # fmt: skip


def listar(
    banco: Path, titular: int | None, ano: int | None, atual: Callable[[str], str] = str
) -> list[ResumoNota]:
    """Notas do titular no ano, da mais recente à mais antiga. ``atual``: o código de hoje de um
    ativo que trocou de código."""
    consulta = (
        select(NotaCorretagem)
        .join(Conta)
        .options(
            selectinload(NotaCorretagem.conta).selectinload(Conta.corretora),
            selectinload(NotaCorretagem.arquivo),
        )
        .order_by(NotaCorretagem.data_pregao.desc(), NotaCorretagem.id.desc())
    )
    negocios = (
        select(Operacao.nota_id, Operacao.papel, Operacao.ticker_impresso, Operacao.ativo_objeto)
        .join(NotaCorretagem, Operacao.nota_id == NotaCorretagem.id)
        .join(Conta, NotaCorretagem.conta_id == Conta.id)
        .distinct()
    )
    if titular is not None:
        dele = Conta.titular_id == titular
        consulta, negocios = consulta.where(dele), negocios.where(dele)
    if ano is not None:
        no_ano = NotaCorretagem.data_pregao.between(date(ano, 1, 1), date(ano, 12, 31))
        consulta, negocios = consulta.where(no_ano), negocios.where(no_ano)
    with conectar(banco) as fabrica, fabrica() as s:
        ativos: dict[int, set[str]] = defaultdict(set)
        for id_nota, *codigos in s.execute(negocios):
            ativos[id_nota].update(x for c in codigos if c for x in (c, atual(c)))
        return [_resumo(n, ativos[n.id] | _contratos(n)) for n in s.scalars(consulta)]


def _contratos(n: NotaCorretagem) -> set[str]:
    """Os contratos da nota de futuros, com os que só têm ajuste de posição (não são operação)."""
    if n.segmento != Segmento.BMF.value:
        return set()
    return {str(x["mercadoria"]) for x in json.loads(n.json_nota)["negocios_bmf"]}


def _conferencias(nota: NotaExtraida) -> tuple[Conferencia, ...]:
    if nota.resumo_bovespa is not None:
        r = nota.resumo_bovespa
        negocios = sum((n.valor for n in nota.negocios_bovespa), Decimal(0))
        return (
            Conferencia("Valor das operações", r.valor_operacoes, negocios),
            Conferencia("Compras", r.compras),
            Conferencia("Vendas", r.vendas),
            Conferencia("Custos (sem IRRF)", nota.custos_total),
            Conferencia("IRRF", r.irrf + r.irrf_day_trade),
            Conferencia("Líquido", r.liquido.assinado),
        )
    r2 = nota.resumo_bmf
    if r2 is None:
        raise ExtracaoError(f"nota {nota.numero} sem resumo")
    negocios = sum((n.valor if n.dc == "C" else -n.valor for n in nota.negocios_bmf), Decimal(0))
    return (
        Conferencia("Valor dos negócios", r2.valor_negocios.assinado, negocios),
        Conferencia("Custos (com impostos)", nota.custos_total),
        Conferencia("IRRF", r2.irrf + r2.irrf_day_trade),
        Conferencia("Líquido", r2.liquido.assinado),
    )


def _versao(v: NotaAnterior) -> VersaoAnterior:
    nota = NotaExtraida.model_validate_json(v.json_nota)
    return VersaoAnterior(v.alterada_em, v.mudou, v.arquivo.nome, nota, _conferencias(nota))


def detalhe(banco: Path, pasta_notas: Path, id_nota: int) -> DetalheNota:
    """A nota como impressa, as operações normalizadas e a conciliação refeita (regra 4)."""
    with conectar(banco) as fabrica, fabrica() as s:
        registro = s.scalars(
            select(NotaCorretagem)
            .where(NotaCorretagem.id == id_nota)
            .options(
                selectinload(NotaCorretagem.conta).selectinload(Conta.corretora),
                selectinload(NotaCorretagem.arquivo),
                selectinload(NotaCorretagem.operacoes),
            )
        ).one_or_none()
        if registro is None:
            raise BancoError(f"nota {id_nota} não existe no banco")
        resumo, ops = _resumo(registro), tuple(operacoes_gravadas(registro))
        nota = NotaExtraida.model_validate_json(registro.json_nota)
        anteriores = tuple(_versao(v) for v in versoes_anteriores(s, registro))
    try:
        conciliar(nota)
        conciliada, motivo = True, ""
    except ConciliacaoError as erro:
        conciliada, motivo = False, str(erro)
    pdf = pasta_notas / resumo.arquivo
    return DetalheNota(resumo, nota, ops, _conferencias(nota), conciliada, motivo,
                       pdf if pdf.is_file() else None, anteriores)  # fmt: skip


def pagina_png(pdf: Path, pagina: int, largura: int = 1100, senhas: Sequence[str] = ()) -> bytes:
    """Página (1..n) do PDF em PNG, com ``largura`` pixels (``senhas``: PDF protegido)."""
    with TRAVA_PDFIUM:  # a tela desenha páginas em threads (run.io_bound)
        try:
            documento = abrir(pdf, senhas)
        except PdfSenhaError as erro:
            raise ExtracaoError(str(erro)) from erro
        except (OSError, PdfError) as erro:
            raise ExtracaoError(f"não foi possível abrir {pdf.name}: {erro}") from erro
        try:
            if not 1 <= pagina <= len(documento):
                raise ExtracaoError(f"{pdf.name}: página {pagina} não existe ({len(documento)})")
            folha = documento[pagina - 1]
            try:
                bitmap = folha.render(scale=largura / folha.get_width())
                try:  # a imagem PIL aponta para a memória do bitmap: gravar antes de liberá-lo
                    saida = BytesIO()
                    bitmap.to_pil().save(saida, format="PNG", optimize=True)
                finally:
                    bitmap.close()
            finally:  # página e bitmap liberados dentro da trava, nunca pelo coletor de lixo
                folha.close()
            return saida.getvalue()
        finally:
            documento.close()


def depois_de(banco: Path, titular: int, hoje: date) -> int:
    """Quantas notas do titular têm pregão depois de ``hoje``."""
    with conectar(banco) as fabrica, fabrica() as s:
        return s.scalar(select(func.count()).select_from(NotaCorretagem)
                        .join(Conta, NotaCorretagem.conta_id == Conta.id)
                        .where(Conta.titular_id == titular,
                               NotaCorretagem.data_pregao > hoje)) or 0  # fmt: skip


def arquivos_incompletos(banco: Path) -> list[str]:
    """PDFs com nota rejeitada na última importação (relidos na próxima)."""
    with conectar(banco) as fabrica, fabrica() as s:
        consulta = select(ArquivoImportado.nome).where(ArquivoImportado.completo.is_(False))
        return sorted(s.scalars(consulta))
