"""Nota do lote que já está no banco em outra conta do mesmo titular.

A chave da nota inclui a conta (regra 8). Se o PDF traz outro número de conta, a mesma nota entra
de novo como nova e dobra as operações. Aqui só se
compara: quem decide é o usuário, e o padrão é não importar.

O que faz duas notas serem a mesma é o conteúdo: mesma corretora, número, data, segmento e as mesmas
operações. O número igual em contas diferentes não basta, porque nada garante que a corretora numere
sem repetir entre as contas. O custo e o líquido não entram na comparação: o que dobra são as
operações, e a corretora pode ter corrigido um custo na segunda via.

A corretora que ganhou perfil numa versão nova: a nota lida antes pelo layout padrão está gravada
com o nome genérico ("CORRETORA 077", "CORRETORA CNPJ ..."), e a mesma nota lida agora pelo perfil
chega com outro nome e, às vezes, a mesma conta. Ela também é comparada, pelo conteúdo, em
qualquer conta; a gravada não muda (regra 7), e a pergunta é a mesma.
"""

from collections import Counter
from collections.abc import Collection, Mapping, Sequence
from dataclasses import dataclass, field
from datetime import date

from sqlalchemy import select
from sqlalchemy.orm import Session

from coir.db import repositorio as repo
from coir.db.modelos import Conta, Corretora, NotaCorretagem, Titular
from coir.domain.cpf import cpf_valido, so_digitos
from coir.domain.nota import NotaExtraida, OperacaoExtraida
from coir.domain.referencias import Referencias
from coir.erros import ExtracaoError
from coir.parsing.extrair import ResultadoExtracao
from coir.parsing.normalizar import classes_das_series, operacoes, operacoes_novas
from coir.parsing.paginas import PREFIXO_GENERICO
from coir.servicos.importacao import Chave, desempate

Negocios = Counter[tuple[object, ...]]
# a operação sem o que identifica a nota (a conta é o que muda)
CAMPOS = ("categoria", "cv", "papel", "mercado", "preco", "quantidade", "total", "ativo_objeto",
          "prazo_termo_dias")  # fmt: skip


@dataclass(frozen=True)
class Repetidas:
    """As notas do lote de uma conta que já estão em outra conta do mesmo titular."""

    corretora: str
    conta: str = field(repr=False)  # onde já estão
    conta_nova: str = field(repr=False)  # onde entrariam
    no_banco: bool  # falso: as duas contas estão neste lote, e a primeira entra
    notas: int
    arquivos: int
    de: date
    ate: date
    chaves: frozenset[Chave] = field(repr=False)
    # o nome com que já estão gravadas, quando é o genérico de antes de a corretora ter perfil
    lida_como: str | None = None

    @property
    def sem_perfil(self) -> bool:
        """A corretora da nota de agora também está com o nome genérico."""
        return self.corretora.startswith(PREFIXO_GENERICO)


@dataclass(frozen=True)
class _Vista:
    """Nota do lote que vai entrar: a mesma nota em outra conta do lote é repetida dela."""

    nota: NotaExtraida
    operacoes: Negocios


class _Leitor:
    """As operações de uma nota do lote ou do banco, com as tabelas atuais."""

    def __init__(self, sessao: Session, refs: Referencias, notas: Sequence[NotaExtraida]) -> None:
        self._sessao = sessao
        self._refs = refs
        self._series = {**classes_das_series(notas, refs), **repo.series(sessao)}

    def do_lote(self, nota: NotaExtraida, titular: int | None) -> Negocios | None:
        """None: a nota seria recusada (ativo sem cadastro, nome em dúvida), então não dobra."""
        try:
            return _negocios(operacoes_novas(nota, self._refs, self._series,
                                             desempate(self._sessao, nota, titular)))  # fmt: skip
        except ExtracaoError:
            return None

    def do_banco(self, registro: NotaCorretagem, nota: NotaExtraida) -> Negocios:
        """As tabelas podem ter mudado depois da gravação: normaliza a nota gravada de novo, como a
        importação faz. Se ela não normaliza mais, valem as operações gravadas."""
        gravadas = repo.operacoes_gravadas(registro)
        decidir = desempate(self._sessao, nota, registro.conta.titular_id, gravadas)
        try:
            return _negocios(operacoes(nota, self._refs, self._series, decidir))
        except ExtracaoError:
            return _negocios(gravadas)


def _negocios(ops: Sequence[OperacaoExtraida]) -> Negocios:
    """Sem ordem: a segunda via pode listar os negócios em outra sequência."""
    return Counter(tuple(getattr(o, c) for c in CAMPOS) for o in ops)


def _mesma(a: NotaExtraida, negocios_a: Negocios, b: NotaExtraida, negocios_b: Negocios) -> bool:
    if negocios_a or negocios_b:
        return negocios_a == negocios_b
    return repo.mesmo_conteudo(a, b)  # nota de futuros só com ajuste de posição: nenhuma operação


def _mesmo_resumo(a: NotaExtraida, b: NotaExtraida) -> bool:
    """Os totais impressos pela corretora no resumo, conciliados ao centavo nas duas leituras. A
    corretora ganha perfil justamente quando o layout padrão lia algo errado (um preço, um ativo),
    então a nota genérica pode ter operações diferentes da lida pelo perfil; os totais não mudam."""
    ra, rb = a.resumo_bovespa, b.resumo_bovespa
    if ra is None or rb is None:
        return False
    return (ra.valor_operacoes, ra.compras, ra.vendas) == (
        rb.valor_operacoes,
        rb.compras,
        rb.vendas,
    )


def _ha_generica(sessao: Session) -> bool:
    """Alguma corretora gravada com nome genérico: sem ela, nada a procurar nota a nota."""
    consulta = select(Corretora.id).where(
        Corretora.nome.startswith(PREFIXO_GENERICO, autoescape=True)
    )
    return sessao.scalar(consulta.limit(1)) is not None


def procurar(
    sessao: Session,
    lote: ResultadoExtracao,
    refs: Referencias,
    titular: str | None = None,
    relidos: Mapping[str, str] | None = None,
) -> list[Repetidas]:
    """As notas de ``lote`` (já sem as duplicadas) que entrariam como novas mas já estão em outra
    conta do mesmo titular, no banco ou no próprio lote, por corretora e par de contas.

    ``titular``: o CPF escolhido (--titular). ``relidos``: no reprocessamento, nome -> SHA-256 dos
    arquivos; a nota que corrige a conta de outra do mesmo arquivo toma o lugar dela e não dobra.
    """
    novas = [n for n in lote.notas if repo.nota_por_chave(sessao, n.chave) is None]
    if not novas:
        return []
    chaves = {n.chave for n in lote.notas}
    leitor = _Leitor(sessao, refs, lote.notas)
    donos = _Donos(sessao, lote, titular)
    # no lote, fica a da conta que já existe no banco; entre contas novas, a do primeiro arquivo
    novas.sort(key=lambda n: not donos.conta_existe(n))
    no_dia = Counter(_numero(n) for n in novas)
    vistas: dict[tuple[object, ...], list[_Vista]] = {}
    grupos: dict[tuple[str, str | None, str, str, bool], list[NotaExtraida]] = {}
    generica = _ha_generica(sessao)
    for nota in novas:
        dono = donos.da_nota(nota)
        if dono is None:
            continue  # recusada ao gravar: conta de outro titular ou sem titular definido
        no_lote = vistas.setdefault((*_numero(nota), dono), [])
        no_banco = repo.em_outra_conta(sessao, nota, dono)
        if generica:
            no_banco += _com_nome_generico(sessao, nota, dono)
        if not no_banco and no_dia[_numero(nota)] == 1:
            continue  # o caso normal: nenhuma outra com esse número, nada a comparar
        negocios = leitor.do_lote(nota, donos.id_do(dono))
        if negocios is None:
            continue
        if not _toma_o_lugar(nota, no_banco, chaves, lote, relidos or {}):
            achada = next(
                (r.conta for r in no_banco
                 if _mesma(gravada := NotaExtraida.model_validate_json(r.json_nota),
                           leitor.do_banco(r, gravada), nota, negocios)
                 or (r.conta.corretora.nome != nota.corretora and _mesmo_resumo(gravada, nota))),
                None)  # fmt: skip
            outra = next((v.nota for v in no_lote
                          if _mesma(v.nota, v.operacoes, nota, negocios)), None)  # fmt: skip
            conta = corretora = None
            if achada is not None:
                conta, corretora = achada.numero, achada.corretora.nome
            elif outra is not None:
                conta, corretora = outra.conta, outra.corretora
            if conta is not None:
                lida_como = corretora if corretora != nota.corretora else None
                grupo = (nota.corretora, lida_como, conta, nota.conta, achada is not None)
                grupos.setdefault(grupo, []).append(nota)
                continue
        no_lote.append(_Vista(nota, negocios))
    return [_resumir(*grupo, notas) for grupo, notas in grupos.items()]


def _com_nome_generico(sessao: Session, nota: NotaExtraida, cpf: str) -> list[NotaCorretagem]:
    """As notas do titular com o mesmo número, data e segmento gravadas com o nome genérico de
    uma corretora sem perfil, em qualquer conta (a conta impressa pode ser a mesma). Quem decide
    se é a mesma nota são as operações; o nome genérico não diz qual corretora a nota de agora é.
    A nota de agora também pode ter nome genérico: duas vias da mesma nota, com o texto em ordens
    diferentes, podem sair uma pelo código e outra pelo CNPJ. Com o mesmo nome, quem compara é
    ``repo.em_outra_conta``."""
    consulta = (
        select(NotaCorretagem)
        .join(Conta)
        .join(Corretora)
        .join(Titular)
        .where(
            Corretora.nome.startswith(PREFIXO_GENERICO, autoescape=True),
            Corretora.nome != nota.corretora,
            Titular.cpf == cpf,
            NotaCorretagem.numero == nota.numero,
            NotaCorretagem.data_pregao == nota.data_pregao,
            NotaCorretagem.segmento == nota.segmento.value,
        )
        .order_by(NotaCorretagem.id)
    )
    return list(sessao.scalars(consulta))


def _numero(nota: NotaExtraida) -> tuple[object, ...]:
    """A chave da nota sem a conta. As corretoras sem perfil contam como uma só: a mesma pode sair
    pelo código numa via da nota e pelo CNPJ em outra."""
    generica = nota.corretora.startswith(PREFIXO_GENERICO)
    corretora = PREFIXO_GENERICO if generica else nota.corretora
    return (corretora, nota.numero, nota.data_pregao, nota.segmento)


def _resumir(
    corretora: str,
    lida_como: str | None,
    conta: str,
    conta_nova: str,
    no_banco: bool,
    notas: Sequence[NotaExtraida],
) -> Repetidas:
    datas = [n.data_pregao for n in notas]
    return Repetidas(
        corretora, conta, conta_nova, no_banco, len(notas), len({n.arquivo for n in notas}),
        min(datas), max(datas), frozenset(n.chave for n in notas), lida_como,
    )  # fmt: skip


def _toma_o_lugar(
    nota: NotaExtraida,
    gravadas: Sequence[NotaCorretagem],
    chaves: Collection[Chave],
    lote: ResultadoExtracao,
    relidos: Mapping[str, str],
) -> bool:
    """A releitura do mesmo arquivo leu outra conta nas mesmas páginas: o registro antigo sai
    (``importacao._remover_sem_releitura``) e este entra no lugar."""
    sha = relidos.get(nota.arquivo)
    recusadas = {p for r in lote.rejeitadas if r.arquivo == nota.arquivo for p in r.paginas}
    for registro in gravadas:
        if sha is None or registro.arquivo.sha256 != sha:
            continue
        antiga = NotaExtraida.model_validate_json(registro.json_nota)
        paginas = set(antiga.paginas)
        if antiga.chave not in chaves and paginas & set(nota.paginas) and not paginas & recusadas:
            return True
    return False


class _Donos:
    """De quem cada nota do lote seria, pelas regras de ``repositorio.Contas`` (CPF)."""

    def __init__(self, sessao: Session, lote: ResultadoExtracao, titular: str | None) -> None:
        self._ids = {t.cpf: t.id for t in repo.titulares(sessao)}
        self._explicito = None if titular is None else so_digitos(titular)
        unico = next(iter(self._ids)) if len(self._ids) == 1 else None
        self._padrao = self._explicito or unico
        self._contas = {
            (corretora, numero): cpf
            for corretora, numero, cpf in sessao.execute(
                select(Corretora.nome, Conta.numero, Titular.cpf)
                .select_from(Conta).join(Corretora).join(Titular)
            )
        }  # fmt: skip
        self._impresso = {n.chave: c.cpf for n in lote.notas
                          if (c := lote.clientes.get(n.chave)) and cpf_valido(c.cpf)}  # fmt: skip
        # a nota sem CPF da mesma conta nova segue a que tem
        self._conta_nova: dict[tuple[str, str], str] = {}
        for n in lote.notas:
            if n.chave in self._impresso:
                self._conta_nova.setdefault((n.corretora, n.conta), self._impresso[n.chave])

    def id_do(self, cpf: str) -> int | None:
        return self._ids.get(cpf)

    def conta_existe(self, nota: NotaExtraida) -> bool:
        return (nota.corretora, nota.conta) in self._contas

    def da_nota(self, nota: NotaExtraida) -> str | None:
        conta = (nota.corretora, nota.conta)
        impresso = self._impresso.get(nota.chave)
        dono = self._contas.get(conta)
        if dono is None:
            dono = impresso or self._conta_nova.get(conta) or self._padrao
        if impresso is not None and impresso != dono:
            return None
        if self._explicito is not None and dono != self._explicito:
            return None
        return dono
