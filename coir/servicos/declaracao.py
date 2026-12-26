"""Tela 14 (declaração anual): marcação dos itens lançados no programa IRPF e a conferência com
a declaração entregue (PDF em ``<dados>/_dirpf/``)."""

from collections import defaultdict
from collections.abc import Callable, Iterable, Mapping, Sequence
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

from sqlalchemy import select

from coir import referencias
from coir.db.modelos import IrpfLancado
from coir.db.sessao import conectar
from coir.domain.irpf import FichasIrpf, MapeamentoIrpf
from coir.domain.proventos import Provento, TipoProvento
from coir.erros import CoirError, ConfiguracaoError
from coir.gabarito.comparar import Tolerancias
from coir.importers.dirpf import Dirpf, ler_dirpf
from coir.servicos.dirpf_comparar import LinhaComparacao, carregar_explicacoes, comparar, explicar

PASTA_DIRPF = "_dirpf"


def lancados(banco: Path, titular: int, ano: int) -> set[str]:
    with conectar(banco) as fabrica, fabrica() as s:
        consulta = select(IrpfLancado.chave).where(IrpfLancado.titular_id == titular,
                                                   IrpfLancado.ano == ano)  # fmt: skip
        return set(s.scalars(consulta))


def marcar(banco: Path, titular: int, ano: int, chave: str, lancado: bool,
           agora: datetime) -> None:  # fmt: skip
    """Marca (ou desmarca) um item como lançado no programa IRPF."""
    with conectar(banco) as fabrica, fabrica() as s, s.begin():
        atual = s.scalar(select(IrpfLancado).where(
            IrpfLancado.titular_id == titular, IrpfLancado.ano == ano,
            IrpfLancado.chave == chave))  # fmt: skip
        if lancado and atual is None:
            s.add(IrpfLancado(titular_id=titular, ano=ano, chave=chave, marcado_em=agora))
        elif not lancado and atual is not None:
            s.delete(atual)


@dataclass(frozen=True)
class Conferencia:
    arquivo: str  # nome do PDF lido (sem caminho)
    linhas: tuple[LinhaComparacao, ...]

    @property
    def abertas(self) -> tuple[LinhaComparacao, ...]:
        return tuple(x for x in self.linhas if x.classe not in ("confere", "explicada"))


def pdfs_dirpf(dados: Path) -> list[Path]:
    return sorted((dados / PASTA_DIRPF).glob("*.pdf"))


# ------------------------------------------------- crédito do JCP proposto pela DIRPF entregue
MAX_PARCELAS = 8  # pagamentos de um mesmo crédito (parcelas) procurados por combinação
MAX_TESTES = 300_000  # por crédito: menos de um segundo
TOLERANCIA = Decimal("0.01")


@dataclass(frozen=True)
class PropostaCredito:
    """JCP pago num ano cujo crédito, pela DIRPF entregue, foi no ano anterior (Bens e Direitos
    99.07, JCP a receber em 31/12). A data proposta é 31/12 do ano do crédito: a DIRPF só diz o
    ano, que é o que decide a declaração."""

    chave: str  # da linha em movimentacao_b3
    codigo: str
    pagamento: date
    liquido: Decimal
    cnpj: str
    credito: date
    origem: str  # PDF que deu a proposta


def codigo_jcp_a_receber(exercicio: int) -> tuple[str, str] | None:
    """Grupo e código de "JCP a receber" no Bens e Direitos do exercício (data/irpf)."""
    try:
        item = referencias.carregar_irpf(exercicio - 1).bens.talvez("JCP_A_RECEBER")
    except ConfiguracaoError:
        return None
    return (item.grupo, item.codigo) if item is not None else None


def _a_receber(
    declaracoes: Iterable[tuple[str, Dirpf]], codigo: Callable[[int], tuple[str, str] | None],
) -> dict[tuple[str, int], tuple[Decimal, str]]:  # fmt: skip
    """(CNPJ, ano do crédito) -> (valor a receber em 31/12, PDF), das colunas das DIRPF lidas
    (o código do JCP a receber vem do mapeamento do exercício de cada uma)."""
    saida: dict[tuple[str, int], tuple[Decimal, str]] = {}
    for nome, d in declaracoes:
        jcp = codigo(d.exercicio)
        for b in d.bens:
            if jcp is None or (b.grupo, b.codigo) != jcp or not b.cnpj:
                continue
            for ano, valor in ((d.ano - 1, b.anterior), (d.ano, b.atual)):
                if valor:
                    atual = saida.get((b.cnpj, ano), (Decimal(0), nome))
                    saida[(b.cnpj, ano)] = (atual[0] + valor, nome) if atual[1] == nome else atual
    return saida


def _que_fecham(pagos: Sequence[Provento], valor: Decimal) -> list[tuple[Provento, ...]]:
    """As combinações de até MAX_PARCELAS pagamentos que somam o valor, no máximo duas: a segunda
    já basta para não haver proposta. Só segue o que ainda pode chegar ao valor, até MAX_TESTES
    combinações (passou disso: nenhuma, como quando nada fecha). Testar todas levaria horas com os
    pagamentos de um ano em várias corretoras."""
    ordem = sorted(pagos, key=lambda p: p.liquido, reverse=True)
    somas = [Decimal(0)]  # dos positivos, do maior ao menor
    for p in ordem:
        somas.append(somas[-1] + max(p.liquido, Decimal(0)))
    negativos = [Decimal(0)]  # o que os pagamentos de cada ponto em diante ainda tiram
    for p in reversed(ordem):
        negativos.append(negativos[-1] + min(p.liquido, Decimal(0)))
    negativos.reverse()
    achadas: list[tuple[Provento, ...]] = []
    testes = 0

    def procurar(inicio: int, escolhidos: tuple[Provento, ...], falta: Decimal) -> None:
        nonlocal testes
        if escolhidos and abs(falta) <= TOLERANCIA:
            achadas.append(escolhidos)
        cabem = MAX_PARCELAS - len(escolhidos)
        for i in range(inicio, len(ordem) if cabem else inicio):
            testes += 1
            if len(achadas) > 1 or testes > MAX_TESTES:
                return
            if somas[min(i + cabem, len(ordem))] - somas[i] < falta - TOLERANCIA:
                return  # nem com os maiores que restam
            if ordem[i].liquido + negativos[i + 1] <= falta + TOLERANCIA:
                procurar(i + 1, (*escolhidos, ordem[i]), falta - ordem[i].liquido)

    procurar(0, (), valor)
    return [] if testes > MAX_TESTES else achadas[:2]


def propor_creditos(
    proventos: Iterable[Provento], cnpj_de: Mapping[str, str],
    declaracoes: Iterable[tuple[str, Dirpf]],
    codigo: Callable[[int], tuple[str, str] | None] = codigo_jcp_a_receber,
) -> list[PropostaCredito]:  # fmt: skip
    """Para cada JCP a receber em 31/12 declarado, os JCP pagos no ano seguinte pela mesma empresa
    cuja soma fecha o valor (uma combinação só; mais de uma ou nenhuma: sem proposta). JCP com a
    data do crédito informada pelo usuário fica de fora; o já creditado até aquele 31/12 (pago
    mais de um ano depois do crédito) não precisa de proposta."""
    por_empresa: dict[tuple[str, int], list[Provento]] = defaultdict(list)
    for p in proventos:
        cnpj = cnpj_de.get(p.codigo)
        if p.tipo is TipoProvento.JCP and cnpj and p.credito_origem != "informada":
            por_empresa[(cnpj, p.data.year)].append(p)
    saida: list[PropostaCredito] = []
    for (cnpj, ano), (valor, origem) in sorted(_a_receber(declaracoes, codigo).items()):
        pagos = sorted(por_empresa.get((cnpj, ano + 1), []), key=lambda p: (p.data, p.chave))
        fecham = _que_fecham(pagos, valor)
        if len(fecham) != 1:
            continue
        saida += [PropostaCredito(chave=p.chave, codigo=p.codigo, pagamento=p.data,
                                  liquido=p.liquido, cnpj=cnpj, credito=date(ano, 12, 31),
                                  origem=origem)
                  for p in pagos if p in fecham[0] and p.ano_declaracao > ano]  # fmt: skip
    return saida


_LIDAS: dict[tuple[Path, float], Dirpf] = {}  # (PDF, data de modificação) -> declaração lida


def declaracoes_lidas(dados: Path, cpf: str | None = None
                      ) -> tuple[list[tuple[str, Dirpf]], list[str]]:  # fmt: skip
    """As DIRPF de <dados>/_dirpf que o COIR consegue ler (as outras viram aviso), só as do
    titular de ``cpf`` quando informado. Cada PDF é lido uma vez por versão do arquivo."""
    lidas: list[tuple[str, Dirpf]] = []
    avisos: list[str] = []
    for pdf in pdfs_dirpf(dados):
        chave = (pdf, pdf.stat().st_mtime)
        try:
            if chave not in _LIDAS:
                _LIDAS[chave] = ler_dirpf(pdf)
        except CoirError as erro:
            avisos.append(f"{pdf.name}: não lida ({erro})")
            continue
        if cpf is None or _LIDAS[chave].cpf == cpf:
            lidas.append((pdf.name, _LIDAS[chave]))
    return lidas, avisos


def conferir(
    dados: Path, fichas: FichasIrpf, mapa: MapeamentoIrpf, codigo_atual: Callable[[str], str],
    cpf: str | None = None,
) -> Conferencia | None:  # fmt: skip
    """Compara as fichas com a DIRPF entregue do titular (``cpf``) e do mesmo ano-calendário,
    se houver o PDF em ``<dados>/_dirpf``; as divergências já analisadas
    (``gabarito/dirpf-explicadas.csv``) saem como explicadas. PDF ilegível é ignorado."""
    lidas, _ = declaracoes_lidas(dados, cpf)
    for nome, declarada in lidas:
        if declarada.ano == fichas.ano:
            tol = Tolerancias.carregar()
            explicacoes = carregar_explicacoes(dados / "gabarito" / "dirpf-explicadas.csv",
                                               fichas.ano)  # fmt: skip
            linhas = explicar(comparar(fichas, declarada, mapa, tol.mes, tol.operacao,
                                       codigo_atual), explicacoes)  # fmt: skip
            return Conferencia(nome, tuple(linhas))
    return None
