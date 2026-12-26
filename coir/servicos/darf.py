"""DARFs do ano para a tela: situação (a pagar, paga, em atraso, acumulada abaixo do mínimo), a
multa e os juros de mora (motor, Lei 9.430/1996 art. 61) e o registro do pagamento com o
comprovante.

A DARF é a do motor (``MesApurado.darf``); o pagamento é um fato lançado pelo usuário e não
muda a apuração.
"""

import calendar
import logging
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal
from enum import StrEnum
from pathlib import Path

from sqlalchemy import select

from coir.db.modelos import DARF_CARNE_LEAO, DARF_RENDA_VARIAVEL, DarfPagamento, Titular
from coir.db.sessao import conectar
from coir.domain import limites
from coir.domain.carne_leao import MesCarneLeao
from coir.domain.fiscal import ZERO, JurosMora, MesApurado, MultaMora
from coir.domain.parametros import ReferenciasFiscais
from coir.engine.darf import juros_mora, multa_mora
from coir.erros import ImportacaoError
from coir.servicos import trilha

log = logging.getLogger(__name__)
PASTA_COMPROVANTES = "comprovantes"
LIMITE_COMPROVANTE = 10 * 1024 * 1024
# de qual DARF é o pagamento gravado (chave fixa; o código impresso vem do parâmetro vigente)
RENDA_VARIAVEL = DARF_RENDA_VARIAVEL
CARNE_LEAO = DARF_CARNE_LEAO


class Situacao(StrEnum):
    A_PAGAR = "a pagar"
    EM_ATRASO = "em atraso"
    PAGA = "paga"
    ACUMULADA = "acumulada"  # abaixo do mínimo: soma à do mês seguinte (Lei 9.430 art. 68 §1º)
    EM_APURACAO = "em apuração"  # o mês ainda não acabou: o valor é parcial


@dataclass(frozen=True)
class Pagamento:
    data: date
    valor: Decimal
    comprovante: str | None  # relativo à pasta de dados
    observacao: str


@dataclass(frozen=True)
class LinhaDarf:
    ano: int
    mes: int
    codigo: str
    vencimento: date | None
    principal: Decimal
    situacao: Situacao
    multa: MultaMora | None  # paga: até o pagamento; em atraso: estimada até hoje
    pagamento: Pagamento | None
    juros: JurosMora | None = None  # Selic + 1% (mesmas datas da multa)
    pendencia: str = ""  # ativo isolado (falta evento): o valor pode mudar
    natureza: str = RENDA_VARIAVEL  # chave do pagamento: RENDA_VARIAVEL ou CARNE_LEAO

    @property
    def total(self) -> Decimal:
        return (self.principal + (self.multa.valor if self.multa else ZERO)
                + (self.juros.valor if self.juros else ZERO))  # fmt: skip

    @property
    def sem_darf(self) -> bool:
        """Só o pagamento registrado: a apuração de hoje não tem DARF no mês."""
        return self.situacao is Situacao.PAGA and self.principal == 0

    @property
    def pago_em_atraso(self) -> bool:
        p, v = self.pagamento, self.vencimento
        return p is not None and v is not None and p.data > v

    @property
    def diferenca(self) -> Decimal | None:
        """Pago menos devido (principal + multa + juros): negativo = falta pagar; positivo = a
        maior."""
        return None if self.pagamento is None else self.pagamento.valor - self.total


def devido_em(linha: LinhaDarf, dia: date, fiscais: ReferenciasFiscais) -> Decimal:
    """Principal + multa + juros de mora se pago em ``dia`` (o valor sugerido no formulário)."""
    if linha.vencimento is None or dia <= linha.vencimento:
        return linha.principal
    competencia = date(linha.ano, linha.mes, 1)
    multa = multa_mora(linha.principal, competencia, linha.vencimento, dia, fiscais.parametros,
                       fiscais.calendario)  # fmt: skip
    juros = juros_mora(linha.principal, competencia, linha.vencimento, dia, fiscais.parametros,
                       fiscais.calendario, fiscais.selic)  # fmt: skip
    return linha.principal + multa.valor + juros.valor


def pagamentos(banco: Path, titular: int,
               codigo: str = RENDA_VARIAVEL) -> dict[tuple[int, int], Pagamento]:  # fmt: skip
    with conectar(banco) as fabrica, fabrica() as s:
        linhas = s.scalars(
            select(DarfPagamento).where(
                DarfPagamento.titular_id == titular, DarfPagamento.codigo == codigo
            )
        )
        return {
            (p.ano, p.mes): Pagamento(p.data_pagamento, p.valor_pago, p.comprovante, p.observacao)
            for p in linhas
        }


def _sem_darf(
    pagos: dict[tuple[int, int], Pagamento], linhas: list[LinhaDarf], ano: int | None,
    fiscais: ReferenciasFiscais, parametro: str, natureza: str,
    pendencias: dict[tuple[int, int], str],
) -> list[LinhaDarf]:  # fmt: skip
    """Os pagamentos registrados de meses que hoje não têm DARF (uma nota ou um evento lançado
    depois zerou o imposto): sem uma linha, o registro sumiria da tela e do aviso de valor pago a
    maior. Com ``ano``, só os dele. ``pendencias``: a do mês que não está todo calculado."""
    vistos = {(x.ano, x.mes) for x in linhas}
    return [
        LinhaDarf(a, m, fiscais.parametros.texto(parametro, date(a, m, 1)), None, ZERO,
                  Situacao.PAGA, None, pago, pendencia=pendencias.get((a, m), ""),
                  natureza=natureza)
        for (a, m), pago in sorted(pagos.items())
        if (a, m) not in vistos and ano in (None, a)
    ]  # fmt: skip


def darfs(
    meses: list[MesApurado], pagos: dict[tuple[int, int], Pagamento], hoje: date,
    fiscais: ReferenciasFiscais, ano: int | None = None,
) -> list[LinhaDarf]:  # fmt: skip
    """Uma linha por mês com DARF, com valor acumulado abaixo do mínimo ou com pagamento
    registrado. ``ano``: o dos ``meses``, se forem de um ano só."""
    linhas: list[LinhaDarf] = []
    for m in meses:
        codigo = fiscais.parametros.texto("darf_codigo", date(m.ano, m.mes, 1))
        linha = _linha(m.ano, m.mes, codigo, m.darf, m.darf_acumulado, m.vencimento,
                       pagos.get((m.ano, m.mes)), hoje, fiscais, pendencia_do_mes(m))  # fmt: skip
        if linha is not None:
            linhas.append(linha)
    linhas += _sem_darf(pagos, linhas, ano, fiscais, "darf_codigo", RENDA_VARIAVEL,
                        {(m.ano, m.mes): pendencia_do_mes(m) for m in meses})  # fmt: skip
    if meses:
        trilha.darfs(meses[0].titular, linhas)
    return linhas


def darfs_carne_leao(meses: list[MesCarneLeao], pagos: dict[tuple[int, int], Pagamento],
                     hoje: date, fiscais: ReferenciasFiscais,
                     ano: int | None = None) -> list[LinhaDarf]:  # fmt: skip
    """DARFs 0190 do carnê-leão do dividendo de BDR (mesmas regras de mora do 6015: Lei
    9.430/1996 arts. 61 e 68). Mês sem cálculo (falta o informe ou a cotação) não gera linha."""
    linhas: list[LinhaDarf] = []
    for m in meses:
        if not m.calculado:
            continue
        codigo = fiscais.parametros.texto("carne_leao_darf_codigo", date(m.ano, m.mes, 1))
        linha = _linha(m.ano, m.mes, codigo, m.darf, m.darf_acumulado, m.vencimento,
                       pagos.get((m.ano, m.mes)), hoje, fiscais, m.pendencia,
                       CARNE_LEAO)  # fmt: skip
        if linha is not None:
            linhas.append(linha)
    return linhas + _sem_darf(pagos, linhas, ano, fiscais, "carne_leao_darf_codigo", CARNE_LEAO,
                              {(m.ano, m.mes): m.pendencia for m in meses})  # fmt: skip


def _linha(ano: int, mes: int, codigo: str, darf: Decimal, acumulado: Decimal,
           vencimento: date | None, pago: Pagamento | None, hoje: date,
           fiscais: ReferenciasFiscais, pendencia: str,
           natureza: str = RENDA_VARIAVEL) -> LinhaDarf | None:  # fmt: skip
    competencia = date(ano, mes, 1)
    if (ano, mes) >= (hoje.year, hoje.month):
        if darf > 0 or acumulado > 0:
            return LinhaDarf(ano, mes, codigo, None, darf + acumulado, Situacao.EM_APURACAO,
                             None, pago, pendencia=pendencia, natureza=natureza)  # fmt: skip
    elif darf > 0 and vencimento is not None:
        multa: MultaMora | None = None
        juros: JurosMora | None = None
        ate: date | None = None
        if pago is not None:
            situacao, ate = Situacao.PAGA, pago.data
        elif hoje > vencimento:
            situacao, ate = Situacao.EM_ATRASO, hoje
        else:
            situacao = Situacao.A_PAGAR
        if ate is not None:
            multa = multa_mora(darf, competencia, vencimento, ate, fiscais.parametros,
                               fiscais.calendario)  # fmt: skip
            juros = juros_mora(darf, competencia, vencimento, ate, fiscais.parametros,
                               fiscais.calendario, fiscais.selic)  # fmt: skip
        return LinhaDarf(ano, mes, codigo, vencimento, darf, situacao, multa, pago, juros,
                         pendencia, natureza)  # fmt: skip
    elif acumulado > 0:
        return LinhaDarf(ano, mes, codigo, None, acumulado, Situacao.ACUMULADA, None, pago,
                         pendencia=pendencia, natureza=natureza)  # fmt: skip
    return None


def pendencia_do_mes(m: MesApurado) -> str:
    """Aviso do mês provisório (ativo isolado por falta de evento), vazio se não for."""
    partes: list[str] = []
    if m.incompletos:
        partes.append(f"operações de {', '.join(m.incompletos)} ficaram fora do cálculo")
    if m.dependentes:
        isolado = "isolado" if len(m.dependentes) == 1 else "isolados"
        partes.append("o prejuízo a compensar e o saldo de IRRF dependem de "
                      f"{', '.join(m.dependentes)}, {isolado} em mês anterior")  # fmt: skip
    if not partes:
        return ""
    return ("Valor provisório: " + "; ".join(partes) + ". Falta um evento corporativo ou dado do "
            "ativo: resolva na tela Eventos e confira esta DARF de novo.")  # fmt: skip


def registrar_pagamento(
    banco: Path, dados: Path, titular: int, ano: int, mes: int, data_pagamento: date,
    valor: Decimal, agora: datetime, comprovante: tuple[str, bytes] | None = None,
    observacao: str = "", codigo: str = RENDA_VARIAVEL,
) -> None:  # fmt: skip
    """Grava (ou substitui) o pagamento da DARF da competência; o comprovante (PDF) vai para
    ``<dados>/comprovantes/<ano>/`` com nome sem CPF."""
    if not 1 <= mes <= 12:
        raise ImportacaoError(f"competência inválida: {mes:02d}/{ano}")
    limites.ano(ano, "competência", agora.date())
    limites.numero(valor, "valor pago", limites.CENTAVO)
    observacao = limites.texto(observacao, "observação", 500)
    if valor <= 0:
        raise ImportacaoError("informe o valor pago")
    if data_pagamento > agora.date():
        raise ImportacaoError("a data do pagamento não pode ser futura")
    fim = date(ano, mes, calendar.monthrange(ano, mes)[1])
    if data_pagamento < fim:
        raise ImportacaoError("a data do pagamento é anterior ao fim da competência")
    relativo: Path | None = None
    if comprovante is not None:
        nome, conteudo = comprovante
        if not conteudo.startswith(b"%PDF"):
            raise ImportacaoError(f"o comprovante não é PDF: {Path(nome).name}")
        if len(conteudo) > LIMITE_COMPROVANTE:
            raise ImportacaoError("o comprovante passa de 10 MB")
        prefixo = "darf" if codigo == RENDA_VARIAVEL else f"darf-{codigo}"
        relativo = (
            Path(PASTA_COMPROVANTES) / str(ano) / f"{prefixo}-{ano}-{mes:02d}-titular{titular}.pdf"
        )
    with conectar(banco) as fabrica, fabrica.begin() as s:
        if s.get(Titular, titular) is None:
            raise ImportacaoError(f"titular {titular} não cadastrado")
        registro = s.scalar(select(DarfPagamento).where(
            DarfPagamento.titular_id == titular, DarfPagamento.ano == ano,
            DarfPagamento.mes == mes, DarfPagamento.codigo == codigo))  # fmt: skip
        if registro is None:
            registro = DarfPagamento(titular_id=titular, ano=ano, mes=mes, codigo=codigo)
            s.add(registro)
        registro.data_pagamento = data_pagamento
        registro.valor_pago = valor
        registro.observacao = observacao
        registro.registrado_em = agora
        if relativo is not None and comprovante is not None:
            try:  # dentro da transação: se o arquivo falhar, o registro não entra
                (dados / relativo).parent.mkdir(parents=True, exist_ok=True)
                (dados / relativo).write_bytes(comprovante[1])
            except OSError as erro:
                raise ImportacaoError(f"não foi possível guardar o comprovante: {erro}") from erro
            registro.comprovante = relativo.as_posix()
    log.info("pagamento de DARF %s registrado: titular %d, %02d/%d", codigo, titular, mes, ano)


def excluir_pagamento(banco: Path, titular: int, ano: int, mes: int,
                      codigo: str = RENDA_VARIAVEL) -> None:  # fmt: skip
    """Desfaz o registro (o comprovante continua na pasta de dados)."""
    with conectar(banco) as fabrica, fabrica.begin() as s:
        registro = s.scalar(select(DarfPagamento).where(
            DarfPagamento.titular_id == titular, DarfPagamento.ano == ano,
            DarfPagamento.mes == mes, DarfPagamento.codigo == codigo))  # fmt: skip
        if registro is not None:
            s.delete(registro)
