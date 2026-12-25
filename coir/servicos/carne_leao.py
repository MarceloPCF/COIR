"""Carnê-leão do dividendo de BDR: o informe do banco depositário (bruto e imposto retido em US$)
que o usuário digita por crédito da B3, os outros rendimentos do carnê-leão do mês e o cálculo
(``coir.engine.carne_leao``)."""

import logging
from collections.abc import Sequence
from datetime import datetime
from decimal import Decimal
from pathlib import Path

from sqlalchemy import select

from coir import auditoria
from coir.db.modelos import CarneLeaoOutros, MovimentacaoB3, Titular
from coir.db.modelos import InformeBdr as InformeBdrBanco
from coir.db.sessao import conectar
from coir.domain import limites
from coir.domain.carne_leao import InformeBdr, MesCarneLeao, RecebimentoExterior
from coir.domain.fiscal import ZERO, TipoAtivo
from coir.domain.parametros import ReferenciasFiscais
from coir.domain.proventos import Provento, TipoProvento
from coir.engine.carne_leao import carne_leao
from coir.engine.proventos import DIVIDENDO
from coir.erros import ImportacaoError

log = logging.getLogger(__name__)
LIMITE_USD = Decimal("100000000")  # acima disso é erro de digitação


def informes(banco: Path, titular: int | None = None) -> dict[str, InformeBdr]:
    """Chave da linha da movimentação -> informe do depositário."""
    consulta = select(InformeBdrBanco)
    if titular is not None:
        consulta = consulta.where(InformeBdrBanco.titular_id == titular)
    with conectar(banco) as fabrica, fabrica() as s:
        return {i.chave: InformeBdr(bruto_usd=i.bruto_usd, imposto_usd=i.imposto_usd,
                                    compensa=i.compensa)
                for i in s.scalars(consulta)}  # fmt: skip


def informar(banco: Path, fiscais: ReferenciasFiscais, chave: str, informe: InformeBdr | None,
             agora: datetime) -> None:  # fmt: skip
    """Grava (ou apaga, com None) o informe do depositário de um dividendo de BDR."""
    if informe is not None:
        if not ZERO < informe.bruto_usd < LIMITE_USD or informe.bruto_usd != round(
                informe.bruto_usd, 2):  # fmt: skip
            raise ImportacaoError("informe o dividendo bruto em US$, com até 2 casas")
        if not ZERO <= informe.imposto_usd < informe.bruto_usd or informe.imposto_usd != round(
                informe.imposto_usd, 2):  # fmt: skip
            raise ImportacaoError("o imposto retido deve ser menor que o bruto, com até 2 casas")
    with conectar(banco) as fabrica, fabrica() as s, s.begin():
        linha = s.scalar(select(MovimentacaoB3).where(MovimentacaoB3.chave == chave))
        if linha is None:
            raise ImportacaoError("linha da movimentação não encontrada")
        if (linha.movimentacao != DIVIDENDO
                or fiscais.tipos.tipo_ou_sem(linha.codigo) is not TipoAtivo.BDR):  # fmt: skip
            raise ImportacaoError("só o dividendo de BDR tem informe do depositário")
        titular, codigo = linha.titular_id, linha.codigo
        atual = s.scalar(select(InformeBdrBanco).where(InformeBdrBanco.chave == chave))
        if informe is None:
            if atual is not None:
                s.delete(atual)
        elif atual is None:
            s.add(InformeBdrBanco(titular_id=titular, chave=chave, bruto_usd=informe.bruto_usd,
                                  imposto_usd=informe.imposto_usd, compensa=informe.compensa,
                                  registrado_em=agora))  # fmt: skip
        else:
            atual.bruto_usd, atual.imposto_usd = informe.bruto_usd, informe.imposto_usd
            atual.compensa, atual.registrado_em = informe.compensa, agora
    situacao = "apagado" if informe is None else "informado"
    auditoria.evento("proventos.informe_bdr", titular=titular, ativo=codigo, situacao=situacao)
    log.info("informe do depositário de %s %s", codigo, situacao)


def outros(banco: Path, titular: int) -> dict[tuple[int, int, int], Decimal]:
    """(titular, ano, mês) -> outros rendimentos do carnê-leão informados."""
    with conectar(banco) as fabrica, fabrica() as s:
        return {(o.titular_id, o.ano, o.mes): o.valor
                for o in s.scalars(select(CarneLeaoOutros).where(
                    CarneLeaoOutros.titular_id == titular))}  # fmt: skip


def informar_outros(banco: Path, titular: int, ano: int, mes: int, valor: Decimal | None,
                    agora: datetime) -> None:  # fmt: skip
    """Grava (ou apaga, com None ou zero) os outros rendimentos do carnê-leão do mês."""
    if not 1 <= mes <= 12:
        raise ImportacaoError(f"mês inválido: {mes}")
    limites.ano(ano, "ano do carnê-leão", agora.date())
    if valor is not None:
        limites.numero(valor, "outros rendimentos")
    if valor is not None and (valor < 0 or valor != round(valor, 2)):
        raise ImportacaoError("informe um valor em reais, com até 2 casas")
    with conectar(banco) as fabrica, fabrica() as s, s.begin():
        if s.get(Titular, titular) is None:
            raise ImportacaoError("titular não encontrado")
        atual = s.scalar(select(CarneLeaoOutros).where(
            CarneLeaoOutros.titular_id == titular, CarneLeaoOutros.ano == ano,
            CarneLeaoOutros.mes == mes))  # fmt: skip
        if not valor:
            if atual is not None:
                s.delete(atual)
        elif atual is None:
            s.add(CarneLeaoOutros(titular_id=titular, ano=ano, mes=mes, valor=valor,
                                  registrado_em=agora))  # fmt: skip
        else:
            atual.valor, atual.registrado_em = valor, agora
    log.info("outros rendimentos do carnê-leão de %02d/%d %s", mes, ano,
             "apagados" if not valor else "informados")  # fmt: skip


def recebimentos(proventos: Sequence[Provento],
                 informados: dict[str, InformeBdr]) -> list[RecebimentoExterior]:  # fmt: skip
    """Os dividendos de BDR da lista, cada um com o informe do depositário, se houver."""
    return [RecebimentoExterior(data=p.data, titular=p.titular, codigo=p.codigo,
                                liquido=p.liquido, origem=p.origem, chave=p.chave,
                                informe=informados.get(p.chave))
            for p in proventos if p.tipo is TipoProvento.DIVIDENDO_BDR]  # fmt: skip


def calcular(banco: Path, titular: int, proventos: Sequence[Provento],
             fiscais: ReferenciasFiscais) -> list[MesCarneLeao]:  # fmt: skip
    """Carnê-leão do titular em todos os meses com dividendo de BDR."""
    lista = recebimentos([p for p in proventos if p.titular == titular],
                         informes(banco, titular))  # fmt: skip
    if not lista:
        return []
    return carne_leao(lista, outros(banco, titular), fiscais)
