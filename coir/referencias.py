"""Carrega as tabelas de referência de data/ que o motor e o parsing recebem prontas.

As tabelas da bolsa (provedor ``coir.fontes.provedores.b3``) entram por baixo das curadas à mão:
nome de pregão, raiz de opção ou tipo de ativo da tabela manual sempre vale. Eventos, proventos e
cadastros que só os serviços leem ficam em ``coir.fontes``, por conceito. A pasta pode ser a
que veio na instalação ou o pacote mais novo baixado em ``<dados>/referencias/atual``
(``pasta_efetiva``).
"""

import json
import logging
from datetime import date, timedelta
from decimal import Decimal, InvalidOperation
from functools import cache
from pathlib import Path

import yaml
from pydantic import ValidationError

from coir import arquivos, fontes
from coir.domain.fiscal import TipoAtivo
from coir.domain.irpf import MapeamentoIrpf
from coir.domain.parametros import (
    Calendario,
    FaixaMensal,
    IsencaoPME,
    Parametro,
    ParametrosFiscais,
    ReferenciasFiscais,
    RegraVencimento,
    TiposAtivo,
)
from coir.domain.referencias import ContratoFuturo, Referencias, TrocaTicker
from coir.erros import ConfiguracaoError
from coir.fontes.leitura import linhas, mapa, opcionais
from coir.fontes.provedores import b3, bcb, cvm
from coir.parsing.numeros import compactar
from coir.recursos import pasta_data

log = logging.getLogger(__name__)
FORMATO = 4  # esquema de data/ desta versão (igual ao de coir/coleta/gerar.py)
# 2: eventos juntos e saidas_b3.csv; 3: um arquivo por origem, com as tabelas da bolsa; 4: sem elas
# (ADR 0006). A 3.1.x não lê o 4: ficaria sem as tabelas da bolsa, que só vinham no pacote
FORMATOS_ACEITOS = frozenset({2, 3, 4})
# chave fontes.b3 da configuração; "pacote" (versões até a 3.1.8) vale como "local" (ADR 0006)
MODOS_B3 = ("local", "desligada", "pacote")
PASTA_B3_LOCAL = Path("b3_local") / "atual"  # dentro da pasta de dados
PACOTE = "pacote.json"
PASTA_BAIXADA = Path("referencias") / "atual"


def info_pacote(pasta: Path) -> tuple[int, date] | None:
    """(formato, data) de ``pacote.json``; None se a pasta não tem pacote legível."""
    try:
        return ler_info((pasta / PACOTE).read_bytes())
    except OSError:
        return None


def ler_info(conteudo: bytes) -> tuple[int, date] | None:
    """(formato, data) do conteúdo de um ``pacote.json``; None se ilegível."""
    try:
        info = json.loads(conteudo)
        return int(info["formato"]), date.fromisoformat(str(info["data"]))
    except (ValueError, KeyError, TypeError):
        return None


def pasta_efetiva(dados: Path | None) -> Path:
    """O pacote baixado (``<dados>/referencias/atual``) se for do formato desta versão e mais novo
    que o da instalação; senão, o ``data/`` da instalação (sem rede, vale o que veio nela)."""
    embutida = pasta_data()
    if dados is None:
        return embutida
    baixada = dados / PASTA_BAIXADA
    b, e = info_pacote(baixada), info_pacote(embutida)
    if b is not None and b[0] in FORMATOS_ACEITOS and (e is None or b[1] > e[1]):
        if arquivos.integra(baixada):
            return baixada
        log.warning("tabelas baixadas danificadas: valem as da instalação")
    return embutida


def pacote_danificado(dados: Path) -> bool:
    """Há um pacote baixado, e algum arquivo dele não está como foi gravado?"""
    baixada = dados / PASTA_BAIXADA
    return baixada.is_dir() and not arquivos.integra(baixada)


def pasta_b3_local(dados: Path) -> Path:
    """Onde ficam as tabelas da bolsa coletadas neste computador (``coir.servicos.coleta_b3``)."""
    return dados / PASTA_B3_LOCAL


def definir_fonte_b3(modo: str, local: Path | None = None) -> bool:
    """Liga ou desliga a fonte da bolsa (chave ``fontes.b3``) e limpa os caches das tabelas;
    devolve se ela ficou ligada. ``local`` (padrão) lê as tabelas coletadas neste computador, na
    pasta ``local`` (``pasta_b3_local``; sem pasta, a fonte fica desligada); ``desligada`` não
    abre nenhuma. ``pacote``, das versões em que as tabelas vinham no pacote, vale como ``local``:
    arquivo da bolsa em pacote antigo nunca é lido."""
    if modo not in MODOS_B3:
        raise ConfiguracaoError(f"fontes.b3: {modo!r} inválido (use local ou desligada)")
    pasta = None if modo == "desligada" else local
    if pasta != b3.pasta():
        b3.ligar(pasta)
        limpar_caches()
    return pasta is not None


def limpar_caches() -> None:
    """Depois de trocar as tabelas da bolsa (coleta nova, voltar à anterior): relê tudo."""
    _GERACAO[0] += 1
    _carregar.cache_clear()
    _carregar_fiscais.cache_clear()
    fontes.ultimos_negocios.cache_clear()


@cache
def carregar_irpf(ano_calendario: int, pasta: Path | None = None) -> MapeamentoIrpf:
    """Mapeamento das fichas do programa IRPF (``data/irpf/<exercício>.yaml``). Vem sempre com a
    versão instalada (não com o pacote público): cada exercício novo pede código novo no COIR.
    Exercício sem arquivo falha alto."""
    exercicio = ano_calendario + 1
    caminho = (pasta or pasta_data()) / "irpf" / f"{exercicio}.yaml"
    if not caminho.is_file():
        raise ConfiguracaoError(f"sem mapeamento das fichas do IRPF {exercicio} (ano-calendário "
                                f"{ano_calendario}): falta data/irpf/{exercicio}.yaml")  # fmt: skip
    try:
        bruto = yaml.safe_load(caminho.read_text(encoding="utf-8"))
        mapeamento = MapeamentoIrpf.model_validate(bruto)
    except (yaml.YAMLError, ValidationError) as erro:
        raise ConfiguracaoError(f"data/irpf/{exercicio}.yaml inválido: {erro}") from erro
    if mapeamento.exercicio != exercicio:
        raise ConfiguracaoError(
            f"data/irpf/{exercicio}.yaml traz o exercício {mapeamento.exercicio}"
        )
    return mapeamento


def _data(texto: str) -> date | None:
    return date.fromisoformat(texto) if texto else None


def _nomes_historicos(pasta: Path) -> dict[str, tuple[tuple[str, str, str], ...]]:
    """Histórico de nomes de pregão (vazio em pacote antigo ou sem a fonte)."""
    saida: dict[str, list[tuple[str, str, str]]] = {}
    for n in b3.nomes_pregao(pasta):
        saida.setdefault(compactar(n.nome_pregao), []).append((n.desde, n.ate, n.ticker))
    return {nome: tuple(periodos) for nome, periodos in saida.items()}


# Geração das tabelas: limpar_caches a avança. Uma leitura que começou antes da troca das pastas
# (coleta em segundo plano) e termina depois fica guardada na geração velha, que ninguém pede mais.
_GERACAO = [0]


def carregar(pasta: Path | None = None) -> Referencias:
    return _carregar(pasta, _GERACAO[0])


def carregar_fiscais(pasta: Path | None = None) -> ReferenciasFiscais:
    """Parâmetros fiscais, tipos de ativo e calendário (feriados e vencimento de opções)."""
    return _carregar_fiscais(pasta, _GERACAO[0])


def conferir_pasta(pasta: Path) -> None:
    """Lê as tabelas de ``pasta`` sem guardar no cache (pacote ainda em preparo): o erro de
    formato sai aqui, antes de a pasta entrar em uso."""
    _carregar.__wrapped__(pasta, -1)
    _carregar_fiscais.__wrapped__(pasta, -1)


def _mudanca(c: dict[str, str], lidas: list[dict[str, str]]) -> tuple[date, Decimal]:
    """(data, fator) da mudança de tamanho da linha. O valor da posição não muda: contratos x
    tamanho dá o mesmo antes e depois; tabela que não fecha falha alto."""
    try:
        inicio, fator = date.fromisoformat(c["inicio"]), Decimal(c["fator_posicao"])
        vespera = (inicio - timedelta(days=1)).isoformat()
        antes = [Decimal(x["multiplicador"]) for x in lidas
                 if x["raiz"] == c["raiz"] and x["fim"] == vespera]  # fmt: skip
        fecha = antes == [Decimal(c["multiplicador"]) * fator]
    except (ValueError, InvalidOperation) as erro:
        raise ConfiguracaoError(
            f"contratos futuros: mudança de {c['raiz']} com data ou número inválido"
        ) from erro
    if not fecha:
        raise ConfiguracaoError(f"contratos futuros: a mudança de {c['raiz']} em {inicio} não "
                                "combina com o tamanho anterior")  # fmt: skip
    return inicio, fator


def _contratos(base: Path) -> tuple[ContratoFuturo, ...]:
    """Contratos futuros, com as mudanças de tamanho de cada raiz. Os de criptoativos ficam num
    arquivo à parte porque as versões até a 3.2.2, que também recebem o pacote de tabelas, não
    convertem a posição aberta do bitcoin e tirariam da coleta o ETF BITH11, que começa igual: sem
    ler o arquivo, elas seguem recusando a nota com aviso."""
    lidas = [
        *linhas(base / "contratos_futuros.csv"),
        *opcionais(base / "contratos_futuros_cripto.csv"),
    ]
    conversoes: dict[str, tuple[tuple[date, Decimal], ...]] = {}
    for c in lidas:
        if c.get("fator_posicao"):
            conversoes[c["raiz"]] = (*conversoes.get(c["raiz"], ()), _mudanca(c, lidas))
    return tuple(
        ContratoFuturo(
            raiz=c["raiz"],
            mercado=c["mercado"],
            multiplicador=Decimal(c["multiplicador"]),
            moeda=c["moeda"],  # type: ignore[arg-type]  (validado pelo modelo)
            liquidacao=c["liquidacao"],  # type: ignore[arg-type]
            grupo=c["grupo"],
            inicio=_data(c["inicio"]),
            fim=_data(c["fim"]),
            conversoes=conversoes.get(c["raiz"], ()),
        )
        for c in lidas
    )


@cache
def _carregar(pasta: Path | None, _geracao: int) -> Referencias:
    base = pasta or pasta_data()
    return Referencias(
        ativos=b3.ativos(base) | mapa(base / "ativos.csv", "nome_pregao", "ticker", compacta=True),
        opcoes_raiz=b3.opcoes_raiz(base) | mapa(base / "opcoes_raiz.csv", "raiz", "ticker"),
        classes=mapa(base / "classes_acao.csv", "classe", "digito"),
        mercados_bovespa=mapa(base / "mercados_bovespa.csv", "tipo_mercado", "mercado"),
        contratos=_contratos(base),
        dolar=tuple(sorted(bcb.dolar_quinzena(base).values(), key=lambda c: c.data)),
        sufixos=tuple(compactar(s["sufixo"]) for s in linhas(base / "sufixos_especificacao.csv")),
        trocas=tuple(
            TrocaTicker(
                ticker_impresso=t["ticker_impresso"],
                ticker=t["ticker"],
                ate=date.fromisoformat(t["ate"]),
            )
            for t in linhas(base / "trocas_ticker.csv")
        ),
        instituicoes_b3=mapa(base / "instituicoes_b3.csv", "prefixo", "corretora"),
        nomes_historicos=_nomes_historicos(base),
    )


DIAS_SEMANA = {"segunda": 0, "terca": 1, "quarta": 2, "quinta": 3, "sexta": 4}


@cache
def _carregar_fiscais(pasta: Path | None, _geracao: int) -> ReferenciasFiscais:
    base = pasta or pasta_data()
    parametros = ParametrosFiscais(
        parametros=tuple(
            Parametro(nome=p["nome"], valor=p["valor"], inicio=_data(p["inicio"]),
                      fim=_data(p["fim"]), fonte=p["fonte"])
            for p in linhas(base / "parametros_fiscais.csv")
        )
    )  # fmt: skip
    tipos: dict[str, TipoAtivo] = {}
    for t in linhas(base / "tipos_ativo.csv"):
        if t["ticker"] in tipos:
            raise ConfiguracaoError(f"tipos_ativo.csv: {t['ticker']} repetido")
        tipos[t["ticker"]] = TipoAtivo(t["tipo"])
    for ticker, tipo in b3.tipos_ativo(base):  # por baixo da tabela manual
        tipos.setdefault(ticker, TipoAtivo(tipo))
    for ticker, tipo in cvm.tipos_ativo(base):  # o que a bolsa não traz (código reaproveitado)
        tipos.setdefault(ticker, TipoAtivo(tipo))
    feriados = linhas(base / "feriados.csv")
    anos = {date.fromisoformat(f["data"]).year for f in feriados}
    regras = tuple(
        RegraVencimento(inicio=_data(r["inicio"]), fim=_data(r["fim"]),
                        dia_semana=DIAS_SEMANA[r["dia_semana"]], ordem=int(r["ordem"]),
                        ajuste=r["ajuste"], fonte=r["fonte"])
        for r in linhas(base / "vencimentos_opcoes.csv")
    )  # fmt: skip
    excecoes = {
        e["chave"]: date.fromisoformat(e["data"])
        for e in linhas(base / "vencimentos_opcoes_excecoes.csv")
    }
    calendario = Calendario(
        primeiro_ano=min(anos), ultimo_ano=max(anos),
        nao_uteis=frozenset(date.fromisoformat(f["data"]) for f in feriados
                            if f["tipo"] == "bancario"),
        sem_pregao=frozenset(date.fromisoformat(f["data"]) for f in feriados),
        vencimentos=regras, excecoes_vencimento=excecoes,
    )  # fmt: skip
    pme = {
        p["ticker"]: IsencaoPME(
            ticker=p["ticker"], aquisicao_desde=date.fromisoformat(p["aquisicao_desde"]),
            aquisicao_ate=date.fromisoformat(p["aquisicao_ate"]),
            vendas_ate=date.fromisoformat(p["vendas_ate"]), fonte=p["fonte"],
            media_fim=Decimal(p["media_fim"]) if p.get("media_fim") else None,
        )
        for p in linhas(base / "isencao_pme.csv")
    }  # fmt: skip
    selic = bcb.selic(base)
    return ReferenciasFiscais(parametros=parametros, tipos=TiposAtivo(tabela=tipos),
                              calendario=calendario, pme=pme, selic=selic,
                              tabela_mensal=tabela_mensal(base),
                              dolar=bcb.dolar_quinzena(base))  # fmt: skip


TABELA_MENSAL = "irpf_tabela_mensal.csv"


def tabela_mensal(pasta: Path) -> tuple[FaixaMensal, ...]:
    """Tabela progressiva mensal (Lei 11.482/2007 art. 1º). Ausente (pacote antigo): vazia, e o
    motor avisa no mês que precisar dela. Em cada vigência as faixas sobem e só a última fica em
    aberto; vigências não se sobrepõem."""
    try:
        faixas = tuple(
            FaixaMensal(inicio=date.fromisoformat(f["inicio"]), fim=_data(f["fim"]),
                        ate=Decimal(f["ate"]) if f["ate"] else None,
                        aliquota=Decimal(f["aliquota"]), parcela=Decimal(f["parcela"]),
                        fonte=f["fonte"])
            for f in opcionais(pasta / TABELA_MENSAL)
        )  # fmt: skip
    except (ValueError, ArithmeticError, ValidationError) as erro:
        raise ConfiguracaoError(f"{TABELA_MENSAL}: linha ilegível ({erro})") from erro
    periodos: dict[tuple[date, date | None], list[FaixaMensal]] = {}
    for f in faixas:
        periodos.setdefault((f.inicio, f.fim), []).append(f)
    anterior: date | None = None
    for (inicio, fim), lista in sorted(periodos.items(), key=lambda p: p[0][0]):
        limites = [f.ate for f in lista]
        abertos = [x for x in limites if x is None]
        fechados = [x for x in limites if x is not None]
        if (len(abertos) != 1 or limites[-1] is not None or fechados != sorted(set(fechados))
                or lista[0].aliquota != 0 or (anterior is not None and inicio <= anterior)
                or (fim is not None and fim < inicio)):  # fmt: skip
            raise ConfiguracaoError(f"{TABELA_MENSAL}: faixas de {inicio} inválidas")
        anterior = fim or date.max
    return faixas
