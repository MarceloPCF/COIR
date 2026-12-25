"""Diagnóstico campo a campo de uma nota que o COIR não leu, sem gravar nada.

A leitura normal para no primeiro campo que falha. Aqui cada campo é lido à parte e o resultado é
um relatório: corretora (nome, CNPJ, código na B3), número da nota, data do pregão, folha, conta e
CPF (nunca o valor), negócios, cada custo do resumo e o líquido, cada um "lido", "não lido" ou
"lido, mas não fecha". Nada afrouxa a gravação: a nota continua recusada, e a conciliação que
aparece aqui é a mesma da regra 4, rodada sobre o que foi lido.

Corretora sem perfil: cada layout padrão é tentado e fica o mais próximo (o que leu mais campos).
Se o PDF deixa, a página remontada pela posição das letras (``coir.parsing.visual``) também é
tentada, e ganha se ler mais.
Cada campo com problema leva as linhas da nota onde ele está (ou onde deveria estar), já em
esqueleto (``coir.parsing.esqueleto``): é o que pode ir ao suporte. O texto original não fica
guardado no diagnóstico.

As notas recusadas são agrupadas por corretora, segmento e layout (``agrupar``): a primeira de
cada grupo é mostrada por completo, e das outras só o que muda.
"""

import re
from collections.abc import Iterable, Sequence
from dataclasses import dataclass, field
from datetime import date
from enum import StrEnum

from pydantic import ValidationError

from coir.domain.cpf import cpf_valido
from coir.domain.nota import (
    NegocioBMF,
    NegocioBovespa,
    NotaExtraida,
    ResumoBMF,
    ResumoBovespa,
    Segmento,
)
from coir.erros import ConciliacaoError, ExtracaoError
from coir.parsing import bmf, bovespa, esqueleto, leitura, observacoes, posicao, rotulos
from coir.parsing.cliente import RE_CPF, cliente
from coir.parsing.conciliar import conciliar
from coir.parsing.numeros import RE_DATA
from coir.parsing.paginas import (
    RE_CNPJ,
    Gramatica,
    Perfil,
    codigos,
    layout_b3rv,
    pela_ancora,
)

VIZINHANCA = 2  # linhas antes e depois de cada linha com problema, no esqueleto
MAXIMO_REGIAO = 40  # linhas de uma região (cabeçalho, negócios, resumo) quando o rótulo some
MAXIMO_ESQUELETO = 150  # linhas do esqueleto de uma nota

CANDIDATOS_BOVESPA: tuple[Gramatica, ...] = ("xp", "btg", "agora", "b3rv")
CANDIDATOS_BMF: tuple[Gramatica, ...] = ("xp", "btg")
# a linha que parece negócio, mesmo fora do padrão de qualquer layout ("1-Bovespa C VIS ...")
RE_PARECE_NEGOCIO_BOVESPA = re.compile(r"^\s*(?i:(?:\d-)?bovespa|b3\s*rv\s*listado)\s*[CV](?:\s|$)")
RE_NUMERO = re.compile(r"\d[\d.]*(?:/[\d.]+)?")
RE_FOLHA = re.compile(r"(?<![\d,./])\d{1,3}(?![\d,./])")
# rótulos que só uma nota de corretagem traz ("Folha" sozinha aparece em qualquer documento)
RE_ROTULO_DE_NOTA = re.compile(
    "|".join(rotulos.padrao(c) for c in ("numero_nota", "data_pregao", "nota_de_corretagem"))
)
RE_INICIO_RESUMO = re.compile(
    rotulos.padrao("resumo_negocios") + "|" + rotulos.padrao("resumo_financeiro")
    + "|" + rotulos.padrao("venda_disponivel")
)  # fmt: skip


class Situacao(StrEnum):
    LIDO = "lido"
    NAO_LIDO = "não lido"
    NAO_FECHA = "lido, mas não fecha"
    AUSENTE = "não impresso"  # campo que nem toda nota traz (uma taxa, o IRRF)


Posicao = tuple[int, int]  # (folha na nota, a partir de 0; linha do texto da folha, a partir de 0)


@dataclass(frozen=True)
class LinhaEsqueleto:
    folha: int  # 1, 2, ... na nota
    linha: int  # 1, 2, ... no texto da folha
    texto: str  # já em esqueleto: nada do texto original


@dataclass(frozen=True)
class Campo:
    chave: str  # estável, para comparar notas ("data_pregao", "taxa_liquidacao")
    nome: str  # como aparece na tela
    grupo: str  # corretora, cabeçalho, cliente, negócios, resumo
    situacao: Situacao
    detalhe: str = ""  # nunca o valor de conta ou CPF
    esqueleto: tuple[LinhaEsqueleto, ...] = ()

    @property
    def problema(self) -> bool:
        return self.situacao in (Situacao.NAO_LIDO, Situacao.NAO_FECHA)


@dataclass(frozen=True)
class Diagnostico:
    corretora: str  # como mostrar: o nome do perfil, "código 308 na B3", "CNPJ ...", ...
    grupo_corretora: str  # para agrupar: "perfil:XP", "codigo:308", "cnpj:<dígitos>"
    segmento: Segmento
    layout: str  # layout mais próximo; "" se nenhum leu nada
    campos: tuple[Campo, ...]
    # cada leitura tentada: (layout, campos lidos, campos com problema)
    tentativas: tuple[tuple[str, int, int], ...] = ()
    motivo: str = ""  # a recusa, quando ela não é de nenhum campo (folhas fora de sequência...)

    @property
    def problemas(self) -> tuple[Campo, ...]:
        return tuple(c for c in self.campos if c.problema)

    @property
    def esqueleto(self) -> tuple[LinhaEsqueleto, ...]:
        return juntar_esqueleto(c.esqueleto for c in self.problemas)

    @property
    def chave_grupo(self) -> tuple[str, str, str]:
        return (self.grupo_corretora, self.segmento.value, self.layout)

    def resumo(self) -> str:
        """Numa frase, o que faltou: "não leu data do pregão e conta; não fecha: Total CBLC"."""
        return resumo_campos(self.problemas) or self.motivo or "todos os campos lidos"


def resumo_campos(campos: Iterable[Campo]) -> str:
    lista = list(campos)
    partes: list[str] = []
    nao_lidos = [c.nome for c in lista if c.situacao is Situacao.NAO_LIDO]
    nao_fecham = [c.nome for c in lista if c.situacao is Situacao.NAO_FECHA]
    if nao_lidos:
        partes.append(f"não leu {_e(nao_lidos)}")
    if nao_fecham:
        partes.append(f"não fecha {_e(nao_fecham)}")
    return "; ".join(partes)


def _e(nomes: Sequence[str]) -> str:
    return nomes[0] if len(nomes) == 1 else f"{', '.join(nomes[:-1])} e {nomes[-1]}"


def juntar_esqueleto(partes: Iterable[Iterable[LinhaEsqueleto]]) -> tuple[LinhaEsqueleto, ...]:
    """As linhas, sem repetir, na ordem da nota."""
    vistas = {(x.folha, x.linha): x for parte in partes for x in parte}
    return tuple(vistas[k] for k in sorted(vistas))


# ------------------------------------------------------------------------------- as folhas
RE_VAO = re.compile(r" {4,}")  # colunas da página remontada: no esqueleto, basta ver que há vão


class _Folhas:
    """As folhas da nota, linha a linha (com as vazias, para a numeração bater com o texto)."""

    def __init__(self, textos: Sequence[str]) -> None:
        self.textos = list(textos)
        self.linhas = [t.splitlines() for t in self.textos]

    @property
    def primeira(self) -> str:
        return self.textos[0]

    @property
    def ultima(self) -> str:
        return self.textos[-1]

    def esqueleto(
        self, posicoes: Iterable[Posicao], vizinhanca: int = VIZINHANCA
    ) -> tuple[LinhaEsqueleto, ...]:
        escolhidas: set[Posicao] = set()
        for folha, linha in posicoes:
            for i in range(linha - vizinhanca, linha + vizinhanca + 1):
                if 0 <= i < len(self.linhas[folha]) and self.linhas[folha][i].strip():
                    escolhidas.add((folha, i))
        saida = [LinhaEsqueleto(f + 1, i + 1,
                                 RE_VAO.sub("   ", esqueleto.mascarar(self.linhas[f][i])))
                 for f, i in sorted(escolhidas)]  # fmt: skip
        return tuple(saida[:MAXIMO_ESQUELETO])

    def achar(self, padrao: re.Pattern[str], folhas: Iterable[int] | None = None) -> list[Posicao]:
        alvo = range(len(self.linhas)) if folhas is None else folhas
        return [(f, i) for f in alvo for i, x in enumerate(self.linhas[f]) if padrao.search(x)]

    def rotulo(self, chave: str, folha: int, colado: bool = False) -> Posicao | None:
        achados = self.achar(rotulos.regex(chave, colado=colado), [folha])
        return achados[0] if achados else None

    def regiao(self, folha: int, inicio: int, fim: int) -> list[Posicao]:
        fim = min(fim, len(self.linhas[folha]), inicio + MAXIMO_REGIAO)
        return [(folha, i) for i in range(max(inicio, 0), fim)]

    def negocios(self) -> list[Posicao]:
        return self.achar(RE_PARECE_NEGOCIO_BOVESPA) + self.achar(bmf.RE_PARECE_NEGOCIO)

    def cabecalho(self) -> list[Posicao]:
        """Do começo da primeira folha até o primeiro negócio (ou o resumo)."""
        fim = next((i for f, i in self.negocios() if f == 0), None)
        if fim is None:
            fim = next((i for f, i in self.achar(RE_INICIO_RESUMO, [0])), MAXIMO_REGIAO)
        return self.regiao(0, 0, fim)

    def resumo(self) -> list[Posicao]:
        folha = len(self.linhas) - 1
        inicio = next((i for f, i in self.achar(RE_INICIO_RESUMO, [folha])), None)
        if inicio is None:
            inicio = max(len(self.linhas[folha]) - MAXIMO_REGIAO, 0)
        return self.regiao(folha, inicio, len(self.linhas[folha]))


def _campo(
    folhas: _Folhas,
    chave: str,
    nome: str,
    grupo: str,
    situacao: Situacao,
    detalhe: str = "",
    posicoes: Iterable[Posicao] = (),
    vizinhanca: int = VIZINHANCA,
) -> Campo:
    linhas = folhas.esqueleto(posicoes, vizinhanca) if situacao is not Situacao.LIDO else ()
    return Campo(chave, nome, grupo, situacao, detalhe, linhas)


# ------------------------------------------------------------------------------- corretora
@dataclass(frozen=True)
class _Corretora:
    perfil: Perfil | None
    nome: str
    grupo: str
    campos: tuple[Campo, ...]


def _corretora(folhas: _Folhas, escolhido: Perfil | None) -> _Corretora:
    ancora = next((p for p in (pela_ancora(t) for t in folhas.textos) if p), None)
    perfil = ancora or escolhido
    cnpjs = sorted({m.group(0) for t in folhas.textos for m in RE_CNPJ.finditer(t)})
    nos_codigos = sorted({c for t in folhas.textos for c in codigos(t)})
    rotulo_cnpj = folhas.achar(re.compile(r"C\.?\s*N\.?\s*P\.?\s*J", re.IGNORECASE), [0])
    campos = [
        _campo(folhas, "corretora_nome", "nome da corretora", "corretora",
               Situacao.LIDO if perfil else Situacao.NAO_LIDO,
               f"{ancora.corretora}" if ancora
               else f"{escolhido.corretora}, pela sua escolha" if escolhido
               else "nenhuma corretora conhecida tem este nome impresso",
               folhas.regiao(0, 0, 8)),
        _campo(folhas, "cnpj", "CNPJ da corretora", "corretora",
               Situacao.LIDO if cnpjs else Situacao.NAO_LIDO,
               _cnpjs_lidos(len(cnpjs)) if cnpjs
               else "nenhum CNPJ no formato 00.000.000/0000-00",
               rotulo_cnpj or folhas.regiao(0, 0, 12)),
        _campo(folhas, "codigo_b3", "código da corretora na B3", "corretora",
               Situacao.LIDO if nos_codigos else Situacao.NAO_LIDO,
               ", ".join(nos_codigos) if nos_codigos
               else "a conta não está no formato \"código-dígito conta\" (como 0-0 000000)",
               folhas.achar(rotulos.regex("codigo_cliente", colado=True),
                            [len(folhas.linhas) - 1])),
    ]  # fmt: skip
    if perfil is not None:
        nome, grupo = perfil.corretora, f"perfil:{perfil.corretora}"
    elif len(nos_codigos) == 1:
        nome, grupo = f"código {nos_codigos[0]} na B3", f"codigo:{nos_codigos[0]}"
    elif len(cnpjs) == 1:
        nome, grupo = "CNPJ impresso (não mostrado)", f"cnpj:{re.sub(r'\D', '', cnpjs[0])}"
    else:
        nome, grupo = "corretora não identificada", "desconhecida"
    if grupo != "desconhecida":  # identificada: o que não serviu para isso não é problema
        campos = [c for c in campos if c.situacao is Situacao.LIDO]
    return _Corretora(perfil, nome, grupo, tuple(campos))


def _cnpjs_lidos(quantos: int) -> str:
    """O CNPJ nunca aparece no detalhe: o de um cliente pessoa jurídica sai no mesmo formato e,
    se for o único da página, nada o distingue do da corretora (o esqueleto também o oculta)."""
    return "não mostrado" if quantos == 1 else f"{quantos} CNPJs, não mostrados"


# -------------------------------------------------------------------------- cabeçalho e cliente
CABECALHO = (
    ("numero_nota", "número da nota", RE_NUMERO),
    ("data_pregao", "data do pregão", RE_DATA),
    ("folha", "folha", RE_FOLHA),
)


def _valor_perto(linhas: list[str], i: int, fim_rotulo: int, padrao: re.Pattern[str]) -> bool:
    """Há um valor da forma esperada ao lado do rótulo: no resto da linha, na anterior ou na
    seguinte (ignorando as vazias)."""
    if padrao.search(linhas[i][fim_rotulo:].lstrip(" :")):
        return True
    vizinhas = [x for x in linhas[max(i - 2, 0) : i] if x.strip()][-1:]
    vizinhas += [x for x in linhas[i + 1 : i + 3] if x.strip()][:1]
    return any(padrao.fullmatch(x.strip().rstrip(":").strip()) for x in vizinhas)


def _cabecalho(folhas: _Folhas, gramatica: Gramatica) -> list[Campo]:
    """Os campos do cabeçalho. Se o layout não o leu, cada rótulo é procurado à parte; se todos
    estão na nota com um valor ao lado, só a posição não é a do layout, e o problema é do
    cabeçalho inteiro, sem acusar um campo (o erro da leitura não diz qual, e a mensagem dele pode
    trazer texto da nota)."""
    try:
        cab = leitura.cabecalho(folhas.primeira, gramatica)
    except ExtracaoError:
        pass
    else:
        return [
            Campo("numero_nota", "número da nota", "cabeçalho", Situacao.LIDO, cab.numero),
            Campo("data_pregao", "data do pregão", "cabeçalho", Situacao.LIDO,
                  f"{cab.data_pregao:%d/%m/%Y}"),
            Campo("folha", "folha", "cabeçalho", Situacao.LIDO, str(cab.folha)),
        ]  # fmt: skip
    campos: list[Campo] = []
    com_valor = 0  # rótulos encontrados com um valor da forma esperada ao lado
    linhas = folhas.linhas[0]
    for chave, nome, padrao in CABECALHO:
        alvo = rotulos.regex(chave)
        achado = next(((i, m) for i, x in enumerate(linhas) if (m := alvo.search(x))), None)
        if achado is None:
            detalhe = f"rótulo {rotulos.referencia(chave)!r} não encontrado"
            campos.append(_campo(folhas, chave, nome, "cabeçalho", Situacao.NAO_LIDO, detalhe,
                                 folhas.cabecalho(), 0))  # fmt: skip
            continue
        i, m = achado
        if _valor_perto(linhas, i, m.end(), padrao):
            com_valor += 1
            detalhe = (f"rótulo encontrado e há um valor ao lado, mas não onde o layout "
                       f"{gramatica} o lê")  # fmt: skip
        else:
            detalhe = "rótulo encontrado, sem valor reconhecível ao lado"
        campos.append(_campo(folhas, chave, nome, "cabeçalho", Situacao.NAO_LIDO, detalhe,
                             [(0, i)]))  # fmt: skip
    # rótulos e valores à vista: o problema é a posição; se algum rótulo falta ou está sem
    # valor, cada campo continua acusado à parte
    if com_valor == len(CABECALHO):
        return [_campo(folhas, "cabecalho", "cabeçalho (número, folha e data)", "cabeçalho",
                       Situacao.NAO_LIDO,
                       "os rótulos de número da nota, folha e data do pregão estão na nota, cada "
                       f"um com um valor ao lado, mas não na posição em que o layout {gramatica} "
                       "os lê", folhas.cabecalho(), 0)]  # fmt: skip
    return campos


def _conta(folhas: _Folhas, segmento: Segmento, gramatica: Gramatica) -> Campo:
    folha = len(folhas.linhas) - 1
    try:
        leitura.conta(folhas.ultima, segmento, gramatica)
    except ExtracaoError:
        rotulo = folhas.rotulo("codigo_cliente", folha, colado=True)
        onde = [rotulo] if rotulo else folhas.regiao(folha, 0, MAXIMO_REGIAO)
        return _campo(folhas, "conta", "conta do cliente", "cliente", Situacao.NAO_LIDO,
                      f"não está onde o layout {gramatica} a lê", onde)  # fmt: skip
    return Campo("conta", "conta do cliente", "cliente", Situacao.LIDO, "não mostrada")


def _cpf(folhas: _Folhas) -> Campo:
    impresso = cliente(folhas.ultima)
    if impresso is None:
        rotulo = folhas.achar(re.compile(r"C\.?\s*P\.?\s*F", re.IGNORECASE))
        return _campo(folhas, "cpf", "CPF do titular", "cliente", Situacao.NAO_LIDO,
                      "nenhum CPF no formato 000.000.000-00", rotulo or folhas.cabecalho(),
                      VIZINHANCA if rotulo else 0)  # fmt: skip
    if not cpf_valido(impresso.cpf):
        return _campo(folhas, "cpf", "CPF do titular", "cliente", Situacao.NAO_FECHA,
                      "o dígito verificador não confere (não mostrado)",
                      folhas.achar(RE_CPF))  # fmt: skip
    return Campo("cpf", "CPF do titular", "cliente", Situacao.LIDO, "não mostrado")


# ------------------------------------------------------------------------------- negócios
@dataclass
class _Negocios:
    lidos: list[NegocioBovespa] = field(default_factory=list[NegocioBovespa])
    lidos_bmf: list[NegocioBMF] = field(default_factory=list[NegocioBMF])
    fora: list[Posicao] = field(default_factory=list[Posicao])
    nao_fecham: list[Posicao] = field(default_factory=list[Posicao])
    campo: Campo | None = None

    @property
    def completos(self) -> bool:
        return bool(self.lidos or self.lidos_bmf) and not self.fora and not self.nao_fecham


def _negocios(folhas: _Folhas, segmento: Segmento, gramatica: Gramatica) -> _Negocios:
    res = _Negocios()
    parece = posicao.RE_PARECE_NEGOCIO if gramatica == "posicao" else RE_PARECE_NEGOCIO_BOVESPA
    for f, texto in enumerate(folhas.textos):
        marcas = observacoes.legenda(texto)
        for i, linha in enumerate(folhas.linhas[f]):
            try:
                if segmento is Segmento.BMF:
                    negocio_bmf = bmf.negocio_da_linha(linha)
                    if negocio_bmf is not None:
                        res.lidos_bmf.append(negocio_bmf)
                    elif bmf.RE_PARECE_NEGOCIO.search(linha):
                        res.fora.append((f, i))
                    continue
                negocio = leitura.negocio_da_linha(linha, gramatica, marcas)
            except ExtracaoError:
                res.nao_fecham.append((f, i))
                continue
            if negocio is not None:
                res.lidos.append(negocio)
            elif parece.match(linha):
                res.fora.append((f, i))
    total = len(res.lidos) + len(res.lidos_bmf) + len(res.fora) + len(res.nao_fecham)
    if res.fora:
        res.campo = _campo(folhas, "negocios", "linhas de negócio", "negócios", Situacao.NAO_LIDO,
                           f"{len(res.fora)} de {total} linha(s) fora do padrão "
                           + ("da leitura pela posição na página" if gramatica == "posicao"
                              else f"do layout {gramatica}"), res.fora, 1)  # fmt: skip
    elif res.nao_fecham:
        res.campo = _campo(folhas, "negocios", "linhas de negócio", "negócios", Situacao.NAO_FECHA,
                           f"quantidade x preço não dá o valor em {len(res.nao_fecham)} de "
                           f"{total} linha(s)", res.nao_fecham, 1)  # fmt: skip
    elif not total:
        res.campo = _campo(folhas, "negocios", "linhas de negócio", "negócios", Situacao.NAO_LIDO,
                           "nenhuma linha de negócio reconhecida", _entre_cabecalho_e_resumo(
                               folhas), 0)  # fmt: skip
    else:
        res.campo = Campo("negocios", "linhas de negócio", "negócios", Situacao.LIDO,
                          f"{total} negócio(s)")  # fmt: skip
    return res


def _entre_cabecalho_e_resumo(folhas: _Folhas) -> list[Posicao]:
    resumo = folhas.achar(RE_INICIO_RESUMO, [0])
    fim = resumo[0][1] if resumo else len(folhas.linhas[0])
    return folhas.regiao(0, max(fim - MAXIMO_REGIAO, 0), fim)


# ---------------------------------------------------------------------------------- resumo
# campos do resumo Bovespa: (chave do rótulo, nome, obrigatório)
RESUMO_BOVESPA: tuple[tuple[str, str, bool], ...] = (
    ("valor_operacoes", "valor das operações", True),
    ("vendas_a_vista", "vendas à vista", True),
    ("compras_a_vista", "compras à vista", True),
    ("valor_liquido_operacoes", "valor líquido das operações", True),
    ("total_cblc", "Total CBLC", True),
    ("total_bovespa", "Total Bovespa / Soma", True),
    ("total_despesas", "Total de despesas", True),
)
# o campo da conciliação (ConciliacaoError.campo) -> chave do campo do diagnóstico
CAMPO_CONCILIACAO = {
    "operações à termo": ("operacoes_a_termo", "operações a termo"),
    "valor das operações": ("valor_operacoes", "valor das operações"),
    "compras (resumo dos negócios)": ("compras_a_vista", "compras à vista"),
    "vendas (resumo dos negócios)": ("vendas_a_vista", "vendas à vista"),
    "valor líquido das operações": ("valor_liquido_operacoes", "valor líquido das operações"),
    "Total CBLC": ("total_cblc", "Total CBLC"),
    "Total Bovespa / Soma": ("total_bovespa", "Total Bovespa / Soma"),
    "Total de despesas": ("total_despesas", "Total de despesas"),
    "líquido": ("liquido_para", "líquido"),
    "ajuste day trade": ("ajuste_day_trade", "ajuste day trade"),
    "valor dos negócios": ("valor_negocios", "valor dos negócios"),
    "ajuste de posição + ajuste day trade": ("ajuste_posicao", "ajuste de posição"),
    "taxa operacional": ("taxa_operacional", "taxa operacional"),
    "total de custos": ("total_custos", "total de custos"),
}


def _custos_bovespa(gramatica: Gramatica) -> list[tuple[str, str]]:
    """Os custos que o layout procura: (chave do rótulo, nome)."""
    if gramatica == "b3rv":
        regras = [(c, n) for grupo in bovespa.CUSTOS_B3RV.values() for c, n, _ in grupo]
        return [*regras, ("taxa_transferencia_ativos", "Taxa de Transferência de Ativos")]
    if gramatica == "posicao":
        return [(chave, nome) for chave, nome, _, _ in posicao.CUSTOS]
    regras = [*bovespa.CUSTOS_COMUNS, *bovespa.CUSTOS_DESPESAS.get(gramatica, ())]
    return [(chaves[0], nome) for chaves, nome, _, _ in regras]


def _resumo_bovespa(
    folhas: _Folhas, gramatica: Gramatica
) -> tuple[list[Campo], ResumoBovespa | None]:
    try:
        resumo = leitura.resumo_bovespa(folhas.ultima, gramatica)
    except ExtracaoError as erro:
        return _sondar_resumo_bovespa(folhas, gramatica, str(erro)), None
    campos = [Campo(c, n, "resumo", Situacao.LIDO) for c, n, _ in RESUMO_BOVESPA]
    lidos = {c.rotulo for c in resumo.custos}
    campos += [Campo(f"custo:{c.rotulo}", c.rotulo, "resumo", Situacao.LIDO) for c in resumo.custos]
    campos += [Campo(f"custo:{n}", n, "resumo", Situacao.AUSENTE)
               for _, n in _custos_bovespa(gramatica) if n not in lidos]  # fmt: skip
    campos.append(
        Campo(
            "irrf_operacoes",
            "IRRF sobre operações",
            "resumo",
            Situacao.LIDO if resumo.irrf_base is not None else Situacao.AUSENTE,
        )
    )
    campos.append(Campo("liquido_para", "líquido para", "resumo", Situacao.LIDO))
    return campos, resumo


def _sondar_resumo_bovespa(folhas: _Folhas, gramatica: Gramatica, falha: str) -> list[Campo]:
    """O resumo não fechou no layout: cada rótulo à parte, achado ou não e com valor ao lado."""
    folha = len(folhas.linhas) - 1
    texto = folhas.ultima
    bloco = _bloco_antes(folhas.linhas[folha]) if gramatica == "xp" else 0
    campos = [_campo(folhas, "resumo", "resumo da nota", "resumo", Situacao.NAO_LIDO, falha,
                     folhas.resumo(), 0)]  # fmt: skip

    def sondar(chave: str, nome: str, obrigatorio: bool) -> Campo:
        onde = folhas.rotulo(chave, folha, colado=True)
        if onde is None:
            if not obrigatorio:
                return Campo(f"custo:{nome}" if chave != "irrf_operacoes" else chave, nome,
                             "resumo", Situacao.AUSENTE)  # fmt: skip
            return _campo(folhas, chave, nome, "resumo", Situacao.NAO_LIDO,
                          f"rótulo {rotulos.referencia(chave)!r} não encontrado", folhas.resumo(),
                          0)  # fmt: skip
        no_bloco = chave in bovespa.RESUMO_NEGOCIOS and bloco == len(bovespa.RESUMO_NEGOCIOS)
        chave_campo = chave if obrigatorio or chave == "irrf_operacoes" else f"custo:{nome}"
        if no_bloco or rotulos.valor_apos(texto, chave) is not None:
            return Campo(
                chave_campo,
                nome,
                "resumo",
                Situacao.LIDO,
                "valor no bloco antes do rótulo" if no_bloco else "valor ao lado",
            )
        return _campo(folhas, chave_campo, nome, "resumo", Situacao.NAO_LIDO,
                      "rótulo encontrado, sem valor na mesma linha", [onde])  # fmt: skip

    campos += [sondar(c, n, o) for c, n, o in RESUMO_BOVESPA]
    campos += [sondar(c, n, False) for c, n in _custos_bovespa(gramatica)]
    campos.append(sondar("irrf_operacoes", "IRRF sobre operações", False))
    liquido = bovespa.RE_LIQUIDO_B3RV if gramatica == "b3rv" else bovespa.RE_LIQUIDO
    if liquido.search(texto):
        campos.append(Campo("liquido_para", "líquido para", "resumo", Situacao.LIDO))
    else:
        onde = folhas.rotulo("liquido_para", folha, colado=True)
        detalhe = (
            "rótulo encontrado, sem a data e o valor ao lado"
            if onde
            else f"rótulo {rotulos.referencia('liquido_para')!r} não encontrado"
        )
        campos.append(_campo(folhas, "liquido_para", "líquido para", "resumo", Situacao.NAO_LIDO,
                             detalhe, [onde] if onde else folhas.resumo(),
                             VIZINHANCA if onde else 0))  # fmt: skip
    return campos


def _bloco_antes(linhas: list[str]) -> int:
    """Quantos valores soltos (um por linha) vêm logo antes de "Resumo dos negócios" (XP)."""
    alvo = rotulos.regex("resumo_negocios")
    cheias = [x for x in linhas if x.strip()]
    i = next((k for k, x in enumerate(cheias) if alvo.search(x)), None)
    if i is None:
        return 0
    n = 0
    while i - n - 1 >= 0 and bovespa.RE_SO_VALOR.match(cheias[i - n - 1]):
        n += 1
    return n


def _resumo_bmf(
    folhas: _Folhas, gramatica: Gramatica, negocios_bmf: list[NegocioBMF]
) -> tuple[list[Campo], ResumoBMF | None]:
    try:
        resumo = leitura.resumo_bmf(folhas.ultima, gramatica, negocios_bmf)
    except ExtracaoError as erro:
        folha = len(folhas.linhas) - 1
        campos = [_campo(folhas, "resumo", "resumo da nota", "resumo", Situacao.NAO_LIDO,
                         str(erro), folhas.resumo(), 0)]  # fmt: skip
        for chaves, _ in bmf.LINHAS_XP:
            onde = next((p for p in folhas.achar(rotulos.regex(*chaves, colado=True), [folha])),
                        None)  # fmt: skip
            nome = rotulos.referencia(*chaves)
            if onde:
                campos.append(Campo(f"bmf:{chaves[0]}", nome, "resumo", Situacao.LIDO,
                                    "rótulo encontrado"))  # fmt: skip
            else:
                campos.append(_campo(folhas, f"bmf:{chaves[0]}", nome, "resumo",
                                     Situacao.NAO_LIDO, "rótulo não encontrado", folhas.resumo(),
                                     0))  # fmt: skip
        return campos, None
    nomes = (("valor_negocios", "valor dos negócios"), ("taxa_operacional", "taxa operacional"),
             ("total_custos", "total de custos"), ("ajuste_posicao", "ajuste de posição"),
             ("ajuste_day_trade", "ajuste day trade"), ("liquido_para", "líquido"))  # fmt: skip
    return [Campo(c, n, "resumo", Situacao.LIDO) for c, n in nomes], resumo


# ------------------------------------------------------------------------------- conciliação
def _conciliar(
    segmento: Segmento,
    negocios: _Negocios,
    resumo_bovespa: ResumoBovespa | None,
    resumo_bmf: ResumoBMF | None,
) -> ConciliacaoError | None:
    """A conciliação da regra 4 sobre o que foi lido (número, data e conta não entram nela)."""
    comum = {"corretora": "", "conta": "0", "numero": "0", "data_pregao": date(2000, 1, 1),
             "segmento": segmento, "arquivo": "", "paginas": (1,)}  # fmt: skip
    try:
        if segmento is Segmento.BOVESPA:
            nota = NotaExtraida(**comum, negocios_bovespa=tuple(negocios.lidos),
                                resumo_bovespa=resumo_bovespa)  # fmt: skip
        else:
            nota = NotaExtraida(**comum, negocios_bmf=tuple(negocios.lidos_bmf),
                                resumo_bmf=resumo_bmf)  # fmt: skip
        conciliar(nota)
    except ConciliacaoError as erro:
        return erro
    except ValidationError:  # negócios e resumo incoerentes: aparece nos próprios campos
        return None
    return None


def _marcar_conciliacao(
    folhas: _Folhas, campos: list[Campo], erro: ConciliacaoError
) -> list[Campo]:
    chave, nome = CAMPO_CONCILIACAO.get(erro.campo, (erro.campo, erro.campo))
    detalhe = f"esperado {erro.esperado}, lido {erro.lido}"
    rotulo = chave if chave in rotulos.chaves() else None
    folha = len(folhas.linhas) - 1
    onde = folhas.rotulo(rotulo, folha, colado=True) if rotulo else None
    novo = _campo(folhas, chave, nome, "resumo", Situacao.NAO_FECHA, detalhe,
                  [onde] if onde else folhas.resumo(), VIZINHANCA if onde else 0)  # fmt: skip
    if any(c.chave == chave for c in campos):
        return [novo if c.chave == chave else c for c in campos]
    return [*campos, novo]


# ------------------------------------------------------------------------------- diagnóstico
def _segmento(folhas: _Folhas) -> Segmento:
    bmf_ = any(rotulos.regex("cv_mercadoria", colado=True).search(t) for t in folhas.textos)
    return Segmento.BMF if bmf_ else Segmento.BOVESPA


def _por_layout(folhas: _Folhas, segmento: Segmento, gramatica: Gramatica) -> list[Campo]:
    campos = _cabecalho(folhas, gramatica)
    campos.append(_conta(folhas, segmento, gramatica))
    negocios = _negocios(folhas, segmento, gramatica)
    if negocios.campo is None:
        raise ExtracaoError("diagnóstico sem o campo das linhas de negócio")
    campos.append(negocios.campo)
    if segmento is Segmento.BOVESPA:
        resumo, lido = _resumo_bovespa(folhas, gramatica)
        resumo_bmf = None
    else:
        resumo, resumo_bmf = _resumo_bmf(folhas, gramatica, negocios.lidos_bmf)
        lido = None
    campos += resumo
    if negocios.completos and (lido is not None or resumo_bmf is not None):
        erro = _conciliar(segmento, negocios, lido, resumo_bmf)
        if erro is not None:
            campos = _marcar_conciliacao(folhas, campos, erro)
    return campos


def parece_nota(textos: Iterable[str]) -> bool:
    """A página tem cara de nota de corretagem: um rótulo que só nota traz (número da nota, data
    do pregão, "Nota de corretagem") ou uma linha com cara de negócio. Um informe, um extrato ou
    outro PDF qualquer não ganha diagnóstico nem faz o COIR perguntar a corretora, mesmo trazendo
    um CNPJ ou um código."""
    for texto in textos:
        for linha in texto.splitlines():
            if (RE_ROTULO_DE_NOTA.search(linha) or RE_PARECE_NEGOCIO_BOVESPA.match(linha)
                    or bmf.RE_PARECE_NEGOCIO.search(linha)):  # fmt: skip
                return True
    return False


def _pontos(campos: Sequence[Campo]) -> tuple[int, int]:
    """Quanto um layout leu: campos lidos e, para desempatar, menos problemas."""
    lidos = sum(c.situacao is Situacao.LIDO for c in campos)
    return lidos, -sum(c.problema for c in campos)


def diagnosticar(
    textos: Sequence[str],
    gramatica: Gramatica | None = None,
    escolhido: Perfil | None = None,
    motivo: str = "",
    remontados: Sequence[str] | None = None,
) -> Diagnostico:
    """O diagnóstico das folhas de uma nota recusada. ``gramatica``: o layout que o COIR usou
    (corretora com perfil); sem ele, cada layout padrão é tentado e fica o mais próximo.
    ``escolhido``: a corretora que o usuário disse ser a da nota. ``motivo``: a recusa original,
    mostrada se nenhum campo explicar a falha. ``remontados``: as mesmas folhas pela posição das
    letras, uma tentativa a mais."""
    if not textos:
        raise ExtracaoError("diagnóstico sem nenhuma folha")
    folhas = _Folhas(textos)
    corretora = _corretora(folhas, escolhido)
    segmento = _segmento(folhas)
    if gramatica is not None:
        b3rv = segmento is Segmento.BOVESPA and layout_b3rv(folhas.primeira)
        candidatos: tuple[Gramatica, ...] = ("b3rv",) if b3rv else (gramatica,)
    elif corretora.perfil is not None and segmento in corretora.perfil.gramaticas:
        candidatos = (corretora.perfil.gramaticas[segmento],)
    else:
        candidatos = CANDIDATOS_BMF if segmento is Segmento.BMF else CANDIDATOS_BOVESPA
    tentativas = [(g, folhas, _por_layout(folhas, segmento, g)) for g in candidatos]
    vistas = _Folhas(remontados) if remontados else None
    if vistas is not None:
        tentativas.append(("posicao", vistas, _por_layout(vistas, _segmento(vistas), "posicao")))
    # se empatar, o primeiro
    layout, folhas, campos = max(tentativas, key=lambda t: _pontos(t[2]))
    if vistas is not None and not corretora.grupo.startswith(("perfil:", "codigo:")):
        pela_vista = _corretora(vistas, escolhido)  # o código da B3 pode só aparecer aqui
        # desconhecida nas duas: os campos dela apontam para as linhas do texto que ganhou
        if pela_vista.grupo != "desconhecida" or (
            corretora.grupo == "desconhecida" and folhas is vistas
        ):
            corretora = pela_vista
    cabecalho = [c for c in campos if c.grupo == "cabeçalho"]  # um campo ou três
    resto = [c for c in campos if c.grupo != "cabeçalho"]
    todos = (*corretora.campos, *cabecalho, _cpf(folhas), *resto)
    return Diagnostico(
        corretora.nome,
        corretora.grupo,
        _segmento(folhas),
        layout if _pontos(campos)[0] else "",
        todos,
        tuple((g, _pontos(c)[0], -_pontos(c)[1]) for g, _, c in tentativas),
        motivo,
    )


# --------------------------------------------------------------------------------- grupos
@dataclass(frozen=True)
class Grupo[T]:
    """Notas recusadas da mesma corretora, segmento e layout: a primeira por completo e, de cada
    outra, só os campos que mudam."""

    primeiro: Diagnostico
    itens: tuple[tuple[T, Diagnostico], ...]

    @property
    def quantas(self) -> int:
        return len(self.itens)

    def novidades(self, diagnostico: Diagnostico) -> tuple[Campo, ...]:
        """Os campos desta nota que não estão como na primeira do grupo."""
        base = {c.chave: c.situacao for c in self.primeiro.campos}
        return tuple(c for c in diagnostico.campos
                     if base.get(c.chave, Situacao.AUSENTE) is not c.situacao)  # fmt: skip

    @property
    def problemas(self) -> tuple[Campo, ...]:
        """Os problemas da primeira e os novos das outras, sem repetir campo."""
        vistos: dict[str, Campo] = {c.chave: c for c in self.primeiro.problemas}
        for _, d in self.itens[1:]:
            for c in self.novidades(d):
                if c.problema:
                    vistos.setdefault(c.chave, c)
        return tuple(vistos.values())

    @property
    def esqueleto(self) -> tuple[tuple[int, tuple[LinhaEsqueleto, ...]], ...]:
        """(nota no grupo, a partir de 1; linhas): a primeira inteira e, das outras, só as
        linhas dos problemas novos."""
        saida: list[tuple[int, tuple[LinhaEsqueleto, ...]]] = [(1, self.primeiro.esqueleto)]
        ja = {x.texto for x in self.primeiro.esqueleto}
        for n, (_, d) in enumerate(self.itens[1:], start=2):
            novas = juntar_esqueleto(c.esqueleto for c in self.novidades(d) if c.problema)
            novas = tuple(x for x in novas if x.texto not in ja)
            if novas:
                saida.append((n, novas))
                ja |= {x.texto for x in novas}
        return tuple(saida)

    def titulo(self) -> str:
        """ "BB, 14 notas: não leu data do pregão"."""
        plural = "s" if self.quantas > 1 else ""
        return f"{self.primeiro.corretora}, {self.quantas} nota{plural}: {self.primeiro.resumo()}"


def agrupar[T](itens: Iterable[tuple[T, Diagnostico]]) -> list[Grupo[T]]:
    """Os diagnósticos agrupados por corretora, segmento e layout, na ordem em que aparecem."""
    grupos: dict[tuple[str, str, str], list[tuple[T, Diagnostico]]] = {}
    for item, d in itens:
        grupos.setdefault(d.chave_grupo, []).append((item, d))
    return [Grupo(lista[0][1], tuple(lista)) for lista in grupos.values()]
