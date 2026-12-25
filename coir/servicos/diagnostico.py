"""Notas que o COIR não leu: os grupos da tela Importar e o esqueleto para o suporte.

As recusas da leitura chegam com o diagnóstico campo a campo (``coir.parsing.diagnostico``). Aqui
elas viram grupos (corretora, segmento e layout) e, quando o usuário pede, o esqueleto do grupo:
um arquivo de texto pequeno com só as linhas dos campos com problema e a vizinhança delas, em que
todo dígito é 9 e toda palavra fora do vocabulário das notas é x (``coir.parsing.esqueleto``).

O esqueleto não passa pelo anonimizador da nota inteira (``coir.parsing.anonimizar``), que procura
os dados pessoais para trocá-los. Aqui nada é procurado: só fica o que está na lista permitida. Por
cima disso, as palavras que o titular cadastrou (nome, endereço, assessor...) viram x mesmo que
sejam palavras do formulário, e a conferência final recusa o arquivo se sobrar alguma, ou um
dígito que não seja 9.

O envio segue o da tela Suporte: o COIR mostra o arquivo inteiro, grava na pasta de dados quando o
usuário confirma e abre a mensagem endereçada; ele anexa e envia. Nada sai sozinho.
"""

import logging
from collections.abc import Iterable, Sequence
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from urllib.parse import quote

from sqlalchemy.exc import SQLAlchemyError

from coir import auditoria
from coir.erros import AnonimizacaoError, CoirError
from coir.parsing.anonimizar import DadosPessoais
from coir.parsing.diagnostico import Campo, Diagnostico, Grupo, LinhaEsqueleto, Situacao, agrupar
from coir.parsing.esqueleto import MASCARA_PALAVRA, RE_PALAVRA, normal, palavras_mantidas
from coir.parsing.extrair import Rejeitada
from coir.servicos.suporte import EMAIL_SUPORTE, PASTA_SUPORTE, carregar_dados, do_banco

log = logging.getLogger(__name__)

GrupoRecusa = Grupo[Rejeitada]
NOMES_SEGMENTO = {"bovespa": "Bovespa", "bmf": "BM&F"}
NOMES_LAYOUT = {"xp": "XP", "btg": "BTG", "agora": "Ágora", "b3rv": "B3 RV (Clear)", "bb": "BB",
                "inter": "Inter", "posicao": "pela posição na página", "": "nenhum"}  # fmt: skip
MINIMO_PALAVRA_PESSOAL = 2  # "LI" pode ser sobrenome
CONECTIVOS = frozenset({"de", "da", "do", "das", "dos", "e"})  # "Maria da Silva": não identificam


def grupos(rejeitadas: Iterable[Rejeitada]) -> list[GrupoRecusa]:
    """As recusas com diagnóstico, agrupadas por corretora, segmento e layout."""
    return agrupar((r, r.diagnostico) for r in rejeitadas if r.diagnostico is not None)


def sem_diagnostico(rejeitadas: Iterable[Rejeitada]) -> list[Rejeitada]:
    """As recusas que não são de leitura (ativo sem cadastro, PDF ilegível, repetida...)."""
    return [r for r in rejeitadas if r.diagnostico is None]


def corretora_publica(d: Diagnostico) -> str:
    """Como o esqueleto identifica a corretora: o nome do perfil ou o código da B3 (dados
    públicos da corretora). O CNPJ fica de fora: o de um cliente pessoa jurídica sai no mesmo
    formato."""
    tipo, _, valor = d.grupo_corretora.partition(":")
    if tipo == "perfil":
        return valor
    if tipo == "codigo":
        return f"código {valor} na B3"
    return "não identificada"


# ------------------------------------------------------------------------------- o esqueleto
@dataclass(frozen=True)
class Pessoais:
    """As palavras dos titulares a ocultar e, quando não deu para conferir todas, o aviso."""

    palavras: frozenset[str] = frozenset()
    aviso: str = ""


def palavras_pessoais(dados: Path, banco: Path) -> Pessoais:
    """As palavras dos dados de cada titular (nome, endereço, assessor...), sem acento e sem caixa:
    as do banco e as informadas na tela Suporte, lidas cada uma por si. A que não abrir, ou nenhum
    titular cadastrado, vira um aviso para o usuário conferir o arquivo com mais atenção."""
    fontes: list[DadosPessoais] = []
    falhas: list[str] = []
    try:
        fontes += do_banco(banco)
    except (CoirError, SQLAlchemyError):
        log.warning("esqueleto sem o cadastro dos titulares: banco inacessível")
        falhas.append("o cadastro dos titulares não abriu")
    try:
        fontes += carregar_dados(dados)
    except CoirError:
        log.warning("esqueleto sem os dados informados na tela Suporte: arquivo ilegível")
        falhas.append("os dados informados na tela Suporte não abriram")
    textos = [v for d in fontes for v in (d.nome, *d.valores()) if v]
    palavras = frozenset(
        n
        for t in textos
        for p in RE_PALAVRA.findall(t)
        if len(n := normal(p)) >= MINIMO_PALAVRA_PESSOAL and n not in CONECTIVOS
    )
    if not falhas and not palavras:
        falhas.append("não há titular cadastrado")
    aviso = ""
    if falhas:
        aviso = (f"Os seus dados não puderam ser conferidos no arquivo ({'; '.join(falhas)}). "
                 "Só a lista de palavras das notas protegeu o arquivo: confira com atenção se "
                 "nada seu aparece antes de gravar.")  # fmt: skip
    return Pessoais(palavras, aviso)


def _ocultar(texto: str, pessoais: frozenset[str]) -> str:
    """A palavra do formulário que é também palavra de um titular vira x."""
    return RE_PALAVRA.sub(
        lambda m: MASCARA_PALAVRA if normal(m.group(0)) in pessoais else m.group(0), texto
    )


def _linhas(linhas: Sequence[LinhaEsqueleto], pessoais: frozenset[str]) -> list[str]:
    return [f"  folha {x.folha}, linha {x.linha:>3} | {_ocultar(x.texto, pessoais)}"
            for x in linhas]  # fmt: skip


def _motivo(problemas: Sequence[Campo]) -> str:
    """O motivo da recusa por categoria: o texto da recusa pode trazer valores da nota."""
    if any(c.situacao is Situacao.NAO_FECHA for c in problemas):
        return "os valores lidos não fecham entre si"
    if problemas:
        return "campo não encontrado ou fora do padrão"
    return "todos os campos lidos, mas a nota não passou nas conferências (datas, folhas, totais)"


def _campo(c: Campo) -> str:
    return f"- {c.nome}: {c.situacao.value}"


@dataclass(frozen=True)
class Esqueleto:
    texto: str  # o arquivo inteiro, como vai sair
    linhas: int  # linhas da nota no arquivo
    campos: tuple[str, ...]  # chaves dos campos com problema (para a auditoria)


def montar(grupo: GrupoRecusa, versao: str, pessoais: frozenset[str] = frozenset()) -> Esqueleto:
    """O arquivo do esqueleto do grupo, para mostrar ao usuário antes de gravar. Só entram textos
    fixos do COIR (nomes e situação dos campos) e as linhas já em esqueleto: nem o motivo da
    recusa, nem valores, nem o nome do arquivo."""
    d = grupo.primeiro
    problemas = grupo.problemas
    paginas = ", ".join(map(str, grupo.itens[0][0].paginas))
    cabecalho = [
        f"COIR {versao} - esqueleto das linhas de uma nota que o COIR não leu",
        "Cada dígito virou 9 e cada palavra fora do vocabulário das notas virou x.",
        "",
        f"Corretora: {corretora_publica(d)}",
        f"Segmento: {NOMES_SEGMENTO.get(d.segmento.value, d.segmento.value)}",
        f"Layout mais próximo: {NOMES_LAYOUT.get(d.layout, d.layout)}",
        f"Notas no grupo: {grupo.quantas}",
        f"Página(s) da nota 1 no PDF: {paginas}",
        f"Motivo da recusa da nota 1: {_motivo(d.problemas)}",
        "",
        "Layouts tentados na nota 1 (campos lidos, campos com problema):",
        *(f"- {NOMES_LAYOUT.get(g, g)}: {lidos}, {ruins}" for g, lidos, ruins in d.tentativas),
        "",
        "Campos com problema:",
        *(_campo(c) for c in problemas),
        *(["- nenhum campo: todos foram lidos"] if not problemas else []),
    ]
    corpo: list[str] = []
    total = 0
    for n, linhas in grupo.esqueleto:
        if not linhas:
            continue
        corpo += ["", f"Nota {n}" + (" (completa)" if n == 1 else " (só o que muda)")]
        corpo += _linhas(linhas, pessoais)
        total += len(linhas)
    texto = "\n".join([*cabecalho, *corpo]) + "\n"
    _conferir("\n".join(corpo), pessoais)
    chaves = sorted({c.chave.split(":", 1)[0] for c in problemas})
    return Esqueleto(texto, total, tuple(chaves))


def _conferir(corpo: str, pessoais: frozenset[str]) -> None:
    """A conferência final das linhas da nota: nenhum dígito que não seja 9 (o "folha N, linha
    N" da numeração fica fora) e nenhuma palavra de um titular."""
    so_nota = "\n".join(x.split("|", 1)[1] for x in corpo.splitlines() if "|" in x)
    if any(c.isnumeric() and c != "9" for c in so_nota):  # "²", "½" e outros sistemas também
        raise AnonimizacaoError("esqueleto não gravado: sobrou um dígito da nota")
    if palavras_mantidas(so_nota) & pessoais:
        raise AnonimizacaoError("esqueleto não gravado: sobrou uma palavra dos seus dados")


def gravar(dados: Path, esqueleto: Esqueleto, grupo: GrupoRecusa, agora: datetime) -> Path:
    """Grava o esqueleto já mostrado ao usuário em ``<dados>/suporte`` e registra na auditoria."""
    pasta = dados / PASTA_SUPORTE
    pasta.mkdir(parents=True, exist_ok=True)
    arquivo = pasta / f"esqueleto-nota-{agora:%Y%m%d-%H%M%S}.txt"
    try:
        with arquivo.open("x", encoding="utf-8", newline="\n") as saida:  # nunca sobrescreve
            saida.write(esqueleto.texto)
    except FileExistsError as erro:
        raise AnonimizacaoError(
            "já existe um esqueleto gravado neste segundo; tente de novo"
        ) from erro
    tipo = grupo.primeiro.grupo_corretora.partition(":")[0]
    auditoria.evento(
        "suporte.esqueleto", segmento=grupo.primeiro.segmento.value, total=grupo.quantas,
        linhas=esqueleto.linhas, campos=list(esqueleto.campos),
        corretora=grupo.primeiro.corretora if tipo == "perfil" else "desconhecida",
    )  # fmt: skip
    log.info("esqueleto gravado: %d linha(s) de %d nota(s)", esqueleto.linhas, grupo.quantas)
    return arquivo


def endereco_email(arquivo: Path, versao: str) -> str:
    """Mensagem para o suporte já endereçada; leva só a versão e o nome do arquivo."""
    assunto = f"COIR {versao} - nota que o COIR não lê"
    corpo = (
        f"Versão do COIR: {versao}\n"
        "Corretora:\n"
        "Ano das notas:\n\n"
        f"(anexe o arquivo {arquivo.name})\n"
    )
    return f"mailto:{EMAIL_SUPORTE}?subject={quote(assunto)}&body={quote(corpo)}"


# ------------------------------------------------------------------------------- para a tela
def detalhe(c: Campo) -> str:
    """A linha de um campo na tela: nome, situação e o detalhe (nunca o valor de conta ou CPF)."""
    return f"{c.nome}: {c.situacao.value}" + (f" ({c.detalhe})" if c.detalhe else "")


def campos_visiveis(d: Diagnostico) -> list[Campo]:
    """Os campos a mostrar: tudo menos os custos que a nota não imprime."""
    return [c for c in d.campos if c.situacao is not Situacao.AUSENTE]
