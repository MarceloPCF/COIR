"""PDF -> notas extraídas e conciliadas.

Cada página é classificada (corretora, segmento); páginas consecutivas com o mesmo número de nota e
data e folhas em sequência (1, 2, ...) formam uma nota. Os negócios vêm de todas as folhas; resumo e
conta, da última. Nota que não concilia, sem conta impressa ou repetida com conteúdo diferente não
entra: vai para `rejeitadas` com o motivo. Nada é descartado em silêncio.

Corretora sem perfil: as páginas são tentadas por cada layout padrão e vale o que mais notas fechar.
A conciliação é o portão: a nota lida entra com um aviso, e a que não fecha é recusada dizendo que
o COIR tentou e o que não deu certo. Se o usuário já disse qual é a corretora (``escolhas``, pelo
código da B3 ou pelo CNPJ), a página é lida pelo perfil dela; sem a escolha, a chave vai para
``perguntar``, para a tela e o CLI perguntarem antes de gravar.

Toda nota recusada pela leitura leva o diagnóstico campo a campo (``coir.parsing.diagnostico``).
"""

from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from coir.domain.nota import Cliente, NotaExtraida, Segmento
from coir.erros import CoirError, ExtracaoError
from coir.parsing import bmf, bovespa
from coir.parsing.cliente import cliente
from coir.parsing.conciliar import conciliar
from coir.parsing.diagnostico import Diagnostico, diagnosticar, parece_nota
from coir.parsing.paginas import (
    GRAMATICAS_PADRAO,
    TESOURO_DIRETO,
    CorretoraDesconhecida,
    Gramatica,
    Pagina,
    Perfil,
    TipoPagina,
    carregar_perfis,
    chave_corretora,
    classificar,
    escolhido,
    nome_da_chave,
    pagina_generica,
    pela_ancora,
    tesouro_direto,
)
from coir.parsing.texto_pdf import PdfError
from coir.parsing.texto_pdf import paginas as ler_paginas


@dataclass
class Rejeitada:
    arquivo: str
    paginas: tuple[int, ...]
    motivo: str
    nota: str = ""  # número da nota, quando o cabeçalho foi lido
    data: date | None = None
    erro: Exception | None = field(default=None, compare=False, repr=False)  # para a auditoria
    # o que a auditoria registra do erro, já calculado onde ele aconteceu (a leitura em outro
    # processo devolve só isto: a exceção não atravessa processos com a pilha)
    auditoria: dict[str, object] | None = field(default=None, compare=False, repr=False)
    # o que foi lido e o que não, campo a campo (sem valores de conta ou CPF)
    diagnostico: Diagnostico | None = field(default=None, compare=False, repr=False)


@dataclass(frozen=True)
class PerguntaCorretora:
    """Corretora que nenhum perfil reconhece e que o usuário ainda não disse qual é: a escolha fica
    guardada pela ``chave`` (``codigo:308`` ou ``cnpj:<dígitos>``)."""

    chave: str
    paginas: int = 1

    @property
    def impresso(self) -> str:
        """Como a nota identifica a corretora: "código 308 na B3" ou "CNPJ 00.000.000/0000-00"."""
        tipo, valor = self.chave.split(":", 1)
        if tipo == "codigo":
            return f"código {valor} na B3"
        return f"CNPJ {valor[:2]}.{valor[2:5]}.{valor[5:8]}/{valor[8:12]}-{valor[12:]}"


@dataclass
class ResultadoExtracao:
    notas: list[NotaExtraida] = field(default_factory=list)
    rejeitadas: list[Rejeitada] = field(default_factory=list)
    avisos: list[str] = field(default_factory=list)
    # cliente impresso em cada nota, pela chave (dado pessoal: fora de NotaExtraida)
    clientes: dict[tuple[object, ...], Cliente] = field(default_factory=dict)
    # corretora sem perfil e sem escolha guardada: a tela e o CLI perguntam qual é
    perguntar: dict[str, PerguntaCorretora] = field(default_factory=dict[str, PerguntaCorretora])
    # escolha guardada que leu alguma nota: chave -> arquivos (a importação marca a escolha usada)
    escolhas_usadas: dict[str, set[str]] = field(default_factory=dict[str, set[str]])

    def juntar(self, outro: "ResultadoExtracao") -> None:
        self.notas += outro.notas
        self.rejeitadas += outro.rejeitadas
        self.avisos += outro.avisos
        self.clientes.update(outro.clientes)
        for chave, arquivos in outro.escolhas_usadas.items():
            self.escolhas_usadas.setdefault(chave, set()).update(arquivos)
        for chave, p in outro.perguntar.items():
            antes = self.perguntar.get(chave)
            self.perguntar[chave] = PerguntaCorretora(chave, p.paginas + (antes.paginas if antes
                                                                          else 0))  # fmt: skip


@dataclass
class _Grupo:
    pagina: Pagina
    cabecalho: bovespa.Cabecalho
    indices: list[int]
    folhas: list[int]


def extrair_pdf(
    caminho: Path, senhas: Sequence[str] = (), escolhas: Mapping[str, str] | None = None
) -> ResultadoExtracao:
    """Notas de um PDF (``senhas``: tentadas se o PDF for protegido); ilegível vira rejeição.
    ``escolhas``: a corretora escolhida pelo usuário para cada chave (``paginas.classificar``)."""
    try:
        textos = ler_paginas(caminho, senhas)
    except PdfError as erro:
        return ResultadoExtracao(rejeitadas=[Rejeitada(caminho.name, (), str(erro), erro=erro)])
    return extrair_textos(caminho.name, textos, escolhas)


def extrair_textos(
    arquivo: str, textos: Sequence[str], escolhas: Mapping[str, str] | None = None
) -> ResultadoExtracao:
    res = ResultadoExtracao()
    ja = dict(escolhas or {})
    perfis = carregar_perfis()
    # o código costuma estar só na última folha da nota; a de Tesouro Direto fica de fora
    do_pdf = chave_corretora(t for t in textos if not tesouro_direto(t))
    usadas: dict[str, str] = {}  # chave -> corretora escolhida que leu alguma folha

    def classifica(texto: str) -> Pagina:
        if pela_ancora(texto, perfis) is None and (achado := escolhido(texto, perfis, ja, do_pdf)):
            usadas[achado[0]] = achado[1].corretora
        return classificar(texto, perfis, ja, do_pdf)

    desconhecidas = _ler(arquivo, textos, range(len(textos)), classifica, res)
    lidas = {n.corretora for n in res.notas}  # a escolha só conta se uma nota dela fechou
    res.escolhas_usadas = {c: {arquivo} for c, nome in usadas.items() if nome in lidas}
    if desconhecidas:
        _pelo_layout_padrao(arquivo, textos, desconhecidas, res, ja, do_pdf)
    return res


def _diagnosticar(
    res: ResultadoExtracao,
    arquivo: str,
    textos: Sequence[str],
    indices: Sequence[int],
    gramatica: Gramatica | None = None,
    escolhido: Perfil | None = None,
    motivo: str = "",
) -> Diagnostico | None:
    """O diagnóstico é só um auxílio sobre texto qualquer: página sem cara de nota (um informe,
    um extrato) fica sem ele, e a recusa vale como está, sem esqueleto para o suporte. Se ele
    falhar, a recusa também continua valendo, e o aviso diz que ele falhou (só o tipo do erro: a
    mensagem poderia trazer texto da nota)."""
    if not parece_nota(textos[k] for k in indices):
        return None
    try:
        return diagnosticar([textos[k] for k in indices], gramatica, escolhido, motivo)
    except (CoirError, ValueError, ArithmeticError, LookupError) as erro:
        paginas = ", ".join(str(k + 1) for k in indices)
        res.avisos.append(f"{arquivo}, página(s) {paginas}: o diagnóstico da nota recusada "
                          f"falhou ({type(erro).__name__}); a recusa continua valendo")  # fmt: skip
        return None


def _generica(gramatica: Gramatica, nome: str) -> Callable[[str], Pagina]:
    return lambda texto: pagina_generica(texto, gramatica, nome)


def _pelo_layout_padrao(
    arquivo: str,
    textos: Sequence[str],
    desconhecidas: dict[int, CorretoraDesconhecida],
    res: ResultadoExtracao,
    escolhas: Mapping[str, str],
    do_pdf: str | None,
) -> None:
    """Corretora sem perfil: tenta cada layout padrão e fica com o que mais notas fechar. Página
    em que nenhum layout achou uma nota mantém a recusa original: pode nem ser nota. Toda recusa
    de página com cara de nota leva o diagnóstico com o layout mais próximo.

    A corretora sai só das páginas com cara de nota (``parece_nota``), e só elas fazem a tela
    perguntar qual é: o CNPJ de um informe no mesmo PDF não vira pergunta nem outra corretora."""
    de_nota = [textos[i] for i in desconhecidas if parece_nota([textos[i]])]
    chave = chave_corretora(de_nota) if de_nota else None
    if chave is not None and chave not in escolhas and do_pdf not in escolhas:
        res.perguntar[chave] = PerguntaCorretora(chave, len(de_nota))
    nome = nome_da_chave(chave) if chave is not None else None
    if nome is None:  # sem identificar a corretora, a conta poderia ser de outra
        res.rejeitadas += [
            Rejeitada(arquivo, (i + 1,), str(erro), erro=erro,
                      diagnostico=_diagnosticar(res, arquivo, textos, [i], motivo=str(erro)))
            for i, erro in desconhecidas.items()
        ]  # fmt: skip
        return
    tentativas: list[ResultadoExtracao] = []
    for gramatica in GRAMATICAS_PADRAO:
        tentativa = ResultadoExtracao()
        _ler(arquivo, textos, list(desconhecidas), _generica(gramatica, nome), tentativa,
             diagnosticar_recusas=False)  # fmt: skip
        tentativas.append(tentativa)
    melhor = max(tentativas, key=lambda t: (len(t.notas), sum(bool(r.nota) for r in t.rejeitadas)))
    for r in melhor.rejeitadas:
        original = desconhecidas[r.paginas[0] - 1]
        if r.nota:
            r.motivo = (
                f"{original}. O COIR tentou ler pelo layout padrão e não conseguiu tudo certo "
                f"({r.motivo}): nada desta nota foi gravado"
            )
        else:
            r.motivo, r.erro = str(original), original
        r.diagnostico = _diagnosticar(res, arquivo, textos, [p - 1 for p in r.paginas],
                                      motivo=r.motivo)  # fmt: skip
    if melhor.notas:
        melhor.avisos.append(
            f"{arquivo}: corretora sem perfil no COIR ({nome}), lida pelo layout padrão. Os "
            f"totais de {len(melhor.notas)} nota(s) conferem, mas confira as operações; se algo "
            "estiver errado, mande a nota pela tela Suporte"
        )
    res.juntar(melhor)


def _ler(
    arquivo: str,
    textos: Sequence[str],
    indices: Sequence[int],
    classifica: Callable[[str], Pagina],
    res: ResultadoExtracao,
    diagnosticar_recusas: bool = True,
) -> dict[int, CorretoraDesconhecida]:
    """Lê as páginas `indices`; devolve as de corretora desconhecida, com o erro. Cada recusa
    leva o diagnóstico (``diagnosticar_recusas``: as tentativas dos layouts padrão deixam para
    depois, quando se sabe qual delas vale)."""
    desconhecidas: dict[int, CorretoraDesconhecida] = {}
    grupos: list[_Grupo] = []

    def diagnostico(
        indices_: Sequence[int], motivo: str, pagina: Pagina | None = None
    ) -> Diagnostico | None:
        if not diagnosticar_recusas:
            return None
        return _diagnosticar(res, arquivo, textos, indices_, pagina.gramatica if pagina else None,
                             _perfil_real(pagina.perfil) if pagina else None, motivo)  # fmt: skip

    for i in indices:
        texto = textos[i]
        pagina: Pagina | None = None
        if tesouro_direto(texto):  # não se aplica: nem recusa, nem diagnóstico
            res.avisos.append(f"{arquivo} p. {i + 1}: {TESOURO_DIRETO}")
            continue
        try:
            pagina = classifica(texto)
            if pagina.tipo is TipoPagina.OPCAO_FLEXIVEL:
                res.avisos.append(
                    f"{arquivo} p. {i + 1}: opção flexível (fora do escopo; lançar à mão)"
                )
                continue
            cab = bovespa.cabecalho(texto, pagina.gramatica)
        except CorretoraDesconhecida as erro:
            desconhecidas[i] = erro
            continue
        except ExtracaoError as erro:
            res.rejeitadas.append(
                Rejeitada(
                    arquivo,
                    (i + 1,),
                    str(erro),
                    erro=erro,
                    diagnostico=diagnostico([i], str(erro), pagina),
                )
            )
            continue
        anterior = grupos[-1] if grupos else None
        if (
            anterior
            and anterior.indices[-1] == i - 1
            and anterior.pagina.perfil == pagina.perfil
            and anterior.pagina.segmento is pagina.segmento
            and (anterior.cabecalho.numero, anterior.cabecalho.data_pregao)
            == (cab.numero, cab.data_pregao)
            and cab.folha == anterior.folhas[-1] + 1
        ):
            anterior.indices.append(i)
            anterior.folhas.append(cab.folha)
        else:
            grupos.append(_Grupo(pagina, cab, [i], [cab.folha]))
    for g in grupos:
        rejeitada = Rejeitada(arquivo, tuple(i + 1 for i in g.indices), "", g.cabecalho.numero,
                              g.cabecalho.data_pregao)  # fmt: skip
        try:
            if g.folhas[0] != 1:
                raise ExtracaoError(f"folhas fora de sequência: {g.folhas}")
            nota = conciliar(_montar(arquivo, g, [textos[i] for i in g.indices]))
            res.notas.append(nota)
            res.avisos += nota.avisos
            impresso = cliente(textos[g.indices[-1]])  # da última folha, como a conta
            if impresso is not None:
                res.clientes[nota.chave] = impresso
        except ExtracaoError as erro:
            rejeitada.motivo, rejeitada.erro = f"nota {g.cabecalho.numero}: {erro}", erro
            rejeitada.diagnostico = diagnostico(g.indices, rejeitada.motivo, g.pagina)
            res.rejeitadas.append(rejeitada)
    return desconhecidas


def _perfil_real(perfil: Perfil) -> Perfil | None:
    """O perfil de uma corretora conhecida; None para o montado na hora (layout padrão)."""
    return perfil if perfil.ancoras or perfil.codigos else None


def _montar(arquivo: str, g: _Grupo, textos: list[str]) -> NotaExtraida:
    ultima = textos[-1]
    comum = {
        "corretora": g.pagina.perfil.corretora,
        "numero": g.cabecalho.numero,
        "data_pregao": g.cabecalho.data_pregao,
        "segmento": g.pagina.segmento,
        "arquivo": arquivo,
        "paginas": tuple(i + 1 for i in g.indices),
    }
    if g.pagina.segmento is Segmento.BOVESPA:
        variante = g.pagina.gramatica
        negocios = [n for t in textos for n in bovespa.negocios(t, variante)]
        if not negocios:
            raise ExtracaoError("nenhuma linha de negócio Bovespa")
        return NotaExtraida(
            **comum,
            conta=bovespa.conta(ultima, variante),
            negocios_bovespa=tuple(negocios),
            resumo_bovespa=bovespa.resumo(ultima, variante),
        )
    variante_bmf = "btg" if g.pagina.gramatica == "btg" else "xp"
    negocios_bmf = [n for t in textos for n in bmf.negocios(t)]
    return NotaExtraida(
        **comum,
        conta=bmf.conta(ultima, variante_bmf),
        negocios_bmf=tuple(negocios_bmf),
        resumo_bmf=bmf.resumo(ultima, variante_bmf, negocios_bmf),
    )


def extrair_pasta(pasta: Path, sufixo: str = ".pdf") -> ResultadoExtracao:
    """Todos os PDFs de nota da pasta, em ordem; outros arquivos e subpastas geram aviso.
    ``sufixo=".txt"``: os textos de nota (base anonimizada de desenvolvimento)."""
    if not pasta.is_dir():
        raise ExtracaoError(f"pasta de notas não encontrada: {pasta}")
    total = ResultadoExtracao()
    try:
        conteudo = sorted(pasta.iterdir())
    except OSError as erro:  # sem permissão de leitura
        raise ExtracaoError(
            f"não foi possível ler a pasta {pasta}: {erro.strerror or erro}"
        ) from erro
    for caminho in conteudo:
        if not (caminho.is_file() and caminho.suffix.lower() == sufixo):
            total.avisos.append(f"ignorado (não é PDF de nota): {caminho.name}")
            continue
        total.juntar(extrair_pdf(caminho))
    return sem_duplicadas(total)


def sem_duplicadas(res: ResultadoExtracao) -> ResultadoExtracao:
    """Mesma nota (chave) em dois lugares: idêntica fica uma (aviso); diferente, saem as duas."""
    por_chave: dict[tuple[object, ...], list[NotaExtraida]] = {}
    for n in res.notas:
        por_chave.setdefault(n.chave, []).append(n)
    notas: list[NotaExtraida] = []
    for repetidas in por_chave.values():
        primeira = repetidas[0]
        conteudo = {
            (n.negocios_bovespa, n.negocios_bmf, n.resumo_bovespa, n.resumo_bmf) for n in repetidas
        }
        if len(repetidas) == 1:
            notas.append(primeira)
        elif len(conteudo) == 1:
            notas.append(primeira)
            onde = ", ".join(f"{n.arquivo} p. {list(n.paginas)}" for n in repetidas)
            res.avisos.append(f"nota {primeira.numero} repetida (idêntica): {onde}; usada uma")
        else:
            for n in repetidas:
                res.rejeitadas.append(
                    Rejeitada(n.arquivo, n.paginas, f"nota {n.numero}: repetida com conteúdo "
                              "diferente em outro arquivo/página", n.numero, n.data_pregao)
                )  # fmt: skip
    res.notas = notas
    return res
