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

Nota que a ordem do texto não deixou ler, de corretora sem perfil ou com layout novo, é tentada de
novo pela posição dos campos na página (``coir.parsing.visual`` e ``coir.parsing.posicao``), com a
mesma conciliação e um aviso.

Toda nota recusada pela leitura leva o diagnóstico campo a campo (``coir.parsing.diagnostico``).
"""

from collections.abc import Callable, Iterable, Mapping, Sequence
from dataclasses import dataclass, field, replace
from datetime import date
from pathlib import Path

from coir.domain.formato import quantos
from coir.domain.nota import Cliente, NotaExtraida, Segmento
from coir.erros import CoirError, ConciliacaoError, ExtracaoError, NotaNaoConferidaError
from coir.parsing import bmf, bovespa, leitura, posicao, visual
from coir.parsing.cliente import cliente
from coir.parsing.conciliar import conciliar
from coir.parsing.diagnostico import Diagnostico, diagnosticar, parece_nota
from coir.parsing.numeros import compactar
from coir.parsing.paginas import (
    GRAMATICAS_PADRAO,
    OUTRA,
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
    perfil_da_pagina,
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


# as páginas (índices a partir de 0) com o texto remontado pela posição das letras
Remontar = Callable[[Sequence[int]], Mapping[int, str]]


def _sem_posicao(_: Sequence[int]) -> Mapping[int, str]:
    """Só há o texto (uma nota em .txt): nada para remontar."""
    return {}


def extrair_pdf(
    caminho: Path, senhas: Sequence[str] = (), escolhas: Mapping[str, str] | None = None
) -> ResultadoExtracao:
    """Notas de um PDF (``senhas``: tentadas se o PDF for protegido); ilegível vira rejeição.
    ``escolhas``: a corretora escolhida pelo usuário para cada chave (``paginas.classificar``)."""
    try:
        textos = ler_paginas(caminho, senhas)
    except PdfError as erro:
        return ResultadoExtracao(rejeitadas=[Rejeitada(caminho.name, (), str(erro), erro=erro)])

    prontas: dict[int, str] = {}

    def remontar(indices: Sequence[int]) -> Mapping[int, str]:
        faltam = [i for i in indices if i not in prontas]
        if faltam:
            try:
                lidas = visual.paginas(caminho, faltam, senhas)
            except PdfError:  # o texto abriu e a posição não: a recusa original fica
                lidas = {}
            prontas.update({i: lidas.get(i, "") for i in faltam})
        return {i: prontas[i] for i in indices if prontas[i]}

    return extrair_textos(caminho.name, textos, escolhas, remontar)


def extrair_textos(
    arquivo: str,
    textos: Sequence[str],
    escolhas: Mapping[str, str] | None = None,
    remontar: Remontar = _sem_posicao,
) -> ResultadoExtracao:
    """Notas dos textos das páginas. ``remontar``: as páginas pela posição das letras, pedidas só
    para as que a ordem do texto não deixou ler."""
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
    if res.rejeitadas:
        _layout_novo(arquivo, textos, res, lambda t: perfil_da_pagina(t, perfis, ja, do_pdf),
                     remontar)  # fmt: skip
    lidas = {n.corretora for n in res.notas}  # a escolha só conta se uma nota dela fechou
    res.escolhas_usadas = {c: {arquivo} for c, nome in usadas.items() if nome in lidas}
    if desconhecidas:
        _pelo_layout_padrao(arquivo, textos, desconhecidas, res, ja, do_pdf, remontar)
    return res


def _diagnosticar(
    res: ResultadoExtracao,
    arquivo: str,
    textos: Sequence[str],
    indices: Sequence[int],
    gramatica: Gramatica | None = None,
    escolhido: Perfil | None = None,
    motivo: str = "",
    remontados: Mapping[int, str] | None = None,
) -> Diagnostico | None:
    """O diagnóstico é só um auxílio sobre texto qualquer: página sem cara de nota (um informe,
    um extrato) fica sem ele, e a recusa vale como está, sem esqueleto para o suporte. Se ele
    falhar, a recusa também continua valendo, e o aviso diz que ele falhou (só o tipo do erro: a
    mensagem poderia trazer texto da nota)."""
    vistas = [remontados[k] for k in indices if k in remontados] if remontados else []
    if not parece_nota([*(textos[k] for k in indices), *vistas]):
        return None
    try:
        return diagnosticar([textos[k] for k in indices], gramatica, escolhido, motivo,
                            vistas if len(vistas) == len(indices) else None)  # fmt: skip
    except (CoirError, ValueError, ArithmeticError, LookupError) as erro:
        paginas = ", ".join(str(k + 1) for k in indices)
        rotulo = "página" if len(indices) == 1 else "páginas"
        res.avisos.append(f"{arquivo}, {rotulo} {paginas}: o diagnóstico da nota recusada "
                          f"falhou ({type(erro).__name__}); a recusa continua valendo")  # fmt: skip
        return None


def _pode_ter_nota(texto: str) -> bool:
    """A página fala em pregão ou traz o título da nota: remontar custa bem mais do que ler o
    texto, e um extrato ou informe de centenas de páginas não precisa disso."""
    compacto = compactar(texto)
    return any(x in compacto for x in ("pregao", "notadecorretagem", "notadenegociacao"))


def _generica(gramatica: Gramatica, nome: str) -> Callable[[str], Pagina]:
    return lambda texto: pagina_generica(texto, gramatica, nome)


def _pela_posicao(
    arquivo: str,
    textos: Sequence[str],
    remontados: Mapping[int, str],
    nomes: Mapping[int, str],
    res: ResultadoExtracao,
) -> list[NotaExtraida]:
    """Tenta de novo, pela posição na página, as recusas de ``res`` nas páginas de ``nomes``
    (página -> corretora). A nota lida entra em ``res`` no lugar da recusa; a que não fechar
    continua recusada, pelo motivo da leitura que foi mais longe."""
    alvo = [i for i in sorted({p - 1 for r in res.rejeitadas for p in r.paginas})
            if i in nomes and i in remontados]  # fmt: skip
    vistos = [remontados.get(i, t) for i, t in enumerate(textos)]
    tentativa = ResultadoExtracao()
    for nome in dict.fromkeys(nomes[i] for i in alvo):
        _ler(arquivo, vistos, [i for i in alvo if nomes[i] == nome], _generica("posicao", nome),
             tentativa, diagnosticar_recusas=False)  # fmt: skip
    # a recusa que chegou ao número da nota diz mais do que a que parou no cabeçalho
    sem_numero = {p for r in res.rejeitadas if not r.nota for p in r.paginas}
    melhores = [r for r in tentativa.rejeitadas if r.nota and sem_numero.issuperset(r.paginas)]
    resolvidas = {p for x in (*tentativa.notas, *melhores) for p in x.paginas}
    if not resolvidas:
        return []
    restam = [replace(r, paginas=tuple(p for p in r.paginas if p not in resolvidas))
              if resolvidas.intersection(r.paginas) else r for r in res.rejeitadas]  # fmt: skip
    res.rejeitadas = sorted([*(r for r in restam if r.paginas), *melhores], key=lambda r: r.paginas)
    res.notas = sorted([*res.notas, *tentativa.notas], key=lambda n: n.paginas)
    res.clientes.update(tentativa.clientes)
    for n in tentativa.notas:
        res.avisos += n.avisos
    return tentativa.notas


def _layout_novo(
    arquivo: str,
    textos: Sequence[str],
    res: ResultadoExtracao,
    perfil_de: Callable[[str], Perfil],
    remontar: Remontar,
) -> None:
    """Corretora conhecida com um layout que o perfil dela não lê (a nota mudou, ou o segmento
    ainda não tem gramática): segunda tentativa pela posição, com aviso. A nota que o perfil leu
    inteira e não fechou na conciliação, ou que ele recusa de propósito, continua recusada."""
    novas = [r for r in res.rejeitadas
             if not isinstance(r.erro, ConciliacaoError | NotaNaoConferidaError)]  # fmt: skip
    indices = sorted({p - 1 for r in novas for p in r.paginas if _pode_ter_nota(textos[p - 1])})
    remontados = remontar(indices)
    if not remontados:
        return
    nomes = {i: perfil_de(textos[i]).corretora for i in indices}
    antes = {p: r.motivo for r in novas for p in r.paginas}
    lidas = _pela_posicao(arquivo, textos, remontados, nomes, res)
    for nome in dict.fromkeys(n.corretora for n in lidas):
        quantas = sum(n.corretora == nome for n in lidas)
        res.avisos.append(
            f"{arquivo}: {quantos(quantas, 'nota', 'notas')} da {nome} num layout que o COIR ainda "
            f"não conhece, {'lida' if quantas == 1 else 'lidas'} pela posição dos campos na "
            "página. Os totais conferem, mas confira as operações; se algo estiver "
            "errado, mande a nota pela tela Suporte"
        )
    for r in res.rejeitadas:
        folhas = [p - 1 for p in r.paginas]
        if not set(folhas) <= remontados.keys():
            continue
        original = antes[r.paginas[0]]
        if r.motivo != original:
            r.motivo = f"{original}. Tentada também pela posição na página: {r.motivo}"
        perfil = perfil_de(textos[folhas[0]])
        r.diagnostico = _diagnosticar(res, arquivo, textos, folhas, None, perfil, r.motivo,
                                      remontados)  # fmt: skip


def _melhor_layout(
    arquivo: str, textos: Sequence[str], indices: Sequence[int], nome: str
) -> ResultadoExtracao:
    """O layout padrão que mais notas fechou."""
    tentativas: list[ResultadoExtracao] = []
    for gramatica in GRAMATICAS_PADRAO:
        tentativa = ResultadoExtracao()
        _ler(arquivo, textos, indices, _generica(gramatica, nome), tentativa,
             diagnosticar_recusas=False)  # fmt: skip
        tentativas.append(tentativa)
    return max(tentativas, key=lambda t: (len(t.notas), sum(bool(r.nota) for r in t.rejeitadas)))


def _chave(textos: Iterable[str]) -> tuple[str | None, int]:
    """A chave da corretora e de quantas páginas com cara de nota ela saiu."""
    de_nota = [t for t in textos if parece_nota([t])]
    return (chave_corretora(de_nota) if de_nota else None), len(de_nota)


def _pelo_layout_padrao(
    arquivo: str,
    textos: Sequence[str],
    desconhecidas: dict[int, CorretoraDesconhecida],
    res: ResultadoExtracao,
    escolhas: Mapping[str, str],
    do_pdf: str | None,
    remontar: Remontar,
) -> None:
    """Corretora sem perfil: tenta cada layout padrão e fica com o que mais notas fechar; o que
    sobrar é tentado pela posição na página. Página em que nenhuma leitura achou uma nota mantém a
    recusa original: pode nem ser nota. Toda recusa de página com cara de nota leva o diagnóstico
    com o layout mais próximo.

    A corretora sai só das páginas com cara de nota (``parece_nota``), e só elas fazem a tela
    perguntar qual é: o CNPJ de um informe no mesmo PDF não vira pergunta nem outra corretora.
    Se nenhum layout padrão ler, o código da B3 vale o da página remontada: na ordem do texto ele
    pode vir separado da conta, e a mesma nota sairia ora pelo código, ora pelo CNPJ."""
    indices = list(desconhecidas)
    candidatas = [i for i in indices if _pode_ter_nota(textos[i])]
    chave, de_nota = _chave(textos[i] for i in indices)
    nome = nome_da_chave(chave) if chave is not None else None
    melhor = _melhor_layout(arquivo, textos, indices, nome) if nome is not None else None
    remontados: Mapping[int, str] = {}
    if chave not in escolhas and (melhor is None or not melhor.notas):
        remontados = remontar(candidatas)
        vista, vistas = _chave(remontados.values())
        if vista is not None and (chave is None or vista.startswith("codigo:")):
            chave, de_nota = vista, vistas
            nome = nome_da_chave(vista)
            if (dita := escolhas.get(vista)) is not None and dita != OUTRA:
                nome = dita  # a chave da escolha só apareceu na página remontada
            melhor = _melhor_layout(arquivo, textos, indices, nome) if melhor is None else melhor
    if chave is None or nome is None or melhor is None:
        # sem identificar a corretora, a conta poderia ser de outra
        res.rejeitadas += [
            Rejeitada(arquivo, (i + 1,), str(erro), erro=erro,
                      diagnostico=_diagnosticar(res, arquivo, textos, [i], motivo=str(erro),
                                                remontados=remontados))
            for i, erro in desconhecidas.items()
        ]  # fmt: skip
        return
    if melhor.rejeitadas:
        recusadas = {p - 1 for r in melhor.rejeitadas for p in r.paginas}
        remontados = remontar([i for i in candidatas if i in recusadas])
        _pela_posicao(arquivo, textos, remontados, dict.fromkeys(indices, nome), melhor)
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
                                      motivo=r.motivo, remontados=remontados)  # fmt: skip
    if chave not in escolhas and do_pdf not in escolhas:
        # a página lida pela posição pode não ter cara de nota na ordem do texto
        lidas = sum(len(n.paginas) for n in melhor.notas)
        res.perguntar[chave] = PerguntaCorretora(chave, max(de_nota, lidas))
    if melhor.notas:
        if nome == escolhas.get(chave):
            melhor.escolhas_usadas = {chave: {arquivo}}
        melhor.avisos.append(
            f"{arquivo}: corretora sem perfil no COIR ({nome}), lida pelo layout padrão. Os "
            f"totais conferem ({quantos(len(melhor.notas), 'nota', 'notas')}), mas confira as "
            "operações; se algo estiver errado, mande a nota pela tela Suporte"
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
            cab = leitura.cabecalho(texto, pagina.gramatica)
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
            impresso = cliente(textos[g.indices[-1]],  # da última folha, como a conta
                               em_celulas=g.pagina.gramatica == "posicao")  # fmt: skip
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
    gramatica = g.pagina.gramatica
    conta = leitura.conta(ultima, g.pagina.segmento, gramatica)
    if g.pagina.segmento is Segmento.BOVESPA:
        negocios = [n for t in textos for n in leitura.negocios_bovespa(t, gramatica)]
        if not negocios:
            raise ExtracaoError("nenhuma linha de negócio Bovespa")
        resumo = leitura.resumo_bovespa(ultima, gramatica)
        if gramatica == "posicao":
            posicao.conferir_datas(g.cabecalho.data_pregao, resumo.data_liquidacao)
            bovespa.conferir_irrf(g.pagina.perfil.corretora, resumo.irrf)
        return NotaExtraida(
            **comum, conta=conta, negocios_bovespa=tuple(negocios), resumo_bovespa=resumo
        )
    negocios_bmf = [n for t in textos for n in bmf.negocios(t)]
    return NotaExtraida(
        **comum,
        conta=conta,
        negocios_bmf=tuple(negocios_bmf),
        resumo_bmf=leitura.resumo_bmf(ultima, gramatica, negocios_bmf),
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
