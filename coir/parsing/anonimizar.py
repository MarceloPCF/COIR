"""Cópia anonimizada do TEXTO de uma nota (o que o COIR lê), para enviar a quem desenvolve.

Nada muda de lugar: cada dado pessoal é trocado no próprio lugar por outro do mesmo formato e
comprimento (dígito por dígito, letra por letra, maiúsculas e pontuação mantidas). É o texto, e
não o PDF, que se anonimiza: mexer no PDF muda a ordem do texto extraído (na 3.0.1 a conta da BTG
foi parar na última linha das cópias, e o leitor ajustado a elas errou nas notas reais).

O que é trocado:
- CPF (com ou sem máscara) por um CPF fictício com dígitos verificadores válidos;
- conta do cliente, em todas as ocorrências (com ou sem zeros à esquerda), pela conta fictícia do
  mapa: a mesma conta real vira sempre a mesma fictícia;
- nome do cliente, onde aparecer (também com as palavras coladas do layout antigo da XP);
- o bloco de endereço que segue o nome (rua, número, bairro, CEP, cidade, telefone, e-mail);
- código do assessor, CEP solto sob "Cliente" (BTG BM&F) e banco, agência e conta corrente;
- os dados que o titular informou (``DadosPessoais``: nome, CPF, contas, endereço, telefones,
  e-mail...), em qualquer layout: o valor inteiro onde aparecer; cada palavra ou número curto, só
  nas linhas pessoais (as que já tiveram troca e, na corretora desconhecida, as três depois da do
  nome);
- numa corretora que nenhum perfil reconhece, também o que tem formato de e-mail, CEP ou
  telefone. O bloco de endereço não é procurado nela (o layout é desconhecido): o titular tem de
  ter informado os dados dele, e o nome tem de aparecer na nota, ou a cópia é recusada.

Dois portões decidem se a cópia vale (``conferir``): o de fidelidade extrai o original e a cópia e
exige o mesmo resultado, fora a conta (trocada pela do mapa); o de privacidade procura na cópia
cada termo pessoal achado no original e os termos da lista local. Qualquer achado recusa a cópia.
"""

import hashlib
import hmac
import re
import secrets
import unicodedata
from collections.abc import Iterable, Iterator, Sequence
from contextlib import contextmanager
from dataclasses import dataclass, field

from pydantic import BaseModel, ConfigDict, Field, PrivateAttr

from coir.domain.cpf import cpf_valido, so_digitos
from coir.erros import AnonimizacaoError, ExtracaoError
from coir.parsing.cliente import JANELA_CONTA_NOME, RE_CODIGO, RE_CONTA_NOME, RE_CPF
from coir.parsing.extrair import ResultadoExtracao, extrair_textos
from coir.parsing.numeros import compactar
from coir.parsing.paginas import carregar_perfis, classificar, layout_b3rv
from coir.parsing.texto_pdf import SEPARADOR_PAGINAS

SEM_CORRETORA = "?"  # página que nenhum perfil reconhece (corretora nova)

RE_LINHA = re.compile(r"[^\r\n]+")
RE_PALAVRA = re.compile(r"[^\W_]+")  # letras (com acento) e dígitos
RE_LETRAS = re.compile(r"[^\W\d_]+")
RE_CODIGO_CONTA = re.compile(
    r"^\s*\d{1,4}-\d\s+(\d[\d.]*?)(?:-\d)?\s*$"
)  # "<código>-<dígito> <conta>" (BB: com pontos e dígito)
RE_SO_NUMERO = re.compile(r"^\s*\d[\d.\-/ ]*\s*$")
# rótulos que ficam no bloco do cliente (o resto do bloco é dado pessoal)
ROTULOS_DO_BLOCO = frozenset({"codigo", "cliente", "assessor", "tel", "fone", "fax", "e", "mail"})
# linha que encerra o bloco de endereço (rótulo de outro quadro do cabeçalho)
FIM_DO_BLOCO = (
    "participantedestino", "corretora", "cliente", "c/vmercadoria", "agentedecompensa",
    "negociosrealizados", "assessor", "banco", "c.n.p.j", "numerodacorretora", "c.p.f",
    "custodiante", "qnegociacao", "ouvidoria", "internet", "sac:",
)  # fmt: skip
NAO_E_NOME = (*FIM_DO_BLOCO, "valor", "agencia", "contacorrente", "datapregao")
RE_SO_LETRAS = re.compile(r"[^\W\d_]+(?:[ '?][^\W\d_?]*)*")
LINHAS_DO_BLOCO = 5  # no máximo, depois da linha do nome
VALOR_NA_LINHA_SEGUINTE = (
    "cliente", "assessor", "participantedestinodorepasse", "codigoclienteassessor",
)  # fmt: skip
VALOR_NA_LINHA_ANTERIOR = ("banco", "agencia", "contacorrente")
VOGAIS = "AEIOU"
CONSOANTES = "BCDFGHJKLMNPQRSTVXZ"
MINIMO_TERMO = 4  # termos menores (DA, 60, PE) não identificam ninguém e colidem com o texto
VARIANTES = 8  # séries de trocas tentadas se uma recriar um pedaço pessoal (quase nunca: 1)
MINIMO_NUMERO_SOLTO = 6  # número informado com menos dígitos só é trocado nas linhas pessoais
LINHAS_DEPOIS_DO_NOME = 3  # linhas pessoais depois da do nome (corretora desconhecida)
# palavras de endereço que não identificam ninguém (não são procuradas sozinhas)
PALAVRAS_GENERICAS = frozenset({
    "rua", "avenida", "alameda", "travessa", "praca", "rodovia", "estrada", "largo", "apto",
    "apartamento", "bloco", "casa", "sala", "andar", "conjunto", "edificio", "torre",
    "condominio", "lote", "quadra", "fundos", "loja", "numero", "bairro", "centro", "jardim",
    "vila", "parque", "cidade", "estado", "brasil", "telefone", "celular", "email", "agencia",
    "conta", "corrente", "banco", "assessor",
})  # fmt: skip
CAMPOS_LIVRES = (
    "endereco", "bairro", "cidade", "cep", "telefones", "email", "assessor", "banco", "outros",
)  # fmt: skip
RE_EMAIL = re.compile(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+")
RE_CEP = re.compile(r"(?<![\d.,/-])(?:\d{5}|\d{2}\.\d{3})-\d{3}(?![\d-])(?![.,]\d)")
RE_TELEFONE = re.compile(r"(?<![\d.,/-])(?:\(\d{2,3}\)\s?)?\d{4,5}-\d{4}(?![\d-])(?![.,]\d)")
# endereço que começa pelo CEP e termina em "CIDADE - UF" (BB: longe do nome, no cabeçalho)
RE_CEP_CIDADE = re.compile(r"^\s*\d{5}-?\d{3}\s+[^\d\r\n]+?-\s*[^\W\d_]{2}\s*$")


class MapaAnonimizacao(BaseModel):
    """Segredo e contas/CPFs fictícios já atribuídos. Fica fora do repositório (pasta de dados):
    com ele, a mesma conta real vira sempre a mesma fictícia. Nunca aparece em repr/log."""

    model_config = ConfigDict(extra="forbid")

    segredo: str = Field(repr=False)  # hex; sem ele não se reverte a troca por força bruta
    contas: dict[str, str] = Field(default_factory=dict, repr=False)  # "CORRETORA|real" -> fict.
    cpfs: dict[str, str] = Field(default_factory=dict, repr=False)  # real -> fictício (dígitos)
    _variante: int = PrivateAttr(default=0)  # série das trocas de ``trocar`` (não é gravada)

    @classmethod
    def novo(cls) -> "MapaAnonimizacao":
        """Mapa vazio com segredo aleatório (só na primeira anonimização da pasta de dados)."""
        return cls(segredo=secrets.token_hex(32))

    def __repr__(self) -> str:
        return f"MapaAnonimizacao({len(self.contas)} conta(s), {len(self.cpfs)} CPF(s))"

    __str__ = __repr__

    def _fluxo(self, chave: str) -> Iterable[int]:
        """Bytes pseudoaleatórios determinísticos (HMAC-SHA256 do segredo) para a chave."""
        contador = 0
        while True:
            bloco = hmac.new(
                bytes.fromhex(self.segredo), f"{chave}#{contador}".encode(), hashlib.sha256
            ).digest()
            yield from bloco
            contador += 1

    def digitos(self, chave: str, n: int) -> str:
        fluxo = iter(self._fluxo(chave))
        return "".join(str(next(fluxo) % 10) for _ in range(n))

    def conta(self, corretora: str, real: str) -> str:
        """Conta fictícia (sem zeros à esquerda, com no máximo os dígitos da real)."""
        real = real.lstrip("0") or "0"
        chave = f"{corretora}|{real}"
        if chave not in self.contas:
            usadas = set(self.contas.values()) | {k.split("|", 1)[1] for k in self.contas}
            tentativa = 0
            while True:
                d = self.digitos(f"conta:{chave}:{tentativa}", len(real))
                nova = str(1 + int(d[0]) % 9) + d[1:]
                if nova != real and nova not in usadas:
                    break
                tentativa += 1
            self.contas[chave] = nova
        return self.contas[chave]

    def cpf(self, real: str) -> str:
        """CPF fictício (11 dígitos, verificadores válidos) para o CPF real (só dígitos)."""
        if real not in self.cpfs:
            usados = set(self.cpfs.values())
            tentativa = 0
            while True:
                base = self.digitos(f"cpf:{real}:{tentativa}", 9)
                nova = base + _dv_cpf(base)
                if cpf_valido(nova) and nova != real and nova not in usados:
                    break
                tentativa += 1
            self.cpfs[real] = nova
        return self.cpfs[real]

    @contextmanager
    def variante(self, n: int) -> Iterator[None]:
        """Outra série de trocas de ``trocar`` (nomes, palavras e números do endereço) enquanto
        durar o bloco; a série 0 é a de sempre. Contas e CPFs não mudam: ficam no mapa."""
        anterior, self._variante = self._variante, n
        try:
            yield
        finally:
            self._variante = anterior

    def trocar(self, tipo: str, texto: str) -> str:
        """Mesmo formato: dígito por dígito, vogal por vogal, consoante por consoante (caixa e
        pontuação mantidas; letra acentuada vira letra simples). Sempre diferente do original."""
        tentativa = 0
        serie = f"~{self._variante}" if self._variante else ""
        while True:
            fluxo = iter(self._fluxo(f"{tipo}:{compactar(texto)}:{tentativa}{serie}"))
            saida = []
            for c in texto:
                if c.isdigit():
                    saida.append(str(next(fluxo) % 10))
                elif c.isalpha():
                    base = _sem_acento(c).upper()
                    grupo = VOGAIS if base in VOGAIS else CONSOANTES
                    novo = grupo[next(fluxo) % len(grupo)]
                    saida.append(novo if c.isupper() else novo.lower())
                else:
                    saida.append(c)
            nova = "".join(saida)
            if compactar(nova) != compactar(texto) or not any(c.isalnum() for c in texto):
                return nova
            tentativa += 1


class DadosPessoais(BaseModel):
    """O que o titular informa para ocultar (tela Suporte), além do que o COIR acha sozinho.

    Fica só na pasta de dados (``_privado``) e nunca aparece em repr/log. Os campos livres aceitam
    vários valores separados por ``;`` ou por linha (dois telefones, dois endereços...)."""

    model_config = ConfigDict(extra="forbid")

    cpf: str = Field(repr=False)  # só dígitos
    nome: str = Field(default="", repr=False)
    contas: list[str] = Field(default_factory=list, repr=False)
    endereco: str = Field(default="", repr=False)
    bairro: str = Field(default="", repr=False)
    cidade: str = Field(default="", repr=False)
    cep: str = Field(default="", repr=False)
    telefones: str = Field(default="", repr=False)
    email: str = Field(default="", repr=False)
    assessor: str = Field(default="", repr=False)
    banco: str = Field(default="", repr=False)  # banco, agência e conta corrente
    outros: str = Field(default="", repr=False)

    def __repr__(self) -> str:
        return "DadosPessoais(...)"

    __str__ = __repr__

    def valores(self) -> list[str]:
        """Cada valor dos campos livres, sem os vazios."""
        return [
            v.strip()
            for campo in CAMPOS_LIVRES
            for v in re.split(r"[;\r\n]+", getattr(self, campo))
            if v.strip()
        ]


def _dv_cpf(base: str) -> str:
    nums = [int(c) for c in base]
    for pos in (9, 10):
        soma = sum(n * peso for n, peso in zip(nums[:pos], range(pos + 1, 1, -1), strict=True))
        nums.append(soma * 10 % 11 % 10)
    return f"{nums[9]}{nums[10]}"


def _sem_acento(texto: str) -> str:
    return unicodedata.normalize("NFKD", texto).encode("ascii", "ignore").decode() or texto


# ------------------------------------------------------------------------------- anonimização
@dataclass
class _Pagina:
    """Texto de uma página com as trocas já feitas e o que foi trocado (para o portão)."""

    original: str
    corretora: str
    chars: list[str] = field(default_factory=list)
    trocado: bytearray = field(default_factory=bytearray)
    termos: set[str] = field(default_factory=set)
    com_bloco: bool = False  # achou o nome e trocou o bloco do cliente
    alertas: list[tuple[int, int]] = field(default_factory=list)  # dado informado à mostra

    def __post_init__(self) -> None:
        self.chars = list(self.original)
        self.trocado = bytearray(len(self.original))

    def livre(self, inicio: int, fim: int) -> bool:
        return not any(self.trocado[inicio:fim])

    def trocar(self, inicio: int, fim: int, novo: str) -> None:
        if len(novo) != fim - inicio:
            raise AnonimizacaoError("a troca mudaria o comprimento do texto")  # nunca deveria
        if not self.livre(inicio, fim):
            return
        self.termos.add(self.original[inicio:fim])
        self.chars[inicio:fim] = list(novo)
        self.trocado[inicio:fim] = b"\x01" * (fim - inicio)

    @property
    def texto(self) -> str:
        return "".join(self.chars)

    def publico(self) -> str:
        """Linhas do original sem nenhuma troca (o que é da corretora, não do cliente). Página em
        que o bloco do cliente não foi achado não conta: o endereço dela pode ter ficado."""
        if not self.com_bloco:
            return ""
        linhas = _linhas(self.original)
        return "\n".join(m.group(0) for m in linhas if self.livre(m.start(), m.end()))


@dataclass(frozen=True)
class Anonimizada:
    textos: list[str]
    termos: frozenset[str]  # tudo o que foi trocado no original (para o portão de privacidade)
    publico: str  # o original sem os trechos trocados, de todas as páginas
    trocados: list[bytes]  # por página, 1 em cada caractere trocado (tarjas das imagens)
    alertas: list[list[tuple[int, int]]]  # por página, trechos informados que ficaram à mostra
    desconhecidas: list[int]  # páginas (1...) que nenhum perfil reconhece
    nome_informado: bool  # algum nome informado apareceu numa dessas páginas


def anonimizar(
    textos: Sequence[str], mapa: MapaAnonimizacao, informados: Sequence[DadosPessoais] = ()
) -> Anonimizada:
    """Troca os dados pessoais de cada página; o mapa ganha as contas e CPFs novos.

    As trocas são sorteadas (pelo segredo do mapa), e trocas vizinhas podem, por acaso, formar
    na cópia um pedaço pessoal do original: o fim do nome trocado e o começo da linha seguinte
    formam "Apto" sem o espaço entre eles. Não é vazamento, mas o portão de privacidade (que
    procura sem espaços) recusaria a cópia; então as trocas são refeitas com outra série
    (``MapaAnonimizacao.variante``). Um pedaço que já estava no original, sem troca nenhuma por
    cima, não se resolve assim e continua sendo recusado pelo portão."""
    anon = _anonimizar(textos, mapa, informados)
    for n in range(1, VARIANTES):
        if not _recriados(anon):
            break
        with mapa.variante(n):
            anon = _anonimizar(textos, mapa, informados)
    return anon


def _anonimizar(
    textos: Sequence[str], mapa: MapaAnonimizacao, informados: Sequence[DadosPessoais]
) -> Anonimizada:
    paginas = [_Pagina(t, _corretora(t)) for t in textos]
    contas = _contas(textos)
    cpfs = {so_digitos(m.group(0)) for t in textos for m in RE_CPF.finditer(t)}
    cpfs |= {c for d in informados if len(c := so_digitos(d.cpf)) == 11}
    achados = {n for p in paginas if p.corretora != SEM_CORRETORA
               and (n := _nome(_linhas(p.original))) is not None}  # fmt: skip
    # nome de uma palavra só não é procurado: pode ser um rótulo ("Cliente", lido errado antes)
    nomes_informados = {" ".join(d.nome.split()) for d in informados
                        if len(RE_LETRAS.findall(d.nome)) >= 2
                        and len("".join(RE_LETRAS.findall(d.nome))) >= MINIMO_TERMO}  # fmt: skip
    nomes: list[str] = sorted(achados | nomes_informados, key=len, reverse=True)
    padroes = [_padrao_do_nome(n) for n in nomes]
    dos_informados = [_padrao_do_nome(n) for n in nomes_informados]
    fortes, fracos = _padroes_informados(informados)
    for p in paginas:
        _trocar_cpfs(p, cpfs, mapa)
        _trocar_contas(p, contas, mapa)
        for nome, padrao in zip(nomes, padroes, strict=True):
            _trocar_nome(p, nome, padrao, mapa)
        if p.corretora == SEM_CORRETORA:
            _trocar_formatos(p, mapa)
            p.com_bloco = any(x.search(p.original) for x in dos_informados)
        else:
            p.com_bloco = _trocar_bloco_do_cliente(p, padroes, mapa)
            _trocar_valores_rotulados(p, mapa)
            if layout_b3rv(p.original):
                _trocar_cabecalho_b3rv(p, mapa)
        _trocar_cep_cidade(p, mapa)
        _trocar_informados(p, fortes, fracos, padroes, mapa)
    termos = frozenset(t for p in paginas for t in p.termos) | frozenset(nomes)
    desconhecidas = [n for n, p in enumerate(paginas, start=1) if p.corretora == SEM_CORRETORA]
    return Anonimizada(
        [p.texto for p in paginas],
        termos,
        "\n".join(p.publico() for p in paginas),
        [bytes(p.trocado) for p in paginas],
        [p.alertas for p in paginas],
        desconhecidas,
        any(paginas[n - 1].com_bloco for n in desconhecidas),
    )


def _linhas(texto: str) -> list[re.Match[str]]:
    return [m for m in RE_LINHA.finditer(texto) if m.group(0).strip()]


def _corretora(texto: str) -> str:
    try:
        return classificar(texto).perfil.corretora
    except ExtracaoError:
        return SEM_CORRETORA


def _chave_corretora(nome: str) -> str:
    """Chave da conta no mapa: corretora sem perfil, lida ou não, é sempre SEM_CORRETORA."""
    return nome if nome in {p.corretora for p in carregar_perfis()} else SEM_CORRETORA


def _contas(textos: Sequence[str]) -> set[tuple[str, str]]:
    """(corretora, conta) de cada nota lida; nas páginas que o leitor recusa, a conta impressa
    no formato SINACOR ("<código>-<dígito> <conta>") ou sob "Codigo do Cliente"."""
    res = extrair_textos("", textos)
    contas = {(_chave_corretora(n.corretora), n.conta) for n in res.notas}
    for texto in textos:
        linhas = _linhas(texto)
        corretora = _corretora(texto)
        for i, m in enumerate(linhas):
            achado = RE_CODIGO_CONTA.match(m.group(0))
            if achado is None and i and compactar(linhas[i - 1].group(0)) == "codigodocliente":
                achado = re.match(r"^\s*(\d+)\s*$", m.group(0))
            if achado:
                contas.add((corretora, achado.group(1).replace(".", "")))
    return {(c, conta.lstrip("0")) for c, conta in contas if len(conta.lstrip("0")) >= MINIMO_TERMO}


def _trocar_cpfs(p: _Pagina, cpfs: set[str], mapa: MapaAnonimizacao) -> None:
    for m in RE_CPF.finditer(p.original):
        p.trocar(m.start(), m.end(), _formatado(m.group(0), mapa.cpf(so_digitos(m.group(0)))))
    for real in cpfs:  # o mesmo CPF sem máscara
        for m in re.finditer(rf"(?<!\d){real}(?!\d)", p.original):
            p.trocar(m.start(), m.end(), mapa.cpf(real))


def _formatado(modelo: str, digitos: str) -> str:
    fila = iter(digitos)
    return "".join(next(fila) if c.isdigit() else c for c in modelo)


def _trocar_contas(p: _Pagina, contas: set[tuple[str, str]], mapa: MapaAnonimizacao) -> None:
    for corretora, real in sorted(contas):
        if corretora not in (p.corretora, SEM_CORRETORA) and p.corretora != SEM_CORRETORA:
            continue
        ficticia = mapa.conta(corretora, real)
        # com pontos e dígito ("1.234.567-8"): o dígito também sai, com outro dígito fictício
        for m in _padrao_conta_pontuada(real).finditer(p.original):
            largura = len(re.sub(r"\D", "", m.group(0))) - 1
            if len(ficticia) > largura:
                raise AnonimizacaoError("conta fictícia com mais dígitos que a impressa")
            dv = mapa.digitos(f"dv:{corretora}|{real}", 1)
            p.trocar(m.start(), m.end(), _formatado(m.group(0), ficticia.zfill(largura) + dv))
        for m in re.finditer(rf"(?<![\d.,/])(0*){real}(?!\d)(?![.,]\d)", p.original):
            largura = m.end() - m.start()
            if len(ficticia) > largura:
                raise AnonimizacaoError("conta fictícia com mais dígitos que a impressa")
            p.trocar(m.start(), m.end(), ficticia.zfill(largura))


def _padrao_conta_pontuada(real: str) -> re.Pattern[str]:
    """Conta com dígito e com ou sem pontos entre os dígitos ("1.234.567-8", "1234567-8")."""
    return re.compile(r"(?<![\d.,/])0*" + r"\.?".join(real) + r"-\d(?!\d)")


def _nome(linhas: list[re.Match[str]]) -> str | None:
    i = _indice_do_nome(linhas)
    return None if i is None else _nome_da_linha(linhas[i].group(0))


def _nome_da_linha(linha: str) -> str | None:
    """A linha sem o código do cliente à esquerda e sem o CPF; None se não parecer um nome."""
    m = RE_CPF.search(linha)
    nome = " ".join(RE_CODIGO.sub("", linha[: m.start()] if m else linha).split())
    if not RE_SO_LETRAS.fullmatch(nome) or compactar(nome).startswith(NAO_E_NOME):
        return None
    return nome if re.search(r"[^\W\d_]{2}", nome) else None


def _indice_do_nome(linhas: list[re.Match[str]]) -> int | None:
    """Linha do nome: a do CPF (Ágora, BTG); a primeira depois do rodapé de atendimento
    ("... Ouvidoria ..."), pulando o rótulo "Cliente" (XP, Rico); ou, se essa for rótulo, a
    última linha só de letras antes do CPF que não seja rótulo (XP BM&F junto da Bovespa)."""
    i_cpf = next((i for i, m in enumerate(linhas) if RE_CPF.search(m.group(0))), None)
    if i_cpf is None:
        return None
    if _nome_da_linha(linhas[i_cpf].group(0)) is not None:
        return i_cpf
    depois = next(
        (
            j
            for j in range(i_cpf + 1, min(len(linhas), i_cpf + 1 + JANELA_CONTA_NOME))
            if RE_CONTA_NOME.match(linhas[j].group(0))
            and _nome_da_linha(linhas[j].group(0)) is not None
        ),
        None,
    )  # BB: o CPF numa linha só dele e o nome na linha "<conta> NOME", depois
    if depois is not None:
        return depois
    rodape = [j for j in range(i_cpf) if "ouvidoria" in linhas[j].group(0).lower()]
    if rodape:
        j = rodape[-1] + 1
        if j < i_cpf and compactar(linhas[j].group(0)) == "cliente":
            j += 1
        if j < i_cpf and _nome_da_linha(linhas[j].group(0)) is not None:
            return j
    return next(
        (j for j in range(i_cpf - 1, -1, -1) if _nome_da_linha(linhas[j].group(0)) is not None),
        None,
    )


def _padrao_do_nome(nome: str) -> re.Pattern[str]:
    """Palavras do nome com ou sem espaço entre elas, com ou sem acento ("?" no lugar de uma
    letra acentuada, como sai em notas antigas da Rico), sem diferenciar caixa."""

    def letra(c: str) -> str:
        base = _sem_acento(c).casefold()
        return f"(?:{re.escape(c)}|[{base}{base.upper()}]|\\?|[^\\x00-\\x7f])"

    palavras = ["".join(letra(c) for c in p) for p in RE_LETRAS.findall(nome)]
    return re.compile(r"(?<![^\W\d_])" + r"\s*".join(palavras) + r"(?![^\W\d_])", re.IGNORECASE)


def _trocar_nome(p: _Pagina, nome: str, padrao: re.Pattern[str], mapa: MapaAnonimizacao) -> None:
    ficticio = "".join(mapa.trocar("nome", w) for w in RE_LETRAS.findall(nome))
    for m in padrao.finditer(p.original):
        letras = iter(ficticio)
        novo = "".join(c if c.isspace() else next(letras) for c in m.group(0))
        original = m.group(0)
        # caixa como no original (o layout antigo da XP mistura)
        novo = "".join(
            n.lower() if o.islower() else n.upper() for n, o in zip(novo, original, strict=True)
        )
        p.trocar(m.start(), m.end(), novo)


def _trocar_bloco_do_cliente(
    p: _Pagina, padroes: Sequence[re.Pattern[str]], mapa: MapaAnonimizacao
) -> bool:
    """A linha do nome e as de endereço que a seguem, até o próximo rótulo do cabeçalho. A linha
    do nome é a primeira com um dos nomes achados no arquivo (o layout pode variar entre as
    páginas); sem nenhum, a que a página indicar."""
    linhas = _linhas(p.original)
    i = next((j for j, m in enumerate(linhas)
              if any(x.search(m.group(0)) for x in padroes)), None)  # fmt: skip
    if i is None:
        i = _indice_do_nome(linhas)
    if i is None:
        return False
    bloco = [linhas[i]]
    for m in linhas[i + 1 : i + 1 + LINHAS_DO_BLOCO]:
        c = compactar(m.group(0))
        if (
            c.startswith(FIM_DO_BLOCO)
            or RE_CODIGO_CONTA.match(m.group(0))
            or RE_CPF.fullmatch(m.group(0).strip())
        ):
            break
        bloco.append(m)
    for m in bloco:
        _trocar_palavras(p, m.start(), m.end(), mapa)
    return True


def _trocar_palavras(
    p: _Pagina, inicio: int, fim: int, mapa: MapaAnonimizacao, tipo: str = "bloco"
) -> None:
    for w in RE_PALAVRA.finditer(p.original, inicio, fim):
        if compactar(w.group(0)) in ROTULOS_DO_BLOCO or not p.livre(w.start(), w.end()):
            continue
        p.trocar(w.start(), w.end(), mapa.trocar(tipo, w.group(0)))


def _trocar_formatos(p: _Pagina, mapa: MapaAnonimizacao) -> None:
    """Corretora desconhecida: o que tem formato de e-mail, CEP ou telefone (o da corretora
    também: não muda a leitura da nota, e não se sabe de quem é)."""
    for tipo, padrao in (("email", RE_EMAIL), ("cep", RE_CEP), ("telefone", RE_TELEFONE)):
        for m in padrao.finditer(p.original):
            antes = set(p.termos)
            _trocar_palavras(p, m.start(), m.end(), mapa, tipo)
            if tipo == "email":  # pedaços do e-mail da corretora estão no nome dela: não é
                p.termos = antes  # vazamento (o e-mail informado é conferido à parte)


def _trocar_cep_cidade(p: _Pagina, mapa: MapaAnonimizacao) -> None:
    """Linha "CEP CIDADE - UF" do endereço: CEP, cidade e UF saem (qualquer corretora)."""
    for m in _linhas(p.original):
        if RE_CEP_CIDADE.match(m.group(0)):
            _trocar_palavras(p, m.start(), m.end(), mapa, "cep")


def _padroes_informados(
    informados: Sequence[DadosPessoais],
) -> tuple[list[tuple[str, re.Pattern[str]]], list[re.Pattern[str]]]:
    """Padrões dos dados informados. Os fortes valem em qualquer lugar (conta, e-mail, número
    longo, valor inteiro de várias palavras); os fracos (palavra ou número curto), só nas linhas
    pessoais: sozinhos podem ser de outra coisa (o bairro "Vale" e a ação VALE ON)."""
    fortes: list[tuple[str, re.Pattern[str]]] = []
    fracos: dict[str, re.Pattern[str]] = {}
    for d in informados:
        for conta in d.contas:
            digitos = so_digitos(conta).lstrip("0")
            if len(digitos) >= MINIMO_TERMO:
                fortes.append(("conta", _padrao_da_conta(digitos)))
        for valor in d.valores():
            if RE_EMAIL.fullmatch(valor):
                fortes.append(("email", re.compile(re.escape(valor), re.IGNORECASE)))
                continue
            if len(RE_LETRAS.findall(valor)) >= 2 and not re.search(r"\d", valor):
                fortes.append(("informado", _padrao_do_nome(valor)))
            for w in RE_PALAVRA.findall(valor):
                if len(w) < MINIMO_TERMO:
                    continue
                if w.isdigit():
                    fracos.setdefault(w, _padrao_do_numero(w))
                elif compactar(w) not in PALAVRAS_GENERICAS:
                    fracos.setdefault(compactar(w), _padrao_do_nome(w))
            digitos = so_digitos(valor)
            if len(digitos) >= MINIMO_NUMERO_SOLTO and re.fullmatch(r"[\d.\-/() +]+", valor):
                # telefone, CEP, agência e conta corrente: inteiro; telefone também sem o DDD
                for n in {digitos, digitos[-8:], digitos[-9:]}:
                    if len(n) >= MINIMO_NUMERO_SOLTO:
                        fortes.append(("informado", _padrao_do_numero(n)))
    return fortes, list(fracos.values())


def _padrao_da_conta(digitos: str) -> re.Pattern[str]:
    """Conta com ou sem zeros à esquerda e com ou sem o traço do dígito; nunca dentro de um
    valor (1.234,56) nem de outro número."""
    return re.compile(
        r"(?<![\d.,/])0*" + r"\.?".join(digitos[:-1]) + rf"\.?-?{digitos[-1]}(?!\d)(?![.,]\d)"
    )


def _padrao_do_numero(digitos: str) -> re.Pattern[str]:
    """Número com ou sem separadores entre os dígitos (11 98765-4321, 12.345-678); nunca dentro
    de um valor nem de outro número."""
    meio = r"[\-\s().]{0,2}".join(digitos)
    return re.compile(rf"(?<![\d,])(?<!\d\.)0*{meio}(?!\d)(?![.,]\d)")


def _trocar_informados(
    p: _Pagina,
    fortes: Sequence[tuple[str, re.Pattern[str]]],
    fracos: Sequence[re.Pattern[str]],
    nomes: Sequence[re.Pattern[str]],
    mapa: MapaAnonimizacao,
) -> None:
    for tipo, padrao in fortes:
        for m in padrao.finditer(p.original):
            if tipo == "conta":
                _trocar_conta_informada(p, m, mapa)
            else:
                _trocar_palavras(p, m.start(), m.end(), mapa, tipo)
    pessoais = _linhas_pessoais(p, nomes)
    for padrao in fracos:
        for m in padrao.finditer(p.original):
            if any(ini <= m.start() < fim for ini, fim in pessoais):
                _trocar_palavras(p, m.start(), m.end(), mapa, "informado")
            elif p.corretora == SEM_CORRETORA and p.livre(m.start(), m.end()):
                p.alertas.append((m.start(), m.end()))


def _trocar_conta_informada(p: _Pagina, m: re.Match[str], mapa: MapaAnonimizacao) -> None:
    if not p.livre(m.start(), m.end()):  # já trocada (a conta que o leitor achou)
        return
    impressa = m.group(0)
    digitos = so_digitos(impressa)
    ficticia = mapa.conta(p.corretora, digitos)
    if len(ficticia) > len(digitos):
        raise AnonimizacaoError("conta fictícia com mais dígitos que a impressa")
    p.trocar(m.start(), m.end(), _formatado(impressa, ficticia.zfill(len(digitos))))


def _linhas_pessoais(p: _Pagina, nomes: Sequence[re.Pattern[str]]) -> list[tuple[int, int]]:
    """Linhas que já tiveram troca e, na corretora desconhecida, as que seguem a do nome."""
    linhas = _linhas(p.original)
    pessoais: set[int] = set()
    for i, m in enumerate(linhas):
        if not p.livre(m.start(), m.end()):
            pessoais.add(i)
        if p.corretora == SEM_CORRETORA and any(x.search(m.group(0)) for x in nomes):
            pessoais |= set(range(i, min(i + 1 + LINHAS_DEPOIS_DO_NOME, len(linhas))))
    return [(linhas[i].start(), linhas[i].end()) for i in sorted(pessoais)]


def _trocar_valores_rotulados(p: _Pagina, mapa: MapaAnonimizacao) -> None:
    """Números junto a rótulos do cabeçalho: assessor e CEP/código (valor na linha seguinte),
    banco, agência e conta corrente (valor antes do rótulo, na Rico; na linha seguinte, na
    Ágora)."""
    linhas = _linhas(p.original)
    for i, m in enumerate(linhas):
        c = compactar(m.group(0))
        alvo = None
        if c in VALOR_NA_LINHA_SEGUINTE and i + 1 < len(linhas):
            alvo = linhas[i + 1]
        elif c.startswith(VALOR_NA_LINHA_ANTERIOR) and i:
            alvo = linhas[i - 1]
        if (
            alvo is not None
            and RE_SO_NUMERO.match(alvo.group(0))
            and re.search(r"[1-9]", alvo.group(0))
        ):
            _trocar_palavras(p, alvo.start(), alvo.end(), mapa)
        if c.startswith("bancoagenciacontacorrente") and i + 1 < len(linhas):
            seguinte = linhas[i + 1]
            # "077 00001 1234567-8" (Inter): cada grupo de dígitos da palavra sai, o dígito depois
            # do hífen também; sem isso a conta com dígito (1234567-8) sobrava na cópia
            for w in re.finditer(r"(?<!\S)\d[\d.\-]*(?!\S)", seguinte.group(0)):
                for d in re.finditer(r"\d+", w.group(0)):
                    ini = seguinte.start() + w.start() + d.start()
                    fim = seguinte.start() + w.start() + d.end()
                    if p.livre(ini, fim):
                        p.trocar(ini, fim, mapa.trocar("banco", d.group(0)))
        elif c.startswith("agenciacontacorrente") and i + 1 < len(linhas):
            seguinte = linhas[i + 1]  # BB: "4.321 654.321-0", cada grupo de dígitos sai
            if RE_SO_NUMERO.match(seguinte.group(0)):
                _trocar_palavras(p, seguinte.start(), seguinte.end(), mapa, "banco")


def _trocar_cabecalho_b3rv(p: _Pagina, mapa: MapaAnonimizacao) -> None:
    """Layout b3rv: o endereço vem depois do CPF, a conta corrente depois do rótulo e o telefone
    logo depois do cabeçalho dos negócios."""
    linhas = _linhas(p.original)
    compactos = [compactar(m.group(0)) for m in linhas]
    i_cpf = next((i for i, m in enumerate(linhas) if RE_CPF.search(m.group(0))), None)
    i_codigo = next((i for i, c in enumerate(compactos) if c.startswith("codigocliente")), None)
    if i_cpf is not None and i_codigo is not None:
        for m in linhas[i_cpf + 1 : i_codigo]:
            _trocar_palavras(p, m.start(), m.end(), mapa)
    for i, c in enumerate(compactos[:-1]):
        seguinte = linhas[i + 1]
        if (c == "contacorrente" and RE_SO_NUMERO.match(seguinte.group(0))) or (
            c.startswith("qnegociacao") and RE_TELEFONE.search(seguinte.group(0))
        ):
            _trocar_palavras(p, seguinte.start(), seguinte.end(), mapa)


# ------------------------------------------------------------------------------------ portões
def divergencias_de_fidelidade(
    original: ResultadoExtracao, copia: ResultadoExtracao, mapa: MapaAnonimizacao
) -> list[str]:
    """O que a cópia extrai diferente do original. Só a conta pode mudar, e só pela do mapa."""
    erros: list[str] = []
    if len(original.notas) != len(copia.notas):
        erros.append(f"{len(original.notas)} nota(s) no original e {len(copia.notas)} na cópia")
    for a, b in zip(original.notas, copia.notas, strict=False):
        onde = f"nota {a.numero} de {a.data_pregao:%d/%m/%Y}"
        chave = f"{_chave_corretora(a.corretora)}|{a.conta.lstrip('0') or '0'}"
        esperada = mapa.contas.get(chave, a.conta)
        if b.conta != esperada:
            erros.append(f"{onde}: campo conta (a fictícia não é a do mapa)")
        da, db = a.model_dump(exclude={"conta"}), b.model_dump(exclude={"conta"})
        erros += [f"{onde}: campo {campo}" for campo in da if da[campo] != db.get(campo)]
        ca = original.clientes.get(a.chave)
        cb = copia.clientes.get(b.chave)
        if (ca is None) != (cb is None) or (ca and cb and mapa.cpfs.get(ca.cpf) != cb.cpf):
            erros.append(f"{onde}: campo cliente (CPF)")
    rej_a = [(r.paginas, r.motivo, r.nota, r.data) for r in original.rejeitadas]
    rej_b = [(r.paginas, r.motivo, r.nota, r.data) for r in copia.rejeitadas]
    for ra, rb in zip(rej_a, rej_b, strict=False):
        if ra != rb:
            erros.append(f"página(s) {list(ra[0])}: recusa diferente na cópia")
    if len(rej_a) != len(rej_b):
        erros.append(f"{len(rej_a)} recusa(s) no original e {len(rej_b)} na cópia")
    if original.avisos != copia.avisos:
        erros.append("avisos da extração diferentes na cópia")
    return erros


def divergencias_de_forma(original: Sequence[str], copia: Sequence[str]) -> list[str]:
    """Nenhuma linha muda de lugar: mesmo comprimento e, posição a posição, o mesmo caractere ou
    outro da mesma classe (dígito por dígito, letra por letra)."""
    if len(original) != len(copia):
        return [f"{len(original)} página(s) no original e {len(copia)} na cópia"]
    erros = []
    for n, (a, b) in enumerate(zip(original, copia, strict=True), start=1):
        if len(a) != len(b) or any(
            x != y and not ((x.isdigit() and y.isdigit()) or (x.isalpha() and y.isalpha()))
            for x, y in zip(a, b, strict=True)
        ):
            erros.append(f"página {n}: texto fora do lugar")
    return erros


def vazamentos(
    copia: Sequence[str], termos: Iterable[str], publico: str, sensiveis: Sequence[str] = ()
) -> list[str]:
    """Termos pessoais do original que ainda aparecem na cópia (descrição, nunca o valor).

    Cada termo trocado (nome, palavra ou número do endereço, CPF, conta, assessor...) com 4 ou
    mais letras/dígitos é procurado na cópia: palavras sem espaço nem acento (o layout antigo da
    XP cola as palavras); números com ou sem separadores. Termo que também está na parte pública
    do original (dados da corretora) não identifica o cliente e fica de fora. ``sensiveis`` é a
    lista local de termos (como em tools/verificar_dados_pessoais.py), procurada sem caixa."""
    achados: list[str] = []
    publico_compacto = compactar(publico)
    partes = sorted({p for t in termos for p in _partes(t)})
    for n, texto in enumerate(copia, start=1):
        compacto, caixa = compactar(texto), texto.casefold()
        for parte in partes:
            if parte.isdigit():
                padrao = _padrao_da_parte(parte)
                if re.search(padrao, texto) and not re.search(padrao, publico):
                    achados.append(f"página {n}: número pessoal de {len(parte)} dígitos na cópia")
            elif compactar(parte) in compacto and compactar(parte) not in publico_compacto:
                achados.append(f"página {n}: palavra pessoal de {len(parte)} letras na cópia")
        if any(t in caixa for t in sensiveis):
            achados.append(f"página {n}: termo da lista local de termos sensíveis na cópia")
    return list(dict.fromkeys(achados))


def _partes(termo: str) -> list[str]:
    """Pedaços que identificam: número sem máscara (CPF, conta sem zeros à esquerda) e palavras.
    Número só de zeros (campo vazio, como "000.000.000-00") não identifica ninguém e não entra:
    sem os zeros à esquerda, como os outros, sobra nada."""
    partes: list[str] = []
    digitos = so_digitos(termo)
    if len(digitos) >= MINIMO_TERMO and re.fullmatch(r"[\d.\-/ ]+", termo.strip()):
        partes.append(digitos.lstrip("0"))
    else:
        partes += [w for w in RE_PALAVRA.findall(termo) if len(w) >= MINIMO_TERMO]
        partes = [w.lstrip("0") if w.isdigit() else w for w in partes]
    nome_compacto = "".join(RE_LETRAS.findall(termo))
    if " " in termo.strip() and len(nome_compacto) >= MINIMO_TERMO and not digitos:
        partes.append(nome_compacto)
    return [p for p in partes if len(p) >= MINIMO_TERMO]


def _padrao_da_parte(digitos: str) -> str:
    """Número pessoal na cópia, com ou sem separadores, nunca dentro de outro número."""
    return r"(?<!\d)" + r"[.\- ]?".join(digitos) + r"(?!\d)"


def _recriados(anon: Anonimizada) -> bool:
    """Algum pedaço pessoal que ``vazamentos`` acharia na cópia passa por um trecho trocado: foi
    a troca (sozinha ou com o vizinho) que o formou, não um dado que ficou."""
    partes = sorted({p for t in anon.termos for p in _partes(t)})
    publico_compacto = compactar(anon.publico)
    for texto, trocado in zip(anon.textos, anon.trocados, strict=True):
        compacto, origem = _compacto_com_origem(texto)
        for parte in partes:
            if parte.isdigit():
                padrao = _padrao_da_parte(parte)
                if re.search(padrao, anon.publico):
                    continue
                trechos = [(m.start(), m.end()) for m in re.finditer(padrao, texto)]
            else:
                alvo = compactar(parte)
                if alvo in publico_compacto:
                    continue
                trechos = [(origem[i], origem[i + len(alvo) - 1] + 1)
                           for i in _posicoes(compacto, alvo)]  # fmt: skip
            if any(any(trocado[a:b]) for a, b in trechos):
                return True
    return False


def _compacto_com_origem(texto: str) -> tuple[str, list[int]]:
    """``compactar(texto)`` e, para cada caractere dele, a posição de onde veio no texto."""
    saida: list[str] = []
    origem: list[int] = []
    for k, c in enumerate(texto):
        forma = (c.lower() if not c.isspace() else "") if c.isascii() else compactar(c)
        saida.append(forma)
        origem += [k] * len(forma)
    return "".join(saida), origem


def _posicoes(texto: str, alvo: str) -> Iterator[int]:
    """Início de cada ocorrência de ``alvo`` em ``texto``, também as sobrepostas."""
    i = texto.find(alvo)
    while i >= 0:
        yield i
        i = texto.find(alvo, i + 1)


def informados_na_copia(
    copia: Sequence[str],
    informados: Sequence[DadosPessoais],
    trocados: Sequence[bytes] = (),
) -> list[str]:
    """Nome, CPF, conta e e-mail informados que ainda aparecem na cópia. Ao contrário dos termos
    achados, não há exceção para o texto da corretora: esses dados nunca são dela. Só não conta
    o que o próprio anonimizador escreveu (``trocados``): a conta fictícia pode coincidir com uma
    informada (de outra corretora, ou numa base já anonimizada)."""
    achados: list[str] = []
    for n, texto in enumerate(copia, start=1):
        mascara = trocados[n - 1] if n - 1 < len(trocados) else bytes(len(texto))

        def sobrou(padrao: re.Pattern[str], texto: str = texto, mascara: bytes = mascara) -> bool:
            return any(not all(mascara[m.start() : m.end()]) for m in padrao.finditer(texto))

        compacto = compactar(re.sub(r"[^\w]", "", texto))
        for d in informados:
            nome = compactar("".join(RE_LETRAS.findall(d.nome)))
            if len(nome) >= MINIMO_TERMO and nome in compacto:
                achados.append(f"página {n}: o nome informado ficou na cópia")
            cpf = so_digitos(d.cpf)
            if len(cpf) == 11 and sobrou(re.compile(r"[.\-\s]?".join(cpf))):
                achados.append(f"página {n}: o CPF informado ficou na cópia")
            for conta in d.contas:
                digitos = so_digitos(conta).lstrip("0")
                if len(digitos) >= MINIMO_TERMO and sobrou(_padrao_da_conta(digitos)):
                    achados.append(f"página {n}: uma conta informada ficou na cópia")
            emails = [v for v in d.valores() if RE_EMAIL.fullmatch(v)]
            if any(e.casefold() in texto.casefold() for e in emails):
                achados.append(f"página {n}: o e-mail informado ficou na cópia")
    return list(dict.fromkeys(achados))


@dataclass(frozen=True)
class Conferida:
    textos: list[str]
    recusas: list[str]  # vazio: a cópia pode ser enviada
    trocados: list[bytes] = field(default_factory=list)  # por página (tarjas das imagens)
    alertas: list[list[tuple[int, int]]] = field(default_factory=list)  # por página
    cpfs: frozenset[str] = frozenset()  # CPFs impressos (de quem é a nota)

    @property
    def aceita(self) -> bool:
        return not self.recusas


def conferir(
    arquivo: str,
    textos: Sequence[str],
    mapa: MapaAnonimizacao,
    sensiveis: Sequence[str] = (),
    informados: Sequence[DadosPessoais] = (),
) -> Conferida:
    """Anonimiza e passa pelos três portões (forma, fidelidade e privacidade). Numa corretora
    que nenhum perfil reconhece, o titular tem de ter informado os dados dele (pelo CPF impresso)
    e o nome informado tem de aparecer: sem isso não se sabe onde estão os dados pessoais."""
    anon = anonimizar(textos, mapa, informados)
    cpfs = frozenset(so_digitos(m.group(0)) for t in textos for m in RE_CPF.finditer(t))
    recusas: list[str] = []
    if anon.desconhecidas:
        com_dados = {so_digitos(d.cpf) for d in informados if d.nome.strip()}
        if cpfs - com_dados:
            recusas.append(
                "corretora não reconhecida: o CPF impresso na nota não tem dados para ocultar "
                "cadastrados (Suporte > Dados para ocultar)"
            )
        elif not anon.nome_informado:
            recusas.append(
                "corretora não reconhecida: o nome informado nos dados para ocultar não aparece "
                "na nota (confira como ele está escrito)"
            )
    recusas += divergencias_de_forma(textos, anon.textos)
    if SEPARADOR_PAGINAS in "".join(textos):
        recusas.append("o texto tem o separador de páginas (\\f) dentro de uma página")
    recusas += divergencias_de_fidelidade(
        extrair_textos(arquivo, textos), extrair_textos(arquivo, anon.textos), mapa
    )
    recusas += vazamentos(anon.textos, anon.termos, anon.publico, sensiveis)
    recusas += informados_na_copia(anon.textos, informados, anon.trocados)
    partes = [p for t in anon.termos for p in _partes(t)]
    if any(compactar(p) in compactar(arquivo) for p in partes if not p.isdigit()) or any(
        p in so_digitos(arquivo) for p in partes if p.isdigit() and len(p) >= 6
    ):
        recusas.append("o nome do arquivo tem dado pessoal")
    return Conferida(anon.textos, recusas, anon.trocados, anon.alertas, cpfs)
