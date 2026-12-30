"""Aponta código, dependência e caminho de documentação que parecem sem uso. Só lista.

- **Código**: função, classe, método ou constante de módulo cujo nome não aparece em mais nenhum
  lugar do repositório, ou só aparece nos testes; e módulo que ninguém importa. A busca é pelo nome,
  sem saber o tipo: nome repetido em outro lugar esconde o achado, e o que um framework chama
  sozinho pode aparecer à toa. Por isso cada item é uma suspeita a conferir antes de remover.
- **Dependência**: pacote do ``pyproject.toml`` que nenhum arquivo importa.
- **Documentação**: caminho do repositório citado nos documentos que não existe mais.

O ``ruff`` já aponta importação e variável local sem uso; aqui fica só o que ele não vê.

Uso: uv run python -m tools.sem_uso
"""

import ast
import re
import subprocess
import sys
import tomllib
from collections import Counter
from collections.abc import Iterable, Iterator
from dataclasses import dataclass
from importlib.metadata import packages_distributions
from pathlib import Path, PurePosixPath

RAIZ = Path(__file__).resolve().parents[1]
CODIGO = ("coir/", "tools/")
FORA = ("legacy/", "coir/db/migracoes/")  # referência antiga; o Alembic chama as migrações
# decoradores que não registram a função em lugar nenhum: sem outra citação, ela está sem uso
DECORADORES_NEUTROS = frozenset(
    {"property", "staticmethod", "classmethod", "dataclass", "cache", "lru_cache",
     "cached_property", "contextmanager", "override", "final", "total_ordering", "wraps"}
)  # fmt: skip
# usadas sem import: servidor de tipos, empacotador, plugins do pytest e ganchos do Git
SEM_IMPORT = frozenset(
    {"pre-commit", "pyinstaller", "pyright", "pytest-asyncio", "pytest-xdist", "ruff",
     "types-pyyaml"}
)  # fmt: skip
# métodos que a biblioteca chama pelo nome (HTMLParser, TypeDecorator do SQLAlchemy)
DA_BIBLIOTECA = re.compile(r"handle_\w+|process_(bind_param|result_value)")
# usado só nos testes de propósito
SO_NOS_TESTES = frozenset({"desligar"})  # auditoria: um teste não grava no registro do outro
PALAVRA = re.compile(r"[^\W\d]\w*")
# caminho entre crases, começando por uma pasta do repositório e sem curinga nem espaço
CAMINHO = re.compile(
    r"`((?:coir|data|docs|empacotamento|site|tests|tools|\.github|\.claude)/[^`\s]*)`"
)
# registros com data (decisões, revisões das normas): citam o que havia na época
HISTORICO = ("CHANGELOG.md", "docs/roteiro-pos-3.0.md", "docs/desenvolvimento/", "docs/adr/",
             "docs/normas/")  # fmt: skip
DE_PACOTE = ("__init__.py", "__main__.py")  # o Python os executa pelo pacote
# só existem na pasta principal do mantenedor, fora do Git
LOCAIS = ("docs/PLANO", "docs/ROTINAS", "docs/divulgacao", "docs/referencias",
          ".claude/agent-memory", ".claude/worktrees")  # fmt: skip

Funcao = ast.FunctionDef | ast.AsyncFunctionDef


@dataclass(frozen=True)
class Definicao:
    arquivo: str
    linha: int
    nome: str
    proprias: int  # citações do nome dentro da própria definição (recursão)


def versionados(raiz: Path = RAIZ) -> list[str]:
    saida = subprocess.run(["git", "-C", str(raiz), "ls-files", "-z"], capture_output=True,
                           text=True, encoding="utf-8", check=True).stdout  # fmt: skip
    return [f for f in saida.split("\0") if f and not f.startswith(FORA) and (raiz / f).is_file()]


def _nomes(no: ast.AST) -> Iterator[str]:
    """Todo nome citado: variável, atributo, importação, argumento e palavra dentro de texto (as
    telas e os testes às vezes chamam pelo nome). Docstring não conta."""
    docstrings = {
        id(n.body[0].value)
        for n in ast.walk(no)
        if isinstance(n, ast.Module | ast.ClassDef | Funcao)
        and n.body and isinstance(n.body[0], ast.Expr)
    }  # fmt: skip
    for n in ast.walk(no):
        match n:
            case ast.Name(id=nome) | ast.Attribute(attr=nome):
                yield nome
            case ast.alias(name=nome):
                yield from nome.split(".")
            case ast.keyword(arg=str(nome)):
                yield nome
            case ast.Constant(value=str(texto)) if id(n) not in docstrings:
                yield from PALAVRA.findall(texto)
            case _:
                pass


def _decorador_registra(no: Funcao | ast.ClassDef) -> bool:
    for decorador in no.decorator_list:
        alvo = decorador.func if isinstance(decorador, ast.Call) else decorador
        nome = alvo.attr if isinstance(alvo, ast.Attribute) else getattr(alvo, "id", "")
        if nome not in DECORADORES_NEUTROS:
            return True
    return False


def definicoes(arquivo: str, arvore: ast.Module) -> Iterator[Definicao]:
    def funcoes(corpo: Iterable[ast.stmt]) -> Iterator[Definicao]:
        for no in corpo:
            if isinstance(no, Funcao | ast.ClassDef):
                especial = no.name.startswith("__") and no.name.endswith("__")
                da_biblioteca = DA_BIBLIOTECA.fullmatch(no.name) is not None
                if not especial and not da_biblioteca and not _decorador_registra(no):
                    proprias = sum(nome == no.name for nome in _nomes(no))
                    yield Definicao(arquivo, no.lineno, no.name, proprias)
                if isinstance(no, ast.ClassDef):
                    yield from funcoes(no.body)

    yield from funcoes(arvore.body)
    for no in arvore.body:
        alvos = no.targets if isinstance(no, ast.Assign) else []
        if isinstance(no, ast.AnnAssign | ast.TypeAlias):
            alvos = [no.target if isinstance(no, ast.AnnAssign) else no.name]
        for alvo in alvos:
            if isinstance(alvo, ast.Name) and not alvo.id.startswith("__"):
                proprias = sum(nome == alvo.id for nome in _nomes(no))
                yield Definicao(arquivo, no.lineno, alvo.id, proprias)


def codigo(raiz: Path, arquivos: Iterable[str]) -> tuple[list[Definicao], list[Definicao]]:
    """(sem citação nenhuma, citadas só nos testes)."""
    no_codigo: Counter[str] = Counter()
    nos_testes: Counter[str] = Counter()
    achadas: list[Definicao] = []
    for arquivo in arquivos:
        if arquivo.endswith(".py"):
            arvore = ast.parse((raiz / arquivo).read_text(encoding="utf-8"))
            (nos_testes if arquivo.startswith("tests/") else no_codigo).update(_nomes(arvore))
            if arquivo.startswith(CODIGO):
                achadas += definicoes(arquivo, arvore)
        elif arquivo.endswith((".toml", ".yaml", ".yml", ".spec", ".mako")):
            texto = (raiz / arquivo).read_text(encoding="utf-8")
            no_codigo.update(PALAVRA.findall(texto))
    sem_codigo = [d for d in achadas if no_codigo[d.nome] <= d.proprias]
    return (
        [d for d in sem_codigo if not nos_testes[d.nome]],
        [d for d in sem_codigo if nos_testes[d.nome] and d.nome not in SO_NOS_TESTES],
    )


def _importados(raiz: Path, arquivos: Iterable[str]) -> set[str]:
    """Módulos importados, com o nome completo; ``from a import b`` conta ``a`` e ``a.b``."""
    nomes: set[str] = set()
    for arquivo in arquivos:
        if not arquivo.endswith(".py"):
            continue
        partes = PurePosixPath(arquivo).with_suffix("").parts
        pacote = partes[:-1]
        for no in ast.walk(ast.parse((raiz / arquivo).read_text(encoding="utf-8"))):
            if isinstance(no, ast.Import):
                nomes.update(a.name for a in no.names)
            elif isinstance(no, ast.ImportFrom):
                base = pacote[: len(pacote) - no.level + 1] if no.level else ()
                origem = ".".join([*base, *([no.module] if no.module else [])])
                nomes.add(origem)
                nomes.update(f"{origem}.{a.name}" for a in no.names)
    return nomes


def modulos_sem_importacao(raiz: Path, arquivos: Iterable[str]) -> list[str]:
    """Módulos de ``coir`` que só são importados por eles mesmos ou por ninguém."""
    arquivos = list(arquivos)
    importados = _importados(raiz, (a for a in arquivos if not a.startswith("tests/")))
    textos = "\n".join(
        (raiz / a).read_text(encoding="utf-8")
        for a in arquivos
        if a.endswith((".toml", ".yml", ".yaml", ".spec"))
    )
    return [
        a
        for a in arquivos
        if a.startswith("coir/") and a.endswith(".py") and not a.endswith(DE_PACOTE)
        and (modulo := a[:-3].replace("/", ".")) not in importados
        and modulo not in textos and a not in textos
    ]  # fmt: skip


def dependencias_sem_importacao(raiz: Path, arquivos: Iterable[str]) -> list[str]:
    projeto = tomllib.loads((raiz / "pyproject.toml").read_text(encoding="utf-8"))
    pedidas = [*projeto["project"]["dependencies"]]
    for grupo in projeto.get("dependency-groups", {}).values():
        pedidas += [d for d in grupo if isinstance(d, str)]
    nomes = {_normal(re.split(r"[\s<>=!~;\[]", d, maxsplit=1)[0]) for d in pedidas}
    raizes = {m.split(".")[0] for m in _importados(raiz, arquivos)}
    usadas = {
        _normal(pacote)
        for modulo, pacotes in packages_distributions().items()
        if modulo in raizes
        for pacote in pacotes
    }
    # grupo opcional não instalado aqui (vídeos): vale o nome do pacote
    usadas |= {n for n in nomes if n.replace("-", "_") in raizes}
    return sorted(nomes - usadas - SEM_IMPORT)


def _normal(nome: str) -> str:
    return re.sub(r"[-_.]+", "-", nome).lower()


def caminhos_quebrados(raiz: Path, arquivos: Iterable[str]) -> list[tuple[str, int, str]]:
    """Caminhos citados em documento atual que não existem. Histórico e decisões não entram: citam
    o que havia na época."""

    def existe(caminho: str) -> bool:
        modulo, _, funcao = caminho.rpartition(".")  # `coir/fontes.eventos`: função do módulo
        da_funcao = (modulo, f"{modulo}.py") if modulo and funcao != "py" else ()
        return any((raiz / c).exists() for c in (caminho, *da_funcao))

    achados: list[tuple[str, int, str]] = []
    for arquivo in arquivos:
        if not arquivo.endswith(".md") or arquivo.startswith(HISTORICO):
            continue
        linhas = (raiz / arquivo).read_text(encoding="utf-8").splitlines()
        for numero, linha in enumerate(linhas, 1):
            for citado in CAMINHO.findall(linha):
                caminho = re.sub(r"(:[\d,-]+|::.*|#.*)$", "", citado).rstrip("/.,;")
                if re.search(r"[*<>{}$%…|]|AAAA", caminho) or caminho.startswith(LOCAIS):
                    continue
                if not existe(caminho):
                    achados.append((arquivo, numero, caminho))
    return achados


def main() -> int:
    arquivos = versionados()
    sem_uso, so_testes = codigo(RAIZ, arquivos)
    for titulo, lista in (("Sem uso", sem_uso), ("Usado só nos testes", so_testes)):
        print(f"\n{titulo}: {len(lista)}")
        for d in lista:
            print(f"  {d.arquivo}:{d.linha}  {d.nome}")
    for titulo, nomes in (
        ("Módulos que ninguém importa", modulos_sem_importacao(RAIZ, arquivos)),
        ("Dependências sem importação", dependencias_sem_importacao(RAIZ, arquivos)),
    ):
        print(f"\n{titulo}: {len(nomes)}")
        for nome in nomes:
            print(f"  {nome}")
    quebrados = caminhos_quebrados(RAIZ, arquivos)
    print(f"\nCaminhos citados que não existem: {len(quebrados)}")
    for arquivo, linha, caminho in quebrados:
        print(f"  {arquivo}:{linha}  {caminho}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
