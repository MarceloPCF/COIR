"""Limpa os temporários deixados pelo desenvolvimento com o Claude Code.

Só olha a lista fechada abaixo; o que não está nela nunca é tocado:
- pastas de rascunho e de saída das sessões, dentro da pasta temporária do sistema (``claude/``);
- pastas que o pytest cria na pasta temporária (``pytest-of-*``);
- pastas ``coir-*`` na pasta temporária (testes e scripts avulsos);
- worktrees do repositório em ``.claude/worktrees/`` cujo trabalho já está todo na main.

Fica no lugar, com o motivo: o que mudou há pouco tempo; o que está em uso; pasta com ligação
(link ou junção) para outro lugar ou com repositório Git, fora das pastas do pytest; worktree com
mudança não salva, com commit fora da ``origin/main``, travada, sem branch ou com arquivo fora do
Git que não seja cache; e qualquer pasta que contenha a pasta de dados do COIR ou esteja dentro
dela.

Cada pasta é renomeada, olhada de novo e só então apagada, sem seguir ligações. Não se usa o
``git worktree remove`` para isso: no Windows ele entra nas junções e, com um arquivo em uso, apaga
metade e esquece a worktree. Ele só tira o registro, depois que a pasta já saiu.

Sem ``--apagar`` só mostra o que faria. Apagar é definitivo (não vai para a Lixeira). A saída traz
nomes de pastas, nunca os nomes dos arquivos: rascunhos podem ter cópia de dados reais.

Uso: uv run python -m tools.limpeza [--apagar]
"""

import argparse
import filecmp
import os
import re
import shutil
import stat
import subprocess
import sys
import tempfile
from collections import Counter
from collections.abc import Callable, Iterator, Sequence
from dataclasses import dataclass
from datetime import datetime, timedelta
from pathlib import Path

from coir import config

RAIZ = Path(__file__).resolve().parents[1]
PRINCIPAL = "origin/main"
DIAS_WORKTREE = 7
MARCA = ".apagando-"  # nome dado à pasta logo antes de apagar; sobra de uma limpeza interrompida
DIAS_SOBRA = 1
_UUID = r"[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}"
# pastas da raiz da worktree que um comando refaz; outro arquivo fora do Git segura a worktree
CACHES = frozenset(
    {".venv", "__pycache__", ".pytest_cache", ".ruff_cache", ".hypothesis", ".cache", "build"}
)
SEM_DADOS = (".venv", ".cache/verificar-coir")  # biblioteca e banco fictício da verificação
# segura mesmo num cache: repositório, banco (e os auxiliares e cópias dele), PDF e planilha
DE_DADOS = re.compile(r"\.git|.*\.(db|sqlite3?|pdf|xls\w?)([-.]\w+)?", re.IGNORECASE)
IMAGENS = frozenset({".exe", ".dll", ".pyd", ".node"})


class LimpezaError(Exception):
    """A limpeza não tem como decidir com segurança."""


class FicaError(Exception):
    """Na hora de apagar, a pasta não podia mais sair: continua inteira, no mesmo lugar."""


@dataclass(frozen=True)
class Grupo:
    """Um lugar da lista fechada: cada nível do caminho tem de casar inteiro com a expressão."""

    nome: str
    niveis: tuple[str, ...]
    dias: int
    de_teste: bool = False  # tudo ali é inventado pelos testes: .git e ligação não seguram


GRUPOS = (
    Grupo("rascunho de sessão", ("claude", "s", r"\d{12}"), 7),
    Grupo("saída de sessão", ("claude", r"[0-9a-f]{16}", _UUID), 7),
    Grupo("pasta do pytest", (r"pytest-of-.+", rf"pytest-\d+|garbage-{_UUID}"), 2, True),
    Grupo("temporário do COIR", (r"coir-[\w-]+",), 7),
)


@dataclass(frozen=True)
class Achado:
    grupo: str
    caminho: Path
    tamanho: int
    ultima: datetime | None
    motivo: str = ""  # por que fica; vazio = pode apagar

    @property
    def apagavel(self) -> bool:
        return not self.motivo


@dataclass(frozen=True)
class _Conteudo:
    tamanho: int
    ultima: float
    ligacao: bool
    git: bool


def _e_ligacao(caminho: Path) -> bool:
    return caminho.is_symlink() or caminho.is_junction()


def _examinar(pasta: Path) -> _Conteudo:
    """Tamanho e última mudança da pasta inteira, sem seguir ligações. Erro de leitura sobe."""
    tamanho, ultima, ligacao, git = 0, pasta.lstat().st_mtime, False, False
    pilha = [pasta]
    while pilha:
        with os.scandir(pilha.pop()) as itens:
            for item in itens:
                git = git or item.name == ".git"
                if item.is_symlink() or item.is_junction():
                    ligacao = True
                    continue
                dados = item.stat(follow_symlinks=False)
                ultima = max(ultima, dados.st_mtime)
                if item.is_dir(follow_symlinks=False):
                    pilha.append(Path(item.path))
                else:
                    tamanho += dados.st_size
    return _Conteudo(tamanho, ultima, ligacao, git)


def pastas_protegidas() -> frozenset[Path]:
    """As pastas de dados do COIR: a da variável, a escolhida no programa e a padrão."""
    pastas = (config.dados_da_variavel(), config.dados_escolhida(), config.dados_dir(),
              Path.home() / config.PASTA_PADRAO)  # fmt: skip
    return frozenset(p.resolve() for p in pastas if p is not None)


def _protegida(caminho: Path, protegidas: frozenset[Path]) -> bool:
    real = caminho.resolve()
    return any(real == p or real in p.parents or p in real.parents for p in protegidas)


def _casam(base: Path, niveis: Sequence[str]) -> Iterator[Path]:
    """Pastas de verdade (nunca ligações) cujo caminho casa nível a nível."""
    if not base.is_dir():
        return
    try:
        itens = sorted(base.iterdir())
    except OSError:  # pasta de outro usuário: não é nossa para limpar
        return
    for item in itens:
        nome = item.name.removeprefix(MARCA) if len(niveis) == 1 else item.name
        if not re.fullmatch(niveis[0], nome) or _e_ligacao(item) or not item.is_dir():
            continue
        if len(niveis) == 1:
            yield item
        else:
            yield from _casam(item, niveis[1:])


def _avaliar_pasta(
    grupo: Grupo, pasta: Path, agora: datetime, protegidas: frozenset[Path]
) -> Achado:
    if _protegida(pasta, protegidas):
        return Achado(grupo.nome, pasta, 0, None, "pasta de dados do COIR")
    try:
        conteudo = _examinar(pasta)
    except OSError as erro:
        return Achado(grupo.nome, pasta, 0, None, f"não deu para ler ({type(erro).__name__})")
    ultima = datetime.fromtimestamp(conteudo.ultima)
    motivo, sobra = "", pasta.name.startswith(MARCA)  # a sobra já foi conferida antes de renomear
    if conteudo.ligacao and not grupo.de_teste:
        motivo = "tem ligação para outra pasta"
    elif conteudo.git and not grupo.de_teste and not sobra:
        motivo = "tem um repositório Git dentro"
    elif agora - ultima < timedelta(days=DIAS_SOBRA if sobra else grupo.dias):
        motivo = "recente"
    return Achado(grupo.nome, pasta, conteudo.tamanho, ultima, motivo)


def temporarios(temp: Path, agora: datetime, protegidas: frozenset[Path]) -> list[Achado]:
    return [
        _avaliar_pasta(grupo, pasta, agora, protegidas)
        for grupo in GRUPOS
        for pasta in _casam(temp, grupo.niveis)
    ]


# ------------------------------------------------------------------ worktrees


def _git(
    pasta: Path, *args: str, aceitar: tuple[int, ...] = (0,)
) -> subprocess.CompletedProcess[str]:
    # sem trava opcional: olhar uma worktree não pode atrapalhar a sessão que a usa
    ambiente = {k: v for k, v in os.environ.items() if not k.startswith("GIT_")}
    ambiente["GIT_OPTIONAL_LOCKS"] = "0"
    saida = subprocess.run(["git", "-C", str(pasta), *args], capture_output=True, text=True,
                           encoding="utf-8", env=ambiente)  # fmt: skip
    if saida.returncode not in aceitar:
        raise LimpezaError(f"git falhou em {pasta.name}: {saida.stderr.strip()[:200]}")
    return saida


def _lista_de_worktrees(raiz: Path) -> list[dict[str, str]]:
    """Os blocos de ``git worktree list --porcelain``; o primeiro é a pasta principal."""
    blocos = _git(raiz, "worktree", "list", "--porcelain").stdout.strip().split("\n\n")
    return [
        {chave: valor for chave, _, valor in (linha.partition(" ") for linha in bloco.splitlines())}
        for bloco in blocos
    ]


def _so_cache(caminho: str) -> bool:
    partes = Path(caminho).parts
    return partes[0] in CACHES or "__pycache__" in partes


def _tem_dados(pasta: Path, ignorado: str) -> bool:
    """Banco, planilha, PDF ou repositório guardado dentro de um cache."""
    lugar = pasta / ignorado
    if any(Path(ignorado).is_relative_to(s) for s in SEM_DADOS):
        return False
    if not lugar.is_dir():
        return bool(DE_DADOS.fullmatch(lugar.name))
    isentos = {pasta / s for s in SEM_DADOS}
    for atual, pastas, arquivos in lugar.walk():
        pastas[:] = [nome for nome in pastas if atual / nome not in isentos]
        if any(DE_DADOS.fullmatch(nome) for nome in (*pastas, *arquivos)):
            return True
    return False


def _igual_na_principal(pasta: Path, ignorado: str, principal: Path) -> bool:
    """Tudo ali (como a memória dos agentes, copiada para cada worktree) existe, byte a byte, no
    mesmo caminho da pasta principal. Pasta sem nenhum arquivo também não faz falta."""
    lugar = pasta / ignorado
    arquivos = [lugar] if lugar.is_file() else [p for p in lugar.rglob("*") if not p.is_dir()]
    pares = [(a, principal / a.relative_to(pasta)) for a in arquivos]
    return all(
        b.is_file()
        and not b.resolve().is_relative_to(pasta.resolve())  # ligação de volta: é o mesmo arquivo
        and filecmp.cmp(a, b, shallow=False)
        for a, b in pares
    )


def _motivo_da_worktree(pasta: Path, dados: dict[str, str], principal: Path) -> str:
    if "locked" in dados:
        return "travada"
    if "detached" in dados:
        return "sem branch (reserva do aplicativo)"
    # as opções valem mais que a configuração do usuário, que pode esconder arquivo novo
    linhas = _git(pasta, "-c", "core.fsmonitor=false", "status", "--porcelain",
                  "--ignored=matching", "--untracked-files=normal", "--ignore-submodules=none",
                  "-z",
                  ).stdout.split("\0")  # fmt: skip
    ignorados = [linha[3:] for linha in linhas if linha.startswith("!! ")]
    if any(linha and not linha.startswith("!! ") for linha in linhas):
        return "mudança não salva"
    if any(not _so_cache(i) and not _igual_na_principal(pasta, i, principal) for i in ignorados):
        return "tem arquivo fora do Git que não é cache"
    if any(_tem_dados(pasta, i) for i in ignorados):
        return "tem arquivo de dados dentro de um cache"
    marcados = _git(pasta, "ls-files", "-v").stdout.splitlines()
    if any(linha[0] == "S" or linha[0].islower() for linha in marcados):
        return "tem arquivo que o git status não confere"
    na_main = _git(pasta, "merge-base", "--is-ancestor", "HEAD", PRINCIPAL, aceitar=(0, 1))
    return "" if na_main.returncode == 0 else f"commit fora da {PRINCIPAL}"


def _avaliar_worktree(
    pasta: Path,
    dados: dict[str, str],
    agora: datetime,
    protegidas: frozenset[Path],
    principal: Path,
) -> Achado:
    def fica(motivo: str) -> Achado:
        return Achado("worktree", pasta, 0, None, motivo)

    if pasta.resolve() == RAIZ or RAIZ.is_relative_to(pasta.resolve()):
        return fica("é a que está rodando esta limpeza")
    if _protegida(pasta, protegidas):
        return fica("pasta de dados do COIR")
    if _e_ligacao(pasta) or not pasta.is_dir():
        return fica("pasta ausente ou ligação")
    try:
        if motivo := _motivo_da_worktree(pasta, dados, principal):
            return fica(motivo)
        registro = Path(_git(pasta, "rev-parse", "--absolute-git-dir").stdout.strip())
        conteudo = _examinar(pasta)
        marcas = [registro / nome for nome in ("HEAD", "index", "logs/HEAD")]
        ultima = datetime.fromtimestamp(
            max(conteudo.ultima, *(m.stat().st_mtime for m in marcas if m.exists()))
        )
    except (OSError, LimpezaError) as erro:  # uma com defeito não impede as outras
        return fica(f"não deu para ler ({type(erro).__name__})")
    motivo = ""
    if conteudo.ligacao:
        motivo = "tem ligação para outra pasta"
    elif agora - ultima < timedelta(days=DIAS_WORKTREE):
        motivo = "recente"
    return Achado("worktree", pasta, conteudo.tamanho, ultima, motivo)


def worktrees(raiz: Path, agora: datetime, protegidas: frozenset[Path]) -> list[Achado]:
    primeira, *outras = _lista_de_worktrees(raiz)
    principal = Path(primeira["worktree"])
    lugar = (principal / ".claude" / "worktrees").resolve()
    achados = [
        _avaliar_worktree(pasta, dados, agora, protegidas, principal)
        for dados in outras
        if (pasta := Path(dados["worktree"])).parent.resolve() == lugar
    ]
    sobra = Grupo("worktree", (), DIAS_SOBRA)
    restos = [p for p in lugar.glob(MARCA + "*") if p.is_dir() and not _e_ligacao(p)]
    return achados + [_avaliar_pasta(sobra, p, agora, protegidas) for p in sorted(restos)]


def branches_mescladas(raiz: Path) -> list[str]:
    """Branches locais já na main e sem worktree. Só para avisar: apagar branch é decisão de quem
    lê (``git branch -d``)."""
    linhas = _git(raiz, "for-each-ref", "refs/heads", "--merged", PRINCIPAL,
                  "--format=%(worktreepath)|%(refname:short)").stdout.splitlines()  # fmt: skip
    return [linha[1:] for linha in linhas if linha.startswith("|") and linha != "|main"]


# ------------------------------------------------------------------ apagar


def _liberar(funcao: Callable[[str], object], caminho: str, erro: BaseException) -> None:
    """Arquivo só de leitura (objetos do Git) não se apaga no Windows: libera e tenta de novo."""
    if not isinstance(erro, PermissionError):
        raise erro
    os.chmod(caminho, stat.S_IWRITE)
    funcao(caminho)


def _tirar_registro(raiz: Path, pasta: Path) -> None:
    """A pasta já saiu: aqui o git só esquece a worktree (se já não esqueceu)."""
    pasta = pasta.with_name(pasta.name.removeprefix(MARCA))
    registradas = {Path(dados["worktree"]) for dados in _lista_de_worktrees(raiz)}
    if pasta in registradas and not pasta.exists():
        _git(raiz, "worktree", "remove", str(pasta))


def _conferir(pasta: Path, atual: Achado) -> None:
    """Última olhada, com a pasta já renomeada: ninguém mais a alcança pelo nome antigo."""
    conteudo = _examinar(pasta)
    if conteudo.tamanho != atual.tamanho or (
        atual.ultima and datetime.fromtimestamp(conteudo.ultima) > atual.ultima
    ):
        raise FicaError("mudou agora")
    if conteudo.ligacao and not any(g.de_teste for g in GRUPOS if g.nome == atual.grupo):
        raise FicaError("tem ligação para outra pasta")
    for lugar, _, arquivos in pasta.walk():
        for nome in arquivos:
            if Path(nome).suffix.lower() in IMAGENS:
                try:  # programa rodando deixa renomear a pasta, mas não abrir para escrita
                    (lugar / nome).open("r+b").close()
                except PermissionError as erro:
                    raise FicaError("em uso") from erro


def _apagar_pasta(atual: Achado) -> None:
    """Renomeia, confere e apaga. Até a conferência, qualquer problema devolve o nome. O
    ``rmtree`` tira a ligação sem entrar nela: o destino fica como está."""
    pasta = atual.caminho
    if not pasta.name.startswith(MARCA):
        try:  # com arquivo aberto ou sessão dentro da pasta, o Windows recusa
            pasta = pasta.rename(pasta.with_name(MARCA + pasta.name))
        except PermissionError as erro:
            raise FicaError("em uso") from erro
    try:
        _conferir(pasta, atual)
    except BaseException:
        pasta.rename(atual.caminho)
        raise
    shutil.rmtree(pasta, onexc=_liberar)


def apagar(
    achados: Sequence[Achado], raiz: Path, reavaliar: Callable[[Achado], Achado]
) -> list[tuple[Achado, str]]:
    """Apaga os apagáveis e devolve cada um com o resultado ("" = apagado). A pasta é olhada de
    novo na hora: entre a lista e a exclusão, uma sessão pode ter voltado a usá-la."""
    resultados: list[tuple[Achado, str]] = []
    for achado in achados:
        if not achado.apagavel or not achado.caminho.exists():
            continue
        atual = reavaliar(achado)
        if not atual.apagavel:
            resultados.append((achado, atual.motivo))
            continue
        try:
            _apagar_pasta(atual)
            if achado.grupo == "worktree":
                _tirar_registro(raiz, achado.caminho)
        except FicaError as motivo:
            resultados.append((achado, str(motivo)))
        except (OSError, LimpezaError) as erro:
            parte = "" if achado.caminho.exists() else "apagada em parte, "
            resultados.append((achado, f"{parte}falhou: {type(erro).__name__}"))
        else:
            resultados.append((achado, ""))
    return resultados


def _mb(tamanho: int) -> str:
    return f"{tamanho / 1024 / 1024:.0f} MB"


def _mostrar(achados: Sequence[Achado], temp: Path) -> None:
    for grupo in [*(g.nome for g in GRUPOS), "worktree"]:
        do_grupo = [a for a in achados if a.grupo == grupo]
        saem = [a for a in do_grupo if a.apagavel]
        print(f"\n{grupo}: {len(saem)} de {len(do_grupo)} para apagar, "
              f"{_mb(sum(a.tamanho for a in saem))}")  # fmt: skip
        for a in saem:
            nome = a.caminho.relative_to(temp) if a.caminho.is_relative_to(temp) else a.caminho.name
            print(f"  apagar  {_mb(a.tamanho):>8}  {a.ultima:%d/%m/%Y}  {nome}")
        ficam = Counter(a.motivo for a in do_grupo if a.motivo == "recente")
        for a in do_grupo:
            if a.motivo and a.motivo != "recente":
                print(f"  fica    {a.caminho.name}: {a.motivo}")
        if ficam:
            print(f"  ficam   {ficam['recente']} por serem recentes")


def _pasta_temporaria() -> Path:
    """A do sistema. Mal configurada, pode ser a raiz do disco ou a pasta do usuário: recusa."""
    temp = Path(tempfile.gettempdir()).resolve()
    if any(lugar.resolve().is_relative_to(temp) for lugar in (Path.home(), RAIZ)):
        raise LimpezaError(f"pasta temporária suspeita: {temp}")
    return temp


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Limpa os temporários do desenvolvimento.")
    parser.add_argument("--apagar", action="store_true", help="apaga; sem isto, só mostra")
    args = parser.parse_args(argv)
    temp, protegidas = _pasta_temporaria(), pastas_protegidas()
    agora = datetime.now()

    def levantar() -> list[Achado]:
        return temporarios(temp, agora, protegidas) + worktrees(RAIZ, agora, protegidas)

    def reavaliar(achado: Achado) -> Achado:
        if achado.grupo == "worktree":
            atuais = worktrees(RAIZ, agora, protegidas)
            sumiu = Achado("worktree", achado.caminho, 0, None, "saiu da lista do git")
            return next((a for a in atuais if a.caminho == achado.caminho), sumiu)
        grupo = next(g for g in GRUPOS if g.nome == achado.grupo)
        return _avaliar_pasta(grupo, achado.caminho, agora, protegidas)

    achados = levantar()
    _mostrar(achados, temp)
    if sobras := branches_mescladas(RAIZ):
        print(f"\nBranches já na {PRINCIPAL}, sem worktree (não são apagadas aqui): "
              f"{', '.join(sobras)}")  # fmt: skip
    total = _mb(sum(a.tamanho for a in achados if a.apagavel))
    if not args.apagar:
        print(f"\nNada foi apagado. Para apagar {total}: uv run python -m tools.limpeza --apagar")
        return 0
    resultados = apagar(achados, RAIZ, reavaliar)
    apagados = [a for a, falha in resultados if not falha]
    print(f"\nApagadas {len(apagados)} pastas, {_mb(sum(a.tamanho for a in apagados))}.")
    falhas = [(a, falha) for a, falha in resultados if falha]
    for achado, falha in falhas:
        print(f"  não apagada  {achado.caminho.name}: {falha}", file=sys.stderr)
    return 1 if falhas else 0


if __name__ == "__main__":
    sys.exit(main())
