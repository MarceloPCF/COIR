"""Limpeza dos temporários: a lista fechada, e tudo o que tem de ficar no lugar."""

import os
import shutil
import stat
import subprocess
import sys
from datetime import datetime, timedelta
from pathlib import Path

import pytest

from tools import limpeza
from tools.limpeza import Achado, apagar, temporarios, worktrees

UUID = "0f80b22e-d737-42e5-81d3-be348ec79e09"
DAQUI_A_UM_MES = datetime.now() + timedelta(days=30)
SEM_PROTECAO: frozenset[Path] = frozenset()


def _pasta(base: Path, caminho: str) -> Path:
    pasta = base / caminho
    pasta.mkdir(parents=True)
    (pasta / "a.txt").write_text("x" * 100, encoding="utf-8")
    return pasta


def _apagaveis(temp: Path, agora: datetime = DAQUI_A_UM_MES) -> list[Path]:
    return [a.caminho for a in temporarios(temp, agora, SEM_PROTECAO) if a.apagavel]


def _motivo(temp: Path, pasta: Path, protegidas: frozenset[Path] = SEM_PROTECAO) -> str:
    [achado] = [a for a in temporarios(temp, DAQUI_A_UM_MES, protegidas) if a.caminho == pasta]
    return achado.motivo


def _ligar(ligacao: Path, destino: Path) -> None:
    """Junção no Windows (não pede administrador); link simbólico nos outros."""
    if sys.platform == "win32":
        subprocess.run(["cmd", "/c", "mklink", "/J", str(ligacao), str(destino)], check=True,
                       capture_output=True)  # fmt: skip
    else:
        ligacao.symlink_to(destino, target_is_directory=True)


# ------------------------------------------------------------------ a lista fechada


def test_so_a_lista_fechada_entra(tmp_path: Path) -> None:
    da_lista = [
        _pasta(tmp_path, "claude/s/123456789012"),
        _pasta(tmp_path, f"claude/681f68efaef27434/{UUID}"),
        _pasta(tmp_path, "pytest-of-ana/pytest-12"),
        _pasta(tmp_path, f"pytest-of-ana/garbage-{UUID}"),
        _pasta(tmp_path, "coir-teste-abc"),
    ]
    for outro in (
        "claude/bundled-skills", "claude/s/rascunho-meu", "claude/s/123456789012-copia",
        "claude/681f68efaef27434/notas", "pytest-of-ana/minha-pasta", "COIR-dados", "coir",
        "tmpabc123", "outro/coir-teste", "Documentos",
    ):  # fmt: skip
        _pasta(tmp_path, outro)
    (tmp_path / "coir-arquivo-solto").write_text("x", encoding="utf-8")
    assert sorted(_apagaveis(tmp_path)) == sorted(da_lista)


def test_recente_fica_pela_ultima_mudanca_la_dentro(tmp_path: Path) -> None:
    """Conta a mudança de qualquer arquivo, não só a data da pasta de cima."""
    rascunho = _pasta(tmp_path, "claude/s/123456789012/scratchpad/fundo").parents[1]
    velho = (datetime.now() - timedelta(days=60)).timestamp()
    for item in [*rascunho.rglob("*"), rascunho]:
        os.utime(item, (velho, velho))
    assert _apagaveis(tmp_path, datetime.now()) == [rascunho]
    os.utime(rascunho / "scratchpad/fundo/a.txt")
    assert _apagaveis(tmp_path, datetime.now()) == []


def test_repositorio_git_segura_o_rascunho_mas_nao_a_pasta_do_pytest(tmp_path: Path) -> None:
    clone = _pasta(tmp_path, "claude/s/123456789012/scratchpad/clone/.git").parents[2]
    do_teste = _pasta(tmp_path, "pytest-of-ana/pytest-12/repo/.git").parents[1]
    assert _motivo(tmp_path, clone) == "tem um repositório Git dentro"
    assert _motivo(tmp_path, do_teste) == ""


def test_pasta_com_ligacao_fica_e_ligacao_da_lista_nem_entra(tmp_path: Path) -> None:
    dados = _pasta(tmp_path, "dados-reais")
    rascunho = _pasta(tmp_path, "claude/s/123456789012")
    _ligar(rascunho / "atalho", dados)
    _ligar(tmp_path / "coir-atalho", dados)
    assert _motivo(tmp_path, rascunho) == "tem ligação para outra pasta"
    assert _apagaveis(tmp_path) == []


@pytest.mark.parametrize("dados", ["coir-uso", "coir-uso/dentro", "."])
def test_pasta_de_dados_do_coir_nunca_entra(tmp_path: Path, dados: str) -> None:
    """Igual à pasta de dados, em volta dela ou dentro dela."""
    alvo = _pasta(tmp_path, "coir-uso/dentro").parent
    protegida = frozenset({(tmp_path / dados).resolve()})
    assert _motivo(tmp_path, alvo, protegida) == "pasta de dados do COIR"


def test_pastas_protegidas_vem_da_variavel_e_da_configuracao(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setenv("COIR_CONFIG", str(tmp_path / "config.json"))
    monkeypatch.setenv("COIR_DADOS", str(tmp_path / "variavel"))
    limpeza.config.salvar_dados_dir(tmp_path / "escolhida")
    protegidas = limpeza.pastas_protegidas()
    padrao = Path.home() / "COIR-dados"
    esperadas = (tmp_path / "variavel", tmp_path / "escolhida", padrao)
    assert {p.resolve() for p in esperadas} <= protegidas


# ------------------------------------------------------------------ apagar


def test_ligacao_dentro_da_pasta_do_pytest_sai_e_o_destino_fica(tmp_path: Path) -> None:
    dados = _pasta(tmp_path, "dados-reais/2025")
    do_teste = _pasta(tmp_path, "pytest-of-ana/pytest-12")
    _ligar(do_teste / "atalho", dados.parent)
    assert [falha for _, falha in _apagar_tudo(tmp_path)] == [""]
    assert not do_teste.exists() and (dados / "a.txt").read_text(encoding="utf-8") == "x" * 100


def _apagar_tudo(temp: Path) -> list[tuple[Achado, str]]:
    achados = temporarios(temp, DAQUI_A_UM_MES, SEM_PROTECAO)
    return apagar(achados, temp, lambda a: a)


def test_apaga_ate_arquivo_so_de_leitura(tmp_path: Path) -> None:
    pasta, fica = _pasta(tmp_path, "coir-teste"), _pasta(tmp_path, "outra")
    (pasta / "a.txt").chmod(stat.S_IREAD)
    assert [falha for _, falha in _apagar_tudo(tmp_path)] == [""]
    assert not pasta.exists() and fica.exists() and list(tmp_path.iterdir()) == [fica]


@pytest.mark.skipif(sys.platform != "win32", reason="só o Windows trava arquivo aberto")
def test_com_arquivo_aberto_nada_e_apagado(tmp_path: Path) -> None:
    pasta = _pasta(tmp_path, "coir-teste")
    (pasta / "b.txt").write_text("y", encoding="utf-8")
    with (pasta / "b.txt").open(encoding="utf-8"):
        assert [falha for _, falha in _apagar_tudo(tmp_path)] == ["em uso"]
        assert sorted(p.name for p in pasta.iterdir()) == ["a.txt", "b.txt"]


def test_sobra_de_limpeza_interrompida_sai_no_dia_seguinte(tmp_path: Path) -> None:
    sobra = _pasta(tmp_path, f"{limpeza.MARCA}coir-teste")
    assert _apagaveis(tmp_path, datetime.now()) == []
    assert _apagaveis(tmp_path, datetime.now() + timedelta(days=1, hours=1)) == [sobra]
    _apagar_tudo(tmp_path)
    assert not sobra.exists()


def test_pasta_que_voltou_a_ser_usada_fica(tmp_path: Path) -> None:
    """Entre a lista e a exclusão, uma sessão pode ter gravado de novo."""
    pasta = _pasta(tmp_path, "coir-teste")
    achados = temporarios(tmp_path, DAQUI_A_UM_MES, SEM_PROTECAO)
    recente = Achado("temporário do COIR", pasta, 0, None, "recente")
    assert apagar(achados, tmp_path, lambda _: recente) == [(achados[0], "recente")]
    assert (pasta / "a.txt").exists()


def test_sem_a_opcao_so_mostra_e_sem_nome_de_arquivo(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    pasta = _pasta(tmp_path, "coir-teste")
    (pasta / "nome de cliente.txt").write_text("x", encoding="utf-8")
    velho = (datetime.now() - timedelta(days=60)).timestamp()
    for item in [*pasta.iterdir(), pasta]:
        os.utime(item, (velho, velho))
    monkeypatch.setattr(limpeza.tempfile, "gettempdir", lambda: str(tmp_path))
    monkeypatch.setattr(limpeza, "pastas_protegidas", lambda: SEM_PROTECAO)
    monkeypatch.setattr(limpeza, "worktrees", lambda *_: [])
    monkeypatch.setattr(limpeza, "branches_mescladas", lambda _: [])
    assert limpeza.main([]) == 0
    saida = capsys.readouterr().out
    assert "coir-teste" in saida and "Nada foi apagado" in saida and "cliente" not in saida
    assert pasta.exists()
    assert limpeza.main(["--apagar"]) == 0
    assert not pasta.exists()


# ------------------------------------------------------------------ worktrees


def _git(pasta: Path, *args: str) -> None:
    ambiente = {k: v for k, v in os.environ.items() if not k.startswith("GIT_")}
    subprocess.run(
        ["git", "-C", str(pasta), "-c", "user.name=t", "-c", "user.email=t@example.com",
         "-c", "commit.gpgsign=false", "-c", "core.hooksPath=/nenhum", *args],
        check=True, capture_output=True, env=ambiente,
    )  # fmt: skip


@pytest.fixture
def repo(tmp_path: Path) -> Path:
    raiz = tmp_path / "repo"
    raiz.mkdir()
    _git(raiz, "init", "-q", "-b", "main")
    (raiz / ".gitignore").write_text("*.db\n.venv/\n.claude/worktrees/\n", encoding="utf-8")
    _git(raiz, "add", ".")
    _git(raiz, "commit", "-q", "-m", "inicial")
    _git(raiz, "update-ref", "refs/remotes/origin/main", "HEAD")
    return raiz


def _worktree(repo: Path, nome: str) -> Path:
    pasta = repo / ".claude" / "worktrees" / nome
    _git(repo, "worktree", "add", "-q", "-b", nome, str(pasta))
    return pasta


def _achado(repo: Path, nome: str, agora: datetime = DAQUI_A_UM_MES) -> Achado:
    [achado] = [a for a in worktrees(repo, agora, SEM_PROTECAO) if a.caminho.name == nome]
    return achado


def test_worktree_mesclada_e_limpa_sai_e_a_branch_continua(repo: Path) -> None:
    pasta = _worktree(repo, "pronta")
    _pasta(pasta, ".venv/lib")  # cache fora do Git não segura
    achado = _achado(repo, "pronta")
    assert achado.apagavel and achado.tamanho > 0
    assert apagar([achado], repo, lambda a: a) == [(achado, "")]
    assert not pasta.exists() and worktrees(repo, DAQUI_A_UM_MES, SEM_PROTECAO) == []
    _git(repo, "rev-parse", "--verify", "refs/heads/pronta")


@pytest.mark.parametrize("registrada", [True, False])
def test_sobra_de_worktree_sai_com_o_registro(repo: Path, registrada: bool) -> None:
    """A máquina desligou entre renomear e apagar; o git pode ou não ter esquecido a worktree."""
    pasta = _worktree(repo, "pronta")
    sobra = pasta.rename(pasta.with_name(limpeza.MARCA + "pronta"))
    if not registrada:
        _git(repo, "worktree", "prune", "--expire=now")
    achados = [a for a in worktrees(repo, DAQUI_A_UM_MES, SEM_PROTECAO) if a.apagavel]
    assert [a.caminho.name for a in achados] == [sobra.name]
    assert apagar(achados, repo, lambda a: a) == [(achados[0], "")]
    assert not sobra.exists() and worktrees(repo, DAQUI_A_UM_MES, SEM_PROTECAO) == []


def test_worktree_que_tem_de_ficar(repo: Path) -> None:
    _worktree(repo, "recente")
    assert _achado(repo, "recente", datetime.now()).motivo == "recente"

    (_worktree(repo, "novo") / "novo.txt").write_text("x", encoding="utf-8")
    assert _achado(repo, "novo").motivo == "mudança não salva"

    (_worktree(repo, "alterado") / ".gitignore").write_text("x", encoding="utf-8")
    assert _achado(repo, "alterado").motivo == "mudança não salva"

    (_worktree(repo, "banco") / "coir.db").write_text("x", encoding="utf-8")
    assert _achado(repo, "banco").motivo == "tem arquivo fora do Git que não é cache"

    sem_merge = _worktree(repo, "sem-merge")
    _git(sem_merge, "commit", "-q", "--allow-empty", "-m", "trabalho")
    assert _achado(repo, "sem-merge").motivo == "commit fora da origin/main"

    _git(repo, "worktree", "lock", str(_worktree(repo, "travada")))
    assert _achado(repo, "travada").motivo == "travada"

    _git(_worktree(repo, "solta"), "checkout", "-q", "--detach")
    assert _achado(repo, "solta").motivo.startswith("sem branch")


def test_branches_mescladas_so_sao_listadas(repo: Path) -> None:
    _git(repo, "branch", "mesclada")
    _worktree(repo, "em-uso")
    _git(repo, "checkout", "-q", "-b", "com-trabalho")
    _git(repo, "commit", "-q", "--allow-empty", "-m", "trabalho")
    assert limpeza.branches_mescladas(repo) == ["mesclada"]


def test_worktree_fora_da_pasta_do_claude_nem_entra(repo: Path) -> None:
    _git(repo, "worktree", "add", "-q", "-b", "fora", str(repo.parent / "fora"))
    assert worktrees(repo, DAQUI_A_UM_MES, SEM_PROTECAO) == []


def test_mudanca_depois_da_lista_segura_a_worktree(repo: Path) -> None:
    """Mesmo sem reavaliar, a última olhada vê o arquivo novo e devolve o nome da pasta."""
    pasta = _worktree(repo, "pronta")
    achado = _achado(repo, "pronta")
    (pasta / "novo.txt").write_text("trabalho", encoding="utf-8")
    assert apagar([achado], repo, lambda a: a) == [(achado, "mudou agora")]
    assert (pasta / "novo.txt").exists() and _achado(repo, "pronta").motivo == "mudança não salva"


@pytest.mark.parametrize("onde", [".venv/atalho", "build"])
def test_juncao_na_worktree_nunca_leva_o_destino(repo: Path, onde: str) -> None:
    """O ``git worktree remove`` entraria na junção e apagaria o destino."""
    dados = _pasta(repo.parent, "dados-reais")
    pasta = _worktree(repo, "pronta")
    (repo / ".git" / "info" / "exclude").write_text("build\n", encoding="utf-8")
    _pasta(pasta, ".venv")
    achado = _achado(repo, "pronta")
    _ligar(pasta / onde, dados)
    assert _achado(repo, "pronta").motivo == "tem ligação para outra pasta"
    # a data posterior tira a outra defesa ("mudou agora"): quem segura é a ligação
    futuro = Achado("worktree", pasta, achado.tamanho, DAQUI_A_UM_MES)
    assert apagar([futuro], repo, lambda a: a) == [(futuro, "tem ligação para outra pasta")]
    assert pasta.exists() and (dados / "a.txt").exists()


def test_configuracao_do_git_nao_esconde_arquivo_novo(repo: Path) -> None:
    _git(repo, "config", "status.showUntrackedFiles", "no")
    (_worktree(repo, "novo") / "novo.txt").write_text("x", encoding="utf-8")
    assert _achado(repo, "novo").motivo == "mudança não salva"


@pytest.mark.parametrize("marca", ["--skip-worktree", "--assume-unchanged"])
def test_mudanca_escondida_do_status_segura(repo: Path, marca: str) -> None:
    pasta = _worktree(repo, "escondida")
    _git(pasta, "update-index", marca, ".gitignore")
    (pasta / ".gitignore").write_text("trabalho", encoding="utf-8")
    assert _achado(repo, "escondida").motivo == "tem arquivo que o git status não confere"


@pytest.mark.parametrize(
    ("arquivo", "motivo"),
    [
        ("build/copia.db", "tem arquivo de dados dentro de um cache"),
        ("build/copia.sqlite", "tem arquivo de dados dentro de um cache"),
        (".cache/coir.db-wal", "tem arquivo de dados dentro de um cache"),
        (".cache/coir.db.bak", "tem arquivo de dados dentro de um cache"),
        (".cache/nota.PDF", "tem arquivo de dados dentro de um cache"),
        (".cache/clone/.git/HEAD", "tem arquivo de dados dentro de um cache"),
        ("docs/build/texto.txt", "tem arquivo fora do Git que não é cache"),
        (".cache/verificar-coir/coir.db", ""),
        ("coir/__pycache__/a.pyc", ""),
    ],
)
def test_dado_guardado_num_cache_segura(repo: Path, arquivo: str, motivo: str) -> None:
    (repo / ".git" / "info" / "exclude").write_text(
        "build/\n.cache/\n__pycache__/\n", encoding="utf-8"
    )
    alvo = _worktree(repo, "cache") / arquivo
    alvo.parent.mkdir(parents=True)
    alvo.write_text("x", encoding="utf-8")
    assert _achado(repo, "cache").motivo == motivo


def test_copia_igual_a_da_pasta_principal_nao_segura(repo: Path) -> None:
    """Cada agente cria a sua pasta de memória na worktree."""
    (repo / ".git" / "info" / "exclude").write_text(".claude/agent-memory/\n", encoding="utf-8")
    fora_do_git = "tem arquivo fora do Git que não é cache"
    memoria = ".claude/agent-memory/fiscal"
    pasta = _worktree(repo, "memoria")
    (pasta / memoria).mkdir(parents=True)
    assert _achado(repo, "memoria").motivo == ""
    (pasta / memoria / "nota.md").write_text("igual", encoding="utf-8")
    assert _achado(repo, "memoria").motivo == fora_do_git
    (repo / memoria).mkdir(parents=True)
    (repo / memoria / "nota.md").write_text("igual", encoding="utf-8")
    assert _achado(repo, "memoria").motivo == ""
    (pasta / memoria / "nota.md").write_text("mudou", encoding="utf-8")
    assert _achado(repo, "memoria").motivo == fora_do_git


def test_ligacao_da_principal_para_a_worktree_nao_conta_como_copia(repo: Path) -> None:
    """Seria comparar o arquivo com ele mesmo e apagar a única cópia."""
    (repo / ".git" / "info" / "exclude").write_text("notas/\n", encoding="utf-8")
    pasta = _worktree(repo, "unica")
    _ligar(repo / "notas", _pasta(pasta, "notas"))
    assert _achado(repo, "unica").motivo == "tem arquivo fora do Git que não é cache"


def test_worktree_com_defeito_nao_impede_as_outras(repo: Path) -> None:
    _worktree(repo, "boa")
    _worktree(repo, "quebrada")
    (repo / ".git" / "worktrees" / "quebrada" / "index").write_bytes(b"lixo")
    assert _achado(repo, "boa").apagavel
    assert _achado(repo, "quebrada").motivo == "não deu para ler (LimpezaError)"


def test_worktree_com_a_pasta_de_dados_ou_da_propria_limpeza_fica(
    repo: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    pasta = _worktree(repo, "pronta")
    [com_dados] = worktrees(repo, DAQUI_A_UM_MES, frozenset({(pasta / "dados").resolve()}))
    assert com_dados.motivo == "pasta de dados do COIR"
    monkeypatch.setattr(limpeza, "RAIZ", pasta.resolve())
    assert _achado(repo, "pronta").motivo == "é a que está rodando esta limpeza"


@pytest.mark.skipif(sys.platform != "win32", reason="só o Windows trava o que está em uso")
@pytest.mark.parametrize("uso", ["arquivo aberto", "sessão na pasta", "programa rodando"])
def test_worktree_em_uso_fica_inteira_e_registrada(repo: Path, uso: str) -> None:
    pasta = _worktree(repo, "em-uso")
    _pasta(pasta, ".venv")
    programa = Path(os.environ["COMSPEC"])
    if uso == "programa rodando":
        programa = Path(shutil.copy(programa, pasta / ".venv" / "cmd.exe"))
    achado = _achado(repo, "em-uso")
    antes = sorted(pasta.rglob("*"))
    lugar = pasta if uso == "sessão na pasta" else repo
    processo = subprocess.Popen(
        [str(programa), "/k", "echo pronto"],
        cwd=lugar,
        stdin=subprocess.PIPE,
        stdout=subprocess.PIPE,
    )
    assert processo.stdout is not None
    processo.stdout.readline()  # só depois de começar é que ele segura a pasta
    aberto = (pasta if uso == "arquivo aberto" else repo) / ".gitignore"
    try:
        with aberto.open(encoding="utf-8"):
            assert apagar([achado], repo, lambda a: a) == [(achado, "em uso")]
    finally:
        processo.kill()
        processo.communicate()
    assert sorted(pasta.rglob("*")) == antes
    assert _achado(repo, "em-uso").apagavel


def test_pasta_temporaria_suspeita_e_recusada(monkeypatch: pytest.MonkeyPatch) -> None:
    """Sem ``--apagar``: se a recusa falhar um dia, o teste não pode apagar nada de verdade."""
    monkeypatch.setattr(limpeza.tempfile, "gettempdir", lambda: str(Path.home()))
    monkeypatch.setattr(limpeza, "temporarios", lambda *_: [])
    monkeypatch.setattr(limpeza, "worktrees", lambda *_: [])
    with pytest.raises(limpeza.LimpezaError):
        limpeza.main([])
