"""Levantamento de código, dependência e documentação sem uso."""

import subprocess
from pathlib import Path

from tools import sem_uso


def _projeto(raiz: Path, arquivos: dict[str, str]) -> list[str]:
    for nome, texto in arquivos.items():
        (raiz / nome).parent.mkdir(parents=True, exist_ok=True)
        (raiz / nome).write_text(texto, encoding="utf-8")
    return list(arquivos)


def test_separa_o_sem_uso_do_usado_so_nos_testes(tmp_path: Path) -> None:
    arquivos = _projeto(tmp_path, {
        "coir/a.py": (
            '"""Cita morta() na docstring, o que não conta."""\n'
            "VIVA = 1\nMORTA = 2\n"
            "def morta():\n    return morta()\n"  # recursão não é uso
            "def so_teste():\n    return VIVA\n"
            "def viva():\n    pass\n"
            "def pelo_nome():\n    pass\n"
            "@app.command()\ndef comando():\n    pass\n"
            "class Tela:\n"
            "    @property\n    def esquecida(self):\n        return 1\n"
            "    def __repr__(self):\n        return ''\n"
            "    def handle_data(self):\n        pass\n"
        ),
        "coir/b.py": "from coir.a import Tela, viva\nviva()\ngetattr(Tela, 'pelo_nome')\n",
        "tests/test_a.py": "from coir.a import so_teste\nso_teste()\n",
    })  # fmt: skip
    nada, testes = sem_uso.codigo(tmp_path, arquivos)
    assert sorted(d.nome for d in nada) == ["MORTA", "esquecida", "morta"]
    assert [(d.arquivo, d.nome) for d in testes] == [("coir/a.py", "so_teste")]


def test_modulo_que_ninguem_importa(tmp_path: Path) -> None:
    arquivos = _projeto(tmp_path, {
        "coir/__init__.py": "", "coir/__main__.py": "", "coir/usado.py": "",
        "coir/relativo.py": "", "coir/so_teste.py": "", "coir/esquecido.py": "",
        "coir/sub/__init__.py": "", "coir/sub/tela.py": "from ..relativo import x\n",
        "tools/x.py": "from coir import usado\nimport coir.sub.tela\n",
        "tests/test_x.py": "import coir.so_teste\n",
    })  # fmt: skip
    assert sem_uso.modulos_sem_importacao(tmp_path, arquivos) == [
        "coir/so_teste.py",
        "coir/esquecido.py",
    ]


def test_dependencia_que_ninguem_importa(tmp_path: Path) -> None:
    arquivos = _projeto(tmp_path, {
        "pyproject.toml": '[project]\ndependencies = ["pyyaml>=6", "esquecida-lib>=1"]\n'
                          '[dependency-groups]\ndev = ["ruff>=0.8", "grupo-opcional"]\n',
        "coir/a.py": "import yaml\nimport grupo_opcional\n",
    })  # fmt: skip
    assert sem_uso.dependencias_sem_importacao(tmp_path, arquivos) == ["esquecida-lib"]


def test_caminho_citado_que_nao_existe(tmp_path: Path) -> None:
    arquivos = _projeto(tmp_path, {
        "coir/a.py": "",
        "docs/b.md": "`coir/a.py:12`, `coir/a.funcao`, `coir/*.py`, `docs/referencias/x.md`\n"
                     "`coir/sumiu.py`, `.claude/worktrees/`\n",
        "docs/normas/n.md": "`coir/antigo.py`\n",
        "CHANGELOG.md": "`coir/antigo.py`\n",
    })  # fmt: skip
    assert sem_uso.caminhos_quebrados(tmp_path, arquivos) == [("docs/b.md", 2, "coir/sumiu.py")]


def test_roda_no_repositorio_de_verdade() -> None:
    """Sem travar em número: o levantamento é da rotina semanal, não do CI."""
    arquivos = sem_uso.versionados()
    versionados = subprocess.run(["git", "ls-files", "coir"], cwd=sem_uso.RAIZ, check=True,
                                 capture_output=True, text=True).stdout.splitlines()  # fmt: skip
    assert set(versionados) - {a for a in arquivos if a.startswith("coir/")} <= {
        v for v in versionados if v.startswith("coir/db/migracoes/")
    }
    nada, _ = sem_uso.codigo(sem_uso.RAIZ, arquivos)
    assert isinstance(nada, list)  # chegou ao fim sem erro; o conteúdo é da rotina
