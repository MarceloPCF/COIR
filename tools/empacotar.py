"""Monta o pacote do COIR para Windows: PyInstaller em modo pasta, .zip para as GitHub Releases.

O zip leva `COIR.exe` (janela), `coir-cli.exe` (linha de comando), `_internal/` (Python e
bibliotecas), `LEIA-ME.txt`, `LICENSE`, `AVISOS-DE-TERCEIROS.txt` (texto integral das licenças de
terceiros; ver tools/licencas.py) e o endereço do código-fonte da versão (AGPL). Depois de montar,
o teste de fumaça roda os executáveis com o PATH sem Python, numa pasta de dados temporária:
versão, migração de um banco antigo (com backup), banco com senha e a interface respondendo. Nada
da pasta de dados do usuário é lido nem gravado.

Uso: uv run python -m tools.empacotar [--sem-fumaca] [--saida dist]
"""

import hashlib
import os
import shutil
import sqlite3
import subprocess
import sys
import tempfile
import time
import tomllib
import urllib.error
import urllib.request
import zipfile
from contextlib import closing
from datetime import datetime
from pathlib import Path

from empacotamento import verificar_pacote
from tools import licencas
from tools.procedencia import TABELAS_B3

RAIZ = Path(__file__).resolve().parents[1]
SPEC = RAIZ / "empacotamento" / "coir.spec"
REPOSITORIO = "https://github.com/MarceloPCF/COIR"
REVISAO_ANTIGA = "0005"  # banco da v3 antes da F8: a fumaça migra dele até a última
PORTA_FUMACA = 8799


PYTHONS = ("python.exe", "python")


def versao() -> str:
    """A versão do pyproject, que tem de ser a mesma de coir.__version__."""
    from coir import __version__

    projeto = tomllib.loads((RAIZ / "pyproject.toml").read_text(encoding="utf-8"))
    declarada = projeto["project"]["version"]
    if declarada != __version__:
        raise SystemExit(f"versão divergente: pyproject {declarada} x coir {__version__}")
    return declarada


def pyinstaller(trabalho: Path) -> Path:
    subprocess.run(
        [sys.executable, "-m", "PyInstaller", str(SPEC), "--noconfirm", "--clean",
         "--distpath", str(trabalho / "dist"), "--workpath", str(trabalho / "work")],
        check=True, cwd=RAIZ,
    )  # fmt: skip
    return trabalho / "dist" / "COIR"


def leia_me(numero: str) -> str:
    return f"""COIR {numero} — Controle de Operações e Imposto de Renda (B3)

Para abrir: dê dois cliques em COIR.exe. Não é preciso instalar nada.
Na primeira vez, o COIR pergunta onde guardar os seus dados (notas, banco, backups e relatórios).
Escolha uma pasta FORA desta pasta do programa: assim, para atualizar, basta trocar esta pasta
pela da versão nova; os dados continuam onde estão e o banco é migrado com backup.

A senha do banco é opcional: com ela, os dados ficam criptografados e só abrem com a senha. Nesse
caso, guarde também a chave de recuperação, fora do computador: sem a senha e sem ela, ninguém abre
o banco.

Se não abrir (aviso do Windows, antivírus), veja:
https://coir.com.br/docs/manual/se-nao-abrir.html

Linha de comando: coir-cli.exe --help

Manual, novidades e versões novas: {REPOSITORIO}/releases
Código-fonte desta versão (licença AGPL-3.0-or-later): {REPOSITORIO}/tree/v{numero}

Privacidade: o COIR roda só no seu computador. Nenhum CPF, quantidade ou valor da sua carteira
é enviado a lugar nenhum. As consultas à internet são estas:
- tabelas públicas da B3, só com a sua autorização: ao importar notas, pelo botão da tela
  Atualizações e ao abrir o programa (desligável na mesma tela). A B3 recebe as listas gerais
  pedidas e o código de 4 letras das empresas e fundos das suas notas (PETR, por exemplo), para
  buscar eventos e proventos delas;
- pacote público do COIR (CVM e Selic) e versão nova do programa: quando você pede, ou ao abrir,
  se você ligar essa opção na tela Atualizações.
"""


def montar_zip(pasta: Path, numero: str, saida: Path) -> Path:
    da_bolsa = sorted(str(a.relative_to(pasta)) for a in pasta.rglob("*") if a.name in TABELAS_B3)
    if da_bolsa:  # ADR 0006: cada computador coleta as tabelas da bolsa; nenhuma vai no programa
        raise SystemExit(f"tabela da bolsa no pacote do programa: {', '.join(da_bolsa)}")
    shutil.copy2(RAIZ / "LICENSE", pasta / "LICENSE.txt")
    (pasta / "LEIA-ME.txt").write_text(leia_me(numero), encoding="utf-8")
    (pasta / "AVISOS-DE-TERCEIROS.txt").write_text(licencas.avisos(pasta, numero), encoding="utf-8")
    saida.mkdir(parents=True, exist_ok=True)
    destino = saida / f"COIR-{numero}-windows.zip"
    with zipfile.ZipFile(destino, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as z:
        for arquivo in sorted(pasta.rglob("*")):
            if arquivo.is_file():
                z.write(arquivo, Path("COIR") / arquivo.relative_to(pasta))
    resumo = hashlib.sha256(destino.read_bytes()).hexdigest()
    (saida / f"{destino.name}.sha256").write_text(f"{resumo}  {destino.name}\n", encoding="ascii")
    return destino


# ------------------------------------------------------------------------- teste de fumaça
def _ambiente(dados: Path) -> dict[str, str]:
    """PATH sem Python (o pacote não pode depender do Python da máquina) e configuração
    temporária (nunca a do usuário)."""
    caminhos = [p for p in os.environ.get("PATH", "").split(os.pathsep)
                if p and not any((Path(p) / n).exists() for n in PYTHONS)]  # fmt: skip
    env = {k: v for k, v in os.environ.items() if not k.startswith(("PYTHON", "VIRTUAL_ENV", "UV"))}
    return env | {"PATH": os.pathsep.join(caminhos), "COIR_DADOS": str(dados),
                  "COIR_CONFIG": str(dados / "config.json")}  # fmt: skip


def _banco_antigo(banco: Path) -> None:
    """Banco na revisão antiga, criado pelo Alembic deste código-fonte."""
    from alembic import command

    from coir.db.sessao import _config_alembic, criar_engine  # pyright: ignore[reportPrivateUsage]

    engine = criar_engine(banco)
    with engine.begin() as conexao:
        config = _config_alembic()
        config.attributes["connection"] = conexao
        command.upgrade(config, REVISAO_ANTIGA)
    engine.dispose()


def fumaca(pasta: Path) -> None:
    from coir.db.sessao import revisao_final

    with tempfile.TemporaryDirectory(prefix="coir-fumaca-") as temporaria:
        dados = Path(temporaria)
        env = _ambiente(dados)
        cli = str(pasta / "coir-cli.exe")
        saida = subprocess.run([cli, "versao"], env=env, capture_output=True, text=True,
                               check=True, timeout=120)  # fmt: skip
        print(f"fumaça: versão -> {saida.stdout.strip()}")
        banco = dados / "coir.db"
        _banco_antigo(banco)
        subprocess.run([cli, "banco", "migrar"], env=env, check=True, timeout=300)
        with closing(sqlite3.connect(banco)) as c:  # o "with" do sqlite3 não fecha a conexão
            [(revisao,)] = c.execute("SELECT version_num FROM alembic_version").fetchall()
        backups = list((dados / "backups").glob("coir-*.db"))
        if revisao != revisao_final() or len(backups) != 1:
            raise SystemExit(f"fumaça: migração {REVISAO_ANTIGA}->{revisao}, {len(backups)} backup")
        print(f"fumaça: banco {REVISAO_ANTIGA} -> {revisao}, com backup")
        _importar_em_processos(cli, env, dados, banco)
        _abrir_com_senha(cli, env, banco)
        ui = subprocess.Popen([cli, "ui", "--navegador", "--no-abrir", "--porta",
                               str(PORTA_FUMACA)], env=env)  # fmt: skip
        try:
            _esperar_http(f"http://127.0.0.1:{PORTA_FUMACA}/", 90)
        finally:  # a árvore inteira: o servidor da interface pode ter processos filhos
            subprocess.run(["taskkill", "/T", "/F", "/PID", str(ui.pid)], capture_output=True)
            ui.kill()  # reserva, se o taskkill falhar
            ui.wait(30)
        print("fumaça: interface respondeu")


def _importar_em_processos(cli: str, env: dict[str, str], dados: Path, banco: Path) -> None:
    """Notas fictícias em PDF, acima do mínimo da leitura em processos: no programa empacotado,
    cada processo de leitura reabre o executável (spawn + freeze_support)."""
    from coir.servicos.extracao import MINIMO_PARALELO
    from tools.notas_ficticias import ROTEIRO_DEMONSTRACAO, carregar, gerar

    pdfs, _ = gerar(carregar(ROTEIRO_DEMONSTRACAO), dados / "notas-ficticias")
    if len(pdfs) < MINIMO_PARALELO:
        raise SystemExit(f"fumaça: só {len(pdfs)} PDFs fictícios (mínimo {MINIMO_PARALELO})")
    subprocess.run([cli, "importar", str(pdfs[0].parent)], env=env, check=True, timeout=300)
    with closing(sqlite3.connect(banco)) as c:
        [(notas,)] = c.execute("SELECT count(*) FROM nota_corretagem").fetchall()
    if notas < len(pdfs):
        raise SystemExit(f"fumaça: {len(pdfs)} PDFs e só {notas} notas no banco")
    print(f"fumaça: {len(pdfs)} PDFs lidos em processos, {notas} notas gravadas")


def _abrir_com_senha(cli: str, env: dict[str, str], banco: Path) -> None:
    """O programa empacotado leva as bibliotecas de criptografia: abre um banco com senha, recusa a
    senha errada e a falta dela. A interface, logo depois, abre na tela de desbloqueio."""
    from coir.config import VAR_SENHA
    from coir.servicos import acesso

    certa = "senha fictícia da fumaça"
    acesso.proteger(banco, certa, acesso.ChaveNova(), datetime.now())
    for senha, codigo in ((certa, 0), ("errada", 1), (None, 1)):
        ambiente = env if senha is None else env | {VAR_SENHA: senha}
        saida = subprocess.run([cli, "titular", "listar"], env=ambiente, timeout=120,
                               stdin=subprocess.DEVNULL, capture_output=True)  # fmt: skip
        if saida.returncode != codigo:
            raise SystemExit(f"fumaça: banco com senha saiu com {saida.returncode}, não {codigo}")
    print("fumaça: banco com senha abre só com ela")


def _esperar_http(url: str, segundos: int) -> None:
    fim = time.monotonic() + segundos
    while time.monotonic() < fim:
        try:
            with urllib.request.urlopen(url, timeout=5) as resposta:
                if resposta.status == 200:
                    return
        except (urllib.error.URLError, OSError):
            time.sleep(1)
    raise SystemExit(f"fumaça: a interface não respondeu em {segundos} s")


def main(argv: list[str] | None = None) -> int:
    args = sys.argv[1:] if argv is None else argv
    saida = Path(args[args.index("--saida") + 1]) if "--saida" in args else RAIZ / "dist"
    numero = versao()
    inicio = datetime.now()
    trabalho = RAIZ / "build" / "pyinstaller"
    pasta = pyinstaller(trabalho)
    # o manifesto vai dentro de _internal/: a conferência ao abrir o programa usa a mesma lista
    verificar_pacote.gerar_manifesto(pasta / "_internal", numero)
    if "--sem-fumaca" not in args:
        fumaca(pasta)
    destino = montar_zip(pasta, numero, saida)
    tamanho = destino.stat().st_size / 1_048_576
    print(f"{destino} ({tamanho:.0f} MB) em {(datetime.now() - inicio).seconds} s")
    return 0


if __name__ == "__main__":
    sys.exit(main())
