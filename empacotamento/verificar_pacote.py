"""Conferência da pasta do pacote ao abrir o COIR.

O manifesto (`_internal/manifesto-do-pacote.json`) é gerado pelo tools/empacotar.py logo depois do
PyInstaller: a lista de cada arquivo de `_internal`, com o tamanho e, nos binários (.pyd, .dll,
.exe), um CRC32 do conteúdo. Ao abrir, o launcher chama `verificar_e_avisar()` antes de importar
qualquer módulo do COIR: se faltar um arquivo, se um binário não for o da release ou se o tamanho
mudou, o usuário vê o nome dos arquivos e o que fazer, em vez do erro "No module named ...".

O CRC32 pega cópia incompleta, arquivo perdido ou corrompido por acidente. Ele não protege contra
alteração deliberada (o manifesto fica na mesma pasta), e por isso não é usado SHA256: é mais
rápido na conferência ao abrir o programa.

Só biblioteca padrão: este módulo roda antes de todo o resto. Sem manifesto (pacote antigo, ou
execução a partir do código-fonte), não há o que conferir e nada é bloqueado.
"""

import ctypes
import json
import sys
import zlib
from pathlib import Path

NOME_MANIFESTO = "manifesto-do-pacote.json"
# binários: conferidos pelo conteúdo, não só pelo tamanho (um .pyd trocado pode ter o mesmo tamanho)
SUFIXOS_COM_CRC = (".pyd", ".dll", ".exe")
MOSTRA_NO_MAXIMO = 10
CODIGO_DE_SAIDA = 3
MB_ICONERRO = 0x10


def _crc32(caminho: Path) -> str:
    crc = 0
    with caminho.open("rb") as arquivo:
        for bloco in iter(lambda: arquivo.read(1 << 20), b""):
            crc = zlib.crc32(bloco, crc)
    return format(crc, "08x")


def gerar_manifesto(pasta_interna: Path, versao: str) -> Path:
    """Grava o manifesto de tudo o que há em `pasta_interna` (exceto o próprio manifesto)."""
    arquivos: dict[str, dict[str, object]] = {}
    for arquivo in sorted(pasta_interna.rglob("*")):
        if not arquivo.is_file() or arquivo.name == NOME_MANIFESTO:
            continue
        rel = arquivo.relative_to(pasta_interna).as_posix()
        info: dict[str, object] = {"tamanho": arquivo.stat().st_size}
        if rel.endswith(SUFIXOS_COM_CRC):
            info["crc32"] = _crc32(arquivo)
        arquivos[rel] = info
    destino = pasta_interna / NOME_MANIFESTO
    destino.write_text(
        json.dumps({"versao": versao, "arquivos": arquivos}, indent=1, ensure_ascii=False),
        encoding="utf-8",
    )
    return destino


def conferir(pasta_interna: Path) -> list[str]:
    """Problemas encontrados, um por arquivo. Lista vazia: pacote íntegro (ou sem manifesto)."""
    manifesto = pasta_interna / NOME_MANIFESTO
    if not manifesto.is_file():
        return []
    try:
        dados = json.loads(manifesto.read_text(encoding="utf-8"))
        esperados = dados["arquivos"]
        if not isinstance(esperados, dict) or not all(
            isinstance(info, dict) and isinstance(info.get("tamanho"), int)
            for info in esperados.values()
        ):
            raise ValueError("entrada malformada")
    except (OSError, ValueError, KeyError, TypeError) as erro:
        return [f"{NOME_MANIFESTO}: ilegível ({erro.__class__.__name__})"]
    problemas: list[str] = []
    for rel, info in esperados.items():
        caminho = pasta_interna / rel
        try:
            if not caminho.is_file():
                problemas.append(f"{rel}: faltando")
            elif caminho.stat().st_size != info["tamanho"]:
                problemas.append(f"{rel}: tamanho diferente do pacote original")
            elif "crc32" in info and _crc32(caminho) != info["crc32"]:
                problemas.append(f"{rel}: conteúdo diferente do pacote original")
        except OSError:  # arquivo travado (antivírus varrendo, sem permissão): nomeia o arquivo
            problemas.append(f"{rel}: não foi possível ler")
    return problemas


def mensagem(problemas: list[str]) -> str:
    linhas = [
        "O COIR não pode abrir: arquivos do programa estão faltando ou foram alterados.",
        "",
        "Arquivos com problema:",
    ]
    linhas += [f"  - {p}" for p in problemas[:MOSTRA_NO_MAXIMO]]
    if len(problemas) > MOSTRA_NO_MAXIMO:
        linhas.append(f"  ... e mais {len(problemas) - MOSTRA_NO_MAXIMO}")
    linhas += [
        "",
        "Como resolver: baixe o COIR-<versão>-windows.zip de novo na página de releases do COIR,",
        "confira o SHA256 com o arquivo .sha256 ao lado dele e extraia numa pasta nova e vazia.",
        "Não copie arquivos de uma instalação para outra.",
    ]
    return "\n".join(linhas)


def avisar(texto: str, janela: bool) -> None:
    if janela and sys.platform == "win32":
        ctypes.windll.user32.MessageBoxW(None, texto, "COIR", MB_ICONERRO)
    else:
        sys.stderr.write(texto + "\n")


def verificar_e_avisar(janela: bool) -> None:
    """Só no programa empacotado: se algo estiver errado, avisa e encerra antes de importar o
    COIR. `janela=True` (COIR.exe, sem console) usa uma caixa de mensagem do Windows."""
    if not getattr(sys, "frozen", False):
        return
    pasta_interna = Path(getattr(sys, "_MEIPASS", Path(sys.executable).parent / "_internal"))
    problemas = conferir(pasta_interna)
    if not problemas:
        return
    avisar(mensagem(problemas), janela)
    raise SystemExit(CODIGO_DE_SAIDA)
