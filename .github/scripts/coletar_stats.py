#!/usr/bin/env python3
"""Coleta diária de estatísticas do repositório (tráfego, downloads, métricas).

Uso: coletar_stats.py <pasta-de-saida>
Variáveis: GITHUB_REPOSITORY (owner/repo), STATS_TOKEN (PAT com acesso ao tráfego).
Grava CSVs idempotentes (rodar duas vezes no mesmo dia não duplica linhas).
"""

import csv
import json
import os
import sys
import urllib.error
import urllib.request
from datetime import UTC, datetime
from pathlib import Path

REPO = os.environ["GITHUB_REPOSITORY"]
TOKEN = os.environ["STATS_TOKEN"]
OUT = Path(sys.argv[1] if len(sys.argv) > 1 else "stats-data")
HOJE = datetime.now(UTC).strftime("%Y-%m-%d")
API = "https://api.github.com"
erros = []


def log(mensagem, erro=False):
    (sys.stderr if erro else sys.stdout).write(mensagem + "\n")


def get(caminho):
    req = urllib.request.Request(
        f"{API}/repos/{REPO}{caminho}",
        headers={
            "Authorization": f"Bearer {TOKEN}",
            "Accept": "application/vnd.github+json",
            "X-GitHub-Api-Version": "2022-11-28",
            "User-Agent": "coir-stats",
        },
    )
    with urllib.request.urlopen(req, timeout=30) as r:
        return json.load(r)


def tentar(nome, fn):
    try:
        fn()
        log(f"ok: {nome}")
    except urllib.error.HTTPError as e:
        erros.append(f"{nome}: HTTP {e.code}")
        log(f"ERRO {nome}: HTTP {e.code} {e.reason}", erro=True)
    except Exception as e:  # noqa: BLE001
        erros.append(f"{nome}: {e}")
        log(f"ERRO {nome}: {e}", erro=True)


def mesclar(arquivo, cabecalho, chave_idx, novas):
    """Mescla linhas em um CSV; a chave (colunas chave_idx) é sobrescrita."""
    caminho = OUT / arquivo
    linhas = {}
    if caminho.exists():
        with caminho.open(newline="", encoding="utf-8") as f:
            leitor = csv.reader(f)
            next(leitor, None)
            for linha in leitor:
                linhas[tuple(linha[i] for i in chave_idx)] = linha
    for linha in novas:
        linha = [str(c) for c in linha]
        linhas[tuple(linha[i] for i in chave_idx)] = linha
    with caminho.open("w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(cabecalho)
        w.writerows(sorted(linhas.values()))


def tipo_asset(tag, nome):
    if tag.startswith("referencias"):
        return "referencias"
    if nome.endswith(".sha256"):
        return "sha256"
    if nome == "COIR-windows.zip":
        return "alias"
    if nome.startswith("COIR-update-"):
        return "atualizacao"
    return "app"


def trafego(rota, arquivo, campo):
    dados = get(f"/traffic/{rota}")
    novas = [[d["timestamp"][:10], d["count"], d["uniques"]] for d in dados[campo]]
    mesclar(arquivo, ["data", "total", "unicos"], [0], novas)


def downloads():
    pagina, novas = 1, []
    while True:
        rels = get(f"/releases?per_page=100&page={pagina}")
        if not rels:
            break
        for r in rels:
            for a in r["assets"]:
                novas.append(
                    [
                        HOJE,
                        r["tag_name"],
                        r["published_at"][:10],
                        a["name"],
                        tipo_asset(r["tag_name"], a["name"]),
                        a["download_count"],
                    ]
                )
        pagina += 1
    mesclar(
        "downloads.csv",
        ["coleta", "tag", "publicada", "arquivo", "tipo", "downloads_acumulados"],
        [0, 1, 3],
        novas,
    )


def repo():
    d = get("")
    mesclar(
        "repo.csv",
        ["data", "estrelas", "forks", "watchers", "issues_abertas"],
        [0],
        [
            [
                HOJE,
                d["stargazers_count"],
                d["forks_count"],
                d["subscribers_count"],
                d["open_issues_count"],
            ]
        ],
    )


def referrers():
    dados = get("/traffic/popular/referrers")
    novas = [[HOJE, r["referrer"], r["count"], r["uniques"]] for r in dados]
    mesclar("referrers.csv", ["coleta", "origem", "total_14d", "unicos_14d"], [0, 1], novas)


def paths():
    novas = [[HOJE, p["path"], p["count"], p["uniques"]] for p in get("/traffic/popular/paths")]
    mesclar("paths.csv", ["coleta", "caminho", "total_14d", "unicos_14d"], [0, 1], novas)


OUT.mkdir(parents=True, exist_ok=True)
tentar("visitas", lambda: trafego("views", "visitas.csv", "views"))
tentar("clones", lambda: trafego("clones", "clones.csv", "clones"))
tentar("downloads", downloads)
tentar("repo", repo)
tentar("origens", referrers)
tentar("caminhos", paths)

if erros:
    log("Falhas: " + "; ".join(erros), erro=True)
    sys.exit(1)
