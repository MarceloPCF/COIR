"""O histórico antigo da bolsa que está numa versão anterior do COIR.

Até a 3.1.9, as tabelas da bolsa vinham no programa. Elas têm eventos, proventos e nomes de pregão
que a bolsa não lista mais, e cada computador só coleta o que ela lista hoje (ADR 0006). Aqui o
usuário aponta a pasta do programa antigo, ou o zip que ainda tem, e o COIR acha e confere as
tabelas; quem as junta às em uso é ``coleta_b3.trazer``. Só lê: nada é baixado nem extraído.
"""

import csv
import io
import zipfile
from collections.abc import Callable, Mapping
from dataclasses import dataclass
from datetime import date
from pathlib import Path, PurePosixPath

from coir import referencias
from coir.coleta.local import (
    ARQUIVOS,
    COLUNAS,
    EMISSORES,
    EVENTOS,
    HISTORICO,
    INSTRUMENTOS,
    NOMES,
    PROVENTOS,
    contar,
    linhas_de,
)
from coir.erros import CoirError
from coir.fontes.modelo import B3, partes_da_origem

# onde as tabelas ficam a partir da pasta escolhida: a do programa (ou a que o zip criou, com uma
# pasta COIR dentro), a data/ dela, a pasta de dados com pacote baixado ou com a cópia da 3.1.9
LUGARES = tuple(
    Path(raiz) / lugar
    for raiz in (".", "COIR")
    for lugar in (".", "data", "_internal/data", "referencias/atual", "b3_local/semente")
)
LIMITE = 60 * 1024 * 1024  # bytes das nove tabelas (as da 3.1.9 somam 1,6 MB)
MAIORES = (EMISSORES, EVENTOS, INSTRUMENTOS, NOMES, PROVENTOS, HISTORICO)  # nunca vazias


class HistoricoB3Error(CoirError):
    """A pasta ou o zip não tem as tabelas da bolsa, ou elas não servem; nada mudou."""


@dataclass(frozen=True)
class Achado:
    """As tabelas da bolsa encontradas, já conferidas, para mostrar antes de trazer."""

    tabelas: Mapping[str, str]
    data: date | None  # a do pacote de onde vieram
    eventos: int
    proventos: int

    @property
    def rotulo(self) -> str:
        """De onde veio, como a 3.1.9 escreve em ``semente.txt``."""
        return f"pacote de {self.data:%d/%m/%Y}" if self.data else "versão anterior"


def procurar(origem: Path) -> Achado:
    """As tabelas da bolsa da pasta ou do zip de uma versão anterior (as mais novas, se houver mais
    de um lugar com elas)."""
    try:
        if origem.is_dir():
            achados = _na_pasta(origem)
        elif origem.is_file():
            achados = _no_zip(origem)
        else:
            raise HistoricoB3Error(f"não encontrei {origem}")
    except (OSError, zipfile.BadZipFile, RuntimeError, NotImplementedError) as erro:
        # RuntimeError: zip com senha; NotImplementedError: compressão que o Python não lê
        raise HistoricoB3Error(f"não foi possível ler {origem.name}: {erro}") from erro
    if not achados:
        raise HistoricoB3Error(
            f"não há tabelas da B3 em {origem.name}: escolha a pasta do programa COIR de uma "
            "versão da 3.1.1 à 3.1.9 (a que tem o COIR.exe) ou o zip dela"
        )
    return max(achados, key=lambda a: a.data or date.min)


def _na_pasta(origem: Path) -> list[Achado]:
    achados: list[Achado] = []
    for lugar in LUGARES:
        pasta = origem / lugar
        if not all((pasta / n).is_file() for n in ARQUIVOS):
            continue
        if sum((pasta / n).stat().st_size for n in ARQUIVOS) > LIMITE:
            raise HistoricoB3Error("tabelas grandes demais para serem as do COIR")
        info = referencias.info_pacote(pasta)
        dia = info[1] if info else _data_da_semente(pasta)
        achados.append(_conferir(lambda n, p=pasta: (p / n).read_bytes(), dia))
    return achados


def _data_da_semente(pasta: Path) -> date | None:
    """A da cópia que a 3.1.9 deixou na pasta de dados: "pacote de 11/11/2026"."""
    try:
        texto = pasta.with_name("semente.txt").read_text(encoding="utf-8")
        d, m, a = texto.strip().removeprefix("pacote de ").split("/")
        return date(int(a), int(m), int(d))
    except (OSError, ValueError):
        return None


def _no_zip(origem: Path) -> list[Achado]:
    achados: list[Achado] = []
    with zipfile.ZipFile(origem) as z:
        tamanhos = {i.filename: i.file_size for i in z.infolist()}
        pastas = {PurePosixPath(n).parent for n in tamanhos if n.endswith(f"{EVENTOS}")}
        for pasta in sorted(pastas):
            nomes = {n: str(pasta / n) for n in ARQUIVOS}
            if not all(caminho in tamanhos for caminho in nomes.values()):
                continue
            if sum(tamanhos[c] for c in nomes.values()) > LIMITE:
                raise HistoricoB3Error("tabelas grandes demais para serem as do COIR")
            pacote = str(pasta / referencias.PACOTE)
            info = (referencias.ler_info(z.read(pacote))
                    if tamanhos.get(pacote, LIMITE) < 1024 * 1024 else None)  # fmt: skip
            achados.append(
                _conferir(lambda n, lidos=nomes: z.read(lidos[n]), info[1] if info else None)
            )
    return achados


def _conferir(ler: Callable[[str], bytes], dia: date | None) -> Achado:
    tabelas: dict[str, str] = {}
    for nome in ARQUIVOS:
        try:
            texto = ler(nome).decode("utf-8-sig").replace("\r\n", "\n")
        except UnicodeDecodeError as erro:
            raise HistoricoB3Error(f"{nome}: o arquivo foi alterado ou está danificado") from erro
        if tuple(next(csv.reader(io.StringIO(texto)), ())) != tuple(COLUNAS[nome]):
            raise HistoricoB3Error(
                f"{nome}: colunas de outra versão. Servem as tabelas do COIR 3.1.1 ao 3.1.9"
            )
        tabelas[nome] = texto
    tabelas[EVENTOS] = _so_da_bolsa(tabelas[EVENTOS])
    if vazias := [n for n in MAIORES if not contar(tabelas[n])]:
        raise HistoricoB3Error(f"tabela sem nenhuma linha: {', '.join(vazias)}")
    return Achado(tabelas, dia, contar(tabelas[EVENTOS]),
                  contar(tabelas[PROVENTOS]) + contar(tabelas[HISTORICO]))  # fmt: skip


def _so_da_bolsa(texto: str) -> str:
    """Até a 3.1.2, os eventos dos documentos da CVM vinham na mesma tabela; hoje são do pacote."""
    saida = io.StringIO()
    escritor = csv.DictWriter(saida, COLUNAS[EVENTOS], lineterminator="\n")
    escritor.writeheader()
    escritor.writerows(r for r in linhas_de(texto) if B3 in partes_da_origem(r["origem"] or ""))
    return saida.getvalue()
