# pyright: reportMissingImports=false, reportInvalidTypeForm=false
# o grupo videos (numpy, imageio-ffmpeg) é opcional: sem ele, o pyright não acusa a falta
"""Trilha sonora original dos vídeos, composta por síntese (sem amostras nem músicas de terceiros).

Perfil do COIR: sóbrio, tecnológico e confiável. Piano elétrico (FM) em arpejo, colchão de
acordes, baixo e bateria leve; introdução só com acordes, seções com e sem bateria e um final
que se apaga junto com a tela de encerramento. Determinística: o mesmo estilo e a mesma duração
dão os mesmos bytes, então o vídeo pode ser refeito sem mudar a música.

Uso direto (para ouvir): uv run --group videos python -m tools.videos.trilha 45 lofi saida.wav
"""

import sys
import wave
from dataclasses import dataclass
from pathlib import Path

import numpy as np
from numpy.typing import NDArray

TAXA = 48_000
Sinal = NDArray[np.float64]


@dataclass(frozen=True)
class Estilo:
    nome: str
    bpm: float
    tonica: int  # MIDI da tônica (oitava do baixo)
    progressao: tuple[tuple[int, ...], ...]  # acordes em semitons acima da tônica
    arpejo: tuple[int, ...]  # índices das notas do acorde em cada colcheia
    arranjo: str = "arpejo"  # arpejo | lofi | synth | ambiente | marimba | bossa
    rotulo: str = ""


# I - vi - IV - V e variações, com sétimas e nonas (som "produto", sem melancolia)
ESTILOS = (
    Estilo("claro", 96, 38, ((0, 4, 7, 11), (9, 12, 16, 19), (5, 9, 12, 16), (7, 11, 14, 17)),
           (0, 1, 2, 3, 2, 1, 2, 3)),
    Estilo("firme", 102, 41, ((0, 4, 7, 14), (7, 11, 14, 17), (9, 12, 16, 19), (5, 9, 12, 16)),
           (0, 2, 1, 3, 0, 2, 1, 3)),
    Estilo("calmo", 88, 36, ((0, 4, 7, 11), (5, 9, 12, 16), (2, 5, 9, 12), (7, 11, 14, 17)),
           (0, 1, 2, 1, 3, 2, 1, 2)),
    Estilo("leve", 100, 43, ((0, 4, 7, 11), (4, 7, 11, 14), (9, 12, 16, 19), (5, 9, 12, 16)),
           (0, 2, 3, 2, 1, 2, 3, 2)),
    # outros arranjos: entram na alternância semanal só se estiverem em ROTACAO
    Estilo("lofi", 80, 40, ((5, 9, 12, 16), (4, 7, 11, 14), (2, 5, 9, 12, 16), (0, 4, 7, 11)),
           (), "lofi", "lo-fi: piano elétrico em acordes, batida lenta com swing e vinil"),
    Estilo("synth", 108, 33, ((0, 3, 7, 12), (8, 12, 15, 20), (3, 7, 10, 15), (10, 14, 17, 22)),
           (), "synth", "synthwave: sintetizadores, baixo pulsante e batida eletrônica"),
    Estilo("ambiente", 72, 36, ((0, 4, 7, 14), (7, 11, 14, 19), (9, 12, 16, 21), (5, 9, 12, 19)),
           (), "ambiente", "piano e ambiente: piano suave com cordas sintéticas, sem bateria"),
    Estilo("marimba", 116, 41, ((0, 4, 7, 12), (7, 11, 14, 19), (9, 12, 16, 21), (5, 9, 12, 17)),
           (), "marimba", "corporativo animado: marimba, palmas e shaker"),
    Estilo("bossa", 132, 38, ((0, 4, 7, 11, 14), (2, 5, 9, 12), (7, 11, 14, 17), (0, 4, 7, 11)),
           (), "bossa", "bossa nova: violão de náilon, baixo e percussão leve"),
)  # fmt: skip
ROTACAO = ("synth", "marimba")  # alternam por semana quando o roteiro não fixa um estilo


def indice(estilo: int | str) -> int:
    """O índice do estilo pelo número ou pelo nome ('lofi')."""
    if isinstance(estilo, str) and not estilo.isdigit():
        nomes = [e.nome for e in ESTILOS]
        if estilo not in nomes:
            raise ValueError(f"estilo de trilha desconhecido: {estilo} (há {', '.join(nomes)})")
        return nomes.index(estilo)
    return int(estilo) % len(ESTILOS)


def _hz(midi: float) -> float:
    return 440.0 * 2 ** ((midi - 69) / 12)


def _t(segundos: float) -> Sinal:
    return np.arange(int(segundos * TAXA)) / TAXA


def _somar(destino: Sinal, som: Sinal, inicio: float) -> None:
    i = int(inicio * TAXA)
    if i >= len(destino):
        return
    fim = min(len(destino), i + len(som))
    destino[i:fim] += som[: fim - i]


def _passa_baixa(x: Sinal, corte: float) -> Sinal:
    """Passa-baixa de um polo (suaviza o brilho do colchão)."""
    a = np.exp(-2 * np.pi * corte / TAXA)
    y = np.empty_like(x)
    acc = 0.0
    for i, v in enumerate(x):  # vetorizar não compensa a clareza; roda uma vez por voz
        acc = (1 - a) * v + a * acc
        y[i] = acc
    return y


def _piano(midi: float, dur: float = 1.4, brilho: float = 1.8, queda: float = 3.2) -> Sinal:
    """Piano elétrico por FM: brilho que cai rápido, corpo que dura."""
    t = _t(dur)
    f = _hz(midi)
    mod = brilho * np.exp(-t * 7) + 0.25
    som = np.sin(2 * np.pi * f * t + mod * np.sin(2 * np.pi * f * t))
    env = np.minimum(t / 0.004, 1) * np.exp(-t * queda)
    return som * env


def _colchao(notas: tuple[int, ...], dur: float, desafina: float) -> Sinal:
    t = _t(dur)
    som = np.zeros_like(t)
    for n in notas:
        f = _hz(n) * 2 ** (desafina / 1200)
        for h in range(1, 6):
            som += np.sin(2 * np.pi * f * h * t) / h**1.6
    env = np.minimum(t / 0.6, 1) * np.minimum((dur - t) / 0.5, 1).clip(0, 1)
    return som * env * (1 + 0.08 * np.sin(2 * np.pi * 0.35 * t)) / len(notas)


def _baixo(midi: int, dur: float) -> Sinal:
    t = _t(dur)
    f = _hz(midi)
    som = np.sin(2 * np.pi * f * t) + 0.25 * np.sin(4 * np.pi * f * t)
    return som * np.minimum(t / 0.01, 1) * np.exp(-t * 1.8) * np.minimum((dur - t) / 0.05, 1)


def _bumbo() -> Sinal:
    t = _t(0.35)
    fase = 2 * np.pi * np.cumsum(45 + 85 * np.exp(-t * 30)) / TAXA
    return np.sin(fase) * np.exp(-t * 14)


def _ruido(dur: float, semente: int) -> Sinal:
    return np.random.default_rng(semente).uniform(-1, 1, int(dur * TAXA))


def _chimbal(semente: int) -> Sinal:
    r = _ruido(0.08, semente)
    agudo = np.diff(r, prepend=0)  # tira o grave
    return agudo * np.exp(-_t(0.08) * 70)


def _caixa(semente: int) -> Sinal:
    t = _t(0.25)
    r = _ruido(0.25, semente)
    corpo = np.sin(2 * np.pi * 185 * t) * np.exp(-t * 30)
    return (0.6 * np.diff(r, prepend=0) + corpo) * np.exp(-t * 18)


def _reverb(x: Sinal, segundos: float = 1.8) -> Sinal:
    """Reverberação por convolução com uma cauda de ruído que decai (FFT)."""
    cauda = _ruido(segundos, 7) * np.exp(-_t(segundos) * 3.5)
    cauda[0] = 0
    n = len(x) + len(cauda)
    tam = 1 << (n - 1).bit_length()
    y = np.fft.irfft(np.fft.rfft(x, tam) * np.fft.rfft(cauda, tam), tam)[: len(x)]
    return y / (np.abs(cauda).sum() ** 0.5 * 4)


# ---- vozes dos outros arranjos ----


def _filtro(x: Sinal, corte: float, ordem: int = 2, alta: bool = False) -> Sinal:
    """Passa-baixa (ou passa-alta) de fase zero, no domínio da frequência."""
    n = 1 << (len(x) - 1).bit_length()
    f = np.fft.rfftfreq(n, 1 / TAXA)
    g = 1 / np.sqrt(1 + (f / corte) ** (2 * ordem))
    if alta:
        g = np.sqrt(1 - g**2)
    return np.fft.irfft(np.fft.rfft(x, n) * g, n)[: len(x)]


def _violao(midi: float, dur: float = 1.8, semente: int = 0) -> Sinal:
    """Corda dedilhada (Karplus-Strong) com ataque suave, timbre de náilon."""
    f = _hz(midi)
    p = max(2, round(TAXA / f))
    total = int(dur * TAXA)
    y = np.zeros(total + p + 1)
    exc = np.random.default_rng(semente).uniform(-1, 1, p + 1)
    y[: p + 1] = np.convolve(exc, np.ones(4) / 4, mode="same")  # menos brilho: náilon
    d = 10 ** (-1.6 / (1.4 * f))  # cai cerca de 30 dB em 1,4 s
    s = p + 1
    while s < len(y):
        e = min(s + p, len(y))
        k = e - s
        y[s:e] = d * 0.5 * (y[s - p : s - p + k] + y[s - p - 1 : s - p - 1 + k])
        s = e
    t = _t(dur)
    return y[:total] * np.minimum(t / 0.002, 1) * np.minimum((dur - t) / 0.05, 1)


def _marimba(midi: float, dur: float = 0.7) -> Sinal:
    t = _t(dur)
    f = _hz(midi)
    som = (np.sin(2 * np.pi * f * t) * np.exp(-t * 7)
           + 0.35 * np.sin(2 * np.pi * f * 3.93 * t) * np.exp(-t * 22)
           + 0.12 * np.sin(2 * np.pi * f * 9.2 * t) * np.exp(-t * 45))  # fmt: skip
    return som * np.minimum(t / 0.002, 1)


def _pluck(midi: float, dur: float = 0.4, abertura: float = 6.0) -> Sinal:
    """Serrote com filtro que fecha (os harmônicos altos caem antes)."""
    t = _t(dur)
    f = _hz(midi)
    som = np.zeros_like(t)
    for h in range(1, 30):
        if f * h > 9000:
            break
        som += np.sin(2 * np.pi * f * h * t) / h * np.exp(-t * (4 + abertura * h))
    return som * np.minimum(t / 0.003, 1) * np.minimum((dur - t) / 0.02, 1)


def _serra(notas: tuple[int, ...], dur: float, desafina: float) -> Sinal:
    """Colchão de serrotes desafinados (synthwave)."""
    t = _t(dur)
    som = np.zeros_like(t)
    for n in notas:
        f = _hz(n) * 2 ** (desafina / 1200)
        for h in range(1, 24):
            if f * h > 7000:
                break
            som += np.sin(2 * np.pi * f * h * t + h) / h
    env = np.minimum(t / 0.25, 1) * np.minimum((dur - t) / 0.3, 1).clip(0, 1)
    return som * env / len(notas)


def _palmas(semente: int) -> Sinal:
    t = _t(0.3)
    r = np.diff(_ruido(0.3, semente), prepend=0)
    env = 0.6 * np.exp(-t * 14)
    for d in (0.0, 0.011, 0.023):
        env = env + (t >= d) * np.exp(-(t - d).clip(0) * 160)
    return r * env


def _shaker(semente: int) -> Sinal:
    r = np.diff(np.diff(_ruido(0.07, semente), prepend=0), prepend=0)
    t = _t(0.07)
    return r * np.minimum(t / 0.01, 1) * np.exp(-t * 55)


def _aro(semente: int) -> Sinal:
    """Batida no aro da caixa (rim click)."""
    t = _t(0.06)
    ruido = np.diff(_ruido(0.06, semente), prepend=0)
    return (np.sin(2 * np.pi * 1750 * t) + 0.5 * ruido) * np.exp(-t * 110)


def _vinil(segundos: float) -> Sinal:
    rng = np.random.default_rng(11)
    total = int(segundos * TAXA)
    x = _filtro(rng.normal(0, 1, total), 6000) * 0.012
    for i in rng.integers(0, total, int(segundos * 9)):
        x[i] += rng.uniform(-0.25, 0.25)
    return _filtro(x, 300, alta=True)


def _abafar(t0: float, total: int, batida: float, profundidade: float = 0.55) -> Sinal:
    """Envelope de 'sidechain': o volume afunda a cada batida e volta."""
    env = np.ones(total)
    janela = int(batida * TAXA)
    queda = 1 - profundidade * np.exp(-_t(batida) / 0.09)
    i = int(t0 * TAXA)
    while i < total:
        k = min(janela, total - i)
        env[i : i + k] = np.minimum(env[i : i + k], queda[:k])
        i += janela
    return env


def _vozes(segundos: float) -> dict[str, Sinal]:
    return {k: np.zeros(int(segundos * TAXA)) for k in ("L", "R", "bat", "baixo", "extra")}


def _lofi(e: Estilo, segundos: float) -> tuple[Sinal, Sinal]:
    b = 60 / e.bpm
    cp = 4 * b
    v = _vozes(segundos)
    final = segundos - 3.0
    escala = (0, 2, 4, 7, 9, 12, 14, 16)
    for c in range(int(np.ceil(segundos / cp))):
        ini = c * cp
        acorde = e.progressao[c % len(e.progressao)]
        notas = [e.tonica + 24 + n for n in acorde]
        for pos, vol in ((0.0, 0.8), (1.5, 0.5)):
            for k, n in enumerate(notas):
                som = _piano(n, 2.6, brilho=0.8, queda=1.4) * vol
                t0 = ini + pos * b + k * 0.02
                _somar(v["L" if k % 2 == 0 else "R"], som, t0)
                _somar(v["R" if k % 2 == 0 else "L"], som * 0.5, t0 + 0.011)
        if c >= 2 and c % 2 == 1 and ini < final:
            rng = np.random.default_rng(c * 7 + 3)
            for pos in (0.5, 1.5, 2.0, 3.0):
                if rng.random() < 0.25:
                    continue
                nota = e.tonica + 48 + escala[int(rng.integers(0, len(escala)))]
                som = _piano(nota, 1.8, brilho=1.2, queda=2.0) * 0.45
                _somar(v["L"], som, ini + pos * b)
                _somar(v["R"], som, ini + pos * b + 0.015)
        if c < 1 or ini >= final:
            continue
        raiz = e.tonica + acorde[0] % 12
        _somar(v["baixo"], _baixo(raiz, 1.4 * b), ini)
        _somar(v["baixo"], _baixo(raiz, 1.2 * b) * 0.8, ini + 2.5 * b)
        if c % 8 == 7:
            continue
        for pos in (0.0, 2.5) + ((3.75,) if c % 2 else ()):
            _somar(v["bat"], _bumbo() * 0.9, ini + pos * b)
        for pos in (1, 3):
            _somar(v["bat"], _caixa(c * 4 + pos) * 0.3, ini + pos * b)
        for i in range(8):
            atraso = b / 2 * 0.2 if i % 2 else 0.0  # swing
            vol = 0.16 if i % 2 == 0 else 0.09
            _somar(v["bat"], _chimbal(c * 8 + i) * vol, ini + i * b / 2 + atraso)
    bat = _filtro(v["bat"], 3500)
    vinil = _vinil(segundos)
    molhado = _reverb(v["L"] + v["R"], 2.2)
    esq = 0.25 * v["L"] + 0.32 * v["baixo"] + 0.3 * bat + vinil + 0.1 * molhado
    dir_ = 0.25 * v["R"] + 0.32 * v["baixo"] + 0.3 * bat + vinil + 0.1 * molhado
    return _filtro(esq, 5200), _filtro(dir_, 5200)


def _synth(e: Estilo, segundos: float) -> tuple[Sinal, Sinal]:
    b = 60 / e.bpm
    cp = 4 * b
    v = _vozes(segundos)
    total = len(v["L"])
    final = segundos - 3.0
    for c in range(int(np.ceil(segundos / cp))):
        ini = c * cp
        acorde = e.progressao[c % len(e.progressao)]
        notas = tuple(e.tonica + 24 + n for n in acorde)
        _somar(v["L"], _serra(notas, cp + 0.4, -9), ini)
        _somar(v["R"], _serra(notas, cp + 0.4, +9), ini)
        if c >= 2 and ini < final:
            for i in range(16):
                nota = e.tonica + 36 + acorde[(i * 3) % len(acorde)] + (12 if i % 8 == 7 else 0)
                vol = 0.8 if i % 4 == 0 else 0.55
                _somar(v["extra"], _pluck(nota, 0.3, 5.0) * vol, ini + i * b / 4)
        if c < 1 or ini >= final:
            continue
        raiz = e.tonica + 12 + acorde[0] % 12
        for i in range(8):
            nota = raiz + (12 if i % 4 == 3 else 0)
            _somar(v["baixo"], _pluck(nota, b / 2, 3.0), ini + i * b / 2)
        if c % 8 == 7:
            continue
        for k in range(4):
            _somar(v["bat"], _bumbo(), ini + k * b)
            _somar(v["bat"], _chimbal(c * 8 + k) * 0.35, ini + k * b + b / 2)
            if k in (1, 3):
                _somar(v["bat"], _palmas(c * 4 + k) * 0.35, ini + k * b)
    duck = _abafar(cp, total, b)
    pad_l, pad_r = _filtro(v["L"], 2200) * duck, _filtro(v["R"], 2200) * duck
    baixo = _filtro(v["baixo"], 900) * duck
    arp = v["extra"]
    eco = np.zeros(total)
    atraso = int(0.75 * b * TAXA)
    eco[atraso:] = arp[:-atraso] * 0.4
    molhado = _reverb(pad_l + pad_r + arp, 2.4)
    comum = 0.3 * baixo + 0.3 * v["bat"] + 0.12 * molhado
    return (0.2 * pad_l + 0.16 * arp + 0.1 * eco + comum,
            0.2 * pad_r + 0.1 * arp + 0.16 * eco + comum)  # fmt: skip


def _ambiente(e: Estilo, segundos: float) -> tuple[Sinal, Sinal]:
    b = 60 / e.bpm
    cp = 4 * b
    v = _vozes(segundos)
    total = len(v["L"])
    cordas_l, cordas_r = np.zeros(total), np.zeros(total)
    for c in range(int(np.ceil(segundos / cp))):
        ini = c * cp
        acorde = e.progressao[c % len(e.progressao)]
        notas = tuple(e.tonica + 24 + n for n in acorde)
        _somar(cordas_l, _colchao(notas, cp + 1.2, -7), ini)
        _somar(cordas_r, _colchao(notas, cp + 1.2, +7), ini)
        raiz = e.tonica + 12 + acorde[0] % 12
        _somar(v["baixo"], _baixo(raiz, cp) * 0.7, ini)
        for k, n in enumerate(notas[:3]):
            som = _piano(n, 3.5, brilho=0.6, queda=1.0) * 0.5
            _somar(v["L" if k % 2 else "R"], som, ini + k * 0.03)
        if c < 1:
            continue
        rng = np.random.default_rng(c * 5 + 1)
        for pos in (0.0, 1.0, 2.0, 3.0):
            if pos and rng.random() < 0.35:
                continue
            nota = e.tonica + 48 + acorde[int(rng.integers(0, len(acorde)))]
            som = _piano(nota, 3.0, brilho=0.7, queda=1.3) * 0.55
            _somar(v["L"], som, ini + pos * b)
            _somar(v["R"], som * 0.8, ini + pos * b + 0.02)
    cordas_l, cordas_r = _filtro(cordas_l, 1800), _filtro(cordas_r, 1800)
    molhado = _reverb(v["L"] + v["R"] + cordas_l + cordas_r, 3.2)
    comum = 0.25 * v["baixo"] + 0.2 * molhado
    return 0.26 * v["L"] + 0.2 * cordas_l + comum, 0.26 * v["R"] + 0.2 * cordas_r + comum


def _marimbas(e: Estilo, segundos: float) -> tuple[Sinal, Sinal]:
    b = 60 / e.bpm
    cp = 4 * b
    v = _vozes(segundos)
    final = segundos - 3.0
    padrao = (0, 2, 1, 3, 2, 0, 3, 1)  # ostinato em colcheias, com síncope
    toca = (1, 0, 1, 1, 0, 1, 1, 0)
    for c in range(int(np.ceil(segundos / cp))):
        ini = c * cp
        acorde = e.progressao[c % len(e.progressao)]
        notas = tuple(e.tonica + 24 + n for n in acorde)
        _somar(v["extra"], _colchao(notas, cp + 0.5, 0), ini)
        for i, idx in enumerate(padrao):
            if not toca[i] and c % 2 == 0:
                continue
            nota = e.tonica + 36 + acorde[idx % len(acorde)]
            _somar(v["L" if i % 2 == 0 else "R"], _marimba(nota) * 0.8, ini + i * b / 2)
            _somar(v["R" if i % 2 == 0 else "L"], _marimba(nota) * 0.35, ini + i * b / 2 + 0.014)
        if c < 1 or ini >= final:
            continue
        raiz = e.tonica + acorde[0] % 12
        for pos in (0.0, 1.5, 2.0, 3.5):
            _somar(v["baixo"], _baixo(raiz, 0.45 * b), ini + pos * b)
        if c % 8 == 7:
            continue
        for k in range(4):
            if k in (0, 2):
                _somar(v["bat"], _bumbo() * 0.85, ini + k * b)
            else:
                _somar(v["bat"], _palmas(c * 4 + k) * 0.4, ini + k * b)
        for i in range(16):
            _somar(v["bat"], _shaker(c * 16 + i) * (0.22 if i % 2 else 0.12), ini + i * b / 4)
    pad = _filtro(v["extra"], 1500)
    molhado = _reverb(v["L"] + v["R"] + pad, 1.6)
    comum = 0.1 * pad + 0.24 * v["baixo"] + 0.3 * _filtro(v["bat"], 6500) + 0.1 * molhado
    return 0.24 * v["L"] + comum, 0.24 * v["R"] + comum


def _bossa(e: Estilo, segundos: float) -> tuple[Sinal, Sinal]:
    b = 60 / e.bpm
    cp = 4 * b
    v = _vozes(segundos)
    final = segundos - 3.0
    batidas = {0: (0, 3, 6), 1: (2, 5)}  # a batida do violão em dois compassos (colcheias)
    for c in range(int(np.ceil(segundos / cp))):
        ini = c * cp
        acorde = e.progressao[(c // 2) % len(e.progressao)]  # um acorde a cada dois compassos
        notas = [e.tonica + 24 + n for n in acorde]
        _somar(v["extra"], _colchao(tuple(notas), cp + 0.5, 0), ini)
        for i in batidas[c % 2]:
            for k, n in enumerate(notas[1:]):
                som = _violao(n + 12, 1.2, semente=c * 31 + i * 5 + k) * (0.7 if i else 0.85)
                _somar(v["L" if k % 2 else "R"], som, ini + i * b / 2 + k * 0.008)
        raiz = e.tonica + 12 + acorde[0] % 12
        quinta = raiz + 7 - (12 if raiz + 7 > e.tonica + 24 else 0)
        _somar(v["baixo"], _violao(raiz, 1.4, semente=c), ini)
        _somar(v["baixo"], _violao(quinta, 1.4, semente=c + 100), ini + 2 * b)
        if c < 2 or ini >= final:
            continue
        for i in range(8):
            _somar(v["bat"], _shaker(c * 8 + i) * (0.2 if i % 2 else 0.12), ini + i * b / 2)
        for i in batidas[c % 2]:
            _somar(v["bat"], _aro(c * 8 + i) * 0.22, ini + i * b / 2)
        _somar(v["bat"], _bumbo() * 0.45, ini)
        _somar(v["bat"], _bumbo() * 0.35, ini + 2 * b)
    pad = _filtro(v["extra"], 1200)
    molhado = _reverb(v["L"] + v["R"] + pad, 1.8)
    comum = 0.08 * pad + 0.38 * v["baixo"] + 0.3 * _filtro(v["bat"], 5000) + 0.1 * molhado
    esq, dir_ = 0.35 * v["L"] + comum, 0.35 * v["R"] + comum
    return _filtro(esq, 6500), _filtro(dir_, 6500)


ARRANJOS = {"lofi": _lofi, "synth": _synth, "ambiente": _ambiente, "marimba": _marimbas,
            "bossa": _bossa}  # fmt: skip


def compor(segundos: float, estilo: int | str = 0) -> NDArray[np.float32]:
    """Trilha estéreo (amostras x 2, float32, -1..1) com a duração pedida."""
    e = ESTILOS[indice(estilo)]
    if e.arranjo != "arpejo":
        return _masterizar(*ARRANJOS[e.arranjo](e, segundos), segundos)
    batida = 60 / e.bpm
    compasso = 4 * batida
    total = int(segundos * TAXA)
    vozes = ("pianoL", "pianoR", "colchaoL", "colchaoR", "baixo", "bateria")
    canais = {k: np.zeros(total) for k in vozes}
    compassos = int(np.ceil(segundos / compasso)) + 1
    final = segundos - 3.0  # os últimos 3 s: só acordes e piano, apagando
    for c in range(compassos):
        ini = c * compasso
        if ini >= segundos:
            break
        acorde = e.progressao[c % len(e.progressao)]
        notas = tuple(e.tonica + 24 + n for n in acorde)
        _somar(canais["colchaoL"], _colchao(notas, compasso + 0.6, -5), ini)
        _somar(canais["colchaoR"], _colchao(notas, compasso + 0.6, +5), ini)
        intro = c < 2
        pausa = c % 8 == 7  # um compasso sem bateria a cada oito
        for i, idx in enumerate(e.arpejo):
            if intro and i % 2:  # na introdução, só as semínimas
                continue
            t0 = ini + i * batida / 2
            nota = e.tonica + 36 + acorde[idx % len(acorde)] + (12 if c % 4 == 3 and i == 7 else 0)
            som = _piano(nota) * (0.9 if i % 2 == 0 else 0.7)
            _somar(canais["pianoL" if i % 2 == 0 else "pianoR"], som, t0)
            _somar(canais["pianoR" if i % 2 == 0 else "pianoL"], som * 0.45, t0 + 0.012)
        if intro or ini >= final:
            continue
        raiz = e.tonica + acorde[0] % 12
        _somar(canais["baixo"], _baixo(raiz, 2 * batida), ini)
        _somar(canais["baixo"], _baixo(raiz, 2 * batida) * 0.8, ini + 2 * batida)
        if pausa:
            continue
        for b in range(4):
            t0 = ini + b * batida
            if b in (0, 2):
                _somar(canais["bateria"], _bumbo(), t0)
            if b in (1, 3):
                _somar(canais["bateria"], _caixa(c * 4 + b) * 0.35, t0)
            _somar(canais["bateria"], _chimbal(c * 8 + b) * 0.18, t0 + batida / 2)
            if b == 1 and c % 2:
                _somar(canais["bateria"], _bumbo() * 0.6, t0 + batida / 2)
    colchao_l = _passa_baixa(canais["colchaoL"], 1400)
    colchao_r = _passa_baixa(canais["colchaoR"], 1400)
    molhado = _reverb(canais["pianoL"] + canais["pianoR"] + colchao_l + colchao_r)
    esquerda = (0.22 * canais["pianoL"] + 0.16 * colchao_l + 0.30 * canais["baixo"]
                + 0.32 * canais["bateria"] + 0.12 * molhado)  # fmt: skip
    direita = (0.22 * canais["pianoR"] + 0.16 * colchao_r + 0.30 * canais["baixo"]
               + 0.32 * canais["bateria"] + 0.12 * molhado)  # fmt: skip
    return _masterizar(esquerda, direita, segundos)


def _masterizar(esquerda: Sinal, direita: Sinal, segundos: float) -> NDArray[np.float32]:
    """Entrada e saída suaves, volume perto de -14 LUFS e limitador macio."""
    total = len(esquerda)
    mix = np.stack([esquerda, direita], axis=1)
    t = np.arange(total) / TAXA
    entrada = np.minimum(t / 0.8, 1)
    saida = np.clip((segundos - t) / 2.5, 0, 1) ** 1.5
    mix *= (entrada * saida)[:, None]
    rms = float(np.sqrt(np.mean(mix**2))) or 1.0
    mix *= 10 ** (-17 / 20) / rms  # cerca de -17 dBFS RMS: presente sem cansar
    return np.tanh(mix * 1.1).astype(np.float32) * 0.95


def gravar_wav(destino: Path, amostras: NDArray[np.float32]) -> None:
    pcm = (np.clip(amostras, -1, 1) * 32767).astype("<i2")
    with wave.open(str(destino), "wb") as w:
        w.setnchannels(2)
        w.setsampwidth(2)
        w.setframerate(TAXA)
        w.writeframes(pcm.tobytes())


if __name__ == "__main__":
    gravar_wav(Path(sys.argv[3]), compor(float(sys.argv[1]), sys.argv[2]))
