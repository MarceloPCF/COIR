"""Trilha sonora original dos vídeos, composta por síntese (sem amostras nem músicas de terceiros).

Perfil do COIR: sóbrio, tecnológico e confiável. Piano elétrico (FM) em arpejo, colchão de
acordes, baixo e bateria leve; introdução só com acordes, seções com e sem bateria e um final
que se apaga junto com a tela de encerramento. Determinística: o mesmo estilo e a mesma duração
dão os mesmos bytes, então o vídeo pode ser refeito sem mudar a música.

Uso direto (para ouvir): uv run --group videos python -m tools.videos.trilha 45 0 saida.wav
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
)  # fmt: skip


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


def _piano(midi: float, dur: float = 1.4) -> Sinal:
    """Piano elétrico por FM: brilho que cai rápido, corpo que dura."""
    t = _t(dur)
    f = _hz(midi)
    indice = 1.8 * np.exp(-t * 7) + 0.25
    som = np.sin(2 * np.pi * f * t + indice * np.sin(2 * np.pi * f * t))
    env = np.minimum(t / 0.004, 1) * np.exp(-t * 3.2)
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


def compor(segundos: float, estilo: int = 0) -> NDArray[np.float32]:
    """Trilha estéreo (amostras x 2, float32, -1..1) com a duração pedida."""
    e = ESTILOS[estilo % len(ESTILOS)]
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
    gravar_wav(Path(sys.argv[3]), compor(float(sys.argv[1]), int(sys.argv[2])))
