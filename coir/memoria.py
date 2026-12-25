"""Ajuste do coletor de memória do Python para o jeito do COIR.

O COIR guarda dezenas de milhares de objetos pequenos (notas, operações, movimentos) que vivem
enquanto a tela usa, e quase nenhum forma ciclo. No padrão, o Python percorre todos eles de novo a
cada poucos milhares criados: era de 10% a 15% do tempo dos cálculos (medição de 25/12/2026).
"""

import gc

LIMIARES = (50_000, 20, 100)


def ajustar() -> None:
    """Uma vez, com o programa já carregado: os módulos saem da ronda, e a coleta (que continua)
    acontece com menos frequência."""
    gc.collect()
    gc.freeze()
    gc.set_threshold(*LIMIARES)
