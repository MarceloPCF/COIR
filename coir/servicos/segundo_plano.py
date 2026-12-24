"""O que o COIR atualiza sozinho enquanto a janela segue livre (coleta da B3 ao abrir, tabelas novas
da CVM e do Banco Central): o que está rodando, quanto já andou e como terminou. As tarefas escrevem
daqui, de qualquer thread; a barra do topo (coir.ui.andamento) lê por um temporizador."""

from collections.abc import Iterator
from contextlib import contextmanager
from dataclasses import dataclass, field


@dataclass
class Tarefa:
    texto: str
    feito: int = 0
    total: int = 0  # 0: ainda não se sabe o tamanho
    fim: str = ""  # o que dizer quando terminar (vazio: nada)
    deu_certo: bool = True

    def avancar(self, feito: int, total: int) -> None:
        self.feito, self.total = feito, total

    def terminar(self, fim: str, *, deu_certo: bool = True) -> None:
        self.fim, self.deu_certo = fim, deu_certo


@dataclass
class SegundoPlano:
    tarefas: list[Tarefa] = field(default_factory=list[Tarefa])
    terminadas: list[Tarefa] = field(default_factory=list[Tarefa])  # só as que têm o que dizer

    @contextmanager
    def tarefa(self, texto: str) -> Iterator[Tarefa]:
        """Aparece no topo até o bloco terminar, com ou sem erro."""
        nova = Tarefa(texto)
        self.tarefas.append(nova)
        try:
            yield nova
        finally:
            self.tarefas.remove(nova)
            if nova.fim:
                self.terminadas.append(nova)

    @property
    def atual(self) -> Tarefa | None:
        """A mais recente das que estão rodando."""
        em_curso = [*self.tarefas]  # cópia: outra thread pode tirar a última no meio
        return em_curso[-1] if em_curso else None
