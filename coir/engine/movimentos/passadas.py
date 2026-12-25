# pyright: reportPrivateUsage=false
# (os nomes com _ são internos do pacote, usados entre os arquivos dele)
"""As passadas do livro já feitas para as mesmas notas e eventos.

Apuração, carteira, movimentos, opções e relatórios percorrem o mesmo livro inteiro até a mesma
data. Quem tem a leitura do banco na mão (o serviço) guarda junto dela um ``Passadas`` e o passa às
funções do pacote: a primeira percorre, as outras reaproveitam. O resultado é o de sempre; muda só
quantas vezes o motor percorre o livro.
"""

from collections.abc import Callable
from datetime import date
from decimal import Decimal
from threading import RLock

from coir.domain.fiscal import AtivoIsolado, Evento, NotaMotor, Visao
from coir.domain.parametros import ParametrosFiscais
from coir.engine.movimentos.livro import Chave, Livro

Foto = list[tuple[Chave, Decimal, Decimal]]  # posições abertas: chave, quantidade e custo
Percorrer = Callable[[list[AtivoIsolado], dict[date, Foto]], Livro]
_Chave = tuple[Visao, date, int, tuple[int, ...], tuple[int, ...]]


class _Feita:
    """Uma passada e o que ela leu: as referências mantêm vivos os objetos da chave (``id``)."""

    def __init__(
        self, livro: Livro, isolados: list[AtivoIsolado], fotos: dict[date, Foto], lido: object
    ) -> None:
        self.livro, self.isolados, self.fotos, self.lido = livro, isolados, fotos, lido


class Passadas:
    """Guarda as últimas passadas. A chave são os próprios objetos lidos (imutáveis), a data, a
    visão e os parâmetros: outra nota, outro evento ou outra tabela é outra passada."""

    GUARDADAS = 8

    def __init__(self) -> None:
        self._feitas: dict[_Chave, _Feita] = {}
        self._trava = RLock()

    def obter(
        self, notas: list[NotaMotor], eventos: list[Evento], parametros: ParametrosFiscais,
        ate: date, visao: Visao, isolados: list[AtivoIsolado], fotos: dict[date, Foto],
        percorrer: Percorrer,
    ) -> Livro:  # fmt: skip
        """O livro até ``ate``; completa ``isolados`` e ``fotos`` como a passada faria. O livro é
        compartilhado: quem recebe não altera. A passada que falha não fica guardada."""
        chave = (visao, ate, id(parametros), tuple(map(id, notas)), tuple(map(id, eventos)))
        with self._trava:
            feita = self._feitas.pop(chave, None)
            if feita is None or not fotos.keys() <= feita.fotos.keys():
                # a carteira do fim do ano anterior sai junto: é a que os relatórios pedem depois
                tiradas: dict[date, Foto] = {date(ate.year - 1, 12, 31): []} if ate.year > 1 else {}
                tiradas |= {d: [] for d in (*fotos, *(feita.fotos if feita else ()))}
                proprios: list[AtivoIsolado] = []
                livro = percorrer(proprios, tiradas)
                feita = _Feita(livro, proprios, tiradas, (notas, eventos, parametros))
            self._feitas[chave] = feita  # a mais recente no fim
            while len(self._feitas) > self.GUARDADAS:
                del self._feitas[next(iter(self._feitas))]
        isolados += feita.isolados
        for dia in fotos:
            fotos[dia] = feita.fotos[dia]
        return feita.livro
