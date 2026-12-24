"""O que está em dia e o que está velho: a versão do programa, as tabelas da CVM e do Banco Central,
as da bolsa e o histórico antigo dela. A mesma resposta serve ao selo da tela Atualizações e ao
aviso do sino e do Painel. Puro: quem lê a data de hoje e a configuração é o ``Estado``."""

from collections.abc import Collection
from dataclasses import dataclass
from datetime import date, timedelta

from coir.servicos.coleta_b3 import Situacao

DIAS_VELHA = 30  # tabelas da bolsa e verificação da versão mais velhas que isto viram aviso
# o Banco Central fecha a Selic do mês no começo do seguinte, e o pacote do COIR sai uma vez por
# semana: antes disso, a falta dela é normal e não vira aviso
CARENCIA_SELIC = timedelta(days=10)


@dataclass(frozen=True)
class EmDia:
    selo: str  # o texto curto da tela Atualizações
    ok: bool
    aviso: str = ""  # o do sino e do Painel ("" sem nada a resolver)
    neutro: bool = False  # nem em dia nem em falta: o selo sai sem cor


@dataclass(frozen=True)
class Atualizacoes:
    programa: EmDia
    publicas: EmDia
    bolsa: EmDia | None = None  # None com a fonte da bolsa desligada
    historico: EmDia | None = None

    @property
    def avisos(self) -> list[str]:
        itens = (self.programa, self.publicas, self.bolsa, self.historico)
        return [i.aviso for i in itens if i is not None and i.aviso]


def programa(hoje: date, instalada: date | None, verificada: date | None,
             nova: str | None) -> EmDia:  # fmt: skip
    """``instalada``: a data das tabelas que vieram no programa, a única pista da idade dele para
    quem nunca verificou (não é a data da instalação, e por isso não entra no texto)."""
    if nova:
        return EmDia("Versão nova", False, f"Versão {nova} do COIR disponível")
    if verificada is None:
        velha = instalada is not None and (hoje - instalada).days > DIAS_VELHA
        aviso = "Versão nova do COIR ainda não verificada neste computador" if velha else ""
        return EmDia("Ainda não verificada", not velha, aviso, neutro=not velha)
    if (dias := (hoje - verificada).days) > DIAS_VELHA:
        return EmDia(f"Sem verificar há {dias} dias", False,
                     f"Versão nova do COIR não verificada há {dias} dias")  # fmt: skip
    return EmDia("Em dia", True)


def publicas(hoje: date, selic: Collection[tuple[int, int]], novas: date | None = None) -> EmDia:
    """A Selic de cada mês encerrado entra nos juros da DARF em atraso. ``novas``: a data de um
    pacote mais novo que o em uso, se a verificação achou um."""
    corte = hoje - CARENCIA_SELIC
    encerrado = corte.year * 12 + corte.month - 2  # o mês anterior ao do corte, em meses corridos
    ultimo = max((ano * 12 + mes - 1 for ano, mes in selic), default=None)
    if ultimo is None:
        return EmDia("Falta a Selic", False, "Falta a tabela da Selic do Banco Central")
    if ultimo < encerrado:
        de, ate = _mes(ultimo + 1), _mes(encerrado)
        falta = de if de == ate else f"{de} a {ate}"
        return EmDia(f"Falta a Selic de {falta}", False, f"Falta a Selic de {falta}")
    return EmDia("Tabelas novas" if novas else "Em dia", novas is None)


def _mes(corridos: int) -> str:
    return f"{corridos % 12 + 1:02d}/{corridos // 12}"


def bolsa(hoje: date, s: Situacao) -> EmDia:
    """Pela última coleta ou, sem nenhuma, pela data das tabelas da versão anterior."""
    data = s.data or s.data_semente
    if data is None:
        return EmDia("Sem coleta", False, "Tabelas da B3 ainda não coletadas neste computador")
    if (dias := (hoje - data).days) > DIAS_VELHA:
        return EmDia(f"Há {dias} dias", False, f"Tabelas da B3 de {data:%d/%m/%Y}, há {dias} dias")
    return EmDia("Em dia", True)


def historico(semente: str, dispensado: bool) -> EmDia:
    """``dispensado``: o usuário disse que não tem versão anterior; o aviso não volta."""
    if semente:
        return EmDia("Em uso", True)
    if dispensado:
        return EmDia("Dispensado", True, neutro=True)
    return EmDia("Falta", False, "Falta o histórico antigo da B3")
