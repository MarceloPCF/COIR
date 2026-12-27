"""F8: mapeamento das fichas do programa IRPF por exercício (data/irpf/<exercício>.yaml, R17)."""

import shutil
from pathlib import Path

import pytest
import yaml

from coir import referencias
from coir.domain.fiscal import Grupo
from coir.domain.irpf import codigo_bem
from coir.erros import ConfiguracaoError
from coir.recursos import pasta_data


def _copia(tmp: Path) -> Path:
    pasta = tmp / "data"
    shutil.copytree(pasta_data() / "irpf", pasta / "irpf")
    return pasta


def _troca(pasta: Path, exercicio: int, mudar: object) -> None:
    caminho = pasta / "irpf" / f"{exercicio}.yaml"
    dados = yaml.safe_load(caminho.read_text(encoding="utf-8"))
    mudar(dados)  # type: ignore[operator]
    caminho.write_text(yaml.safe_dump(dados, allow_unicode=True), encoding="utf-8")


def test_exercicios_publicados() -> None:
    m = referencias.carregar_irpf(2025)
    assert (m.exercicio, m.ano_calendario, m.provisorio) == (2026, 2025, False)
    linhas = {grupo: x.rotulo for x in m.renda_variavel.linhas for grupo in x.grupos}
    assert linhas[Grupo.A_VISTA] == "Mercado à Vista - Ações"
    assert linhas[Grupo.OPCOES_OUTROS] == "Mercado de Opções - Outros"
    assert linhas[Grupo.TERMO] == "Mercado a Termo - Ações/Ouro"
    assert [x.rotulo for x in m.renda_variavel.linhas][:2] == [
        "Mercado à Vista - Ações", "Mercado à Vista - Ouro"]  # fmt: skip
    assert (m.bens.item("ACAO").grupo, m.bens.item("ACAO").codigo) == ("03", "01")
    assert m.bens.item("OPCAO").codigo == "04" and m.bens.item("JCP_A_RECEBER").grupo == "99"
    assert m.isentos.linha("lucro_acoes_ate_limite").codigo == "20"
    assert referencias.carregar_irpf(2026).provisorio  # programa de 2027 ainda não saiu


# Códigos conferidos nas tabelas (tipoBens, tipoRendIsento) e na Ajuda de cada programa IRPF,
# pacote oficial da Receita lido sem instalar (13/12/2026): código único até o exercício 2021
# (31 ações, 47 opções, 73 FII, 74 fundos de ações/FIP/índice); grupo e código desde 2022, com o
# grupo 07 antigo até 2024 (07.09 ETF, 07.06 FIP); "Outros" isentos 26 até 2022 e 99 desde 2023.
@pytest.mark.parametrize(
    ("ano", "acao", "opcao", "etf", "fip", "fii", "outros"),
    [
        (2017, ("", "31"), ("", "47"), ("", "74"), ("", "74"), ("", "73"), "26"),
        (2018, ("", "31"), ("", "47"), ("", "74"), ("", "74"), ("", "73"), "26"),
        (2019, ("", "31"), ("", "47"), ("", "74"), ("", "74"), ("", "73"), "26"),
        (2020, ("", "31"), ("", "47"), ("", "74"), ("", "74"), ("", "73"), "26"),
        (2021, ("03", "01"), ("04", "04"), ("07", "09"), ("07", "06"), ("07", "03"), "26"),
        (2022, ("03", "01"), ("04", "04"), ("07", "09"), ("07", "06"), ("07", "03"), "99"),
        (2023, ("03", "01"), ("04", "04"), ("07", "09"), ("07", "06"), ("07", "03"), "99"),
    ],
)  # fmt: skip
def test_exercicios_anteriores(ano: int, acao: tuple[str, str], opcao: tuple[str, str],
                               etf: tuple[str, str], fip: tuple[str, str], fii: tuple[str, str],
                               outros: str) -> None:  # fmt: skip
    m = referencias.carregar_irpf(ano)
    assert (m.exercicio, m.ano_calendario, m.provisorio) == (ano + 1, ano, False)
    par = {i.tipo: (i.grupo, i.codigo) for i in m.bens.itens
           if i.tipo in ("ACAO", "OPCAO", "ETF", "FIP", "FII")}  # fmt: skip
    assert par == {"ACAO": acao, "OPCAO": opcao, "ETF": etf, "FIP": fip, "FII": fii}
    assert m.isentos.linha("rendimento_fii").codigo == outros
    assert m.isentos.linha("lucro_acoes_ate_limite").codigo == "20"
    assert m.exclusivos.linha("jcp").codigo == "10"
    assert not m.exclusivos.tem("rendimento_etf")  # Lei 14.754/2023: só desde 2024
    assert m.bens.talvez("FI_INFRA") is None  # nenhuma tabela até 2024 diz o código
    sem_grupo = ano <= 2020
    assert (m.bens.talvez("JCP_A_RECEBER") is None) is sem_grupo  # 99.07 desde o exercício 2022
    assert (m.bens.talvez("FIAGRO") is None) is sem_grupo  # Lei 14.130/2021
    assert (m.bens.talvez("BDR") is None) is sem_grupo


@pytest.mark.parametrize("ano", [2024, 2025, 2026])
def test_fundos_desde_o_exercicio_2025(ano: int) -> None:
    """Tabela tipoBens dos programas IRPF 2025 e 2026 (lida em 15/12/2026; 2027 repete, provisório):
    07.06 = "FIP - Entidade de investimento, FIDC - Entidade de investimento sem tributação
    periódica (come-cotas), ETF - Entidade de investimento - Lei 14.754/2023"; 07.07 = só FIP-IE e
    FIP-PD&I (Lei 11.478/2007); 07.08 = ETF de renda fixa (Lei 13.043/2014 art. 2º). O FIP que não
    é entidade de investimento tem come-cotas (Lei 14.754/2023 art. 26): 07.01, só em aviso."""
    bens = referencias.carregar_irpf(ano).bens
    par = {i.tipo: (i.grupo, i.codigo) for i in bens.itens
           if i.tipo in ("ETF", "ETF_RF", "FIP", "FIP_IE")}  # fmt: skip
    assert par == {"ETF": ("07", "06"), "ETF_RF": ("07", "08"), "FIP": ("07", "06"),
                   "FIP_IE": ("07", "07")}  # fmt: skip
    assert "07.01" in bens.item("FIP").aviso
    assert [i.tipo for i in bens.itens if i.aviso] == ["FIP"]


def test_codigo_bem_com_e_sem_grupo() -> None:
    assert (codigo_bem("03", "01"), codigo_bem("", "31")) == ("03.01", "31")


def test_exercicio_sem_arquivo_falha_alto(tmp_path: Path) -> None:
    with pytest.raises(ConfiguracaoError, match=r"falta data/irpf/2017.yaml"):
        referencias.carregar_irpf(2016, _copia(tmp_path))


@pytest.mark.parametrize(
    ("mudar", "erro"),
    [
        (lambda d: d["renda_variavel"]["linhas"].pop(0), "cada grupo"),
        (lambda d: d["bens"]["itens"].append(d["bens"]["itens"][0]), "repetido"),
        (lambda d: d.update(exercicio=2030), "ano-calendário"),
        (lambda d: d["isentos"]["linhas"][0].update(extra="x"), "extra"),
    ],
)
def test_mapeamento_invalido_falha_alto(tmp_path: Path, mudar: object, erro: str) -> None:
    pasta = _copia(tmp_path)
    _troca(pasta, 2026, mudar)
    with pytest.raises(ConfiguracaoError, match=erro):
        referencias.carregar_irpf.__wrapped__(2025, pasta)
