"""Esqueleto das linhas de uma nota que o COIR não leu: só fica o que está na lista permitida.

Os dados pessoais abaixo são fictícios e ficam misturados em várias posições: no começo, no meio,
no fim da linha, colados a rótulos e na linha de negócio. Nenhum deles pode sobrar."""

import re

import pytest
from hypothesis import given
from hypothesis import strategies as st

from coir.parsing import esqueleto
from coir.parsing.esqueleto import mascarar, mascarar_linhas, palavras_mantidas
from tests.apoio import cpf_de_teste

CPF = cpf_de_teste()
# nomes que também são palavras comuns, de cidade ou de ticker
NOMES = ("MARIA ROSA", "JOSE VALE", "ANA MERCADO", "PEDRO CASA", "LUIZ SANTOS", "BELA VISTA",
         "Joana Prado", "rosa vale")  # fmt: skip
PESSOAIS = ("MARIA", "ROSA", "JOSE", "VALE", "ANA", "PEDRO", "LUIZ", "SANTOS", "BELA", "JOANA",
            "PRADO", "PAULISTA", "PAULO", "CAMPINAS", "SP", "RJ", "AVENIDA", "RUA", "APTO",
            "JARDIM", "EMAIL", "GMAIL", "HOTMAIL")  # fmt: skip
LINHAS_PESSOAIS = (
    f"Cliente MARIA ROSA MERCADO  CPF {CPF}",
    f"{CPF} MARIA ROSA Código cliente 123456-7",
    "Conta 0012345 Agência 1234-5 Banco 001",
    "AVENIDA PAULISTA 1000 APTO 52 BELA VISTA SAO PAULO SP 01310-100",
    "Rua das Flores, 15 - Jardim Rosa - Campinas/SP",
    "joao.rosa@gmail.com Tel (11) 91234-5678",
    "Cliente\tJOSE VALE",
    "Nome: ANA MERCADO   Conta: 98765",
    "E-mail: rosa.vale@hotmail.com",
    "1-BOVESPA C VISTA VALE ON NM 100 61,50 6.150,00 D",
    "MARIA ROSA",
    "Total MARIA ROSA",
)


def _sobrou(texto: str) -> set[str]:
    return palavras_mantidas(texto) & {esqueleto.normal(p) for p in PESSOAIS}


@pytest.mark.parametrize("linha", LINHAS_PESSOAIS)
def test_dado_pessoal_nunca_sai(linha: str) -> None:
    saida = mascarar(linha)
    assert not re.search(r"[0-8]", saida), saida
    assert not _sobrou(saida), saida
    assert "@" not in saida or not re.search(r"[^x.@]", saida.split("@")[1].split()[0])


@pytest.mark.parametrize("nome", NOMES)
@pytest.mark.parametrize("molde", ["Cliente {n}", "{n} Cliente", "Nome {n} Conta 123",
                                   "Total {n}", "{n}", "Data pregão {n} 15/03/2024"])  # fmt: skip
def test_nome_em_qualquer_posicao(nome: str, molde: str) -> None:
    saida = mascarar(molde.format(n=nome))
    assert not _sobrou(saida), saida


def test_digitos_viram_9_e_formato_fica() -> None:
    assert mascarar("Nr. nota 12345 Folha 1 Data pregão 15/03/2024") == (
        "Nr. nota 99999 Folha 9 Data pregão 99/99/9999"
    )
    valor = "Valor líquido das operações"
    assert mascarar(f"{valor} 1.234,56 D") == f"{valor} 9.999,99 D"


def test_rotulos_ficam_e_palavra_de_fora_some() -> None:
    assert mascarar("Resumo dos Negócios") == "Resumo dos Negócios"
    assert mascarar("Taxa de liquidação 1,23") == "Taxa de liquidação 9,99"
    assert mascarar("Taxa esquisita 1,23") == "x x 9,99"  # uma palavra de fora derruba a linha


def test_linha_de_negocio_mantem_mercado_e_esconde_ticker() -> None:
    assert mascarar("1-BOVESPA C VISTA PETROBRAS PN N1 100 30,00 3.000,00 D") == (
        "9-BOVESPA C VISTA x PN x9 999 99,99 9.999,99 D"
    )
    assert mascarar("B3 RV LISTADO V FRACIONARIO ITAUSA PN 7 10,00 70,00 C") == (
        "B9 RV LISTADO V FRACIONARIO x PN 9 99,99 99,99 C"
    )


def test_palavra_de_negocio_fora_da_linha_de_negocio_nao_fica() -> None:
    """ "Bela Vista" num endereço: VISTA só vale solta na linha de negócio."""
    assert mascarar("BELA VISTA") == "x x"
    assert mascarar("Rua Bela Vista 10") == "x x x 99"


def test_email_some_por_inteiro() -> None:
    saida = mascarar("Ouvidoria corretora@corretora.com.br")
    assert "corretora@" not in saida and saida.endswith("x@x.x.x")


def test_mascarar_linhas_e_palavras_mantidas() -> None:
    linhas = mascarar_linhas(["Folha 1", "MARIA 2"])
    assert linhas == ["Folha 9", "x 9"]
    assert palavras_mantidas("\n".join(linhas)) == {"folha"}


def test_vocabulario_sem_nomes_cidades_ou_uf() -> None:
    """A lista permitida é o que pode sair: nada de nomes próprios, cidades, UF ou logradouro."""
    proibidas = {"maria", "jose", "joao", "ana", "silva", "santos", "souza", "oliveira", "rosa",
                 "sao", "paulo", "rio", "janeiro", "belo", "horizonte", "curitiba", "campinas",
                 "sp", "rj", "mg", "pr", "rs", "sc", "ba", "rua", "avenida", "av", "alameda",
                 "travessa", "jardim", "bairro", "cep", "apto", "bloco", "sala", "andar", "bela",
                 "gmail", "hotmail", "outlook", "com", "br"} - {"com"}  # fmt: skip
    vocabulario = esqueleto.de_negocio() | esqueleto.do_formulario()
    assert not vocabulario & proibidas


_LETRAS = st.characters(categories=["Lu", "Ll"], codec="utf-8")
_PALAVRA = st.text(_LETRAS, min_size=2, max_size=10)


@given(st.lists(_PALAVRA, min_size=1, max_size=4),
       st.sampled_from(["Cliente {n}", "{n}", "Nome {n} CPF 000", "C VISTA {n} ON 10 1,00",
                        "1-BOVESPA C VISTA {n} ON 10 1,00 10,00 D", "{n}@{n}.com"]))  # fmt: skip
def test_palavra_qualquer_so_fica_se_estiver_no_vocabulario(nomes: list[str], molde: str) -> None:
    saida = mascarar(molde.format(n=" ".join(nomes)))
    vocabulario = esqueleto.de_negocio() | esqueleto.do_formulario()
    for p in palavras_mantidas(saida):
        assert p in vocabulario or any(p.startswith(x) for x in esqueleto._dos_rotulos()[1])
    assert not re.search(r"[0-8]", saida)


@given(st.text(max_size=80))
def test_nenhum_digito_sobra(texto: str) -> None:
    assert not re.search(r"[0-8]", mascarar(texto))
