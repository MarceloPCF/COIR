"""Diagnóstico campo a campo da nota que o COIR não leu (notas fictícias de uma corretora sem
perfil, montadas a partir das notas de demonstração). O diagnóstico só explica: a nota recusada
continua recusada e nada muda na conciliação."""

import re
from functools import cache

import pytest

from coir.domain.nota import Segmento
from coir.erros import ExtracaoError
from coir.parsing.diagnostico import Situacao, agrupar, diagnosticar, parece_nota
from coir.parsing.extrair import PerguntaCorretora, extrair_textos
from coir.parsing.paginas import OUTRA, chave_corretora, classificar
from tools import notas_ficticias

CPF_DA_DEMONSTRACAO = "529.982.247"
CONTA_DA_DEMONSTRACAO = "1234567"


@cache
def _demonstracao() -> tuple[str, ...]:
    return tuple(t for _, t in notas_ficticias.textos(notas_ficticias.carregar()))


def _nova(texto: str) -> str:
    """A nota da demonstração como se fosse de uma corretora que o COIR não conhece."""
    return (
        texto.replace("XP INVESTIMENTOS", "CORRETORA NOVA")
        .replace("02.332.886/0001-04", "00.000.000/0001-91")
        .replace("3-5 ", "999-9 ")
        .replace("\n3-5\n", "\n999-9\n")
    )


def _bovespa(i: int = 0) -> str:
    return _nova(_demonstracao()[i])


def _bmf() -> str:
    return _nova(next(t for t in _demonstracao() if "C/V Mercadoria" in t))


def _situacao(texto: str) -> dict[str, Situacao]:
    return {c.chave: c.situacao for c in diagnosticar([texto]).campos}


# ------------------------------------------------------------------------------ campos
def test_nota_inteira_de_corretora_sem_perfil() -> None:
    d = diagnosticar([_bovespa()])
    assert d.segmento is Segmento.BOVESPA and d.layout == "xp"
    assert d.grupo_corretora == "codigo:999" and "999" in d.corretora
    # identificada pelo código e pelo CNPJ: o nome que nenhum perfil conhece não é problema
    assert not d.problemas and "corretora_nome" not in {c.chave for c in d.campos}
    lidos = {c.chave for c in d.campos if c.situacao is Situacao.LIDO}
    assert {"cnpj", "codigo_b3", "numero_nota", "data_pregao", "folha", "cpf", "conta",
            "negocios", "total_cblc", "liquido_para", "custo:Emolumentos"} <= lidos  # fmt: skip


def test_falta_a_data_do_pregao_e_a_leitura_continua() -> None:
    texto = _bovespa().replace("Data pregão", "Quando")
    s = _situacao(texto)
    assert s["data_pregao"] is Situacao.NAO_LIDO
    # os outros campos continuam sendo lidos depois da falha
    assert s["negocios"] is s["liquido_para"] is s["conta"] is s["cpf"] is Situacao.LIDO
    res = extrair_textos("nova.pdf", [texto])
    assert not res.notas and len(res.rejeitadas) == 1
    d = res.rejeitadas[0].diagnostico
    assert d is not None and "data do pregão" in d.resumo()


def test_liquido_que_nao_fecha_e_a_nota_continua_recusada() -> None:
    texto = _bovespa().replace("75.342,60", "75.442,60")
    d = diagnosticar([texto])
    liquido = next(c for c in d.campos if c.chave == "liquido_para")
    assert liquido.situacao is Situacao.NAO_FECHA and "75442.60" in liquido.detalhe
    assert "não fecha líquido" in d.resumo()
    res = extrair_textos("nova.pdf", [texto])
    assert not res.notas and "nada desta nota foi gravado" in res.rejeitadas[0].motivo


def test_linha_de_negocio_fora_do_padrao() -> None:
    texto = _bovespa().replace("1-BOVESPA C VISTA WEG", "1-BOVESPA C VISTAX WEG")
    d = diagnosticar([texto])
    negocios = next(c for c in d.campos if c.chave == "negocios")
    assert negocios.situacao is Situacao.NAO_LIDO and "1 de 4" in negocios.detalhe
    assert negocios.esqueleto and all("WEG" not in x.texto for x in negocios.esqueleto)
    assert not extrair_textos("nova.pdf", [texto]).notas


def test_conta_e_cpf_nunca_aparecem() -> None:
    for texto in (_bovespa(), _bmf(), _bovespa().replace("Data pregão", "Quando")):
        d = diagnosticar([texto])
        visivel = " ".join(f"{c.detalhe} {' '.join(x.texto for x in c.esqueleto)}"
                           for c in d.campos)  # fmt: skip
        assert CPF_DA_DEMONSTRACAO not in visivel and CONTA_DA_DEMONSTRACAO not in visivel
        assert {c.chave: c.detalhe for c in d.campos}["cpf"] == "não mostrado"


def test_corretora_nao_identificada_ainda_e_diagnosticada() -> None:
    texto = (_bovespa().replace("CORRETORA NOVA", "").replace("00.000.000/0001-91", "")
             .replace("999-9 ", ""))  # fmt: skip
    d = diagnosticar([texto])
    assert d.grupo_corretora == "desconhecida" and d.corretora == "corretora não identificada"
    s = {c.chave: c.situacao for c in d.campos}
    assert s["cnpj"] is s["codigo_b3"] is Situacao.NAO_LIDO
    assert s["data_pregao"] is s["negocios"] is Situacao.LIDO  # o diagnóstico segue
    res = extrair_textos("nova.pdf", [texto])
    assert not res.notas and not res.perguntar  # sem código nem CNPJ, nada a perguntar
    assert res.rejeitadas[0].diagnostico is not None


def test_bmf_de_corretora_sem_perfil() -> None:
    d = diagnosticar([_bmf()])
    assert d.segmento is Segmento.BMF and d.layout == "xp"
    assert d.grupo_corretora == "cnpj:00000000000191"
    s = {c.chave: c.situacao for c in d.campos}
    assert s["negocios"] is s["liquido_para"] is s["conta"] is Situacao.LIDO


def test_bmf_com_liquido_que_nao_fecha() -> None:
    texto = _bmf().replace("298,60 | C 295,62 | C", "298,60 | C 296,62 | C")
    assert texto != _bmf()
    assert _situacao(texto)["liquido_para"] is Situacao.NAO_FECHA
    assert not extrair_textos("nova.pdf", [texto]).notas


def test_diagnostico_sem_folhas_falha_alto() -> None:
    with pytest.raises(ExtracaoError):
        diagnosticar([])


def test_esqueleto_da_nota_so_tem_rotulos_e_noves() -> None:
    texto = _bovespa().replace("75.342,60", "75.442,60").replace("Data pregão", "Quando")
    linhas = [x.texto for x in diagnosticar([texto]).esqueleto]
    assert linhas
    corpo = "\n".join(linhas)
    assert not re.search(r"[0-8]", corpo)
    for pessoal in ("TITULAR", "DEMONSTRAÇÃO", "Exemplo", "Cidade", "NOVA", "PETROBRAS"):
        assert pessoal not in corpo


# ------------------------------------------------------------------------------- grupos
def test_grupo_le_a_primeira_e_mostra_so_o_novo() -> None:
    sem_data = [_bovespa(i).replace("Data pregão", "Quando") for i in (0, 1)]
    tambem_negocio = _bovespa(2).replace("Data pregão", "Quando")
    tambem_negocio = re.sub(r"1-BOVESPA ([CV]) ", r"1-BOVESPA \1 X", tambem_negocio, count=1)
    bmf = _bmf()
    itens = [(f"n{i}", diagnosticar([t])) for i, t in enumerate([*sem_data, tambem_negocio, bmf])]
    grupos = agrupar(itens)
    assert [g.quantas for g in grupos] == [3, 1]
    g = grupos[0]
    assert g.titulo().startswith("código 999 na B3, 3 notas: não leu")
    assert not g.novidades(itens[1][1])  # igual à primeira
    assert [c.chave for c in g.novidades(itens[2][1])] == ["negocios"]
    assert "negocios" in {c.chave for c in g.problemas}
    esqueleto = g.esqueleto
    assert esqueleto[0][0] == 1 and esqueleto[0][1]
    assert [n for n, _ in esqueleto[1:]] == [3]  # da segunda nada de novo; da terceira, o negócio
    assert grupos[1].titulo().endswith("1 nota: todos os campos lidos")


# ------------------------------------------------------------------- escolha da corretora
def test_chave_pelo_codigo_ou_pelo_cnpj() -> None:
    assert chave_corretora([_bovespa()]) == "codigo:999"
    assert chave_corretora([_bmf()]) == "cnpj:00000000000191"
    assert chave_corretora(["nada aqui"]) is None
    assert PerguntaCorretora("codigo:999").impresso == "código 999 na B3"
    assert PerguntaCorretora("cnpj:00000000000191").impresso == "CNPJ 00.000.000/0001-91"


def test_sem_escolha_a_corretora_vai_para_perguntar() -> None:
    res = extrair_textos("nova.pdf", [_bovespa(), _bovespa(1)])
    assert res.perguntar == {"codigo:999": PerguntaCorretora("codigo:999", 2)}
    assert len(res.notas) == 2  # o layout padrão lê; a tela pergunta antes de gravar


def test_escolha_le_pelo_perfil_da_corretora_escolhida() -> None:
    res = extrair_textos("nova.pdf", [_bovespa()], {"codigo:999": "XP"})
    assert [n.corretora for n in res.notas] == ["XP"] and not res.perguntar and not res.avisos
    assert classificar(_bovespa(), None, {"codigo:999": "XP"}).perfil.corretora == "XP"


def test_outra_le_pelo_layout_padrao_sem_perguntar_de_novo() -> None:
    res = extrair_textos("nova.pdf", [_bovespa()], {"codigo:999": OUTRA})
    assert [n.corretora for n in res.notas] == ["CORRETORA 999"] and not res.perguntar
    assert res.avisos and "layout padrão" in res.avisos[0]


def test_escolha_nao_afrouxa_a_conciliacao() -> None:
    texto = _bovespa().replace("75.342,60", "75.442,60")
    for escolha in ("XP", OUTRA):
        res = extrair_textos("nova.pdf", [texto], {"codigo:999": escolha})
        assert not res.notas and len(res.rejeitadas) == 1
        d = res.rejeitadas[0].diagnostico
        assert d is not None and "não fecha líquido" in d.resumo()


def test_escolha_de_outra_chave_nao_vale() -> None:
    res = extrair_textos("nova.pdf", [_bovespa()], {"codigo:998": "XP"})
    assert "codigo:999" in res.perguntar


def test_folha_sem_o_codigo_segue_a_escolha_do_pdf() -> None:
    """O código da B3 costuma vir só na folha com a conta: a folha sem ele segue a escolha feita
    pela chave do PDF, em vez de virar outra pergunta (pelo CNPJ)."""
    sem_codigo = _bovespa(1).replace("999-9 ", "")
    assert chave_corretora([sem_codigo]) == "cnpj:00000000000191"
    res = extrair_textos("nova.pdf", [sem_codigo, _bovespa()], {"codigo:999": "XP"})
    assert [n.corretora for n in res.notas] == ["XP"] and not res.perguntar
    [recusa] = res.rejeitadas  # lida pelo perfil escolhido: falta a conta, não a corretora
    assert "conta do cliente" in recusa.motivo
    assert res.escolhas_usadas == {"codigo:999": {"nova.pdf"}}


def test_escolha_que_nao_leu_nota_nao_fica_marcada_como_usada() -> None:
    texto = _bovespa().replace("75.342,60", "75.442,60")
    res = extrair_textos("nova.pdf", [texto], {"codigo:999": "XP"})
    assert not res.notas and not res.escolhas_usadas


@pytest.mark.parametrize(
    "texto",
    [
        "",
        "   \n\n",
        "Nota de corretagem\nNr. nota Folha Data pregão\n",
        "NOTA DE CORRETAGEM\nNr. nota Folha Data pregão\n12345 1 31/02/2025\n",
        "Resumo dos Negócios\nValor líquido das operações\nLíquido para 99/99/9999 abc\n",
        "C/V Mercadoria Vencimento Quantidade Preço/Ajuste\nC WIN Z99 x y z\n",
    ],
)
def test_pagina_qualquer_nao_derruba_a_leitura(texto: str) -> None:
    res = extrair_textos("lixo.pdf", [texto])
    assert not res.notas and len(res.rejeitadas) == 1


def test_falha_do_diagnostico_mantem_a_recusa(monkeypatch: pytest.MonkeyPatch) -> None:
    def quebra(*_: object, **__: object) -> None:
        raise ValueError("texto da nota que não pode aparecer")

    monkeypatch.setattr("coir.parsing.extrair.diagnosticar", quebra)
    texto = _bovespa().replace("75.342,60", "75.442,60")
    res = extrair_textos("nova.pdf", [texto], {"codigo:999": "XP"})
    [recusa] = res.rejeitadas
    assert recusa.diagnostico is None and "líquido: esperado" in recusa.motivo
    assert any("diagnóstico da nota recusada falhou (ValueError)" in a for a in res.avisos)
    assert not any("texto da nota" in a for a in res.avisos)


# ------------------------------------------------------------- PDF que não é nota, CNPJ, cabeçalho
INFORME = (
    "INFORME DE RENDIMENTOS\n"
    "CORRETORA NOVA 00.000.000/0001-91\n"
    "Cliente: FULANO DE TAL\n"
    "999-9 000000\n"
    "Dividendos 100,00\n"
)


def test_pdf_que_nao_e_nota_nao_pergunta_a_corretora_nem_ganha_diagnostico() -> None:
    res = extrair_textos("informe.pdf", [INFORME])
    assert not res.notas and not res.perguntar
    [recusa] = res.rejeitadas  # a recusa continua, sem esqueleto para o suporte
    assert recusa.diagnostico is None


def test_nota_sem_linha_de_negocio_reconhecida_ainda_parece_nota() -> None:
    """Defeito achado em 25/12/2026: os três rótulos eram exigidos em sequência, e a nota de um
    layout em que nenhum negócio era reconhecido ficava sem diagnóstico e sem a pergunta."""
    for rotulo in ("Nr. nota", "Data pregão 05/01/2026", "NOTA DE CORRETAGEM"):
        assert parece_nota([rotulo])
    assert not parece_nota(["EXTRATO MENSAL", "Informe de rendimentos", "Folha 1", "Data"])
    texto = _bovespa().replace("1-BOVESPA", "PRACA NOVA")
    [r] = extrair_textos("nova.pdf", [texto]).rejeitadas
    assert r.diagnostico is not None


def test_corretora_sai_so_das_paginas_de_nota() -> None:
    """O informe de outra corretora no mesmo PDF não muda a chave nem o nome das notas."""
    informe = INFORME.replace("00.000.000/0001-91", "11.111.111/0001-91").replace("999-9", "88-8")
    res = extrair_textos("nova.pdf", [_bovespa(), informe, _bovespa(1)])
    assert [n.corretora for n in res.notas] == ["CORRETORA 999"] * 2
    assert res.perguntar == {"codigo:999": PerguntaCorretora("codigo:999", 2)}
    assert [r.diagnostico for r in res.rejeitadas] == [None]


def test_nota_que_nenhum_layout_leu_ainda_pergunta_a_corretora() -> None:
    texto = _bovespa().replace("Data pregão", "Quando")
    res = extrair_textos("nova.pdf", [texto])
    assert not res.notas and "codigo:999" in res.perguntar
    assert res.rejeitadas[0].diagnostico is not None


def test_cnpj_nunca_aparece_no_diagnostico() -> None:
    d = diagnosticar([_bmf()])
    assert d.grupo_corretora == "cnpj:00000000000191"  # agrupa pelo CNPJ, sem mostrá-lo
    detalhes = {c.chave: c.detalhe for c in d.campos}
    assert detalhes["cnpj"] == "não mostrado"
    [grupo] = agrupar([(1, d)])
    visivel = f"{d.corretora} {grupo.titulo()} {' '.join(detalhes.values())}"
    assert "0001" not in visivel and "00000000000191" not in visivel
    sem_cnpj = _bovespa().replace("00.000.000/0001-91", "")
    s = {c.chave: c.detalhe for c in diagnosticar([sem_cnpj]).campos}
    assert "cnpj" not in s  # identificada pelo código: o CNPJ ausente não é problema


def test_cabecalho_fora_da_posicao_nao_acusa_um_campo() -> None:
    """Os três rótulos estão na nota com o valor ao lado, mas na mesma linha, e nenhum layout o
    lê assim: o problema é o cabeçalho, não o número da nota."""
    texto = _bovespa().replace(
        "Nr. nota\n41001\nFolha\n1\nData pregão\n10/01/2025",
        "Nr. nota 41001\nFolha 1\nData pregão 10/01/2025",
    )
    assert texto != _bovespa()
    d = diagnosticar([texto])
    chaves = {c.chave: c for c in d.campos}
    assert not {"numero_nota", "data_pregao", "folha"} & set(chaves)
    cabecalho = chaves["cabecalho"]
    assert cabecalho.situacao is Situacao.NAO_LIDO and "posição" in cabecalho.detalhe
    assert "41001" not in cabecalho.detalhe and cabecalho.esqueleto
    assert d.resumo() == "não leu cabeçalho (número, folha e data)"
    ordem = [c.chave for c in d.campos]  # o CPF continua logo depois do cabeçalho
    assert ordem.index("cpf") == ordem.index("cabecalho") + 1


def test_so_um_rotulo_sem_valor_acusa_o_campo() -> None:
    texto = _bovespa().replace(
        "Nr. nota\n41001\nFolha\n1\nData pregão\n10/01/2025",
        "Nr. nota 41001\nFolha 1\nData pregão",
    )
    s = _situacao(texto)
    assert "cabecalho" not in s and s["data_pregao"] is Situacao.NAO_LIDO
