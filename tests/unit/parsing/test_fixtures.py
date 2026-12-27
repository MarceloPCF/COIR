"""As 14 notas de tests/fixtures/notas extraídas e conciliadas = o esperado.json."""

import json
import re
from datetime import date
from decimal import Decimal
from pathlib import Path

import pytest

from coir.domain.nota import Segmento
from coir.erros import ExtracaoError
from coir.parsing.cliente import cliente
from coir.parsing.diagnostico import parece_nota
from coir.parsing.extrair import extrair_textos
from coir.parsing.paginas import carregar_perfis, chave_corretora, classificar, nome_da_chave

PASTA = Path(__file__).parents[2] / "fixtures" / "notas"
FIXTURES = sorted(p.name.removesuffix(".txt") for p in PASTA.glob("*.txt"))


def _ler(nome: str) -> tuple[list[str], dict]:
    texto = (PASTA / f"{nome}.txt").read_text(encoding="utf-8")
    esperado = json.loads((PASTA / f"{nome}.esperado.json").read_text(encoding="utf-8"))
    return texto.split("\f"), esperado


def test_ha_catorze_fixtures() -> None:
    assert len(FIXTURES) == 14


@pytest.mark.parametrize("nome", FIXTURES)
def test_fixture_extraida_conciliada_e_igual_ao_esperado(nome: str) -> None:
    paginas, esperado = _ler(nome)
    res = extrair_textos(f"{nome}.pdf", paginas)
    assert res.rejeitadas == []
    [nota] = res.notas
    assert nota.corretora == esperado["corretora"].upper()
    assert nota.segmento is Segmento(esperado["segmento"])
    assert nota.numero == esperado["numero_nota"]
    assert nota.data_pregao == date.fromisoformat(esperado["data_pregao"])
    assert len(nota.paginas) == esperado.get("folhas", 1)
    ops = esperado["operacoes"]
    lidos = nota.negocios_bovespa or nota.negocios_bmf
    assert [(n.cv, n.quantidade, n.preco, n.valor) for n in lidos] == [
        (o["cv"], Decimal(o["quantidade"]), Decimal(o["preco"]), Decimal(o["valor"])) for o in ops
    ]
    liquido = esperado["resumo_financeiro"]["liquido"]
    resumo = nota.resumo_bovespa or nota.resumo_bmf
    assert resumo is not None
    assert (resumo.liquido.valor, resumo.liquido.dc) == (Decimal(liquido["valor"]), liquido["dc"])


def test_bovespa_marcas_e_especificacao() -> None:
    paginas, _ = _ler("xp_2016_11_bovespa_antigo_multipagina")
    [nota] = extrair_textos("x.pdf", paginas).notas
    assert {n.observacao for n in nota.negocios_bovespa} >= {"D", "#"}
    assert any(n.day_trade for n in nota.negocios_bovespa)
    r = nota.resumo_bovespa
    assert r is not None and r.irrf == Decimal("2.23") and r.irrf_no_liquido


def test_btg_opcoes_irrf_nao_descontado_e_exercicio() -> None:
    paginas, _ = _ler("btg_2023_01_bovespa_opcoes")
    [nota] = extrair_textos("x.pdf", paginas).notas
    r = nota.resumo_bovespa
    assert r is not None and (r.irrf, r.irrf_no_liquido) == (Decimal("0.01"), False)
    assert nota.negocios_bovespa[0].prazo == "02/23"
    paginas, _ = _ler("btg_2023_01_bovespa_exercicio")
    [ex] = extrair_textos("x.pdf", paginas).notas
    assert ex.negocios_bovespa[0].mercado == "EXERC OPC VENDA"
    assert ex.negocios_bovespa[0].especificacao == "KLBNM199E"


def test_bmf_custos_ajustes_e_irrf_day_trade() -> None:
    paginas, _ = _ler("xp_2019_02_bmf_daytrade")
    [nota] = extrair_textos("x.pdf", paginas).notas
    r = nota.resumo_bmf
    assert r is not None
    assert (r.ajuste_day_trade.valor, r.ajuste_day_trade.dc) == (Decimal("44.00"), "C")
    assert (r.total_custos, r.impostos, r.irrf_day_trade) == (
        Decimal("2.64"),
        Decimal("0.08"),
        Decimal("0.41"),
    )
    assert nota.custos_total == Decimal("2.72")
    paginas, _ = _ler("xp_2024_01_bmf_novo_ajupos_negativo")
    [ajupos] = extrair_textos("x.pdf", paginas).notas
    assert any(n.quantidade < 0 and n.tipo == "AJUPOS" for n in ajupos.negocios_bmf)


@pytest.mark.parametrize("nome", FIXTURES)
def test_cliente_impresso_na_nota(nome: str) -> None:
    """CPF (anonimizado) e nome do cliente em todos os layouts, 2008-2026; fora da NotaExtraida."""
    paginas, _ = _ler(nome)
    res = extrair_textos(f"{nome}.pdf", paginas)
    [nota] = res.notas
    cliente = res.clientes[nota.chave]
    assert (cliente.cpf, cliente.nome) == ("00000000000", "FULANO DE TAL")
    assert "cpf" not in nota.model_dump_json()


def test_pagina_sem_cpf_nao_tem_cliente() -> None:
    assert cliente("Cliente\nFULANO DE TAL\nRua Exemplo, 0\n") is None


def test_nome_depois_do_rotulo_cliente_xp_rico_bovespa() -> None:
    """XP/Rico Bovespa: o rótulo "Cliente" fica sozinho entre a ouvidoria e o nome."""
    texto = (
        "Ouvidoria: Tel. 0800 000 0000 e-mail ouvidoria:\n"
        "Cliente\n"
        "0012345 FULANO DE TAL\n"
        "RUA EXEMPLO, 0\n"
        "Participante destino do repasse\n"
        "000.000.000-00\n"
    )
    c = cliente(texto)
    assert c is not None and c.nome == "FULANO DE TAL"


def test_nome_antes_da_ouvidoria_xp_bmf_novo() -> None:
    """XP BM&F novo: nome logo depois da linha do site; depois da ouvidoria só há rótulos."""
    texto = (
        "Internet: https://www.exemplo.com.br/ SAC: 0800-000-0000 e-mail:\n"
        "FULANO DE TAL\n"
        "Rua Exemplo, 0 - apto 1\n"
        "Ouvidoria: 0800 000 0000 e-mail ouvidoria:\n"
        "Corretora\n"
        "Cliente\n"
        "C.N.P.J.\n"
        "00.000.000/0001-00\n"
        "Numero da Corretora\n"
        "C.N.P.J/C.P.F\n"
        "000.000.000-00\n"
    )
    c = cliente(texto)
    assert c is not None and c.nome == "FULANO DE TAL"


def test_nota_clear_com_razao_social_ctvm() -> None:
    """Clear (grupo XP) usa o layout da XP; a nota de 2026 traz "CLEAR CTVM S/A" e o CNPJ da Clear
    no cabeçalho, sem "Corretora". Antes a nota era recusada (corretora não reconhecida)."""
    paginas, esperado = _ler("xp_2026_08_bovespa")
    clear = [
        p.replace(
            "XP INVESTIMENTOS CORRETORA DE CÂMBIO, TÍTULOS E VALORES MOBILIÁRIOS S.A.",
            "CLEAR CTVM S/A",
        ).replace("02.332.886/0001-04", "15.107.963/0001-66")
        for p in paginas
    ]
    assert "XP INVESTIMENTOS" not in "".join(clear)
    res = extrair_textos("clear.pdf", clear)
    assert res.rejeitadas == []
    [nota] = res.notas
    assert nota.corretora == "CLEAR"
    assert nota.numero == esperado["numero_nota"]
    assert len(nota.negocios_bovespa) == len(esperado["operacoes"])


def _sem_nome_nem_cnpj(paginas: list[str], codigo: str) -> list[str]:
    """Nota da XP com a razão social e o CNPJ trocados por desconhecidos e o código da B3 dado."""
    novas = [
        p.replace("XP INVESTIMENTOS CORRETORA DE CÂMBIO, TÍTULOS E VALORES MOBILIÁRIOS S.A.",
                  "CORRETORA NOVA S.A.")
        .replace("02.332.886/0001-04", "00.000.000/0001-91")
        .replace("\n3-5 000000\n", f"\n{codigo} 000000\n")
        for p in paginas
    ]  # fmt: skip
    assert all(f"\n{codigo} 000000\n" in p for p in novas)  # a troca do código aconteceu
    return novas


def test_corretora_pelo_codigo_da_b3_sem_nome_nem_cnpj() -> None:
    """Segunda tentativa: sem nome nem CNPJ conhecidos, o código da corretora na B3 impresso antes
    da conta ("3-5" é a XP) identifica a corretora; a nota é lida normalmente."""
    paginas, esperado = _ler("xp_2026_08_bovespa")
    res = extrair_textos("nova.pdf", _sem_nome_nem_cnpj(paginas, "3-5"))
    assert res.rejeitadas == []
    [nota] = res.notas
    assert nota.corretora == "XP" and nota.numero == esperado["numero_nota"]


def test_corretora_sem_perfil_e_lida_pelo_layout_padrao_com_aviso() -> None:
    """Pedido do usuário de 05/11/2026: corretora não implementada não é recusada de saída. O COIR
    tenta os layouts que conhece; a conciliação fecha, a nota entra e o cliente é avisado."""
    paginas, esperado = _ler("xp_2026_08_bovespa")
    res = extrair_textos("nova.pdf", _sem_nome_nem_cnpj(paginas, "999-9"))
    assert res.rejeitadas == []
    [nota] = res.notas
    assert nota.corretora == "CORRETORA 999" and nota.numero == esperado["numero_nota"]
    assert len(nota.negocios_bovespa) == len(esperado["operacoes"])
    [aviso] = res.avisos
    assert "nova.pdf" in aviso and "CORRETORA 999" in aviso and "confira as operações" in aviso


def _ancora_nova(ancora: str) -> str:
    return "00.000.000/0001-91" if ancora[0].isdigit() else "NOVA"


@pytest.mark.parametrize(
    ("fixture", "segmento"),
    [
        ("agora_2008_04_bovespa", Segmento.BOVESPA),
        ("btg_2023_11_bmf", Segmento.BMF),
    ],
)
def test_corretora_sem_perfil_nos_outros_layouts(fixture: str, segmento: Segmento) -> None:
    """Vale o layout que fechar a nota, não só o da XP, em Bovespa e em BM&F; a nota lida faz a
    tela perguntar a corretora."""
    paginas, esperado = _ler(fixture)
    perfil = next(p for p in carregar_perfis() if classificar(paginas[0]).perfil == p)
    for ancora in perfil.ancoras:
        padrao = re.compile(re.escape(ancora), re.IGNORECASE)
        paginas = [padrao.sub(_ancora_nova(ancora), p) for p in paginas]
    res = extrair_textos("nova.pdf", paginas)
    assert res.rejeitadas == []
    [nota] = res.notas
    assert nota.numero == esperado["numero_nota"] and nota.segmento is segmento
    assert nota.corretora.startswith("CORRETORA ") and "layout padrão" in res.avisos[0]
    [pergunta] = res.perguntar.values()
    assert pergunta.paginas == len([p for p in paginas if p.strip()])


@pytest.mark.parametrize("nome", FIXTURES)
def test_toda_folha_de_nota_tem_cara_de_nota(nome: str) -> None:
    """Cada folha de cada layout (até a segunda de uma nota de várias folhas) é reconhecida como
    nota: senão, a de uma corretora sem perfil perderia o diagnóstico e a pergunta da corretora."""
    paginas, _ = _ler(nome)
    assert all(parece_nota([p]) for p in paginas if p.strip())


def test_corretora_sem_perfil_que_nao_fecha_e_recusada_dizendo_o_problema() -> None:
    """Sem extrair tudo certo, nada entra: a mensagem diz o código, que houve a tentativa e o que
    não fechou."""
    paginas, esperado = _ler("xp_2026_08_bovespa")
    sem_perfil = _sem_nome_nem_cnpj(paginas, "999-9")
    preco = str(esperado["operacoes"][0]["preco"]).replace(".", ",")
    quebradas = [p.replace(preco, "1,23", 1) for p in sem_perfil]
    assert quebradas != sem_perfil
    res = extrair_textos("nova.pdf", quebradas)
    assert res.notas == [] and res.avisos == []
    [rejeitada] = res.rejeitadas
    assert "código 999 na B3" in rejeitada.motivo and "CNPJ" in rejeitada.motivo
    assert "tentou ler pelo layout padrão" in rejeitada.motivo and "nada" in rejeitada.motivo


def test_pdf_que_nao_e_nota_continua_recusado() -> None:
    """Sem cabeçalho de nota, a mensagem não diz que uma nota falhou."""
    res = extrair_textos("outro.pdf", ["Extrato 00.000.000/0001-91\nsem nota de corretagem"])
    assert res.notas == []
    [rejeitada] = res.rejeitadas
    assert "corretora não identificada" in rejeitada.motivo and "tentou" not in rejeitada.motivo


def test_sem_identificar_a_corretora_a_nota_e_recusada() -> None:
    """Sem um único código nem um único CNPJ, duas corretoras virariam a mesma conta."""
    paginas, _ = _ler("xp_2026_08_bovespa")
    sem_perfil = _sem_nome_nem_cnpj(paginas, "999-9")
    sem_id = [p.replace("999-9", "").replace("00.000.000/0001-91", "") for p in sem_perfil]
    outra = [f"{p}\n11.111.111/0001-11\n22.222.222/0001-22" for p in sem_id]
    res = extrair_textos("nova.pdf", outra)
    assert res.notas == [] and "corretora não identificada" in res.rejeitadas[0].motivo


def test_corretora_sem_perfil_pelo_codigo_ou_pelo_cnpj() -> None:
    pelo_codigo = chave_corretora(["88-4 123", "sem nada"])
    pelo_cnpj = chave_corretora(["C.N.P.J. 00.000.000/0001-91"])
    assert (pelo_codigo, pelo_cnpj) == ("codigo:88", "cnpj:00000000000191")
    assert nome_da_chave("codigo:88") == "CORRETORA 88"
    assert nome_da_chave("cnpj:00000000000191") == "CORRETORA CNPJ 00000000000191"
    assert chave_corretora(["88-4 123", "85-0 123"]) is None
    assert chave_corretora(["sem nada"]) is None


@pytest.mark.parametrize(
    ("linha", "impresso"),
    [
        ("Número da Corretora 88-4 Cliente", "(código 88 na B3)"),
        ("Numero da Corretora 88-4", "(código 88 na B3)"),
        ("NÚMERO DA CORRETORA\t88-4 Cliente", "(código 88 na B3)"),
        ("Númeroda Corretora 88-4 Cliente", "(código 88 na B3)"),
    ],
)
def test_corretora_desconhecida_com_o_codigo_na_linha_do_rotulo(linha: str, impresso: str) -> None:
    """A CM Capital imprime o código da B3 no próprio rótulo, sem a conta na mesma linha; a
    mensagem mostra o código lido, para o usuário saber qual corretora falta."""
    with pytest.raises(ExtracaoError, match="corretora não identificada") as erro:
        classificar(f"NOTA DE CORRETAGEM\nCorretora Nova S.A.\n{linha}\n")
    assert impresso in str(erro.value)


def test_codigo_no_rotulo_nao_identifica_a_corretora() -> None:
    """O código no rótulo só informa: "3-5" é o da XP, mas sem a conta ao lado o layout não é o
    que o perfil da XP sabe ler, e a nota continua recusada dizendo o código."""
    with pytest.raises(ExtracaoError, match=r"código 3 na B3"):
        classificar("NOTA DE CORRETAGEM\nCorretora Nova S.A.\nNúmero da Corretora 3-5 Cliente\n")


@pytest.mark.parametrize(
    "linha",
    ["Número da Corretora 123456-7 Cliente", "Número da Corretora", "Número da Corretora 88"],
)
def test_rotulo_sem_codigo_valido_nao_mostra_codigo(linha: str) -> None:
    """A conta do cliente (mais de 4 dígitos) nunca aparece na mensagem como se fosse o código."""
    with pytest.raises(ExtracaoError, match="corretora não identificada") as erro:
        classificar(f"NOTA DE CORRETAGEM\nCorretora Nova S.A.\n{linha}\n")
    assert "código" not in str(erro.value).split(":")[0]


def test_bb_cabecalho_conta_e_resumo_em_blocos() -> None:
    """BB (2020): número "DDMMAAAA/número" com a data do pregão, conta com pontos e dígito,
    totais sem D/C (o sentido vem da compra) e resumo dos negócios em bloco."""
    paginas, _ = _ler("bb_2020_07_bovespa_fii")
    [nota] = extrair_textos("x.pdf", paginas).notas
    assert (nota.numero, nota.conta, nota.data_pregao) == (
        "1000011",
        "123456",
        date(2020, 7, 6),
    )
    r = nota.resumo_bovespa
    assert r is not None
    assert (r.compras, r.vendas, r.valor_operacoes) == (
        Decimal("483.41"),
        Decimal("0"),
        Decimal("483.41"),
    )
    assert (r.total_cblc.valor, r.total_cblc.dc) == (Decimal("483.54"), "D")
    assert (r.liquido.valor, r.liquido.dc) == (Decimal("493.44"), "D")
    assert sum(c.valor for c in r.custos) == Decimal("493.44") - Decimal("483.41")


def test_bb_data_do_numero_da_nota_tem_de_ser_a_do_pregao() -> None:
    """Se o número traz outra data, a nota não é lida (falhar alto, nunca um número errado)."""
    paginas, _ = _ler("bb_2020_07_bovespa_fii")
    paginas[0] = paginas[0].replace("06072020/1.000.011", "07072020/1.000.011", 1)
    res = extrair_textos("x.pdf", paginas)
    assert res.notas == [] and res.rejeitadas
    assert "não é a do pregão" in res.rejeitadas[0].motivo


def test_bb_com_irrf_sobre_operacoes_e_recusada() -> None:
    """Sem nota da BB com IRRF conferida, o valor poderia virar custo sem aviso: a nota é recusada
    com o motivo (falhar alto)."""
    paginas, _ = _ler("bb_2020_07_bovespa_fii")
    paginas[-1] = paginas[-1] + "\nI.R.R.F. s/ operações, base 1.000,00 0,05\n"
    res = extrair_textos("x.pdf", paginas)
    assert res.notas == [] and res.rejeitadas
    assert "I.R.R.F." in res.rejeitadas[0].motivo


def test_inter_cabecalho_conta_resumo_e_notas_de_rodape() -> None:
    """Inter (2020): rótulos e valores na mesma linha, mercado "VIS", notas de rodapé (1), (2),
    (A+B) e "/Futuro" fora dos valores, subtotal "Total(1+2+3) A" do CBLC e total da Bolsa com
    sinal de menos e D ("-0,01 D") gravado como débito positivo."""
    paginas, _ = _ler("inter_2020_02_bovespa")
    [nota] = extrair_textos("x.pdf", paginas).notas
    assert (nota.numero, nota.conta, nota.data_pregao) == (
        "1000012",
        "123456",
        date(2020, 2, 3),
    )
    assert {n.mercado for n in nota.negocios_bovespa} == {"VISTA"}
    r = nota.resumo_bovespa
    assert r is not None
    assert (r.compras, r.vendas, r.valor_operacoes) == (
        Decimal("172.40"),
        Decimal("200.23"),
        Decimal("372.63"),
    )
    vl = r.valor_liquido_operacoes
    assert (vl.valor, vl.dc) == (Decimal("27.83"), "C")
    assert (r.total_cblc.valor, r.total_cblc.dc) == (Decimal("27.73"), "C")
    assert (r.total_bovespa.valor, r.total_bovespa.dc) == (Decimal("0.01"), "D")
    assert (r.total_despesas.valor, r.total_despesas.dc) == (Decimal("0.00"), "D")
    assert (r.liquido.valor, r.liquido.dc) == (Decimal("27.72"), "C")
    assert r.irrf == Decimal("0.01") and r.irrf_base == Decimal("200.23")


def test_inter_nota_com_valor_de_bolsa_a_credito_e_recusada() -> None:
    """Total da Bolsa com C não foi visto em nota Inter: a nota não entra (falhar alto)."""
    paginas, _ = _ler("inter_2020_02_bovespa")
    paginas[0] = paginas[0].replace("Total Bolsa B -0,01 D", "Total Bolsa B 0,01 C", 1)
    res = extrair_textos("x.pdf", paginas)
    assert res.notas == [] and res.rejeitadas


def _inter_de_compra() -> list[str]:
    """A nota Inter da fixture virada em nota de compra (cada C/V e D/C trocado), com os débitos
    impressos com sinal de menos, como na nota de compra de 2019 de um usuário."""
    paginas, _ = _ler("inter_2020_02_bovespa")
    texto = re.sub(
        r"^( 1-Bovespa )([CV])( .* )([CD])$",
        lambda m: m[1] + ("C" if m[2] == "V" else "V") + m[3] + ("D" if m[4] == "C" else "C"),
        paginas[0],
        flags=re.MULTILINE,
    )
    trocas = {
        "Vendas à Vista 200,23\nCompras à Vista 172,40": (
            "Vendas à Vista 172,40\nCompras à Vista 200,23"
        ),
        "Valor Líquido das Operações(1) 27,83 C": "Valor Líquido das Operações(1) -27,83 D",
        "Total(1+2+3) A 27,73 C": "Total(1+2+3) A -27,93 D",
        "base 200,23 0,01 D": "base 172,40 0,00 D",
        "para 05/02/2020 27,72 C": "para 05/02/2020 -27,94 D",
    }
    for velho, novo in trocas.items():
        assert velho in texto
        texto = texto.replace(velho, novo)
    return [texto, *paginas[1:]]


def test_inter_nota_de_compra_com_debitos_negativos() -> None:
    """Inter (2019): numa nota de compra, o valor líquido, o "Total A" e o líquido saem com sinal
    de menos e D ("-27,83 D"), como o total da Bolsa: o menos repete o D, e o valor é gravado
    positivo com D."""
    [nota] = extrair_textos("x.pdf", _inter_de_compra()).notas
    assert {n.cv for n in nota.negocios_bovespa} == {"C", "V"}
    r = nota.resumo_bovespa
    assert r is not None
    assert (r.compras, r.vendas) == (Decimal("200.23"), Decimal("172.40"))
    assert (r.valor_liquido_operacoes.valor, r.valor_liquido_operacoes.dc) == (
        Decimal("27.83"),
        "D",
    )
    assert (r.total_cblc.valor, r.total_cblc.dc) == (Decimal("27.93"), "D")
    assert (r.liquido.valor, r.liquido.dc) == (Decimal("27.94"), "D")


def test_inter_valor_negativo_a_credito_e_recusado() -> None:
    """Menos com C não foi visto: a nota não entra (falhar alto)."""
    paginas = _inter_de_compra()
    paginas[0] = paginas[0].replace("-27,83 D", "-27,83 C", 1)
    res = extrair_textos("x.pdf", paginas)
    assert res.notas == [] and "negativo sem D" in res.rejeitadas[0].motivo
