"""A leitura pela posição na página (``coir.parsing.visual`` e ``coir.parsing.posicao``): notas
fictícias de uma corretora inventada, com os campos gravados fora de ordem no PDF, como fazem as
corretoras que nenhum perfil conhece. O que não fecha ou é ambíguo continua recusado."""

import json
from collections.abc import Sequence
from decimal import Decimal
from pathlib import Path

import pypdfium2 as pdfium
import pytest

from coir.domain.nota import NotaExtraida
from coir.erros import ExtracaoError
from coir.parsing import bmf, leitura, posicao, visual
from coir.parsing.extrair import ResultadoExtracao, extrair_pdf, extrair_textos
from coir.parsing.paginas import carregar_perfis
from coir.parsing.texto_pdf import paginas as texto_gravado
from coir.parsing.visual import Letra, montar
from tests import notas_visuais as nv

D = Decimal
FIXTURES = Path(__file__).parents[2] / "fixtures" / "notas"


def _extrair(pasta: Path, *folhas: Sequence[nv.Campo], semente: int = 1) -> ResultadoExtracao:
    return extrair_pdf(nv.gravar(pasta / "nota.pdf", folhas, semente))


def _uma(res: ResultadoExtracao) -> NotaExtraida:
    assert [r.motivo for r in res.rejeitadas] == []
    [nota] = res.notas
    return nota


def _recusada(res: ResultadoExtracao) -> str:
    assert not res.notas and len(res.rejeitadas) == 1
    return res.rejeitadas[0].motivo


# --------------------------------------------------------------------------- texto remontado
def _palavra(texto: str, x: float, y: float, altura: float = 10) -> list[Letra]:
    return [Letra(c, x + 5 * i, x + 5 * i + 5, y, y + altura) for i, c in enumerate(texto)
            if c != " "]  # fmt: skip


def test_celulas_separadas_por_dois_espacos_e_palavras_por_um() -> None:
    letras = [*_palavra("10,00", 300, 50), *_palavra("Taxa de", 0, 50), *_palavra("Total", 0, 30)]
    linhas = montar(letras).splitlines()
    assert linhas[0].split("  ")[0] == "Taxa de" and linhas[0].endswith("  10,00")
    assert linhas[1] == "Total"
    assert montar([]) == ""


def test_altura_declarada_pela_fonte_nao_muda_as_linhas(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Defeito achado no CI do Linux em 25/12/2026: sem a fonte embutida, a substituta do sistema
    declarava letras mais altas, duas linhas próximas viravam uma e um valor se perdia."""
    pdf = nv.gravar(tmp_path / "nota.pdf", [[*nv.nota(), (200, 60, "Nr. nota"), (200, 71, "9999")]])
    esperado = visual.paginas(pdf, [0])
    caixa = pdfium.PdfTextPage.get_charbox

    def mais_alta(self: pdfium.PdfTextPage, index: int, loose: bool = False) -> tuple[float, ...]:
        x0, baixo, x1, alto = caixa(self, index, loose)
        return x0, baixo - 1, x1, alto + 2

    monkeypatch.setattr(pdfium.PdfTextPage, "get_charbox", mais_alta)
    assert visual.paginas(pdf, [0]) == esperado


def test_coordenada_absurda_nao_vira_linha_sem_fim() -> None:
    texto = montar([*_palavra("a", 0, 50), *_palavra("b", 9e9, 50)])
    assert texto.split() == ["a", "b"] and len(texto) < 3000


def test_letra_desenhada_duas_vezes_conta_uma() -> None:
    """Negrito simulado: a mesma letra no mesmo ponto. Repetida em outro ponto, são duas."""
    assert montar([*_palavra("11,00", 0, 50), *_palavra("11,00", 0.1, 50)]) == "11,00"


def test_txt_e_pagina_girada_nao_sao_remontados(tmp_path: Path) -> None:
    txt = tmp_path / "nota.txt"
    txt.write_text("qualquer coisa", encoding="utf-8")
    assert visual.paginas(txt, [0]) == {}
    girada = nv.gravar(tmp_path / "girada.pdf", [nv.nota()], girar=90)
    assert visual.paginas(girada, [0]) == {}
    res = extrair_pdf(girada)
    assert not res.notas and res.rejeitadas  # nem lida, nem derruba a importação


# ------------------------------------------------------------------ corretora desconhecida
@pytest.mark.parametrize("semente", range(1, 6))
def test_le_a_nota_em_qualquer_ordem_de_gravacao(tmp_path: Path, semente: int) -> None:
    pdf = nv.gravar(tmp_path / "nota.pdf", [nv.nota()], semente)
    # sem a posição, a ordem do texto não deixa ler
    assert not extrair_textos("nota.pdf", texto_gravado(pdf)).notas
    res = extrair_pdf(pdf)
    nota = _uma(res)
    assert (nota.corretora, nota.conta, nota.numero) == ("CORRETORA 999", "1234567", "4321")
    assert [(n.cv, n.especificacao, n.quantidade, n.preco, n.valor, n.dc)
            for n in nota.negocios_bovespa] == [
        ("C", "PETROBRAS PN N2", D(100), D("30.00"), D("3000.00"), "D"),
        ("V", "VALE ON NM", D(100), D("60.00"), D("6000.00"), "C"),
    ]  # fmt: skip
    r = nota.resumo_bovespa
    assert r is not None
    # 3.000,00 - 2,25 - 0,45 - 10,89 = 2.986,41; o IRRF de 0,30 é só informado
    assert r.liquido.assinado == D("2986.41") and r.irrf == D("0.30")
    assert sum(c.valor for c in r.custos) == D("13.59")
    assert any("sem perfil" in a and "confira as operações" in a for a in res.avisos)
    assert list(res.perguntar) == ["codigo:999"]
    [cliente] = res.clientes.values()
    assert cliente.cpf == "00000000000"


def test_nota_com_senha(tmp_path: Path) -> None:
    pdf = nv.gravar(tmp_path / "nota.pdf", [nv.nota()], senha="000")
    assert _uma(extrair_pdf(pdf, ["000"])).numero == "4321"
    assert not extrair_pdf(pdf).notas


def test_nota_de_duas_folhas(tmp_path: Path) -> None:
    primeira = [*nv.cabecalho(folha="1"), *nv.negocios(nv.NEGOCIOS[:1]), (330, 500, "CONTINUA...")]
    segunda = [*nv.cabecalho(folha="2"), *nv.negocios(nv.NEGOCIOS[1:]), *nv.resumo()]
    nota = _uma(_extrair(tmp_path, primeira, segunda))
    assert nota.paginas == (1, 2) and len(nota.negocios_bovespa) == 2
    # sem a primeira folha, a nota não entra
    assert "folhas fora de sequência" in _recusada(_extrair(tmp_path, segunda))


def test_nota_que_nao_fecha_nao_leva_a_vizinha(tmp_path: Path) -> None:
    ruim = nv.trocar([*nv.cabecalho("4322"), *nv.negocios(), *nv.resumo()],
                     {"2.986,41": "2.996,41"})  # fmt: skip
    res = _extrair(tmp_path, nv.nota(), ruim)
    assert [n.numero for n in res.notas] == ["4321"]
    [r] = res.rejeitadas
    assert r.paginas == (2,) and "nada desta nota foi gravado" in r.motivo


# ------------------------------------------------- o que já fez BB, Inter e Clear falharem
def test_totais_sem_dc_e_numero_com_data(tmp_path: Path) -> None:
    """Como a BB: o sentido dos totais sai da conta (compra), e a conciliação confere."""
    nota = _uma(_extrair(tmp_path, nv.nota_estilo_bb()))
    assert (nota.numero, nota.conta) == ("4321", "1234567")
    assert nota.resumo_bovespa is not None
    assert nota.resumo_bovespa.liquido.assinado == D("-401.86")  # 391,86 + 0,10 + 0,01 + 9,89
    assert nota.negocios_bovespa[0].especificacao == "FII KINEA RI CI ER - KNRI11"


def test_cabecalho_em_linha_rodapes_e_debito_negativo(tmp_path: Path) -> None:
    """Como a Inter: a corretagem é a da linha dela, e não a do "IR sobre Corretagem 0,00"."""
    nota = _uma(_extrair(tmp_path, nv.nota_estilo_inter()))
    assert (nota.numero, nota.conta) == ("4321", "1234567")
    r = nota.resumo_bovespa
    assert r is not None and r.total_bovespa.assinado == D("-0.45")
    assert {c.rotulo: c.valor for c in r.custos}["Corretagem"] == D("10.00")
    assert r.total_despesas.valor == D("10.50") and r.liquido.assinado == D("2986.80")


def test_codigo_colado_na_praca_e_dc_antes_do_valor() -> None:
    n = posicao.negocio_da_linha("B3 RV LISTADOC VISTA  FII BCFFII BCFF11 CI  10  80,00  800,00 D")
    assert n is not None and (n.cv, n.especificacao, n.dc) == ("C", "FII BCFFII BCFF11 CI", "D")
    n = posicao.negocio_da_linha("1-Bovespa  V  Fracionário  VALE ON NM  3  60,00  C  180,00")
    assert n is not None and (n.cv, n.valor, n.dc) == ("V", D("180.00"), "C")


@pytest.mark.parametrize("nome", ["bb_2020_07_bovespa_fii", "inter_2020_02_bovespa"])
def test_conta_igual_a_do_perfil(nome: str) -> None:
    """A conta é parte da chave da nota: a leitura pela posição tem de dar a mesma do perfil,
    senão a mesma nota entraria em dobro."""
    texto = (FIXTURES / f"{nome}.txt").read_text(encoding="utf-8")
    [nota] = extrair_textos("a.pdf", [texto]).notas
    assert posicao.conta(texto) == nota.conta


def test_corretagem_da_inter_nao_e_o_ir_sobre_ela() -> None:
    """Defeito achado em 25/12/2026: a nota da Inter com corretagem era recusada, porque a linha
    "IR Sobre Corretagem 0,00" vinha antes. 27,73 - 0,01 - 2,50 = 25,22."""
    texto = (FIXTURES / "inter_2020_02_bovespa.txt").read_text(encoding="utf-8")
    cobrada = texto.replace("Corretagem 0,00 D", "Corretagem 2,50 D").replace("27,72 C", "25,22 C")
    assert cobrada.count("2,50 D") == 1 and "IR Sobre Corretagem 0,00" in cobrada
    r = _uma(extrair_textos("inter.pdf", [cobrada])).resumo_bovespa
    assert r is not None and r.total_despesas.valor == D("2.50")
    com_ir = texto.replace("IR Sobre Corretagem 0,00", "IR Sobre Corretagem 0,03")
    assert "IR sobre corretagem com valor" in _recusada(extrair_textos("inter.pdf", [com_ir]))


def test_bmf_pela_posicao(tmp_path: Path) -> None:
    nota = _uma(_extrair(tmp_path, nv.nota_bmf()))
    assert (nota.segmento.value, nota.conta, len(nota.negocios_bmf)) == ("bmf", "1234567", 2)
    assert nota.resumo_bmf is not None
    # 300,00 - 1,40 - 2,98 = 295,62
    assert nota.resumo_bmf.liquido.assinado == D("295.62")


# --------------------------------------------------------------- o que continua recusado
@pytest.mark.parametrize(
    ("trocas", "motivo"),
    [
        ({"2.986,41": "2.986,51"}, "líquido: esperado 2986.41, lido 2986.51"),
        ({"60,00": "61,00"}, "quantidade x preço = 6100.00 difere do valor 6000.00"),
        ({"9.000,00": "9.100,00"}, "9100"),  # negócios x resumo
        # custo sem nome conhecido não vira ajuste
        ({"Outras": "Taxa que ninguém conhece"}, "espesas"),
        ({"Líquido para 08/01/2026": "Líquido para 08/03/2026"}, "data de liquidação"),
        ({"VISTA": "MERCADO NOVO"}, "linha de negócio fora do padrão"),
        ({"Taxa de liquidação": "Emolumentos"}, "2 valores diferentes"),
    ],
)
def test_ambigua_ou_que_nao_fecha_continua_recusada(
    tmp_path: Path, trocas: dict[str, str], motivo: str
) -> None:
    res = _extrair(tmp_path, nv.trocar(nv.nota(), trocas))
    assert motivo in _recusada(res)
    assert res.rejeitadas[0].diagnostico is not None


@pytest.mark.parametrize(
    ("campos", "motivo"),
    [
        ([*nv.nota(), (200, 60, "Nr. nota"), (200, 71, "9999")], "2 valores diferentes"),
        (nv.trocar(nv.nota(), {"Data pregão": "Quando"}), "não encontrado"),
        (nv.trocar(nv.nota_estilo_bb(), {"06012026/4.321": "05012026/4.321"}), "não é a do pregão"),
    ],
)
def test_cabecalho_ambiguo_recusa(tmp_path: Path, campos: list[nv.Campo], motivo: str) -> None:
    pdf = nv.gravar(tmp_path / "nota.pdf", [campos])
    with pytest.raises(ExtracaoError, match=motivo):
        posicao.cabecalho(visual.paginas(pdf, [0])[0])
    res = extrair_pdf(pdf)
    assert _recusada(res) and res.rejeitadas[0].diagnostico is not None


@pytest.mark.parametrize(
    ("trocas", "motivo"),
    [
        ({"1,00 | D": "2,00 | D"}, "ustos"),
        ({"295,62 | C": "395,62 | C"}, "líquido"),
    ],
)
def test_bmf_que_nao_fecha_continua_recusada(
    tmp_path: Path, trocas: dict[str, str], motivo: str
) -> None:
    assert motivo in _recusada(_extrair(tmp_path, nv.trocar(nv.nota_bmf(), trocas)))


@pytest.mark.parametrize("trocas", [{"WIN G26": "win?"}, {"V": "7 V"}, {"2": "2 x"}])
def test_negocio_de_ajuste_zero_nao_reconhecido_nunca_some(
    tmp_path: Path, trocas: dict[str, str]
) -> None:
    """Defeito achado em 25/12/2026: a linha de ajuste zero não muda nenhum total, a conciliação
    fechava e a operação sumia sem aviso."""
    base = nv.nota_bmf()
    segunda = [(x, 188.5, trocas.get(t, t)) for x, y, t in base if y == 183]
    pdf = nv.gravar(tmp_path / "nota.pdf", [[*base, *segunda]])
    with pytest.raises(ExtracaoError, match="fora do padrão"):
        bmf.negocios(visual.paginas(pdf, [0])[0])
    assert _recusada(extrair_pdf(pdf))


def _mover(campos: Sequence[nv.Campo], para: dict[str, float]) -> list[nv.Campo]:
    return [(para.get(t, x), y, t) for x, y, t in campos]


def test_codigo_da_corretora_nunca_vira_conta(tmp_path: Path) -> None:
    """Achado da revisão de 25/12/2026: com a conta impressa embaixo de "Assessor", só "999-9"
    ficava embaixo de "Código cliente", e a nota entrava na conta 999."""
    campos = _mover(nv.nota(), {"1234567 -8": 505, "Assessor": 520, "77": 570})
    assert "só o código da corretora" in _recusada(_extrair(tmp_path, campos))
    perto = _mover(nv.nota(), {"1234567 -8": 440, "Assessor": 520, "77": 520})
    assert _uma(_extrair(tmp_path, perto)).conta == "1234567"


def test_endereco_ao_lado_da_conta_nao_atrapalha(tmp_path: Path) -> None:
    campos = [*nv.nota(), (30, 131, "RUA INVENTADA, 10"), (30, 56, "Tel. 0000")]
    assert _uma(_extrair(tmp_path, campos)).conta == "1234567"


def test_celula_ao_lado_nao_entra_no_nome_do_cliente(tmp_path: Path) -> None:
    campos = [*nv.nota(), (200, 106, "Banco Inventado")]
    [cliente] = _extrair(tmp_path, campos).clientes.values()
    assert cliente.nome == "FULANO DE TAL"


def test_mesma_corretora_em_qualquer_ordem_de_gravacao(tmp_path: Path) -> None:
    """Achado da revisão: conforme a ordem do texto, a corretora saía pelo código ou pelo CNPJ, e
    duas vias da mesma nota tinham chaves diferentes."""
    chaves = {_uma(_extrair(tmp_path, nv.nota(), semente=s)).chave for s in range(1, 31)}
    assert len(chaves) == 1


def test_extrato_sem_pregao_nao_e_remontado() -> None:
    def remontar(indices: Sequence[int]) -> dict[int, str]:
        assert not indices
        return {}

    extrato = "EXTRATO MENSAL\nC.N.P.J.: 00.000.000/0001-91\nSaldo 1.234,56"
    assert extrair_textos("extrato.pdf", [extrato] * 3, remontar=remontar).rejeitadas


# ------------------------------------------------------------------- corretora conhecida
def _de(corretora: str, campos: Sequence[nv.Campo]) -> list[nv.Campo]:
    ancora = next(p.ancoras[0] for p in carregar_perfis() if p.corretora == corretora)
    return nv.trocar(campos, {"CORRETORA INVENTADA S.A.": ancora})


@pytest.mark.parametrize("corretora", ["XP", "AGORA", "BTG", "EASYNVEST"])
def test_layout_novo_de_corretora_conhecida(tmp_path: Path, corretora: str) -> None:
    res = _extrair(tmp_path, _de(corretora, nv.nota()))
    assert _uma(res).corretora == corretora
    assert any("num layout que o COIR ainda não conhece" in a for a in res.avisos)
    assert not res.perguntar


def test_recusa_proposital_e_conciliacao_nao_ganham_segunda_leitura(tmp_path: Path) -> None:
    """A nota da BB com IRRF espera uma nota real, e a que o perfil leu e não fechou continua
    recusada: a posição não é um jeito de contornar as duas."""
    # também quando a BB muda o layout, e só a posição leria a nota
    nova = _extrair(tmp_path, _de("BB", nv.nota()))
    assert "ainda não conferida" in _recusada(nova)
    sem_irrf = nv.trocar(_de("BB", nv.nota()), {"0,30": "0,00"})
    assert _uma(_extrair(tmp_path, sem_irrf)).corretora == "BB"
    pedidas: list[int] = []

    def remontar(indices: Sequence[int]) -> dict[int, str]:
        pedidas.extend(indices)
        return {}

    bb = (FIXTURES / "bb_2020_07_bovespa_fii.txt").read_text(encoding="utf-8")
    com_irrf = bb.replace(" Outras\n", " I.R.R.F. s/ operações, base R$ 483,41 0,02\n Outras\n")
    assert com_irrf != bb
    [r] = extrair_textos("bb.pdf", [com_irrf], remontar=remontar).rejeitadas
    assert "ainda não conferida" in r.motivo
    inter = (FIXTURES / "inter_2020_02_bovespa.txt").read_text(encoding="utf-8")
    nao_fecha = inter.replace("27,72 C", "37,72 C")
    assert extrair_textos("inter.pdf", [nao_fecha], remontar=remontar).rejeitadas
    assert pedidas == []


def test_nota_que_o_perfil_le_nao_e_remontada() -> None:
    def remontar(_: Sequence[int]) -> dict[int, str]:
        raise AssertionError("a posição só é lida quando a ordem do texto falha")

    for esperado in sorted(FIXTURES.glob("*.esperado.json")):
        texto = esperado.with_name(json.loads(esperado.read_text("utf-8"))["id"] + ".txt")
        res = extrair_textos("a.pdf", texto.read_text("utf-8").split("\f"), remontar=remontar)
        assert res.notas, esperado.name


# ------------------------------------------------------------------------------ diagnóstico
def test_diagnostico_escolhe_a_leitura_que_mais_leu(tmp_path: Path) -> None:
    res = _extrair(tmp_path, nv.trocar(nv.nota(), {"2.986,41": "2.996,41"}))
    d = res.rejeitadas[0].diagnostico
    assert d is not None and d.grupo_corretora == "codigo:999"
    assert d.layout == "posicao" and "não fecha" in d.resumo()
    assert {g for g, _, _ in d.tentativas} == {"xp", "btg", "agora", "b3rv", "posicao"}
    linhas = [x.texto for c in d.campos for x in c.esqueleto]
    assert linhas and not any("    " in x for x in linhas)  # as colunas largas encolhem


def test_valor_do_quadro_diferente_do_padrao_falha_alto() -> None:
    with pytest.raises(ExtracaoError, match="não encontrado"):
        posicao.cabecalho("Nr. nota   Folha   Data pregão\nabc        1       06/01/2026")
    with pytest.raises(ExtracaoError, match="não encontrado"):
        leitura.resumo_bovespa("Valor das operações   10,00", "posicao")
