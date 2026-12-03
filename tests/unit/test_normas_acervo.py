"""Conversão de HTML em texto do baixador de normas (tools/normas_acervo.py).

Os fechamentos malformados (``</script >``, ``</script foo="bar">``, ``</SCRIPT\\n>``) são aceitos
pelos navegadores; a regra py/bad-tag-filter do CodeQL exige que o filtro também os aceite.
"""

from __future__ import annotations

import pytest

from tools.normas_acervo import _NAV_HEADER, _texto_html


@pytest.mark.parametrize(
    "bloco",
    [
        "<script>alerta()</script>",
        "<script>alerta()</script >",
        '<script>alerta()</script foo="bar">',
        "<SCRIPT>alerta()</SCRIPT\n>",
        "<Script type='text/javascript'>if (a<b) {x()}</sCrIpT\t>",
        "<style>p{color:red}</style>",
        "<style media=print>p{color:red}</style >",
        "<STYLE>p{color:red}</STYLE\nfoo>",
    ],
)
def test_script_e_style_saem_inteiros_com_fechamento_malformado(bloco: str) -> None:
    assert _texto_html(f"<p>Art. 1º</p>{bloco}<p>Art. 2º</p>") == "Art. 1º\n Art. 2º"


def test_varios_blocos_de_script_sem_engolir_o_texto_entre_eles() -> None:
    h = "<script>a()</script >meio<script>b()</script\n>fim"
    assert _texto_html(h) == "meiofim"


@pytest.mark.parametrize(
    "tachado",
    [
        "<strike>texto velho</strike>",
        "<strike>texto velho</strike >",
        '<STRIKE class="r">texto velho</strike\n>',
        "<s>texto velho</s >",
        "<S>texto velho</s>",
        '<del datetime="2025">texto velho</del foo>',
    ],
)
def test_tachado_vira_revogado_com_fechamento_malformado(tachado: str) -> None:
    assert _texto_html(f"I - {tachado} texto novo") == "I - [[REVOGADO: texto velho]] texto novo"


def test_tachado_curto_nao_fecha_em_outra_tag_com_a_mesma_letra() -> None:
    h = "<s>a <span>b</span> c</s> d"
    assert _texto_html(h) == "[[REVOGADO: a b c]] d"


def test_quebra_de_linha_aceita_espaco_e_atributos() -> None:
    h = 'a<br>b<br/>c<br />d<br clear="all">e</p >f</DIV\n>g</li class=x>h</tr>i</h2 >j'
    assert _texto_html(h) == "a\nb\nc\nd\ne\nf\ng\nh\ni\nj"


def test_fechamento_parecido_nao_vira_quebra() -> None:
    assert _texto_html("a</pre>b</span>c") == "a b c"


def test_html_bem_formado_sem_mudanca() -> None:
    h = (
        "<html><head><style>x{}</style><script>y()</script></head><body>"
        "<h1>Lei n&ordm; 1</h1><p>Art. 1&ordm;&nbsp;Texto.</p>"
        "<p><strike>Antigo</strike> Novo</p><ul><li>um</li><li>dois</li></ul>"
        "<table><tr><td>c1</td><td>c2</td></tr></table></body></html>"
    )
    assert _texto_html(h) == (
        "Lei nº 1\n Art. 1º Texto.\n [[REVOGADO: Antigo]] Novo\n um\n dois\n c1 c2"
    )


@pytest.mark.parametrize(
    "bloco",
    [
        "<nav><a href='/x'>menu</a></nav>",
        "<nav class='m'>menu</nav >",
        "<HEADER>topo</header\n>",
        '<header id="h">topo</header foo="bar">',
    ],
)
def test_nav_e_header_das_paginas_gov_br_saem_inteiros(bloco: str) -> None:
    assert _NAV_HEADER.sub("", f"antes{bloco}depois") == "antesdepois"
