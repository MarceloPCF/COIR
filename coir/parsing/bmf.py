"""Gramática BM&F (SINACOR) nas variantes XP (antiga e nova) e BTG.

XP: resumo em quatro pares "linha de rótulos" / "linha de valores", com "|" e D/C em posições
variáveis. BTG: cada valor vem antes do seu rótulo; os indicadores D/C ficam soltos no fim e o sinal
é deduzido dos negócios.
"""

import re
from decimal import Decimal
from typing import Literal

from coir.domain.nota import CategoriaCusto, Custo, Montante, NegocioBMF, ResumoBMF
from coir.erros import ExtracaoError
from coir.parsing import rotulos
from coir.parsing.bovespa import RE_SO_VALOR
from coir.parsing.numeros import RE_DECIMAL, RE_INTEIRO, data_br, decimal_br, montantes

Variante = Literal["xp", "btg"]

RE_NEGOCIO = re.compile(
    rf"^\s*(?P<cv>[CV])\s+(?P<mercadoria>[A-Z0-9]{{3,}}(?:\s(?:[FGHJKMNQUVXZ]\d{{2}}|PPPP))?)\s+"
    rf"(?:(?P<contraparte>@)?(?P<vencimento>\d{{2}}/\d{{2}}/\d{{4}})\s+)?"
    rf"(?P<qtd>{RE_INTEIRO})\s+(?P<preco>{RE_DECIMAL})\s+(?P<tipo>[A-ZÀ-Ú][A-ZÀ-Ú. ]*?)\s+"
    rf"(?P<valor>{RE_DECIMAL})(?:\s+(?P<dc>[DC]))?\s+(?P<taxa>{RE_DECIMAL})\s*$"
)
# XP: rótulos (rotulos.yaml) que abrem cada linha de rótulos -> nomes dos valores da linha seguinte
LINHAS_XP: tuple[tuple[tuple[str, ...], tuple[str, ...]], ...] = (
    (("venda_disponivel",),
     ("venda_disp", "compra_disp", "venda_opc", "compra_opc", "valor_negocios")),
    (("irrf", "irrf_day_trade"),
     ("irrf", "irrf_dt", "taxa_operacional", "taxa_registro", "taxas_bmf")),
    (("outros_custos",),
     ("outros_custos", "impostos", "ajuste_posicao", "ajuste_dt", "total_custos")),
    (("outros", "irrf_operacional"),
     ("outros", "irrf_operacional", "conta_investimento", "conta_normal", "liquido_parcial",
      "liquido")),
)  # fmt: skip
# BTG: rótulos na ordem do texto; o i-ésimo valor do bloco pertence ao i-ésimo rótulo
ROTULOS_BTG: tuple[tuple[str, str], ...] = (
    ("outros", "Outros"),
    ("irrf_corretagem", "IRRF Corretagem"),
    ("conta_investimento", "Total Conta Investimento"),
    ("conta_normal", "Total Conta Normal"),
    ("liquido_parcial", "Total liquido (#)"),
    ("liquido", "Total líquido da nota"),
    ("ajuste_posicao", "Ajuste de posição"),
    ("ajuste_dt", "Ajuste day trade"),
    ("total_custos", "Total das despesas"),
    ("irrf_dt", "IRRF Day Trade (proj.)"),
    ("taxa_operacional", "Taxa operacional"),
    ("taxa_registro", "Taxa registro BM&F"),
    ("taxas_bmf", "Taxas BM&F (emol+f.gar)"),
    ("irrf", "IRRF"),
    ("compra_disp", "Compra disponível"),
    ("venda_opc", "Venda Opções"),
    ("compra_opc", "Compra Opções"),
    ("valor_negocios", "Valor dos negócios"),
    ("venda_disp", "Venda disponível"),
    ("outros_custos", "+Outros Custos"),
    ("impostos", "I.S.S"),
)


RE_CONTA_XP = re.compile(r"^\s*(?P<conta>\d+)\s*$")
# BTG: número inteiro no fim da linha do endereço (não o "0,00" de um negócio)
RE_CONTA_BTG = re.compile(r"(?:^|\s)(\d{3,})\s*$")
# "CIDADE - UF 000000" (o fim do endereço do cliente e a conta) ou só a conta
RE_CONTA_BTG_NO_FIM = re.compile(r"(?:^|-\s*[A-Z]{2}\s+)(\d{3,})\s*$")
CODIGO_CLIENTE_NO_FIM = re.compile(rotulos.padrao("codigo_cliente", colado=True) + r"\s*$")
# o que o COIR não reconhece precisa falhar alto: o negócio de ajuste zero não muda nenhum total, e
# a conciliação não daria falta dele. Vale C/V no começo com a mercadoria em qualquer grafia, ou em
# outra coluna se a linha trouxer vencimento e dois valores
RE_PARECE_NEGOCIO = re.compile(
    r"^\s*[CV]\s+[A-Z0-9]{3,}\b.*\d,\d"
    r"|^\s*[CV]\s+(?=\S*[^\W\d_]).*\d,\d.*\d,\d"
    r"|(?:^|\s)[CV]\s.*\d{2}/\d{2}/\d{4}.*\d,\d.*\d,\d"
)


def negocio_da_linha(linha: str) -> NegocioBMF | None:
    """O negócio BM&F de uma linha, None se ela não for do layout."""
    m = RE_NEGOCIO.match(linha)
    if not m:
        return None
    venc = m["vencimento"]
    return NegocioBMF(
        cv=m["cv"],  # type: ignore[arg-type]
        mercadoria=m["mercadoria"].replace(" ", ""),
        vencimento=data_br(venc) if venc and not venc.endswith("/0001") else None,
        quantidade=decimal_br(m["qtd"]),
        preco=decimal_br(m["preco"]),
        tipo=re.sub(r"\s+", " ", m["tipo"]).strip(),
        valor=decimal_br(m["valor"]),
        dc=m["dc"],  # type: ignore[arg-type]
        taxa_operacional=decimal_br(m["taxa"]),
    )


def negocios(texto: str) -> list[NegocioBMF]:
    saida: list[NegocioBMF] = []
    for linha in texto.splitlines():
        negocio = negocio_da_linha(linha)
        if negocio is None:
            if RE_PARECE_NEGOCIO.search(linha):
                raise ExtracaoError(f"linha de negócio BM&F fora do padrão: {linha.strip()!r}")
            continue
        saida.append(negocio)
    return saida


def _valores_xp(texto: str) -> dict[str, Montante]:
    linhas = [linha for linha in texto.splitlines() if linha.strip()]
    valores: dict[str, Montante] = {}
    for chaves, nomes in LINHAS_XP:
        inicio = rotulos.referencia(*chaves)
        i = next((k for k, linha in enumerate(linhas) if rotulos.no_inicio(linha, *chaves)), None)
        if i is None or i + 1 >= len(linhas):
            raise ExtracaoError(f"resumo BM&F: linha de rótulos {inicio!r} não encontrada")
        lidos = montantes(linhas[i + 1])
        if len(lidos) != len(nomes):
            raise ExtracaoError(
                f"resumo BM&F: {len(lidos)} valores após {inicio!r} (esperado {len(nomes)})"
            )
        valores.update(zip(nomes, lidos, strict=True))
    return valores


def _valores_btg(texto: str, ajuste_dt: Decimal, total: Decimal) -> dict[str, Montante]:
    linhas = [linha.strip() for linha in texto.splitlines() if linha.strip()]
    inicio = next((i for i, s in enumerate(linhas) if rotulos.linha_inteira(s, "outros")), None)
    fim = next((i for i, s in enumerate(linhas) if inicio is not None and i > inicio
                and rotulos.linha_inteira(s, "iss")), None)  # fmt: skip
    if inicio is None or fim is None:
        raise ExtracaoError("resumo BM&F (BTG): bloco Outros ... I.S.S não encontrado")
    valores = [v for linha in linhas[inicio:fim] if RE_SO_VALOR.match(linha) or _so_valores(linha)
               for v in montantes(linha)]  # fmt: skip
    if len(valores) != len(ROTULOS_BTG):
        raise ExtracaoError(
            f"resumo BM&F (BTG): {len(valores)} valores (esperado {len(ROTULOS_BTG)})"
        )
    lidos = dict(zip((nome for nome, _ in ROTULOS_BTG), valores, strict=True))
    # D/C soltos no fim: o sinal de cada ajuste vem dos negócios (a conciliação confere os valores)
    sinais = {"valor_negocios": total, "ajuste_dt": ajuste_dt, "ajuste_posicao": total - ajuste_dt}
    for nome, referencia in sinais.items():
        lidos[nome] = Montante(valor=lidos[nome].valor, dc="C" if referencia >= 0 else "D")
    return lidos


def _so_valores(linha: str) -> bool:
    return bool(re.fullmatch(rf"(?:{RE_DECIMAL}\s*)+", linha))


def resumo(texto: str, variante: Variante, negocios_bmf: list[NegocioBMF]) -> ResumoBMF:
    if variante == "xp":
        v = _valores_xp(texto)
    else:

        def soma(so_day_trade: bool) -> Decimal:
            return sum((n.valor if n.dc == "C" else -n.valor for n in negocios_bmf
                        if n.day_trade or not so_day_trade), Decimal(0))  # fmt: skip

        v = _valores_btg(texto, soma(True), soma(False))
    custos = (
        Custo(rotulo="Taxa operacional", categoria=CategoriaCusto.CORRETAGEM, grupo="bmf",
              valor=v["taxa_operacional"].valor),
        Custo(rotulo="Taxa registro BM&F", categoria=CategoriaCusto.REGISTRO, grupo="bmf",
              valor=v["taxa_registro"].valor),
        Custo(rotulo="Taxas BM&F (emol+f.gar)", categoria=CategoriaCusto.TAXAS_BMF, grupo="bmf",
              valor=v["taxas_bmf"].valor),
        Custo(rotulo="+Outros Custos", categoria=CategoriaCusto.OUTROS, grupo="bmf",
              valor=v["outros_custos"].valor),
        Custo(rotulo="Outros", categoria=CategoriaCusto.OUTROS, grupo="bmf",
              valor=v["outros"].valor),
    )  # fmt: skip
    liquido = v["liquido"]
    if variante == "btg":
        base = v["ajuste_dt"].assinado - v["total_custos"].valor - v["impostos"].valor
        liquido = Montante(valor=liquido.valor, dc="C" if base >= 0 else "D")
    return ResumoBMF(
        valor_negocios=v["valor_negocios"],
        ajuste_posicao=v["ajuste_posicao"],
        ajuste_day_trade=v["ajuste_dt"],
        custos=custos,
        total_custos=v["total_custos"].valor,
        impostos=v["impostos"].valor,
        irrf=v["irrf"].valor,
        irrf_day_trade=v["irrf_dt"].valor,
        liquido=liquido,
    )


def conta(texto: str, variante: Variante) -> str:
    """Conta do cliente da nota BM&F, sem zeros à esquerda."""
    linhas = [linha for linha in texto.splitlines() if linha.strip()]
    if variante == "xp":
        # 2022+: a conta vem logo após "Codigo do Cliente"; antes, na última linha
        for i, linha in enumerate(linhas[:-1]):
            if rotulos.linha_inteira(linha, "codigo_cliente"):
                m = RE_CONTA_XP.match(linhas[i + 1])
                if m:
                    return str(int(m["conta"]))
        m = RE_CONTA_XP.match(linhas[-1]) if linhas else None
        if m:
            return str(int(m["conta"]))
        raise ExtracaoError("conta do cliente (BM&F XP) não impressa")
    # BTG: no fim da linha seguinte a "... Código cliente" (depois do endereço) ou, conforme a ordem
    # do texto no PDF, na última linha. Esta pode ser o rodapé (telefone da ouvidoria, endereço da
    # BTG): com o rótulo impresso, só vale no formato da conta
    com_rotulo = [i for i, linha in enumerate(linhas) if CODIGO_CLIENTE_NO_FIM.search(linha)]
    for i in com_rotulo:
        m = RE_CONTA_BTG.search(linhas[i + 1]) if i + 1 < len(linhas) else None
        if m:
            return str(int(m.group(1)))
    no_fim = RE_CONTA_BTG_NO_FIM if com_rotulo else re.compile(r"(\d+)\s*$")
    m = no_fim.search(linhas[-1]) if linhas else None
    if m:
        return str(int(m.group(1)))
    raise ExtracaoError("conta do cliente (BM&F BTG) não encontrada")
