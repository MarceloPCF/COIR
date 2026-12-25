"""CPF e nome do cliente no cabeçalho da nota (todos os layouts SINACOR os imprimem).

O CPF vem com máscara, com traço ou ponto antes dos dígitos verificadores (000.000.000-00 ou
000.000.000.00). O nome fica na mesma linha do CPF (Ágora, BTG) ou na primeira linha depois do
rodapé de atendimento ("... Ouvidoria ..."), às vezes precedido do código do cliente (XP, Rico)
e do rótulo "Cliente" numa linha só dele. No layout BM&F novo da XP o nome vem antes da
ouvidoria, logo depois da linha do site ("Internet: ..."). No layout b3rv, entre a ouvidoria e o
nome vêm a folha e o título da nota, e o código do cliente tem dígito ("123456 - 7 NOME").
"""

import re

from coir.domain.cpf import so_digitos
from coir.domain.nota import Cliente

RE_CPF = re.compile(r"(?<![\d./])\d{3}\.\d{3}\.\d{3}[-.]\d{2}(?![\d])")
RE_CODIGO = re.compile(r"^\s*\d[\d.-]*(?:\s+-\s+\d)?\s+")
# BB: o nome vem numa linha só dele, com o número da conta antes ("123.456-7 NOME"), longe do CPF
RE_CONTA_NOME = re.compile(r"^\s*\d[\d.]*\d-\d\s+(?P<nome>[^\W\d_][^\d]*?)\s*$")
JANELA_CONTA_NOME = 30  # linhas depois do CPF em que o nome com a conta é procurado
ROTULOS = {"cliente", "corretora", "nota de corretagem"}


def cliente(texto: str, *, em_celulas: bool = False) -> Cliente | None:
    """Cliente da página, ou None se nenhum CPF estiver impresso. ``em_celulas``: a página foi
    remontada pela posição, com dois ou mais espaços entre as células; o nome é uma célula só."""
    linhas = [linha for linha in texto.splitlines() if linha.strip()]
    for i, linha in enumerate(linhas):
        m = RE_CPF.search(linha)
        if m is None:
            continue
        antes = linha[: m.start()]
        partes = antes.split("  ") if em_celulas else [antes]
        nome = next((n for p in partes if (n := _nome(p)) is not None), None)
        if nome is None:
            nome = (
                _conta_e_nome(linhas, i)
                or _depois_do_rotulo(linhas, i, "ouvidoria")
                or _depois_do_rotulo(linhas, i, "internet")
            )
        return Cliente(cpf=so_digitos(m.group(0)), nome=nome)
    return None


def _conta_e_nome(linhas: list[str], cpf: int) -> str | None:
    """Nome na linha "<conta> NOME" logo depois do CPF (layout BB, com o CPF numa linha só dele)."""
    for linha in linhas[cpf + 1 : cpf + 1 + JANELA_CONTA_NOME]:
        m = RE_CONTA_NOME.match(linha)
        if m and _nome(m["nome"]):
            return _nome(m["nome"])
    return None


def _depois_do_rotulo(linhas: list[str], cpf: int, rotulo: str) -> str | None:
    """Nome na primeira linha depois da última que contém `rotulo`, pulando rótulos soltos."""
    antes = [j for j in range(cpf) if rotulo in linhas[j].lower()]
    if not antes:
        return None
    for linha in linhas[antes[-1] + 1 : cpf]:
        pulo = linha.strip().lower()
        if pulo not in ROTULOS and not pulo.isdigit():
            return _nome(linha)
    return None


def _nome(trecho: str) -> str | None:
    nome = " ".join(RE_CODIGO.sub("", trecho).split())
    if re.search(r"\d", nome) or nome.lower() in ROTULOS:
        return None
    return nome if re.search(r"[A-Za-zÀ-ÿ]{2}", nome) else None
