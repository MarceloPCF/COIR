"""Setor das companhias para a rosca da Carteira: o campo ``SETOR_ATIV`` do cadastro de
companhias abertas da CVM (dados abertos, ODbL), num grupo curto do COIR (``setores_grupos.csv``).
A classificação setorial da bolsa não é usada.

O cadastro aqui é fictício, no layout do ``cad_cia_aberta.csv`` (latin-1, separado por ";").
"""

import csv
import json
import shutil
from pathlib import Path

import pytest

from coir import fontes
from coir.coleta import gerar
from coir.erros import ConfiguracaoError
from coir.recursos import pasta_data
from tools import procedencia
from tools.referencias import __main__ as comando
from tools.referencias import cvm
from tools.referencias import fontes as coleta

CABECALHO = "CNPJ_CIA;DENOM_SOCIAL;DT_REG;DT_CANCEL;SIT;CD_CVM;SETOR_ATIV;TP_MERC"
CNPJ_A = "11.222.333/0001-81"  # dígitos válidos, empresas fictícias
CNPJ_B = "11.444.777/0001-61"
CNPJ_C = "04.252.011/0001-10"


def _cadastro(*linhas: str) -> bytes:
    return "\n".join((CABECALHO, *linhas)).encode("latin-1") + b"\n"


CADASTRO = _cadastro(
    # registro antigo cancelado e o atual, ativo: vale o ativo, mesmo mais antigo na data
    f"{CNPJ_A};FICTÍCIA S.A.;2001-05-02;2010-01-04;CANCELADA;1;Têxtil e Vestuário;BOLSA",
    f"{CNPJ_A};FICTÍCIA S.A.;1999-03-01;;ATIVO;2;Energia  Elétrica;BOLSA",
    # dois cancelados: vale o registro mais recente
    f"{CNPJ_B};NUMÉRICA S.A.;2003-01-01;2005-01-01;CANCELADA;3;Bancos;",
    f"{CNPJ_B};NUMÉRICA S.A.;2008-01-01;2012-01-01;CANCELADA;4;Emp. Adm. Part. - Bancos;",
    # sem setor: fica de fora
    f"{CNPJ_C};SEM SETOR S.A.;2010-01-01;;ATIVO;5;;BOLSA",
)


def test_setor_por_cnpj_vale_o_registro_ativo_e_o_mais_recente() -> None:
    assert cvm.ler_setores(CADASTRO) == [
        {"cnpj": "11222333000181", "setor": "Energia Elétrica"},  # espaços do texto juntados
        {"cnpj": "11444777000161", "setor": "Emp. Adm. Part. - Bancos"},
    ]


def test_cadastro_sem_a_coluna_de_setor_falha_na_coleta() -> None:
    sem = "CNPJ_CIA;DENOM_SOCIAL\n11.222.333/0001-81;FICTÍCIA S.A.\n".encode("latin-1")
    assert cvm.ler_setores(sem) == []
    with pytest.raises(gerar.GeracaoError, match="SETOR_ATIV"):
        coleta.setores_cvm(lambda url: sem)
    pedidos: list[str] = []
    assert coleta.setores_cvm(lambda url: pedidos.append(url) or CADASTRO)
    assert pedidos == [coleta.CVM_CADASTRO]


def test_juntar_setores_vale_o_cadastro_novo_e_nunca_apaga() -> None:
    """A companhia que saiu do cadastro fica com o último setor; a que mudou de setor, com o
    novo."""
    anteriores = [{"cnpj": "1", "setor": "Bancos"}, {"cnpj": "2", "setor": "Alimentos"}]
    novas = [{"cnpj": "2", "setor": "Bebidas e Fumo"}, {"cnpj": "3", "setor": "Pesca"}]
    assert cvm.juntar_setores(anteriores, novas) == [
        {"cnpj": "1", "setor": "Bancos"},
        {"cnpj": "2", "setor": "Bebidas e Fumo"},
        {"cnpj": "3", "setor": "Pesca"},
    ]


def test_setor_novo_da_cvm_sem_grupo_e_listado() -> None:
    setores = [{"cnpj": "1", "setor": "Bancos"}, {"cnpj": "2", "setor": "Setor Novo"}]
    grupos = [{"setor_cvm": "Bancos", "grupo": "Finanças e seguros"}]
    assert cvm.setores_sem_grupo(setores, grupos) == ["Setor Novo"]


def _pasta_minima(tmp_path: Path) -> Path:
    """Uma pasta data/ com o manifesto e o pacote, como a do repositório, para o comando."""
    pasta = tmp_path / "data"
    pasta.mkdir()
    (pasta / "procedencia.csv").write_text(
        "arquivo,categoria,licenca,fonte\n"
        "setores_cvm.csv,cvm,ODbL-1.0,CVM\n"
        "setores_grupos.csv,curadoria,AGPL-3.0-or-later,COIR\n",
        encoding="utf-8",
    )
    (pasta / "pacote.json").write_text('{"formato": 3, "data": "2026-11-11"}\n', encoding="utf-8")
    (pasta / "setores_grupos.csv").write_text(
        "setor_cvm,grupo\nEnergia Elétrica,Energia elétrica\n", encoding="utf-8"
    )
    return pasta


def test_comando_setores_regrava_a_tabela_e_lista_o_setor_sem_grupo(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    pasta = _pasta_minima(tmp_path)
    (pasta / "setores_cvm.csv").write_text(
        "cnpj,setor\n99999999000191,Pesca\n", encoding="utf-8"
    )  # companhia que saiu do cadastro: continua
    baixado = tmp_path / "baixado" / "cad_cia_aberta.csv"
    baixado.parent.mkdir()
    baixado.write_bytes(CADASTRO)
    resumo = tmp_path / "resumo.md"
    args = ["setores", "--pasta", str(pasta), "--cadastro", str(baixado), "--resumo", str(resumo)]
    assert comando.main(args) == 0
    with (pasta / "setores_cvm.csv").open(encoding="utf-8", newline="") as f:
        linhas = list(csv.DictReader(f))
    assert [(r["cnpj"], r["setor"]) for r in linhas] == [
        ("11222333000181", "Energia Elétrica"),
        ("11444777000161", "Emp. Adm. Part. - Bancos"),
        ("99999999000191", "Pesca"),
    ]
    texto = resumo.read_text(encoding="utf-8")
    assert texto.startswith("3 companhias com setor; 2 setores sem grupo")
    assert "- Emp. Adm. Part. - Bancos" in texto and "- Pesca" in texto
    # a data do pacote não muda; a lista de fontes, sim
    pacote = json.loads((pasta / "pacote.json").read_text(encoding="utf-8"))
    assert pacote["data"] == "2026-11-11"
    assert pacote["fontes"]["cvm"] == {"licenca": "ODbL-1.0", "arquivos": ["setores_cvm.csv"]}
    assert "arquivos alterados: setores_cvm.csv" in capsys.readouterr().out
    # de novo, com o mesmo cadastro: nada muda
    assert comando.main(args) == 0
    assert "arquivos alterados: nenhum" in capsys.readouterr().out


def test_comando_setores_recusa_cadastro_sem_a_coluna(tmp_path: Path) -> None:
    pasta = _pasta_minima(tmp_path)
    baixado = tmp_path / "cad.csv"
    baixado.write_bytes(b"CNPJ_CIA;DENOM_SOCIAL\n")
    assert comando.main(["setores", "--pasta", str(pasta), "--cadastro", str(baixado)]) == 1
    assert not (pasta / "setores_cvm.csv").exists()


def test_setores_no_pacote_todos_com_grupo_e_procedencia() -> None:
    """A tabela do pacote: CNPJ de 14 dígitos, um setor por companhia, todo setor com grupo, 15
    grupos; a da CVM é ODbL e a de-para é curadoria do COIR."""
    pasta = pasta_data()
    setores = gerar.ler_csv(pasta / cvm.SETORES)
    grupos = gerar.ler_csv(pasta / cvm.GRUPOS)
    assert setores and tuple(setores[0]) == cvm.COLUNAS_SETORES
    assert tuple(grupos[0]) == ("setor_cvm", "grupo")
    assert all(len(r["cnpj"]) == 14 and r["cnpj"].isdigit() and r["setor"] for r in setores)
    assert len({r["cnpj"] for r in setores}) == len(setores)
    assert len({r["setor_cvm"] for r in grupos}) == len(grupos)
    assert cvm.setores_sem_grupo(setores, grupos) == []
    assert len({r["grupo"] for r in grupos}) == 15
    manifesto = procedencia.ler(pasta)
    setores_cvm = manifesto[cvm.SETORES]
    assert (setores_cvm.categoria, setores_cvm.licenca) == ("cvm", "ODbL-1.0")
    assert manifesto[cvm.GRUPOS].categoria == "curadoria"


def _copiar_tabelas(destino: Path, setores: str, grupos: str) -> Path:
    destino.mkdir()
    (destino / cvm.SETORES).write_text(setores, encoding="utf-8")
    (destino / cvm.GRUPOS).write_text(grupos, encoding="utf-8")
    return destino


def test_fontes_setores_pelo_grupo_e_texto_da_cvm_sem_grupo(tmp_path: Path) -> None:
    pasta = _copiar_tabelas(
        tmp_path / "pacote",
        "cnpj,setor\n11222333000181,Emp. Adm. Part. - Bancos\n11444777000161,Setor Novo\n",
        "setor_cvm,grupo\nEmp. Adm. Part. - Bancos,Finanças e seguros\n",
    )
    assert fontes.setores(pasta) == {
        "11222333000181": "Finanças e seguros",
        "11444777000161": "Setor Novo",  # a curadoria ainda não agrupou: o texto da CVM
    }
    # pacote antigo, sem as tabelas: nenhum setor (a rosca põe as ações em "Sem setor")
    vazio = tmp_path / "antigo"
    vazio.mkdir()
    assert fontes.setores(vazio) == {}


def test_mesmo_setor_em_dois_grupos_falha_alto(tmp_path: Path) -> None:
    pasta = _copiar_tabelas(
        tmp_path / "pacote",
        "cnpj,setor\n11222333000181,Bancos\n",
        "setor_cvm,grupo\nBancos,Finanças e seguros\nBancos,Bancos\n",
    )
    with pytest.raises(ConfiguracaoError, match=r"setores_grupos\.csv"):
        fontes.setores(pasta)


def test_cadastro_sem_registro_ativo_e_formato_novo() -> None:
    """Se a CVM trocar o rótulo da situação, nenhum registro sai como ativo: a escolha entre os
    registros da companhia ficaria calada pela data. A leitura devolve vazio, e a coleta falha."""
    so_cancelados = _cadastro(
        f"{CNPJ_A};FICTÍCIA S.A.;2001-05-02;;EM FUNCIONAMENTO;1;Bancos;BOLSA",
    )
    assert cvm.ler_setores(so_cancelados) == []
    with pytest.raises(gerar.GeracaoError, match="ATIVO"):
        coleta.setores_cvm(lambda url: so_cancelados)


def test_setor_do_estado_muda_ao_aplicar_outro_pacote(tmp_path: Path) -> None:
    """O Estado guarda o setor dos tickers; aplicar um pacote de referências mais novo
    (``recarregar_referencias``) descarta o guardado e o setor novo aparece na rosca."""
    from coir.servicos.estado import Estado

    dados = tmp_path / "dados"
    baixada = dados / "referencias" / "atual"
    shutil.copytree(pasta_data(), baixada)
    pacote = json.loads((baixada / "pacote.json").read_text(encoding="utf-8"))
    pacote["data"] = "2099-01-01"  # mais novo que o da instalação: o app usa o baixado
    (baixada / "pacote.json").write_text(json.dumps(pacote), encoding="utf-8")
    estado = Estado(dados / "coir.db")
    assert estado.pasta_refs == baixada
    vale = frozenset({"VALE3"})
    assert estado.setores(vale) == {"VALE3": "Mineração e siderurgia"}  # "Extração Mineral"
    grupos = (baixada / cvm.GRUPOS).read_text(encoding="utf-8")
    (baixada / cvm.GRUPOS).write_text(
        grupos.replace("Extração Mineral,Mineração e siderurgia", "Extração Mineral,Mineração"),
        encoding="utf-8",
    )
    assert estado.setores(vale) == {"VALE3": "Mineração e siderurgia"}  # guardado
    estado.recarregar_referencias()
    assert estado.setores(vale) == {"VALE3": "Mineração"}
