"""Gerador das tabelas da bolsa (coleta local, ADR 0006) a partir de amostras reais (recortadas)
do Cadastro de Instrumentos e das empresas listadas da B3, e do pacote público (série 4390 do BCB,
PTAX)."""

import json
import shutil
from dataclasses import replace
from datetime import date
from pathlib import Path

import pytest

from coir import referencias
from coir.coleta import b3, gerar
from coir.coleta.gerar import GeracaoError
from coir.coleta.local import ColetaLocal, gerar_local
from coir.recursos import pasta_data
from tools.referencias import fontes, pacote
from tools.referencias.__main__ import a_vencer

FIXTURES = Path(__file__).parents[1] / "fixtures" / "referencias"
DIA = date(2026, 10, 19)


def _coleta(dia: date = DIA, instrumentos: bytes | None = None) -> ColetaLocal:
    eventos = {c: json.loads((FIXTURES / f"empresa-{c}.json").read_text(encoding="utf-8"))
               for c in ("DIRR", "MGLU", "ITSA", "VAMO")}  # fmt: skip
    return ColetaLocal(
        data=dia,
        instrumentos=instrumentos or (FIXTURES / "instrumentos-2026-10-16.csv").read_bytes(),
        empresas=json.loads((FIXTURES / "empresas.json").read_text(encoding="utf-8"))["results"],
        eventos=eventos,
        fundos=json.loads((FIXTURES / "fundos.json").read_text(encoding="utf-8")),
        historico={"ITSA": json.loads((FIXTURES / "historico-ITSA.json").read_text("utf-8"))},
    )


def _linhas(texto: str) -> list[str]:
    return texto.strip().splitlines()[1:]


def test_instrumentos_tipos_e_nomes_de_pregao(tmp_path: Path) -> None:
    arquivos, resumo = gerar_local(tmp_path, _coleta())
    tickers = [linha.split(",")[0] for linha in _linhas(arquivos["instrumentos_b3.csv"])]
    # só o mercado à vista (sem lote fracionário, índice nem opção), com ISIN
    assert tickers == ["AAPL34", "AATH11", "AMOB3", "BOVA11", "DIRR3", "HGLG11", "ITSA3",
                       "ITSA4", "MGLU3", "TAEE11", "VAMO3"]  # fmt: skip
    assert "DIRECIONAL ON,DIRR3" in _linhas(arquivos["ativos_b3.csv"])
    assert "MAGAZ LUIZA ON,MGLU3" in _linhas(arquivos["ativos_b3.csv"])  # como a nota imprime
    assert "TAESA UNT,TAEE11" in _linhas(arquivos["ativos_b3.csv"])
    tipos = {
        linha.split(",")[0]: linha.split(",")[1]
        for linha in _linhas(arquivos["tipos_ativo_b3.csv"])
    }
    # FIP de infraestrutura (AATH11) fica sem tipo: o motor isola, sem palpite
    assert tipos == {"AAPL34": "BDR", "BOVA11": "ETF", "HGLG11": "FII", "TAEE11": "UNIT"}
    assert _linhas(arquivos["opcoes_raiz_b3.csv"]) == ["ITSA,ITSA4"]
    assert len(resumo.ativos_novos) == 11 and not resumo.trocas_candidatas


def test_eventos_da_b3_com_data_com_e_fator(tmp_path: Path) -> None:
    arquivos, _ = gerar_local(tmp_path, _coleta())
    eventos = _linhas(arquivos["eventos_b3.csv"])
    dirr = "DIRR,BRDIRRACNOR0,DESDOBRAMENTO,200,2025-08-08,2025-08-08,BRDIRRACNOR0,,,,b3,,"
    assert dirr in eventos
    assert "MGLU,BRMGLUACNOR2,GRUPAMENTO,0.1,2024-05-24,2024-04-24,BRMGLUACNOR2,,,,b3,," in eventos
    cisao = [e for e in eventos if "CIS RED CAP" in e and "BRAMOBACNOR9" in e]
    assert cisao == [
        "VAMO,BRVAMOACNOR7,CIS RED CAP,28.290555,2024-12-13,2024-11-22,BRAMOBACNOR9,,,,b3,,"
    ]
    subscricao = [e for e in eventos if e.startswith("VAMO") and "SUBSCRICAO" in e]
    assert subscricao and ",3.85,11/03/2026 a 27/04/2026,2026-04-30,b3,," in subscricao[0]


def test_selic_so_meses_encerrados(tmp_path: Path) -> None:
    (tmp_path / "selic_mensal.csv").write_text(
        "mes,taxa\n2026-06,1.12\n2026-07,1.22\n", encoding="utf-8"
    )
    serie = json.loads((FIXTURES / "selic.json").read_text(encoding="utf-8"))
    arquivos, resumo = gerar.atualizar_pacote(tmp_path, date(2026, 10, 5), serie, [])
    assert _linhas(arquivos["selic_mensal.csv"]) == ["2026-06,1.12", "2026-07,1.22",
                                                    "2026-08,1.09", "2026-09,1.08"]  # fmt: skip
    assert resumo.selic_nova == ["2026-08: 1.09%", "2026-09: 1.08%"]  # outubro ainda parcial


def test_comando_selic_so_toca_a_selic(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """``selic`` atualiza só ``selic_mensal.csv``, sem consultar a B3 e sem mudar a data do pacote
    (que é a da última coleta completa)."""
    from tools.referencias.__main__ import main

    serie = json.loads((FIXTURES / "selic.json").read_text(encoding="utf-8"))
    monkeypatch.setattr(fontes, "selic", lambda: serie)
    pacote = '{"formato": 3, "data": "2026-09-01"}\n'
    (tmp_path / "pacote.json").write_text(pacote, encoding="utf-8")
    (tmp_path / "selic_mensal.csv").write_text("mes,taxa\n2026-07,1.22\n", encoding="utf-8")
    assert main(["selic", "--data", "2026-10-05", "--pasta", str(tmp_path)]) == 0
    assert _linhas((tmp_path / "selic_mensal.csv").read_text(encoding="utf-8")) == [
        "2026-07,1.22", "2026-08,1.09", "2026-09,1.08"]  # fmt: skip
    assert (tmp_path / "pacote.json").read_text(encoding="utf-8") == pacote
    assert sorted(p.name for p in tmp_path.iterdir()) == ["pacote.json", "selic_mensal.csv"]


def _ptax(*dias: tuple[str, str]) -> list[dict[str, object]]:
    return [{"cotacaoCompra": float(c), "dataHoraCotacao": f"{d} 13:09:27.123"} for d, c in dias]


PTAX = _ptax(("2025-09-12", "5.4321"), ("2025-09-15", "5.3365"), ("2025-09-16", "5.3001"),
             ("2025-10-15", "5.4512"), ("2025-11-14", "5.3010"),
             ("2025-11-17", "5.2900"))  # fmt: skip


def test_dolar_da_quinzena_pelo_mes_do_recebimento() -> None:
    """RIR/2018 art. 119: dólar de compra do último dia útil da 1ª quinzena do mês anterior ao
    recebimento. 15/11/2025 foi sábado: vale a sexta, 14/11. A quinzena que fecha no dia da coleta
    ainda não entra (a PTAX do dia sai à tarde)."""
    assert gerar.ler_dolar(PTAX, date(2025, 11, 20)) == {
        "2025-10": ("2025-09-15", "5.3365"),
        "2025-11": ("2025-10-15", "5.4512"),
        "2025-12": ("2025-11-14", "5.3010"),  # a PTAX tem 4 casas
    }
    assert "2025-11" not in gerar.ler_dolar(PTAX, date(2025, 10, 15))
    with pytest.raises(GeracaoError, match="cotação inválida"):
        gerar.ler_dolar(_ptax(("2025-09-15", "0")), date(2025, 10, 1))


def test_juntar_dolar_revisa_e_nunca_apaga() -> None:
    resumo = gerar.Resumo()
    anteriores = [{"mes": "2025-09", "data": "2025-08-15", "compra": "5.4000"},
                  {"mes": "2025-10", "data": "2025-09-15", "compra": "5.3000"}]  # fmt: skip
    linhas = gerar.juntar_dolar(anteriores, gerar.ler_dolar(PTAX, date(2025, 10, 20)), resumo)
    assert linhas == [{"mes": "2025-09", "data": "2025-08-15", "compra": "5.4000"},
                      {"mes": "2025-10", "data": "2025-09-15", "compra": "5.3365"},
                      {"mes": "2025-11", "data": "2025-10-15", "compra": "5.4512"}]  # fmt: skip
    assert resumo.dolar_novo == ["2025-10: 5.3365 de 2025-09-15 (era 5.3000 de 2025-09-15)",
                                 "2025-11: 5.4512 de 2025-10-15"]  # fmt: skip


def test_comando_dolar_so_toca_o_dolar(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """``dolar`` regrava só ``dolar_quinzena.csv`` e a lista de arquivos do pacote, sem mudar
    a data."""
    from tools.referencias.__main__ import main

    monkeypatch.setattr(fontes, "dolar", lambda _ate: PTAX)  # pyright: ignore[reportUnknownLambdaType]
    pacote = '{"formato": 3, "data": "2025-09-01"}\n'
    (tmp_path / "pacote.json").write_text(pacote, encoding="utf-8")
    assert main(["dolar", "--data", "2025-10-20", "--pasta", str(tmp_path)]) == 0
    assert _linhas((tmp_path / "dolar_quinzena.csv").read_text(encoding="utf-8")) == [
        "2025-10,2025-09-15,5.3365", "2025-11,2025-10-15,5.4512"]  # fmt: skip
    assert (
        json.loads((tmp_path / "pacote.json").read_text(encoding="utf-8"))["data"] == "2025-09-01"
    )


def test_reprocessar_e_deterministico_e_nao_apaga_historico(tmp_path: Path) -> None:
    arquivos, _ = gerar_local(tmp_path, _coleta())
    gerar.gravar(tmp_path, arquivos)
    # coleta seguinte sem VAMO3 e com o mesmo ISIN em outro ticker: troca candidata
    bruto = (FIXTURES / "instrumentos-2026-10-16.csv").read_bytes().decode("latin-1")
    seguinte = bruto.replace(";VAMO3;", ";VAMN3;").replace("2026-10-16;", "2026-10-23;")
    seguinte = seguinte.encode("latin-1")
    novos, resumo = gerar_local(tmp_path, _coleta(date(2026, 10, 26), seguinte))
    linhas = _linhas(novos["instrumentos_b3.csv"])
    assert any(x.startswith("VAMO3,BRVAMOACNOR7") and x.endswith("2026-10-16,2026-10-16")
               for x in linhas)  # fmt: skip
    assert resumo.trocas_candidatas == [("VAMO3", "VAMN3", "2026-10-16")]
    assert gerar_local(tmp_path, _coleta())[0] == arquivos  # mesma entrada, mesmos bytes
    assert gerar.gravar(tmp_path, arquivos) == []  # nada mudou: nada é regravado


def test_cnpj_de_companhias_e_fundos(tmp_path: Path) -> None:
    """CNPJ com zeros à esquerda restaurados (a B3 os tira: TAEE 7859971000130), fundos pelo
    detalhe e CNPJ com dígito errado fora, nos conflitos."""
    arquivos, resumo = gerar_local(tmp_path, _coleta())
    linhas = _linhas(arquivos["emissores_b3.csv"])
    assert (
        "TAEE,07859971000130,TRANSMISSORA ALIANÇA DE ENERGIA ELÉTRICA S.A.,COMPANHIA,"
        "2026-10-19,2026-10-19"
    ) in linhas
    assert any(x.startswith("HGLG,11728688000147,PÁTRIA LOG") and ",FII," in x for x in linhas)
    assert any(x.startswith("BOVA,10406511000161,") and ",ETF," in x for x in linhas)
    assert not any(x.startswith("XXXX") for x in linhas)
    assert resumo.conflitos == ["CNPJ inválido para XXXX: 11111111111111"]
    assert len(resumo.emissores_novos) == 8 and not resumo.cnpj_mudou


def test_cnpj_novo_de_emissor_conhecido_fica_no_historico(tmp_path: Path) -> None:
    arquivos, _ = gerar_local(tmp_path, _coleta())
    gerar.gravar(tmp_path, arquivos)
    coleta = _coleta(date(2026, 10, 26))
    fundos = [dict(f, cnpj="63375304000153") if f["acronym"] == "HGLG" else f
              for f in coleta.fundos]  # fmt: skip
    novos, resumo = gerar_local(tmp_path, replace(coleta, fundos=fundos))
    hglg = [x for x in _linhas(novos["emissores_b3.csv"]) if x.startswith("HGLG")]
    assert [x.split(",")[1] for x in hglg] == ["11728688000147", "63375304000153"]
    assert hglg[0].endswith("2026-10-19,2026-10-19") and hglg[1].endswith("2026-10-26,2026-10-26")
    assert resumo.cnpj_mudou and resumo.cnpj_mudou[0].startswith("HGLG: 63375304000153")


def test_emissores_no_app_curado_por_cima(tmp_path: Path) -> None:
    from coir import fontes
    from coir.erros import ConfiguracaoError

    pasta = _copia_data(tmp_path / "data")
    referencias.definir_fonte_b3("local", pasta)  # a coleta da bolsa do teste
    (pasta / "emissores_b3.csv").write_text(
        "emissor,cnpj,razao_social,tipo,visto_desde,visto_ate\n"
        "HGLG,11728688000147,ANTIGO,FII,2026-01-01,2026-05-01\n"
        "HGLG,63375304000153,NOVO,FII,2026-05-08,2026-10-19\n"
        "TAEE,07859971000130,TAESA,COMPANHIA,2026-10-19,2026-10-19\n",
        encoding="utf-8",
    )
    (pasta / "emissores.csv").write_text(
        "emissor,cnpj,razao_social,observacao\nTAEE,10406511000161,CURADO,teste\n", encoding="utf-8"
    )
    e = fontes.emissores(pasta)
    assert e["HGLG"] == ("63375304000153", "NOVO", "FII")  # o visto por último
    assert e["TAEE"] == ("10406511000161", "CURADO", "COMPANHIA")  # a curada vale
    fontes.validar_pacote(pasta)
    (pasta / "emissores.csv").write_text(
        "emissor,cnpj,razao_social,observacao\nTAEE,11111111111111,X,\n", encoding="utf-8"
    )
    with pytest.raises(ConfiguracaoError, match="CNPJ inválido"):
        fontes.emissores(pasta)


def test_resposta_fora_do_formato_falha_alto(tmp_path: Path) -> None:
    with pytest.raises(GeracaoError, match="cabeçalho"):
        gerar_local(tmp_path, _coleta(instrumentos=b"TckrSymb;ISIN\nPETR4;BR\n"))


def _copia_data(destino: Path) -> Path:
    import shutil

    from coir.recursos import pasta_data

    shutil.copytree(pasta_data(), destino)
    return destino


def test_tabela_gerada_entra_por_baixo_da_manual(tmp_path: Path) -> None:
    pasta = _copia_data(tmp_path / "data")
    referencias.definir_fonte_b3("local", pasta)  # a coleta da bolsa do teste
    (pasta / "ativos_b3.csv").write_text(
        "nome_pregao,ticker\nNOVA EMPRESA ON,NOVA3\nDIRECIONAL ON,XXXX3\n", encoding="utf-8"
    )
    (pasta / "tipos_ativo_b3.csv").write_text(
        "ticker,tipo,observacao\nHGLG11,FII,B3\nBIDI11,ETF,B3\n", encoding="utf-8"
    )
    refs = referencias.carregar(pasta)
    assert refs.ativos["novaempresaon"] == "NOVA3"
    assert refs.ativos["direcionalon"] == "DIRR3"  # a manual vale
    tipos = referencias.carregar_fiscais(pasta).tipos
    assert tipos.tipo("HGLG11").value == "FII" and tipos.tipo("BIDI11").value == "UNIT"


@pytest.mark.parametrize(
    ("formato", "data", "baixada"),
    [
        (2, "2099-01-01", True),
        (3, "2099-01-01", True),
        (4, "2099-01-01", True),
        (1, "2099-01-01", False),
        (5, "2099-01-01", False),
        (2, "2000-01-01", False),
    ],
)
def test_pacote_baixado_so_vale_se_mais_novo_e_do_mesmo_formato(
    tmp_path: Path, formato: int, data: str, baixada: bool
) -> None:
    from coir.recursos import pasta_data

    atual = tmp_path / "referencias" / "atual"
    atual.mkdir(parents=True)
    (atual / "pacote.json").write_text(json.dumps({"formato": formato, "data": data}))
    esperado = atual if baixada else pasta_data()
    assert referencias.pasta_efetiva(tmp_path) == esperado
    assert referencias.pasta_efetiva(None) == pasta_data()
    assert referencias.FORMATO == gerar.FORMATO


def test_pacote_deterministico_com_hash_de_cada_arquivo(tmp_path: Path) -> None:
    import hashlib
    import zipfile

    from coir.coleta import local as b3_local
    from coir.recursos import pasta_data
    from tools.referencias import pacote

    primeiro = pacote.montar(pasta_data(), tmp_path / "a")
    segundo = pacote.montar(pasta_data(), tmp_path / "b")
    assert primeiro.read_bytes() == segundo.read_bytes()  # mesmo data/, mesmo zip
    assert primeiro.name == pacote.nome_do_release(pasta_data()) + ".zip"
    with zipfile.ZipFile(primeiro) as z:
        manifesto = json.loads(z.read("manifesto.json"))
        for nome, sha in manifesto["arquivos"].items():
            assert hashlib.sha256(z.read(nome)).hexdigest() == sha
    assert {"ativos.csv", "eventos_cvm.csv", "pacote.json"} <= set(manifesto["arquivos"])
    assert not set(manifesto["arquivos"]) & set(b3_local.ARQUIVOS)  # ADR 0006


def test_selic_e_eventos_fora_do_formato_falham_alto(tmp_path: Path) -> None:
    with pytest.raises(GeracaoError, match="fora do formato"):
        gerar.atualizar_pacote(tmp_path, DIA, [{"data": "outubro", "valor": "x"}], [])
    with pytest.raises(GeracaoError, match="fora do formato"):
        gerar_local(tmp_path, replace(_coleta(), eventos={"XXXX": [{"stockDividends": [{}]}]}))


def test_proventos_em_dinheiro_com_data_de_aprovacao(tmp_path: Path) -> None:
    """O crédito do JCP (data de aprovação) vem dos proventos em dinheiro da companhia; o
    histórico nunca apaga (a B3 só lista os últimos meses)."""
    arquivos, resumo = gerar_local(tmp_path, _coleta())
    linhas = _linhas(arquivos["proventos_b3.csv"])
    vamo = [x for x in linhas if x.startswith("VAMO,")]
    assert vamo == ["VAMO,BRVAMOACNOR7,JRS CAP PROPRIO,0.140701568,2025-12-15,2025-12-18,"
                    "2026-04-02,Anual/2025"]  # fmt: skip
    assert len(resumo.proventos_novos) == len(linhas)
    gerar.gravar(tmp_path, arquivos)
    seguinte = _coleta(date(2026, 10, 26))
    sem_vamo = replace(seguinte, eventos={k: v for k, v in seguinte.eventos.items()
                                          if k != "VAMO"})  # fmt: skip
    novos, resumo = gerar_local(tmp_path, sem_vamo)
    assert _linhas(novos["proventos_b3.csv"]) == linhas and not resumo.proventos_novos


def test_historico_de_jcp_com_classe_aprovacao_e_data_com(tmp_path: Path) -> None:
    """Aba "Proventos em dinheiro" da Itaúsa (amostra real): só JCP, com classe; dividendos e
    linhas anteriores a HISTORICO_DESDE (1996) ficam de fora; nunca apaga."""
    arquivos, resumo = gerar_local(tmp_path, _coleta())
    linhas = _linhas(arquivos["proventos_historico_b3.csv"])
    assert len(linhas) == 12 and len(resumo.historico_novos) == 12
    assert linhas[:3] == ["ITSA,PN,JRS CAP PROPRIO,0.0591,2025-06-16,2025-06-20",
                          "ITSA,PN,JRS CAP PROPRIO,0.1859,2025-08-11,2025-08-18",
                          "ITSA,PN,JRS CAP PROPRIO,0.0235295,2025-02-10,2025-08-29"]  # fmt: skip
    assert "ITSA,ON,JRS CAP PROPRIO,0.0242425,2026-02-09,2026-08-31" in linhas
    gerar.gravar(tmp_path, arquivos)
    seguinte = _coleta(date(2026, 10, 26))
    sem_itsa = replace(seguinte, historico={})
    novos, resumo = gerar_local(tmp_path, sem_itsa)
    assert _linhas(novos["proventos_historico_b3.csv"]) == linhas and not resumo.historico_novos


def test_historico_sem_aprovacao_ou_por_lote_fica_de_fora() -> None:
    base = {"typeStock": "ON", "corporateAction": "JRS CAP PROPRIO", "valueCash": "0,10",
            "lastDatePriorEx": "02/01/2020", "dateApproval": "20/12/2019",
            "quotedPerShares": "1"}  # fmt: skip
    linhas = gerar.ler_historico("XXXX", [base, {**base, "dateApproval": None},
                                          {**base, "quotedPerShares": "1000"},
                                          {**base, "lastDatePriorEx": "30/12/2015"}])  # fmt: skip
    assert linhas == [{"emissor": "XXXX", "classe": "ON", "tipo": "JRS CAP PROPRIO",
                       "valor": "0.1", "aprovado_em": "2019-12-20",
                       "data_com": "2020-01-02"}]  # fmt: skip
    with pytest.raises(GeracaoError, match="ilegível"):
        gerar.ler_historico("XXXX", [{**base, "valueCash": "x"}])


def test_historico_guarda_restituicao_de_capital_e_deixa_dividendo_de_fora() -> None:
    """A restituição de capital em dinheiro reduz o custo: a consulta de empresas só traz os
    últimos meses, e a antiga vinha só do histórico (que guardava só JCP)."""
    base = {"typeStock": "PN", "corporateAction": "REST CAP DIN", "valueCash": "0,25",
            "lastDatePriorEx": "28/11/2024", "dateApproval": "20/11/2024",
            "quotedPerShares": "1"}  # fmt: skip
    linhas = gerar.ler_historico("XXXX", [base, {**base, "corporateAction": "DIVIDENDO"}])
    assert [r["tipo"] for r in linhas] == ["REST CAP DIN"]


# ------------------------------------------------------------- correções de 07/11/2026
CABECALHO_CADASTRO = (
    "Status do Arquivo: Final\nRptDt;TckrSymb;Asst;SgmtNm;SctyCtgyNm;ISIN;SpcfctnCd;CrpnNm\n"
)


def _cadastro(*linhas: str) -> bytes:
    return (CABECALHO_CADASTRO + "\n".join(linhas) + "\n").encode("latin-1")


def test_cadastro_le_etf_de_renda_fixa_fora_do_segmento_a_vista() -> None:
    bruto = _cadastro(
        "2026-11-06;LFTB11;LFTB;FORWARD;FIXED INCOME TRADABLE INSTRUMENT T1;BRLFTBCTF002;;",
        "2026-11-06;RAIZ55;RAIZ;CASH;SHARES;BRRAIZA01PA3;PNA P   N2;RAIZEN S.A.",
        "2026-11-06;XXXX11;XXXX;FORWARD;OUTRA COISA;BRXXXXCTF002;;",
    )
    lista, _ = gerar.ler_instrumentos(bruto)
    assert [i.ticker for i in lista] == ["LFTB11", "RAIZ55"]


def _instrumento(ticker: str, categoria: str, especificacao: str = "") -> dict[str, str]:
    return {"ticker": ticker, "isin": "BR" + ticker, "categoria": categoria, "emissor": ticker[:4],
            "especificacao": especificacao, "nome": "", "visto_desde": "2026-01-01",
            "visto_ate": "2026-01-01"}  # fmt: skip


def test_tipos_etf_rf_acao_de_lote_e_ticker_antigo_pelo_cotahist() -> None:
    linhas = gerar.tipos(
        [_instrumento("LFTB11", gerar.CATEGORIA_RF), _instrumento("GPRE11", gerar.CATEGORIA_RF),
         _instrumento("RAIZ55", "SHARES", "PNA P N2"), _instrumento("MGRI15", "SHARES", "REC")],
        [{"ticker": "AEFI11", "tipo": "FII"}, {"ticker": "AEDU11", "tipo": "UNIT"},
         {"ticker": "LFTB11", "tipo": "FII"}, {"ticker": "ABCD3", "tipo": ""}],
    )  # fmt: skip
    assert {r["ticker"]: r["tipo"] for r in linhas} == {
        "LFTB11": "ETF_RF", "RAIZ55": "ACAO", "AEFI11": "FII", "AEDU11": "UNIT",
        "MGRI15": "DIREITO",  # recibo: parecer de 09/11/2026 (posição B)
    }  # fmt: skip


def test_saida_do_cadastro_vai_para_o_resumo_com_ou_sem_sucessor() -> None:
    anteriores = [
        {**_instrumento("RAIZ4", "SHARES", "PN N2"), "isin": "BRRAIZACNPR6", "emissor": "RAIZ"},
        {**_instrumento("PETZ3", "SHARES", "ON NM"), "isin": "BRPETZACNOR2", "emissor": "PETZ"},
        {**_instrumento("VALE3", "SHARES", "ON NM"), "isin": "BRVALEACNOR0", "emissor": "VALE"},
    ]
    atuais = [
        gerar.Instrumento("RAIZ55", "BRRAIZA01PA3", "SHARES", "PNA P N2", "RAIZ", ""),
        gerar.Instrumento("AUAU3", "BRAUAUACNOR1", "SHARES", "ON NM", "AUAU", ""),
        gerar.Instrumento("VALE3", "BRVALEACNOR0", "SHARES", "ON NM", "VALE", ""),
    ]
    resumo = gerar.Resumo()
    gerar.atualizar_instrumentos(anteriores, atuais, date(2026, 11, 9), resumo)
    saidas = "\n".join(resumo.saidas)
    assert "RAIZ4" in saidas and "novos do emissor: RAIZ55" in saidas
    assert "PETZ3" in saidas and "sem sucessor" in saidas
    assert "VALE3" not in saidas
    assert "Ativos que saíram do cadastro" in resumo.markdown(date(2026, 11, 9))


def test_mesmo_isin_entra_na_tabela_de_trocas_com_o_ultimo_negocio() -> None:
    instrumentos = [{"ticker": "AAAA3", "isin": "BRAAAA"}, {"ticker": "BBBB3", "isin": "BRAAAA"}]
    nomes = [{"ticker": "AAAA3", "ate": "2026-10-30"}, {"ticker": "AAAA3", "ate": "2026-01-02"}]
    linhas = gerar.juntar_trocas([], [("AAAA3", "BBBB3", "2026-11-02")], instrumentos, nomes)
    assert linhas[0]["ate"] == "2026-10-30" and "mesmo ISIN" in linhas[0]["fonte"]
    # já registrada: não duplica
    assert len(gerar.juntar_trocas(linhas, [("AAAA3", "BBBB3", "2026-11-02")], instrumentos,
                                   nomes)) == 1  # fmt: skip


def test_nomes_de_renda_fixa_vem_da_lista_de_fundos() -> None:
    fundos = [{"typeName": "ETF-RF", "tradingName": "INVESTO LFTB", "tradingCode": "LFTB11"},
              {"typeName": "ETF", "tradingName": "ISHARES", "tradingCode": "BOVA11"}]  # fmt: skip
    linhas = gerar.nomes_renda_fixa(fundos, date(2026, 11, 6))
    assert {r["nome_pregao"] for r in linhas} == {"INVESTO LFTB", "INVESTO LFTB CI"}
    assert {r["ticker"] for r in linhas} == {"LFTB11"}


def test_juntar_nomes_estende_o_periodo_e_nunca_apaga() -> None:
    resumo = gerar.Resumo()
    anteriores = [{"nome_pregao": "X ON", "ticker": "XXXX3", "desde": "2010-01-01",
                   "ate": "2012-01-01", "tipo": ""}]  # fmt: skip
    novos = [{"nome_pregao": "X ON", "ticker": "XXXX3", "desde": "2011-01-01", "ate": "2013-01-01"},
             {"nome_pregao": "Y ON", "ticker": "YYYY3", "desde": "2013-01-01",
              "ate": "2013-01-01"}]  # fmt: skip
    linhas = gerar.juntar_nomes(anteriores, novos, resumo)
    assert (linhas[0]["desde"], linhas[0]["ate"]) == ("2010-01-01", "2013-01-01")
    assert len(linhas) == 2 and resumo.nomes_novos == ["Y ON -> YYYY3"]


def test_feriado_e_fim_de_semana_nao_tem_pregao() -> None:
    feriados = [{"data": "2026-11-02"}]
    assert not gerar.houve_pregao(date(2026, 11, 2), feriados)  # segunda de Finados
    assert not gerar.houve_pregao(date(2026, 11, 7), feriados)  # sábado
    assert gerar.houve_pregao(date(2026, 11, 3), feriados)


def test_cotahist_so_do_ano_pedido() -> None:
    """Nome de pregão desconhecido: só o arquivo anual daquele ano é baixado (ADR 0006)."""
    pedidos: list[str] = []

    def obter(url: str) -> bytes:
        pedidos.append(url)
        return b"zip"

    assert b3.cotahist(2019, obter) == b"zip"
    assert len(pedidos) == 1 and "2019" in pedidos[0] and "2020" not in pedidos[0]


def test_pregao_tem_codigo_proprio_de_saida(tmp_path: Path) -> None:
    from tools.referencias.__main__ import SEM_PREGAO, main

    (tmp_path / "feriados.csv").write_text("data,tipo\n2026-11-02,bancario\n", encoding="utf-8")
    assert main(["pregao", "--data", "2026-11-03", "--pasta", str(tmp_path)]) == 0
    assert main(["pregao", "--data", "2026-11-02", "--pasta", str(tmp_path)]) == SEM_PREGAO
    assert SEM_PREGAO != 1  # traceback do Python sai com 1 e não pode passar por feriado


def test_opcao_com_objeto_de_final_99_nao_derruba_a_raiz() -> None:
    resumo = gerar.Resumo()
    linhas = gerar.opcoes_raiz([gerar.Opcao("AUAUK1", "AUAU3"), gerar.Opcao("AUAUK2", "AUAU99"),
                                gerar.Opcao("RAIZK1", "RAIZ55")], resumo)  # fmt: skip
    assert {r["raiz"]: r["ticker"] for r in linhas} == {"AUAU": "AUAU3", "RAIZ": "RAIZ55"}
    assert resumo.conflitos == []


def test_datar_faz_o_pacote_semanal_ser_publicado(tmp_path: Path) -> None:
    """O release leva a data de pacote.json e não é sobrescrito: sem data nova, a Selic coletada
    na semana ficava na main e não chegava ao programa instalado (visto em 24/12/2026)."""
    from tools.referencias.__main__ import main

    shutil.copy(pasta_data() / "procedencia.csv", tmp_path)
    (tmp_path / "pacote.json").write_text('{"formato": 4, "data": "2026-12-23"}', encoding="utf-8")
    assert main(["datar", "--data", "2027-01-05", "--pasta", str(tmp_path)]) == 0
    assert pacote.nome_do_release(tmp_path) == "referencias-2027.01.05"
    assert main(["datar", "--data", "2027-01-04", "--pasta", str(tmp_path)]) == 1  # nunca volta


def test_coleta_semanal_data_o_pacote_depois_de_coletar() -> None:
    passos = (Path(__file__).parents[2] / ".github/workflows/referencias.yml").read_text("utf-8")
    assert passos.index("for tabela in") < passos.index("tools.referencias datar")
    assert passos.index("tools.referencias datar") < passos.index("gh pr create")


def test_validade_avisa_antes_de_acabar(tmp_path: Path) -> None:
    (tmp_path / "irpf").mkdir()
    (tmp_path / "irpf" / "2027.yaml").touch()
    (tmp_path / "feriados.csv").write_text(
        "data,tipo,descricao\n2027-01-01,bancario,Confraternização Universal\n"
        "2029-01-01,bancario,Confraternização Universal (projeção)\n",
        encoding="utf-8",
    )
    assert a_vencer(tmp_path, date(2027, 11, 30)) == []
    calendario, fichas = a_vencer(tmp_path, date(2027, 12, 1))  # hora de trocar pelo oficial
    assert "2028 ainda é projeção" in calendario and "exercício 2028" in fichas
    assert any("acaba em 2029" in i for i in a_vencer(tmp_path, date(2028, 1, 10)))
