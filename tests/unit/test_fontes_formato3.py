"""Formatos 3 e 4 do pacote: eventos divididos por origem, ``saidas.csv``, lista de fontes em
``pacote.json`` (o 4 é o 3 sem as tabelas da bolsa) e a chave ``fontes.b3`` (fonte da bolsa ligada
ou desligada).

- a união dos arquivos divididos é a tabela de antes (uma linha por evento, origens somadas);
- o app lê os formatos 2, 3 e 4 com o mesmo resultado;
- com a fonte da bolsa desligada, nenhum arquivo da bolsa é aberto.
"""

import json
import shutil
from collections.abc import Callable, Iterator
from datetime import date
from pathlib import Path

import pytest

from coir import fontes, referencias
from coir.coleta import gerar
from coir.config import modo_fonte_b3
from coir.erros import ConfiguracaoError
from coir.fontes.provedores import b3 as provedor_b3
from coir.fontes.provedores import curadoria, cvm
from coir.recursos import pasta_data

ARQUIVOS_B3 = {
    "ativos_b3.csv", "emissores_b3.csv", "eventos_b3.csv", "instrumentos_b3.csv",
    "nomes_pregao_b3.csv", "opcoes_raiz_b3.csv", "proventos_b3.csv",
    "proventos_historico_b3.csv", "tipos_ativo_b3.csv",
}  # fmt: skip


@pytest.fixture
def b3_desligada() -> Iterator[None]:
    antes = provedor_b3.pasta()
    referencias.definir_fonte_b3("desligada")
    try:
        yield
    finally:
        referencias.definir_fonte_b3("local", antes)


def _formato_2(destino: Path) -> Path:
    """O data/ de hoje como era no formato 2: eventos juntos e ``saidas_b3.csv``."""
    shutil.copytree(pasta_data(), destino)
    juntos = gerar.ler_eventos_pacote(destino)
    (destino / "eventos_cvm.csv").unlink()
    (destino / "eventos_b3.csv").write_text(gerar.texto_csv(gerar.COLUNAS_EVENTOS, juntos),
                                            encoding="utf-8", newline="")  # fmt: skip
    (destino / "saidas.csv").rename(destino / "saidas_b3.csv")
    (destino / "pacote.json").write_text('{"formato": 2, "data": "2026-11-11"}', "utf-8")
    return destino


def test_dividir_e_juntar_devolve_a_mesma_tabela() -> None:
    juntos = gerar.ler_eventos_pacote(pasta_data())
    cvm, b3 = gerar.dividir_eventos(juntos)
    assert gerar.juntar_divididos(cvm, b3) == juntos
    assert all(set(r["origem"].split("+")) <= {"cvm_fre", "cvm_ipe"} for r in cvm)
    # data com pela cotação: a do FRE sempre; a do aviso que não a informa, pela referência
    assert all(r["conferido_cotahist"] == ("sim" if "cvm_fre" in r["origem"]
                                           or gerar.PELA_COTACAO in r["referencia"] else "nao")
               for r in cvm)  # fmt: skip
    assert any(r["conferido_cotahist"] == "sim" and r["origem"] == "cvm_ipe" for r in cvm)
    assert {r["origem"] for r in b3} <= {"b3"}  # o pacote não traz mais linha só da bolsa
    # o documento e o custo atribuído ficam do lado da CVM
    chaves_cvm = {tuple(r[c] for c in gerar.COLUNAS_CHAVE) for r in cvm}
    assert not any(r["referencia"] or r["custo_atribuido"] for r in b3
                   if tuple(r[c] for c in gerar.COLUNAS_CHAVE) in chaves_cvm)  # fmt: skip


def test_arquivos_do_data_sao_os_da_divisao() -> None:
    """data/ está dividido como o pipeline divide (gerar de novo não muda nada)."""
    arquivos = gerar.arquivos_eventos(gerar.ler_eventos_pacote(pasta_data()))
    for nome, texto in arquivos.items():
        assert (pasta_data() / nome).read_text(encoding="utf-8") == texto, nome


def test_pacote_json_lista_os_arquivos_por_fonte() -> None:
    info = json.loads((pasta_data() / "pacote.json").read_text(encoding="utf-8"))
    assert info["formato"] == referencias.FORMATO == gerar.FORMATO == 4
    fontes_ = info["fontes"]
    assert "b3" not in fontes_  # coletadas em cada computador (ADR 0006)
    assert not {a for f in fontes_.values() for a in f["arquivos"]} & ARQUIVOS_B3
    assert fontes_["cvm"] == {"licenca": "ODbL-1.0", "arquivos": [
        "eventos_cvm.csv", "fundos_cvm.csv", "setores_cvm.csv",
        "valores_mobiliarios_cvm.csv"]}  # fmt: skip
    assert {"saidas.csv", "setores_grupos.csv"} <= set(fontes_["curadoria"]["arquivos"])
    gerado = gerar.pacote_json(pasta_data(), date.fromisoformat(info["data"]))
    assert gerado == (pasta_data() / "pacote.json").read_text(encoding="utf-8")


def _formato_3(destino: Path) -> Path:
    """O data/ de hoje como era no formato 3: com as tabelas da bolsa junto."""
    shutil.copytree(pasta_data(), destino)
    local = provedor_b3.pasta()
    assert local is not None
    for nome in ARQUIVOS_B3:
        shutil.copyfile(local / nome, destino / nome)
    # linha que só este pacote tem: não pode aparecer em lugar nenhum
    with (destino / "ativos_b3.csv").open("a", encoding="utf-8") as f:
        f.write("SO DO PACOTE ON,ZZZZ3\n")
    (destino / "pacote.json").write_text('{"formato": 3, "data": "2026-11-11"}', "utf-8")
    return destino


@pytest.mark.parametrize("como_era", [_formato_2, _formato_3])
def test_pacote_antigo_da_o_mesmo_resultado(
    tmp_path: Path, como_era: Callable[[Path], Path]
) -> None:
    antigo = como_era(tmp_path / "data-antigo")
    novo = pasta_data()
    assert fontes.eventos(antigo) == fontes.eventos(novo)
    assert fontes.saidas.__wrapped__(antigo) == fontes.saidas.__wrapped__(novo)
    assert referencias.carregar(antigo) == referencias.carregar(novo)


def test_pasta_efetiva_aceita_os_formatos_de_2_a_4(tmp_path: Path) -> None:
    baixada = tmp_path / referencias.PASTA_BAIXADA
    baixada.mkdir(parents=True)
    for formato, aceita in ((1, False), (2, True), (3, True), (4, True), (5, False)):
        (baixada / "pacote.json").write_text(
            json.dumps({"formato": formato, "data": "2099-01-01"}), "utf-8")  # fmt: skip
        assert (referencias.pasta_efetiva(tmp_path) == baixada) is aceita, formato


def test_b3_desligada_nao_abre_arquivo_da_bolsa(
    b3_desligada: None, monkeypatch: pytest.MonkeyPatch
) -> None:
    abertos: list[str] = []
    original = Path.open

    def abrir(self: Path, *args: object, **kwargs: object):  # type: ignore[no-untyped-def]
        abertos.append(self.name)
        return original(self, *args, **kwargs)  # type: ignore[arg-type]

    monkeypatch.setattr(Path, "open", abrir)
    pasta = pasta_data()
    referencias.carregar(pasta)
    referencias.carregar_fiscais(pasta)
    eventos = fontes.eventos(pasta)
    lidos = (fontes.proventos(pasta), fontes.proventos_historicos(pasta),
             fontes.instrumentos(pasta), fontes.ultimos_negocios(pasta))  # fmt: skip
    assert not any(lidos)  # só a bolsa traz esses conceitos hoje
    assert abertos and not set(abertos) & ARQUIVOS_B3
    # o que sobra é o que a CVM e a curadoria trazem
    assert eventos and all("b3" not in e.origem.split("+") for e in eventos)
    # emissores e ISIN -> ticker só pela curadoria e pela CVM
    assert {t for _, _, t in fontes.emissores(pasta).values()} <= {"", "COMPANHIA", "FII",
                                                                    "FIAGRO"}  # fmt: skip
    conhecidos = {t for r in gerar.ler_csv(pasta / "trocas_ticker.csv")
                  for t in (r["ticker"], r["ticker_impresso"])}  # fmt: skip
    conhecidos |= cvm.tickers(pasta) | curadoria.tickers(pasta)
    assert set(fontes.tickers_por_isin(pasta).values()) <= conhecidos


def test_b3_desligada_no_formato_2_nao_le_a_tabela_junta(
    b3_desligada: None, tmp_path: Path
) -> None:
    """No pacote antigo os eventos da CVM estão no arquivo da bolsa: desligada, ficam de fora."""
    assert fontes.eventos(_formato_2(tmp_path / "data2")) == []


def test_desligar_e_religar_limpa_os_caches() -> None:
    pasta = pasta_data()
    local = provedor_b3.pasta()
    com_b3 = referencias.carregar(pasta)
    try:
        assert referencias.definir_fonte_b3("desligada") is False
        sem_b3 = referencias.carregar(pasta)
        assert len(sem_b3.ativos) < len(com_b3.ativos) and not sem_b3.nomes_historicos
        assert fontes.ultimos_negocios(pasta) == {}
    finally:
        assert referencias.definir_fonte_b3("local", local) is True
    assert referencias.carregar(pasta) == com_b3


def test_modo_local_sem_pasta_desliga_pacote_vale_como_local_e_invalido_falha(
    tmp_path: Path,
) -> None:
    local = provedor_b3.pasta()
    try:
        assert referencias.definir_fonte_b3("local") is False  # sem pasta de dados
        assert referencias.definir_fonte_b3("pacote", tmp_path) is True  # versão até a 3.1.8
        assert provedor_b3.pasta() == tmp_path
    finally:
        referencias.definir_fonte_b3("local", local)
    with pytest.raises(ConfiguracaoError, match=r"fontes\.b3"):
        referencias.definir_fonte_b3("outro")


def test_arquivo_da_bolsa_no_pacote_baixado_e_ignorado(tmp_path: Path) -> None:
    """Pacote antigo com as tabelas da bolsa: o app lê só as da coleta local (ADR 0006)."""
    pacote = tmp_path / "pacote"
    shutil.copytree(pasta_data(), pacote)
    (pacote / "ativos_b3.csv").write_text("nome_pregao,ticker\nVELHO PACOTE ON,VELH3\n",
                                          encoding="utf-8")  # fmt: skip
    local = provedor_b3.pasta()
    try:
        referencias.definir_fonte_b3("local", tmp_path / "vazia")
        assert "VELH3" not in referencias.carregar(pacote).ativos.values()
    finally:
        referencias.definir_fonte_b3("local", local)


def test_chave_da_configuracao(tmp_path: Path) -> None:
    config = tmp_path / "config.json"
    ambiente = {"COIR_CONFIG": str(config)}
    assert modo_fonte_b3(ambiente) == "local"  # sem a chave: o padrão (ADR 0006)
    config.write_text('{"fontes.b3": "desligada"}', encoding="utf-8")
    assert modo_fonte_b3(ambiente) == "desligada"


def test_estado_avisa_o_que_fica_sem_cobertura(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from coir.servicos import estado as modulo

    monkeypatch.setattr(modulo, "modo_fonte_b3", lambda: "desligada")
    try:
        e = modulo.Estado(tmp_path / "coir.db")
        assert e.fonte_b3 is False
        assert "CVM" in (e.sem_fonte_b3("eventos") or "")
        assert "JCP" in (e.sem_fonte_b3("proventos") or "")
        monkeypatch.setattr(modulo, "modo_fonte_b3", lambda: "outro")
        e.recarregar_referencias()  # valor inválido: vale o padrão, com aviso
        assert e.fonte_b3 is True and e.sem_fonte_b3("eventos") is None
        assert "inválido" in (e.aviso_fonte_b3 or "")
    finally:
        referencias.definir_fonte_b3("local", provedor_b3.pasta())


def test_resumo_da_atualizacao_ignora_os_arquivos_da_bolsa(tmp_path: Path) -> None:
    """Pacote com tabela da bolsa (versão antiga do pipeline): o resumo não conta nem lista os
    arquivos dela, que o app nunca lê (ADR 0006)."""
    from coir.servicos import atualizacao

    atual, nova = tmp_path / "atual", tmp_path / "nova"
    sem_irpf = shutil.ignore_patterns("irpf")  # o pacote baixado só tem os arquivos
    shutil.copytree(pasta_data(), atual, ignore=sem_irpf)
    shutil.copytree(pasta_data(), nova, ignore=sem_irpf)
    with (nova / "eventos_b3.csv").open("a", encoding="utf-8") as f:
        f.write("FICT,BRFICTACNOR0,DESDOBRAMENTO,100,2026-11-02,,BRFICTACNOR0,,,,b3,,\n")
    with (nova / "eventos_cvm.csv").open("a", encoding="utf-8") as f:
        f.write("FICT,BRFICTACNOR0,GRUPAMENTO,0.5,2026-11-03,,BRFICTACNOR0,,,,cvm_ipe,IPE 1,,nao\n")
    mudancas = atualizacao._mudancas(atual, nova)  # pyright: ignore[reportPrivateUsage]
    assert (mudancas.eventos_novos, mudancas.arquivos) == (1, ("eventos_cvm.csv",))


def test_aviso_do_pacote_antigo_com_a_fonte_desligada(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Pacote do formato 2 com a fonte da bolsa desligada: não há eventos da CVM a propor."""
    from coir.servicos import estado as modulo

    monkeypatch.setattr(modulo, "modo_fonte_b3", lambda: "desligada")
    e = modulo.Estado(tmp_path / "coir.db")
    e.pasta_refs = _formato_2(tmp_path / "data2")
    assert e.sem_fonte_b3("eventos") == modulo.SEM_FONTE_B3_FORMATO_2
