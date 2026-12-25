"""Coleta das tabelas da bolsa neste computador (ADR 0006), com a B3 simulada: nenhuma rede.

A bolsa falsa responde com as amostras reais (recortadas) de ``tests/fixtures/referencias`` e
guarda cada URL pedida, para conferir que só os emissores do usuário são consultados."""

import base64
import gzip
import http.client
import io
import json
import os
import shutil
import ssl
import threading
import urllib.error
import zipfile
from datetime import date, datetime, timedelta
from decimal import Decimal
from email.message import Message
from pathlib import Path

import pytest

from coir import arquivos
from coir.coleta import b3
from coir.coleta.b3 import baixar as BAIXAR_DE_VERDADE  # antes do conftest trocar por sem rede
from coir.coleta.local import _com_tipos_de_fundo  # pyright: ignore[reportPrivateUsage]
from coir.db.modelos import ArquivoB3, MovimentacaoB3, Titular
from coir.db.sessao import conectar
from coir.erros import NomeSemCadastroError, ReferenciaError
from coir.parsing.extrair import Rejeitada
from coir.servicos import coleta_b3
from coir.servicos.coleta_b3 import ColetaB3Error

FIXTURES = Path(__file__).parents[1] / "fixtures" / "referencias"
SINTETICA = Path(__file__).parents[1] / "fixtures" / "b3_local"
DIA = datetime(2026, 10, 19, 10, 0)
USUARIO = {"DIRR3", "ITSA4", "HGLG11"}  # o que as notas do usuário teriam
CADASTRO = (FIXTURES / "instrumentos-2026-10-16.csv").read_bytes()
HOSTS = ("https://sistemaswebb3-listados.b3.com.br/",
         "https://bvmf.bmfbovespa.com.br/")  # fmt: skip


def _ler(nome: str) -> object:
    return json.loads((FIXTURES / nome).read_text(encoding="utf-8"))


def _consulta(url: str) -> dict[str, object]:
    return json.loads(base64.b64decode(url.rsplit("/", 1)[1]))


def _pagina(linhas: object) -> bytes:
    return json.dumps({"page": {"totalPages": 1}, "results": linhas}).encode()


def _cotahist(*linhas: tuple[str, str, str, str]) -> bytes:
    """Zip de COTAHIST com negócios à vista: (dia AAAAMMDD, ticker, nome, especificação)."""
    texto = b"".join(
        (b"01" + d.encode() + b"02" + t.ljust(12).encode() + b"010" + n.ljust(12).encode()
         + e.ljust(10).encode()).ljust(245) + b"\n"
        for d, t, n, e in linhas
    )  # fmt: skip
    saida = io.BytesIO()
    with zipfile.ZipFile(saida, "w") as z:
        z.writestr("COTAHIST_A2019.TXT", texto)
    return saida.getvalue()


class BolsaFalsa:
    def __init__(self) -> None:
        self.pedidos: list[str] = []
        self.empresas: object = _ler("empresas.json")
        self.fundos = [f for f in _ler("fundos.json") if isinstance(f, dict)]  # type: ignore[union-attr]
        self.parar_em = ""  # trecho de URL que derruba a coleta (programa fechado no meio)
        self.sem_resposta = ""  # trecho de URL que a bolsa não responde
        self.recusa = ""  # trecho de URL que a bolsa recusa (HTTP 403)

    def __call__(self, url: str) -> bytes:
        self.pedidos.append(url)
        if self.parar_em and self.parar_em in url:
            raise KeyboardInterrupt
        if self.recusa and self.recusa in url:
            raise b3.BolsaRecusouError("a bolsa recusou o pedido (HTTP 403)")
        if self.sem_resposta and self.sem_resposta in url:
            raise b3.ColetaError("HTTP Error 503")
        if "GetInitialCompanies" in url:
            return json.dumps(self.empresas).encode()
        if "GetListFunds" in url:
            tipo = _consulta(url)["typeFund"]
            lista = [{"id": n, "acronym": f["acronym"], "fundName": f["fundName"],
                      "typeName": f["typeName"]}
                     for n, f in enumerate(self.fundos) if f["typeName"] == tipo]  # fmt: skip
            return _pagina(lista)
        if "GetDetailFund" in url:
            sigla = _consulta(url)["idCEM"]
            f = next(f for f in self.fundos if f["acronym"] == sigla)
            return json.dumps({"cnpj": f["cnpj"], "tradingName": f"{sigla} CI",
                               "tradingCode": f"{sigla}11"}).encode()  # fmt: skip
        if "GetListedSupplementCompany" in url:
            emissor = _consulta(url)["issuingCompany"]
            arquivo = FIXTURES / f"empresa-{emissor}.json"
            return arquivo.read_bytes() if arquivo.is_file() else b"[]"
        if "GetListedCashDividends" in url:
            nome = _consulta(url)["tradingName"]
            return _pagina(_ler("historico-ITSA.json") if nome == "ITAUSA" else [])
        if "COTAHIST" in url:
            return _cotahist(("20190315", "VELH3", "VELHA SA", "ON"),
                             ("20190318", "VELH3", "VELHA SA", "ON"))  # fmt: skip
        raise AssertionError(f"URL inesperada: {url}")

    def emissores_consultados(self) -> set[str]:
        return {str(_consulta(u)["issuingCompany"]) for u in self.pedidos
                if "GetListedSupplementCompany" in u}  # fmt: skip


def _coletar(dados: Path, bolsa: BolsaFalsa, agora: datetime = DIA,
             **kw: object) -> coleta_b3.Resultado:  # fmt: skip
    return coleta_b3.coletar(dados, dados / "coir.db", agora, obter=bolsa, extras=USUARIO,
                             pausa=0, esperar=lambda _s: None, **kw)  # type: ignore[arg-type]  # fmt: skip


def _tabelas(pasta: Path) -> dict[str, bytes]:
    return {p.name: p.read_bytes() for p in sorted(pasta.iterdir()) if p.is_file()}


def test_coleta_grava_as_tabelas_e_consulta_so_os_emissores_do_usuario(tmp_path: Path) -> None:
    bolsa = BolsaFalsa()
    r = _coletar(tmp_path, bolsa)
    atual = tmp_path / "b3_local" / "atual"
    assert {p.name for p in atual.iterdir()} == {
        *coleta_b3.ARQUIVOS, coleta_b3.ESTADO, arquivos.SELO}  # fmt: skip
    assert r.data == DIA.date() and r.falhas == [] and r.mudou
    # só as companhias e os fundos das notas; as outras da lista geral (MGLU, TAEE...) não
    assert bolsa.emissores_consultados() == {"DIRR", "ITSA"}
    detalhes = {str(_consulta(u)["idCEM"]) for u in bolsa.pedidos if "GetDetailFund" in u}
    assert detalhes == {"HGLG"}
    # só os endereços da bolsa, e nada de CPF, conta ou quantidade nas consultas
    assert all(u.startswith(HOSTS) for u in bolsa.pedidos)
    chaves = {k for u in bolsa.pedidos if "listados" in u for k in _consulta(u)}
    assert chaves <= {"language", "pageNumber", "pageSize", "typeFund", "issuingCompany",
                      "tradingName", "idFNET", "idCEM"}  # fmt: skip
    eventos = (atual / "eventos_b3.csv").read_text(encoding="utf-8")
    assert "DIRR,BRDIRRACNOR0,DESDOBRAMENTO,200,2025-08-08" in eventos
    assert "ITSA,PN,JRS CAP PROPRIO" in (atual / "proventos_historico_b3.csv").read_text("utf-8")
    s = coleta_b3.situacao(tmp_path)
    assert (s.data, s.falhas, s.anterior) == (DIA.date(), (), None)
    # as respostas ficam guardadas com o SHA-256 de cada uma
    indice = json.loads((tmp_path / "b3_local" / "bruto" / "2026-10-19" / "indice.json")
                        .read_text(encoding="utf-8"))  # fmt: skip
    assert {"empresas", "fundos", "eventos/DIRR", "historico/ITSA",
            "fundos/HGLG"} <= set(indice)  # fmt: skip


def test_falha_no_meio_nao_muda_as_tabelas_em_uso(tmp_path: Path) -> None:
    _coletar(tmp_path, BolsaFalsa())
    atual = tmp_path / "b3_local" / "atual"
    antes = _tabelas(atual)
    ruim = BolsaFalsa()
    ruim.empresas = {"pagina": 1}  # formato mudou
    ruim.sem_resposta = "GetListFunds"
    with pytest.raises(ColetaB3Error, match="fora do formato"):
        _coletar(tmp_path, ruim, datetime(2026, 10, 26, 10, 0))
    assert _tabelas(atual) == antes
    assert not (tmp_path / "b3_local" / "novo").exists()
    assert coleta_b3.situacao(tmp_path).data == DIA.date()


def test_resposta_fora_do_formato_e_recusada_sem_criar_tabela(tmp_path: Path) -> None:
    bolsa = BolsaFalsa()
    bolsa.empresas = {"pagina": 1}  # sem "page" e "results"
    bolsa.sem_resposta = "GetListFunds"
    with pytest.raises(ColetaB3Error, match="fora do formato"):
        _coletar(tmp_path, bolsa)
    assert not (tmp_path / "b3_local" / "atual").exists()


def test_tabela_de_historico_que_encolhe_e_recusada(tmp_path: Path) -> None:
    _coletar(tmp_path, BolsaFalsa())
    atual = tmp_path / "b3_local" / "atual"
    antes = (atual / "eventos_b3.csv").read_text(encoding="utf-8")
    novos = {n: (atual / n).read_text(encoding="utf-8") for n in coleta_b3.ARQUIVOS}
    novos["eventos_b3.csv"] = antes.splitlines(keepends=True)[0]  # só o cabeçalho
    anteriores = {n: (atual / n).read_text(encoding="utf-8") for n in coleta_b3.ARQUIVOS}
    from coir.coleta.local import recusas

    assert any("eventos_b3.csv" in m for m in recusas(anteriores, novos))


def test_coleta_repetida_nao_duplica_e_no_mesmo_dia_nao_consulta_de_novo(tmp_path: Path) -> None:
    _coletar(tmp_path, BolsaFalsa())
    atual = tmp_path / "b3_local" / "atual"
    primeira = _tabelas(atual)
    mesmo_dia = BolsaFalsa()
    _coletar(tmp_path, mesmo_dia)
    assert mesmo_dia.pedidos == []  # listas gerais e emissores já respondidos hoje
    assert _tabelas(atual) == primeira
    outro_dia = BolsaFalsa()
    _coletar(tmp_path, outro_dia, datetime(2026, 10, 26, 10, 0))
    assert outro_dia.emissores_consultados() == {"DIRR", "ITSA"}
    for nome in ("eventos_b3.csv", "proventos_b3.csv", "proventos_historico_b3.csv"):
        assert (atual / nome).read_bytes() == primeira[nome], nome  # nada em dobro


def test_coleta_interrompida_continua_de_onde_parou(tmp_path: Path) -> None:
    bolsa = BolsaFalsa()
    bolsa.parar_em = "GetListedSupplementCompany/" + base64.b64encode(json.dumps(
        {"issuingCompany": "ITSA", "language": "pt-br"}).encode()).decode()  # fmt: skip
    with pytest.raises(KeyboardInterrupt):
        _coletar(tmp_path, bolsa)
    assert not (tmp_path / "b3_local" / "atual").exists()
    assert (tmp_path / "b3_local" / coleta_b3.PROGRESSO).is_file()
    retomada = BolsaFalsa()
    _coletar(tmp_path, retomada)
    assert retomada.emissores_consultados() == {"ITSA"}  # DIRR já tinha respondido
    assert not any("GetInitialCompanies" in u for u in retomada.pedidos)  # lista geral guardada
    assert not (tmp_path / "b3_local" / coleta_b3.PROGRESSO).exists()


def test_emissor_sem_resposta_fica_registrado_e_e_consultado_de_novo(tmp_path: Path) -> None:
    bolsa = BolsaFalsa()
    bolsa.sem_resposta = "GetListedCashDividends"
    r = _coletar(tmp_path, bolsa)
    assert r.falhas == ["DIRR", "ITSA"]
    assert coleta_b3.situacao(tmp_path).falhas == ("DIRR", "ITSA")
    de_novo = BolsaFalsa()
    r = _coletar(tmp_path, de_novo)
    assert r.falhas == [] and de_novo.emissores_consultados() == {"DIRR", "ITSA"}
    assert coleta_b3.situacao(tmp_path).falhas == ()


def test_bolsa_fora_do_ar_interrompe_depois_de_falhas_seguidas() -> None:
    def fora(_url: str) -> bytes:
        raise b3.ColetaError("HTTP Error 503")

    consulta = b3.Consultas(fora, pausa=0, esperar=lambda _s: None)
    for n in range(b3.MAX_FALHAS_SEGUIDAS - 1):
        assert consulta.eventos(f"E{n:03d}") is None
    with pytest.raises(b3.ColetaError, match="seguidas"):
        consulta.eventos("ULTI")


def test_consulta_que_responde_nao_esconde_a_que_esta_fora() -> None:
    """Coleta real de 22/12/2026: o histórico respondia e os eventos não."""

    def so_historico(url: str) -> bytes:
        if "GetListedSupplementCompany" in url:
            raise b3.ColetaError("timed out")
        return _pagina([])

    consulta = b3.Consultas(so_historico, pausa=0, esperar=lambda _s: None)
    with pytest.raises(b3.ColetaError, match="seguidas"):
        for n in range(b3.MAX_FALHAS_SEGUIDAS):
            assert consulta.eventos(f"E{n:03d}") is None
            assert consulta.historico(f"E{n:03d}", "NOME") == []


def test_nunca_consultada_vem_antes_na_coleta_seguinte(tmp_path: Path) -> None:
    """A bolsa parou no meio: noutro dia, a fila começa por quem ficou sem consulta."""
    _coletar(tmp_path, BolsaFalsa())
    lista = _ler("empresas.json")
    assert isinstance(lista, dict)
    lista["results"].append({**lista["results"][0], "issuingCompany": "ZZZZ",
                             "tradingName": "NOVA"})  # fmt: skip
    bolsa = BolsaFalsa()
    bolsa.empresas = lista
    coleta_b3.coletar(tmp_path, tmp_path / "coir.db", datetime(2026, 10, 26), obter=bolsa, pausa=0,
                      esperar=lambda _s: None, extras=USUARIO | {"ZZZZ3"})  # fmt: skip
    fila = [_consulta(u)["issuingCompany"] for u in bolsa.pedidos
            if "GetListedSupplementCompany" in u]  # fmt: skip
    assert fila == ["ZZZZ", "DIRR", "ITSA"]


def test_quem_nao_respondeu_vai_para_o_fim_da_fila(tmp_path: Path) -> None:
    """Coletas reais de 22/12/2026: as mesmas três empresas sem resposta, sempre na frente da fila,
    paravam toda coleta antes de chegar às outras."""
    mudas = {"AAAA", "BBBB", "CCCC"}

    class TresMudas(BolsaFalsa):
        def __call__(self, url: str) -> bytes:
            resposta = super().__call__(url)
            if "GetListedSupplementCompany" in url and _consulta(url)["issuingCompany"] in mudas:
                raise b3.ColetaError("timed out")
            return resposta

    def coletar(agora: datetime) -> TresMudas:
        bolsa = TresMudas()
        lista = _ler("empresas.json")
        assert isinstance(lista, dict)
        modelo = lista["results"][0]
        lista["results"] = [{**modelo, "issuingCompany": e, "tradingName": f"NOME {e}"}
                            for e in (*sorted(mudas), "DDDD", "EEEE")]  # fmt: skip
        bolsa.empresas = lista
        coleta_b3.coletar(tmp_path, tmp_path / "coir.db", agora, obter=bolsa, pausa=0,
                          esperar=lambda _s: None,
                          extras={f"{e}3" for e in (*mudas, "DDDD", "EEEE")})  # fmt: skip
        return bolsa

    assert coletar(DIA).emissores_consultados() == mudas
    assert set(coleta_b3.situacao(tmp_path).falhas) == mudas  # inclusive a que parou a fonte
    assert {"DDDD", "EEEE"} <= coletar(DIA).emissores_consultados()  # no mesmo dia
    assert set(coleta_b3.situacao(tmp_path).falhas) == mudas
    # e em outro dia: as que respondem vêm antes das que ficaram devendo
    fila = [str(_consulta(u)["issuingCompany"]) for u in coletar(datetime(2026, 10, 26)).pedidos
            if "GetListedSupplementCompany" in u]  # fmt: skip
    assert fila[:2] == ["DDDD", "EEEE"]


def test_voltar_a_anterior_e_desfazer(tmp_path: Path) -> None:
    _coletar(tmp_path, BolsaFalsa())
    _coletar(tmp_path, BolsaFalsa(), datetime(2026, 10, 26, 10, 0))
    assert coleta_b3.situacao(tmp_path).anterior == DIA.date()
    coleta_b3.voltar(tmp_path)
    s = coleta_b3.situacao(tmp_path)
    assert (s.data, s.anterior) == (DIA.date(), date(2026, 10, 26))
    coleta_b3.voltar(tmp_path)
    assert coleta_b3.situacao(tmp_path).data == date(2026, 10, 26)
    with pytest.raises(ColetaB3Error, match="não há coleta anterior"):
        coleta_b3.voltar(tmp_path / "outra")


def test_refazer_sem_rede_pelas_respostas_guardadas(tmp_path: Path) -> None:
    _coletar(tmp_path, BolsaFalsa())
    atual = tmp_path / "b3_local" / "atual"
    antes = {n: b for n, b in _tabelas(atual).items() if n != coleta_b3.ESTADO}
    (atual / "eventos_b3.csv").write_text("estragado\n", encoding="utf-8")
    coleta_b3.refazer(tmp_path, date(2026, 10, 20))
    assert {n: b for n, b in _tabelas(atual).items() if n != coleta_b3.ESTADO} == antes


def test_troca_interrompida_e_recomposta(tmp_path: Path) -> None:
    _coletar(tmp_path, BolsaFalsa())
    base = tmp_path / "b3_local"
    (base / "atual").rename(base / "novo")  # fechou entre as duas trocas de nome
    assert coleta_b3.recuperar(tmp_path)
    assert coleta_b3.situacao(tmp_path).data == DIA.date()
    assert not coleta_b3.recuperar(tmp_path)  # nada a fazer


def test_nome_desconhecido_baixa_so_o_cotahist_daquele_ano(tmp_path: Path) -> None:
    bolsa = BolsaFalsa()
    r = _coletar(tmp_path, bolsa, anos_nomes=[2019, 1990])  # 1990: antes das notas, ignorado
    assert r.anos_nomes == [2019]
    assert [u for u in bolsa.pedidos if "COTAHIST" in u] == [b3.B3_COTAHIST.format(ano=2019)]
    nomes = (tmp_path / "b3_local" / "atual" / "nomes_pregao_b3.csv").read_text(encoding="utf-8")
    assert "VELHA SA ON,VELH3,2019-03-15,2019-03-18" in nomes
    de_novo = BolsaFalsa()
    _coletar(tmp_path, de_novo, anos_nomes=[2019])
    assert not any("COTAHIST" in u for u in de_novo.pedidos)  # já baixado hoje


def test_anos_das_notas_recusadas_por_nome_sem_cadastro() -> None:
    rejeitadas = [
        Rejeitada("a.pdf", (1,), "nota 1", "1", date(2019, 3, 15), NomeSemCadastroError("x")),
        Rejeitada("a.pdf", (2,), "nota 2", "2", date(2021, 1, 4), ReferenciaError("opção")),
        Rejeitada("b.pdf", (1,), "nota 3", "3", None, NomeSemCadastroError("x")),
        Rejeitada("c.pdf", (1,), "nota 4", "4", date(2019, 7, 1), NomeSemCadastroError("y")),
    ]
    assert coleta_b3.anos_sem_nome(rejeitadas) == [2019]


def test_primeira_coleta_parte_das_tabelas_do_pacote_baixado(tmp_path: Path) -> None:
    pacote = tmp_path / "referencias" / "atual"
    pacote.mkdir(parents=True)
    shutil.copy2(SINTETICA / "nomes_pregao_b3.csv", pacote)  # o histórico que a bolsa não lista
    (pacote / "pacote.json").write_text('{"formato": 3, "data": "2026-11-11"}', encoding="utf-8")
    assert coleta_b3.semear(tmp_path) == "pacote de 11/11/2026"
    assert (tmp_path / "b3_local" / "semente" / "nomes_pregao_b3.csv").is_file()
    assert coleta_b3.semear(tmp_path) == ""  # uma vez só
    _coletar(tmp_path, BolsaFalsa())
    nomes = (tmp_path / "b3_local" / "atual" / "nomes_pregao_b3.csv").read_text(encoding="utf-8")
    assert "PETZCOBASI ON,AUAU3" in nomes  # o histórico do pacote continua
    assert coleta_b3.situacao(tmp_path).semente


def test_sem_internet_o_app_abre_com_a_ultima_coleta_boa(tmp_path: Path) -> None:
    from coir.servicos.estado import Estado

    estado = Estado(tmp_path / "coir.db")
    estado.preparar(DIA)
    tarefa = estado.coletar_b3_ao_abrir()  # a consulta falha (conftest: sem rede da bolsa)
    assert tarefa is not None
    tarefa.join(timeout=30)
    assert not tarefa.is_alive()
    assert estado.refs.ativos  # as tabelas em uso continuam carregadas
    assert coleta_b3.situacao(tmp_path).data is None
    assert "ainda não coletados" in (estado.situacao_b3() or "")
    assert estado.segundo_plano.atual is None
    [fim] = estado.segundo_plano.terminadas
    assert not fim.deu_certo and "valem os dados de antes" in fim.fim


def test_coleta_ao_abrir_aplica_as_tabelas_novas_as_notas(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Como na coleta pedida na tela: sem isto, o nome e o código novos só chegavam às notas na
    abertura seguinte."""
    from coir.servicos import estado as modulo

    e = modulo.Estado(tmp_path / "coir.db")
    e.preparar(DIA)
    monkeypatch.setattr(
        e, "coletar_b3", lambda avancar: coleta_b3.Resultado(data=DIA.date(), mudou=True)
    )
    aplicadas: list[Path] = []
    monkeypatch.setattr(modulo, "aplicar_tabelas", lambda banco, _r, _a: aplicadas.append(banco))
    tarefa = e.coletar_b3_ao_abrir()
    assert tarefa is not None
    tarefa.join(timeout=30)
    assert aplicadas == [e.banco]


def test_tabelas_da_bolsa_danificadas_voltam_as_anteriores(tmp_path: Path) -> None:
    """Arquivo cortado no disco: o selo acusa, a coleta anterior volta e a próxima refaz."""
    from coir.servicos.estado import Estado

    _coletar(tmp_path, BolsaFalsa())
    anterior = _tabelas(tmp_path / "b3_local" / "atual")
    _coletar(tmp_path, BolsaFalsa(), DIA + timedelta(days=9))
    alvo = tmp_path / "b3_local" / "atual" / "eventos_b3.csv"
    alvo.write_bytes(alvo.read_bytes()[:100])
    estado = Estado(tmp_path / "coir.db")
    estado.preparar(DIA)
    assert _tabelas(tmp_path / "b3_local" / "atual") == anterior


def test_coleta_informa_quantos_emissores_ja_foram(tmp_path: Path) -> None:
    andou: list[tuple[int, int]] = []
    r = _coletar(tmp_path, BolsaFalsa(), avancar=lambda n, total: andou.append((n, total)))
    assert andou == [(n, r.consultados) for n in range(1, r.consultados + 1)]
    assert len(andou) > 1


def test_coleta_ao_abrir_respeita_a_chave_e_a_data(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from coir.servicos import estado as modulo

    e = modulo.Estado(tmp_path / "coir.db")
    monkeypatch.setattr(modulo, "coletar_ao_abrir", lambda: False)
    assert e.coletar_b3_ao_abrir() is None
    monkeypatch.setattr(modulo, "coletar_ao_abrir", lambda: True)
    _coletar(tmp_path, BolsaFalsa())
    e.agora = lambda: datetime(2026, 10, 22, 9, 0)  # 3 dias depois: ainda vale
    assert e.coletar_b3_ao_abrir() is None
    assert e.situacao_b3() == "Dados da B3 de 19/10/2026"


# ------------------------------------------------------------- casos da revisão (21/12/2026)
def test_download_cortado_ou_ssl_vira_erro_de_coleta(monkeypatch: pytest.MonkeyPatch) -> None:
    """IncompleteRead e erro de SSL (COTAHIST grande em rede ruim) saem como ColetaError."""
    for erro in (http.client.IncompleteRead(b"parcial"), ssl.SSLError("conexão cortada")):

        def falha(*_a: object, erro: Exception = erro, **_k: object) -> bytes:
            raise erro

        monkeypatch.setattr(b3.urllib.request, "urlopen", falha)
        with pytest.raises(b3.ColetaError, match="falha ao baixar"):
            BAIXAR_DE_VERDADE("https://bvmf.bmfbovespa.com.br/x.zip", tentativas=2, pausa=0)


def test_troca_com_pasta_presa_tenta_de_novo_e_sem_sucesso_mantem_a_em_uso(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    _coletar(tmp_path, BolsaFalsa())
    monkeypatch.setattr(arquivos, "ESPERAS", (0.01, 0.01, 0.01))
    renomear = Path.rename
    presas = {"vezes": 2}

    def presa(self: Path, destino: Path) -> Path:
        if self.name == "novo" and presas["vezes"] > 0:
            presas["vezes"] -= 1
            raise PermissionError(32, "arquivo em uso por outro processo")
        return renomear(self, destino)

    monkeypatch.setattr(Path, "rename", presa)
    _coletar(tmp_path, BolsaFalsa(), datetime(2026, 10, 26, 10, 0))  # 2 falhas, depois vai
    assert coleta_b3.situacao(tmp_path).data == date(2026, 10, 26)
    presas["vezes"] = 99
    with pytest.raises(ColetaB3Error, match="seguem as de antes"):
        _coletar(tmp_path, BolsaFalsa(), datetime(2026, 11, 2, 10, 0))
    assert coleta_b3.situacao(tmp_path).data == date(2026, 10, 26)  # a em uso, inteira
    assert (tmp_path / "b3_local" / "anterior").is_dir()


def _prender_como_o_dropbox(monkeypatch: pytest.MonkeyPatch, segundos: float) -> list[str]:
    """Cada arquivo trocado fica aberto por outro programa logo em seguida, como na sincronização
    do Dropbox e do OneDrive: no Windows, a troca seguinte dele dá "Acesso negado"."""
    trocar = os.replace
    presos: list[str] = []

    def troca(origem: Path, destino: Path) -> None:
        trocar(origem, destino)
        presos.append(Path(destino).name)
        aberto = Path(destino).open("rb")  # noqa: SIM115 (o relógio fecha)
        threading.Timer(segundos, aberto.close).start()

    monkeypatch.setattr(os, "replace", troca)
    return presos


def test_coleta_termina_com_a_pasta_sincronizada_por_outro_programa(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    presos = _prender_como_o_dropbox(monkeypatch, 0.15)
    _coletar(tmp_path, BolsaFalsa())
    assert presos.count("indice.json") > 3
    assert coleta_b3.situacao(tmp_path).data == date(2026, 10, 19)


def test_gravacao_negada_ate_o_fim_e_erro_claro_e_a_proxima_coleta_continua(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(arquivos, "ESPERAS", (0.0,))
    trocar = os.replace

    def presa(origem: Path, destino: Path) -> None:
        if Path(destino).name == "indice.json" and Path(destino).exists():
            raise PermissionError(5, "Acesso negado")
        trocar(origem, destino)

    with monkeypatch.context() as m:
        m.setattr(os, "replace", presa)
        with pytest.raises(ColetaB3Error, match="outro programa"):
            _coletar(tmp_path, BolsaFalsa())
    _coletar(tmp_path, BolsaFalsa())
    assert coleta_b3.situacao(tmp_path).data == date(2026, 10, 19)


def test_voltar_recusa_coleta_anterior_incompleta(tmp_path: Path) -> None:
    _coletar(tmp_path, BolsaFalsa())
    _coletar(tmp_path, BolsaFalsa(), datetime(2026, 10, 26, 10, 0))
    (tmp_path / "b3_local" / "anterior" / "ativos_b3.csv").unlink()
    with pytest.raises(ColetaB3Error, match="incompleta"):
        coleta_b3.voltar(tmp_path)
    assert coleta_b3.situacao(tmp_path).data == date(2026, 10, 26)


def test_refazer_guarda_a_cobertura_e_quem_ficou_sem_resposta(tmp_path: Path) -> None:
    bolsa = BolsaFalsa()
    bolsa.sem_resposta = "GetListedCashDividends"
    _coletar(tmp_path, bolsa)
    antes = coleta_b3.situacao(tmp_path)
    assert antes.falhas == ("DIRR", "ITSA")
    coleta_b3.refazer(tmp_path, date(2026, 10, 20))
    depois = coleta_b3.situacao(tmp_path)
    assert (depois.falhas, depois.emissores) == (antes.falhas, antes.emissores)


def test_refazer_com_resposta_guardada_alterada_falha_alto(tmp_path: Path) -> None:
    _coletar(tmp_path, BolsaFalsa())
    [arquivo] = (tmp_path / "b3_local" / "bruto").glob("*/empresas.gz")
    arquivo.write_bytes(gzip.compress(b"[]"))
    antes = _tabelas(tmp_path / "b3_local" / "atual")
    with pytest.raises(ColetaB3Error, match="alterada"):
        coleta_b3.refazer(tmp_path, date(2026, 10, 20))
    assert _tabelas(tmp_path / "b3_local" / "atual") == antes


def test_voltar_e_refazer_nao_esperam_a_coleta_em_andamento(tmp_path: Path) -> None:
    _coletar(tmp_path, BolsaFalsa())
    _coletar(tmp_path, BolsaFalsa(), datetime(2026, 10, 26, 10, 0))
    with coleta_b3._TRAVA:  # outra coleta rodando (thread da abertura do app)
        for acao in (lambda: coleta_b3.voltar(tmp_path),
                     lambda: coleta_b3.refazer(tmp_path, date(2026, 10, 27)),
                     lambda: _coletar(tmp_path, BolsaFalsa())):  # fmt: skip
            with pytest.raises(ColetaB3Error, match="em andamento"):
                acao()


def test_leitura_antiga_nao_fica_no_cache_depois_da_troca(tmp_path: Path) -> None:
    """Uma leitura que termina depois de limpar_caches fica na geração velha, que ninguém pede."""
    from coir import referencias

    pasta = Path(__file__).parents[2] / "data"
    geracao = referencias._GERACAO[0]
    referencias.limpar_caches()
    velha = referencias._carregar(pasta, geracao)  # a leitura atrasada grava no cache velho
    assert referencias.carregar(pasta) is not velha


def test_semente_guarda_de_onde_veio(tmp_path: Path) -> None:
    origem = tmp_path / "referencias" / "atual"
    origem.mkdir(parents=True)
    shutil.copy2(SINTETICA / "nomes_pregao_b3.csv", origem / "nomes_pregao_b3.csv")
    (origem / "pacote.json").write_text('{"formato": 3, "data": "2026-11-11"}', encoding="utf-8")
    coleta_b3.semear(tmp_path)
    _coletar(tmp_path, BolsaFalsa())
    assert coleta_b3.situacao(tmp_path).semente == "pacote de 11/11/2026"


def test_semente_da_3_1_9_vale_e_volta_de_troca_interrompida(tmp_path: Path) -> None:
    """A 3.1.9 grava ``semente`` ao abrir; uma queda na troca deixa só ``semente.velha``."""
    base = tmp_path / "b3_local"
    shutil.copytree(SINTETICA, base / "semente.velha")
    antes = _tabelas(base / "semente.velha")
    assert coleta_b3.semear(tmp_path) == ""
    assert _tabelas(base / "semente") == antes
    assert not (base / "semente.velha").exists()
    assert coleta_b3.semear(tmp_path) == ""  # a semente pronta fica como está
    assert _tabelas(base / "semente") == antes


def test_sobra_da_troca_nao_substitui_a_semente_nem_a_coleta(tmp_path: Path) -> None:
    base = tmp_path / "b3_local"
    for pasta in ("semente.velha", "atual"):
        shutil.copytree(SINTETICA, base / pasta)
    coleta_b3.semear(tmp_path)
    assert not (base / "semente").exists()
    (base / "atual").rename(base / "semente")
    coleta_b3.semear(tmp_path)
    assert (base / "semente.velha").is_dir()


# --------------------------------------------- cadastro de instrumentos importado (22/12/2026)
HOJE = DIA.date()


def _cadastro(dia: str = "2026-10-16", sem: str = "") -> bytes:
    """O cadastro da amostra com outra data, sem o ticker ``sem``."""
    linhas = CADASTRO.decode("latin-1").splitlines(keepends=True)
    return "".join(linha.replace("2026-10-16", dia, 1) for linha in linhas
                   if not sem or f";{sem};" not in linha).encode("latin-1")  # fmt: skip


def _sem_estado(dados: Path) -> dict[str, bytes]:
    return {n: b for n, b in _tabelas(dados / "b3_local" / "atual").items()
            if n != coleta_b3.ESTADO}  # fmt: skip


def _movimentar(banco: Path, *linhas: tuple[str, date]) -> None:
    with conectar(banco) as fabrica, fabrica() as s:
        s.add(Titular(id=1, cpf="0" * 11, nome="TITULAR DE TESTE"))
        s.flush()
        arquivo = ArquivoB3(sha256="0" * 64, nome="mov.xlsx", tipo="movimentacao", titular_id=1,
                            importado_em=DIA, linhas=len(linhas))  # fmt: skip
        s.add(arquivo)
        s.flush()
        for n, (codigo, dia) in enumerate(linhas):
            s.add(MovimentacaoB3(chave=str(n), arquivo_id=arquivo.id, titular_id=1, data=dia,
                                 entrada=True, movimentacao="Compra", produto=codigo,
                                 codigo=codigo, instituicao="TESTE",
                                 quantidade=Decimal(1)))  # fmt: skip
        s.commit()


def test_coleta_nao_pede_o_cadastro_e_mantem_o_importado(tmp_path: Path) -> None:
    coleta_b3.importar_cadastro(tmp_path, CADASTRO, HOJE)
    atual = tmp_path / "b3_local" / "atual"
    antes = (atual / "instrumentos_b3.csv").read_bytes()
    assert b"DIRR3,BRDIRRACNOR0" in antes and b",2026-10-16,2026-10-16" in antes  # data do arquivo
    assert coleta_b3.situacao(tmp_path).data is None  # importar não é coletar
    bolsa = BolsaFalsa()
    _coletar(tmp_path, bolsa, datetime(2026, 10, 26, 10, 0))
    assert not any("arquivos.b3.com.br" in u for u in bolsa.pedidos)
    assert (atual / "instrumentos_b3.csv").read_bytes() == antes
    assert "DIRECIONAL ON,DIRR3" in (atual / "ativos_b3.csv").read_text(encoding="utf-8")


def test_importar_cadastro_depois_da_coleta_guarda_a_data_e_acha_os_nomes(tmp_path: Path) -> None:
    bolsa = BolsaFalsa()
    bolsa.sem_resposta = "GetListedCashDividends"
    _coletar(tmp_path, bolsa)
    r = coleta_b3.importar_cadastro(tmp_path, CADASTRO, date(2026, 10, 20))
    assert r.data == date(2026, 10, 16) and r.novos > 0 and r.mudou
    s = coleta_b3.situacao(tmp_path)
    assert (s.data, s.falhas) == (HOJE, ("DIRR", "ITSA"))  # as da coleta, intactas
    atual = tmp_path / "b3_local" / "atual"
    assert "DIRECIONAL ON,DIRR3" in (atual / "ativos_b3.csv").read_text(encoding="utf-8")
    # o emissor não conta como visto no dia da importação: a lista é a da coleta
    assert "2026-10-20" not in (atual / "emissores_b3.csv").read_text(encoding="utf-8")


def test_cadastro_repetido_nao_muda_nada_nem_gasta_a_anterior(tmp_path: Path) -> None:
    _coletar(tmp_path, BolsaFalsa())
    coleta_b3.importar_cadastro(tmp_path, CADASTRO, HOJE)
    anterior = _tabelas(tmp_path / "b3_local" / "anterior")
    r = coleta_b3.importar_cadastro(tmp_path, CADASTRO, HOJE)
    assert (r.novos, r.mudou) == (0, False)
    assert _tabelas(tmp_path / "b3_local" / "anterior") == anterior


@pytest.mark.parametrize(
    ("conteudo", "erro"),
    [
        (b"%PDF-1.7 outra coisa", "cabeçalho inesperado"),
        (b"", "cabeçalho inesperado"),
        (CADASTRO[: len(CADASTRO) - 60], "última linha está cortada"),
        (_cadastro("16/10/2026"), "salvo de novo por outro programa"),
        (CADASTRO.replace(b"2026-10-16;VAMO3", b"2026-10-15;VAMO3"), "2 datas diferentes"),
        (_cadastro("2026-10-15"), "mais antigo que o em uso"),
        (_cadastro("2026-12-31"), "data futura"),
        (b"Status do Arquivo: Final\nRptDt;TckrSymb\n2026-10-17;PETR4\n", "sem as colunas"),
    ],
)
def test_cadastro_ruim_e_recusado_e_o_em_uso_continua(
    tmp_path: Path, conteudo: bytes, erro: str
) -> None:
    coleta_b3.importar_cadastro(tmp_path, CADASTRO, HOJE)
    antes = _tabelas(tmp_path / "b3_local" / "atual")
    guardado = _tabelas(tmp_path / "b3_local" / "bruto" / "2026-10-19")
    with pytest.raises(ColetaB3Error, match=erro):
        coleta_b3.importar_cadastro(tmp_path, conteudo, HOJE)
    assert _tabelas(tmp_path / "b3_local" / "atual") == antes
    assert _tabelas(tmp_path / "b3_local" / "bruto" / "2026-10-19") == guardado


# --- o formato que a B3 publica desde 12/2025, no Boletim Diário do Mercado (linhas fictícias)
COLUNAS_NOVAS = (
    "Instrumento financeiro;Ativo;Descrição do ativo;Segmento;Mercado;Categoria;"
    "Data de expiração;Código ISIN;Código de especificação;Nome da instituição"
)
LINHAS_NOVAS = (
    "FICT3;FICT;FIC;CASH;EQUITY-CASH;SHARES;-;BRFICTACNOR1;ON      NM;FICTÍCIA S.A. \u2013 HOLDING",
    "FICT3F;FICT;FICTICIA;ODD LOT;EQUITY-CASH;SHARES;-;BRFICTACNOR1;ON      NM;FICTÍCIA S.A.",
    "FICTA100;FICT3;FICT;EQUITY CALL;EQUITY-DERIVATE;OPTION ON EQUITIES;15/01/2027;BRFICT9A01;-;-",
    "RFIX11;RFIX;-;FORWARD;FIXED INCOME;-;-;BRRFIXCTF001;-;-",
    "RFIXETF11;RFIX;RFIX;FORWARD;FIXED INCOME;-;15/08/2050;BRRFIXCTF001;-;ETF FICTÍCIO",
    "SOZI11;SOZI;-;FORWARD;FIXED INCOME;-;-;BRSOZICTF001;-;-",  # sem o par XXXXETF11
)
NOME_NOVO = "Cadastro de instrumentos-16-10-2026.csv"


def _boletim(*linhas: str, colunas: str = COLUNAS_NOVAS, fim: str = "\nInformamos que") -> bytes:
    texto = "Reúne detalhes disponíveis no \nGlossário;https://exemplo/Glossario.pdf\n\n"
    return (texto + "\n".join((colunas, *linhas)) + fim).encode("utf-8-sig")


BOLETIM = _boletim(*LINHAS_NOVAS)


def test_cadastro_no_formato_novo_entra_com_a_data_do_nome(tmp_path: Path) -> None:
    r = coleta_b3.importar_cadastro(tmp_path, BOLETIM, HOJE, NOME_NOVO)
    assert (r.data, r.novos, r.mudou) == (date(2026, 10, 16), 2, True)
    atual = tmp_path / "b3_local" / "atual"
    linhas = (atual / "instrumentos_b3.csv").read_text(encoding="utf-8").splitlines()[1:]
    assert linhas == [
        "FICT3,BRFICTACNOR1,SHARES,ON NM,FICT,FICTÍCIA S.A. \u2013 HOLDING,2026-10-16,2026-10-16",
        "RFIX11,BRRFIXCTF001,FIXED INCOME TRADABLE INSTRUMENT T1,,RFIX,,2026-10-16,2026-10-16",
    ]
    assert "FICT,FICT3" in (atual / "opcoes_raiz_b3.csv").read_text(encoding="utf-8")
    assert not coleta_b3.importar_cadastro(
        tmp_path, BOLETIM, HOJE, "Cadastro de instrumentos-16-10-2026 (1).csv"
    ).mudou


def test_refazer_lembra_a_data_do_cadastro_no_formato_novo(tmp_path: Path) -> None:
    coleta_b3.importar_cadastro(tmp_path, BOLETIM, HOJE, NOME_NOVO)
    antes = _sem_estado(tmp_path)
    shutil.rmtree(tmp_path / "b3_local" / "atual")
    coleta_b3.refazer(tmp_path, HOJE)
    assert _sem_estado(tmp_path) == antes


def test_formato_novo_depois_do_antigo_mantem_os_ativos(tmp_path: Path) -> None:
    """Os dois formatos viram a mesma linha: o ETF de renda fixa não muda de categoria."""
    antigo = (
        "Status do Arquivo: Final\nRptDt;TckrSymb;Asst;SgmtNm;SctyCtgyNm;ISIN;SpcfctnCd;CrpnNm\n"
        "2026-10-15;FICT3;FICT;CASH;SHARES;BRFICTACNOR1;ON      NM;FICTÍCIA S.A.\n"
        "2026-10-15;FICTA100;FICT3;EQUITY CALL;OPTION ON EQUITIES;BRFICT9A0011;;\n"
        "2026-10-15;RFIX11;RFIX;FORWARD;FIXED INCOME TRADABLE INSTRUMENT T1;BRRFIXCTF001;;\n"
    ).encode("latin-1")
    coleta_b3.importar_cadastro(tmp_path, antigo, HOJE)
    r = coleta_b3.importar_cadastro(tmp_path, BOLETIM, HOJE, NOME_NOVO)
    assert (r.novos, r.mudou) == (0, True)
    texto = (tmp_path / "b3_local" / "atual" / "instrumentos_b3.csv").read_text(encoding="utf-8")
    assert (
        "RFIX11,BRRFIXCTF001,FIXED INCOME TRADABLE INSTRUMENT T1,,RFIX,,2026-10-15,2026-10-16"
        in (texto)
    )


@pytest.mark.parametrize(
    ("conteudo", "nome", "erro"),
    [
        (BOLETIM, "cadastro.csv", "não traz a data"),
        (BOLETIM, "", "não traz a data"),
        (BOLETIM, "Cadastro de instrumentos-31-02-2026.csv", "data inválida no nome"),
        (BOLETIM, "Cadastro de instrumentos-20-10-2026.csv", "data futura"),
        (_boletim(*LINHAS_NOVAS, fim=""), NOME_NOVO, "falta o fim do arquivo"),
        (_boletim(*LINHAS_NOVAS, "CORT3;CORT"), NOME_NOVO, "última linha está cortada"),
        (_boletim("A;B", colunas="Instrumento financeiro;Ativo"), NOME_NOVO, "sem as colunas"),
        (
            _boletim("A;B;1", colunas="Instrumento financeiro;Ativo;Multiplicador do contrato"),
            "Cadastro de instrumentos-derivativos-16-10-2026.csv",
            "cadastro de derivativos",
        ),
        (_boletim(LINHAS_NOVAS[3]), NOME_NOVO, "sem ações nem fundos"),
    ],
)
def test_cadastro_novo_ruim_e_recusado(
    tmp_path: Path, conteudo: bytes, nome: str, erro: str
) -> None:
    with pytest.raises(ColetaB3Error, match=erro):
        coleta_b3.importar_cadastro(tmp_path, conteudo, HOJE, nome)
    assert not (tmp_path / "b3_local" / "atual").exists()


def test_ativo_que_sai_do_cadastro_continua_na_tabela(tmp_path: Path) -> None:
    coleta_b3.importar_cadastro(tmp_path, CADASTRO, HOJE)
    coleta_b3.importar_cadastro(tmp_path, _cadastro("2026-10-19", sem="MGLU3"), HOJE)
    texto = (tmp_path / "b3_local" / "atual" / "instrumentos_b3.csv").read_text(encoding="utf-8")
    linha = next(x for x in texto.splitlines() if x.startswith("MGLU3,"))
    assert linha.endswith(",2026-10-16,2026-10-16")  # a última data em que foi visto


def test_voltar_desfaz_o_cadastro_e_refazer_o_aplica_de_novo(tmp_path: Path) -> None:
    _coletar(tmp_path, BolsaFalsa())
    sem_cadastro = _sem_estado(tmp_path)
    coleta_b3.importar_cadastro(tmp_path, CADASTRO, date(2026, 10, 20))
    com_cadastro = _sem_estado(tmp_path)
    assert com_cadastro != sem_cadastro
    coleta_b3.voltar(tmp_path)
    assert _sem_estado(tmp_path) == sem_cadastro
    r = coleta_b3.refazer(tmp_path, date(2026, 10, 21))
    assert _sem_estado(tmp_path) == com_cadastro
    assert r.data == HOJE == coleta_b3.situacao(tmp_path).data  # a da coleta, não a do arquivo


def test_refazer_so_com_cadastro_nao_inventa_coleta(tmp_path: Path) -> None:
    coleta_b3.importar_cadastro(tmp_path, CADASTRO, HOJE)
    antes = _sem_estado(tmp_path)
    shutil.rmtree(tmp_path / "b3_local" / "atual")
    coleta_b3.refazer(tmp_path, HOJE)
    assert _sem_estado(tmp_path) == antes
    assert coleta_b3.situacao(tmp_path).data is None


def test_avisa_o_ativo_das_notas_fora_do_cadastro(tmp_path: Path) -> None:
    """Sem o cadastro, o evento (que vem por ISIN) não acha o ticker: o usuário precisa saber."""
    from coir.servicos.estado import Estado

    estado = Estado(tmp_path / "coir.db")
    estado.agora = lambda: datetime(2026, 10, 22, 9, 0)
    estado.preparar(estado.agora())
    _coletar(tmp_path, BolsaFalsa())
    _movimentar(tmp_path / "coir.db", ("NOVA3", date(2026, 10, 20)), ("VELH3", date(2019, 3, 15)),
                ("DIRR3", date(2026, 10, 20)), ("PETRK380", date(2026, 10, 20)))  # fmt: skip
    # nenhum cadastro: vale para todos, menos a opção
    assert coleta_b3.cadastro(tmp_path, estado.banco) == coleta_b3.Cadastro(
        None, ("DIRR3", "NOVA3", "VELH3"))  # fmt: skip
    r = estado.importar_cadastro_b3(CADASTRO)
    assert r.mudou
    # VELH3 já não era negociado na data do cadastro: não conta
    assert coleta_b3.cadastro(tmp_path, estado.banco) == coleta_b3.Cadastro(
        date(2026, 10, 16), ("NOVA3",))  # fmt: skip
    assert "1 ativo(s) fora do cadastro da B3" in (estado.situacao_b3() or "")


def test_coleta_sem_obter_usa_a_rede_do_momento(tmp_path: Path) -> None:
    """O padrão guardado na definição furava o bloqueio dos testes: a linha de comando consultava a
    B3 de verdade (22/12/2026)."""
    with pytest.raises(ColetaB3Error, match="consulta à bolsa nos testes"):
        coleta_b3.coletar(tmp_path, tmp_path / "coir.db", DIA)
    with pytest.raises(AssertionError, match="internet de verdade"):
        BAIXAR_DE_VERDADE("https://exemplo.invalid/", tentativas=1, pausa=0)


# ------------------------------------------------- fontes independentes, recusa (22/12/2026)
SEGUINTE = datetime(2026, 10, 27, 10, 0)


@pytest.mark.parametrize("codigo, pedidos", [(400, 1), (403, 1), (429, 1), (404, 3), (503, 3)])
def test_pedido_recusado_nao_e_repetido(
    codigo: int, pedidos: int, monkeypatch: pytest.MonkeyPatch
) -> None:
    feitos: list[object] = []

    def negar(pedido: object, **_k: object) -> bytes:
        feitos.append(pedido)
        raise urllib.error.HTTPError("https://b3", codigo, "x", Message(), None)

    monkeypatch.setattr(b3.urllib.request, "urlopen", negar)
    with pytest.raises(b3.ColetaError) as erro:
        BAIXAR_DE_VERDADE("https://sistemaswebb3-listados.b3.com.br/x", pausa=0)
    assert len(feitos) == pedidos
    assert isinstance(erro.value, b3.BolsaRecusouError) == (pedidos == 1)


def test_empresas_fora_nao_impedem_fundos_nem_cotacoes(tmp_path: Path) -> None:
    _coletar(tmp_path, BolsaFalsa())
    atual = tmp_path / "b3_local" / "atual"
    antes = _tabelas(atual)
    bolsa = BolsaFalsa()
    bolsa.sem_resposta = "CompanyCall"
    r = _coletar(tmp_path, bolsa, SEGUINTE, anos_nomes=[2019])
    assert list(r.fontes) == [coleta_b3.EMPRESAS] and r.anos_nomes == [2019]
    assert any("GetDetailFund" in u for u in bolsa.pedidos)
    depois = _tabelas(atual)
    for nome in ("eventos_b3.csv", "proventos_b3.csv", "proventos_historico_b3.csv",
                 "ativos_b3.csv"):  # fmt: skip
        assert depois[nome] == antes[nome], nome  # os dados anteriores
    assert b"VELH3" in depois["nomes_pregao_b3.csv"]
    # a data continua a da coleta completa, e a próxima abertura tenta de novo
    s = coleta_b3.situacao(tmp_path)
    assert s.data == DIA.date() and list(s.fontes) == [coleta_b3.EMPRESAS]
    assert coleta_b3.precisa_coletar(tmp_path, SEGUINTE.date())
    # refazer não toma a parcial por completa
    coleta_b3.refazer(tmp_path, SEGUINTE.date())
    assert coleta_b3.situacao(tmp_path).data == DIA.date()
    assert _coletar(tmp_path, BolsaFalsa(), SEGUINTE).fontes == {}
    s = coleta_b3.situacao(tmp_path)
    assert s.data == SEGUINTE.date() and not s.fontes


def test_fundos_fora_mantem_o_tipo_que_a_lista_deu(tmp_path: Path) -> None:
    _coletar(tmp_path, BolsaFalsa())
    coleta_b3.importar_cadastro(tmp_path, CADASTRO, DIA.date())
    _coletar(tmp_path, BolsaFalsa())
    tipos = tmp_path / "b3_local" / "atual" / "tipos_ativo_b3.csv"
    antes = tipos.read_text(encoding="utf-8")
    assert "B3: FUNDS" in antes
    bolsa = BolsaFalsa()
    bolsa.recusa = "GetListFunds"
    r = _coletar(tmp_path, bolsa, SEGUINTE, anos_nomes=[2019])
    assert list(r.fontes) == [coleta_b3.FUNDOS]
    assert bolsa.emissores_consultados() == {"DIRR", "ITSA"}
    fundos = {linha for linha in antes.splitlines() if linha.endswith("B3: FUNDS")}
    assert fundos <= set(tipos.read_text(encoding="utf-8").splitlines())


def test_tipo_de_fundo_ja_sabido_vence_o_nome_do_cadastro() -> None:
    fidc = {"ticker": "ABCD11", "tipo": "FIDC", "observacao": "B3: FUNDS"}
    novas = [{**fidc, "tipo": "FII"}, {"ticker": "PETR4", "tipo": "ACAO", "observacao": "x"}]
    assert _com_tipos_de_fundo(novas, [fidc]) == [fidc, novas[1]]


def test_fonte_que_recusou_so_e_procurada_no_dia_seguinte(tmp_path: Path) -> None:
    bolsa = BolsaFalsa()
    bolsa.recusa = "CompanyCall"
    r = _coletar(tmp_path, bolsa)
    assert "HTTP 403" in r.fontes[coleta_b3.EMPRESAS]
    assert sum("CompanyCall" in u for u in bolsa.pedidos) == 1
    mesmo_dia = BolsaFalsa()
    assert list(_coletar(tmp_path, mesmo_dia).fontes) == [coleta_b3.EMPRESAS]
    assert not any("CompanyCall" in u for u in mesmo_dia.pedidos)
    assert coleta_b3.situacao(tmp_path).data is None  # nunca houve uma completa
    assert _coletar(tmp_path, BolsaFalsa(), SEGUINTE).fontes == {}


def test_recusa_no_meio_para_a_fonte_e_guarda_o_que_veio(tmp_path: Path) -> None:
    bolsa = BolsaFalsa()
    bolsa.recusa = "GetListedCashDividends"
    r = _coletar(tmp_path, bolsa)
    assert bolsa.emissores_consultados() == {"DIRR"}  # parou no primeiro recusado
    assert list(r.fontes) == [coleta_b3.EMPRESAS]
    eventos = (tmp_path / "b3_local" / "atual" / "eventos_b3.csv").read_text(encoding="utf-8")
    assert "DIRR,BRDIRRACNOR0" in eventos


def test_resposta_ilegivel_de_um_emissor_nao_impede_os_outros(tmp_path: Path) -> None:
    class ComLixo(BolsaFalsa):
        def __call__(self, url: str) -> bytes:
            resposta = super().__call__(url)
            if "GetListedSupplementCompany" in url and _consulta(url)["issuingCompany"] == "DIRR":
                return b'[{"stockDividends": [{"label": "x"}]}]'
            return resposta

    r = _coletar(tmp_path, ComLixo())
    assert r.falhas == ["DIRR"] and not r.fontes
    assert "ITSA," in (tmp_path / "b3_local" / "atual" / "proventos_historico_b3.csv").read_text(
        encoding="utf-8")  # fmt: skip


def test_etf_de_renda_fixa_so_e_detalhado_com_nome_desconhecido(tmp_path: Path) -> None:
    def detalhes(anos: list[int], dia: datetime) -> set[str]:
        bolsa = BolsaFalsa()
        bolsa.fundos = [{"acronym": s, "fundName": s, "typeName": t, "cnpj": "0"}
                        for s, t in (("HGLG", "FII"), ("LFTB", "ETF-RF"))]  # fmt: skip
        _coletar(tmp_path, bolsa, dia, anos_nomes=anos)
        return {str(_consulta(u)["idCEM"]) for u in bolsa.pedidos if "GetDetailFund" in u}

    assert detalhes([], DIA) == {"HGLG"}  # o ETF não está nas notas: nada a perguntar dele
    assert detalhes([2019], SEGUINTE) == {"HGLG", "LFTB"}  # o nome dele não vem no COTAHIST


def test_cotacoes_fora_nao_impedem_o_resto(tmp_path: Path) -> None:
    bolsa = BolsaFalsa()
    bolsa.sem_resposta = "COTAHIST"
    r = _coletar(tmp_path, bolsa, anos_nomes=[2019])
    assert list(r.fontes) == ["cotações de 2019"] and not coleta_b3.serviu(r, [2019])
    assert coleta_b3.situacao(tmp_path).data == DIA.date()  # as listas vieram todas
