"""Antes e depois de importar notas: o que a pasta tem de novo, o titular que ainda não existe
(só entra com confirmação) e o desfazer, que volta ao backup feito logo antes da importação
(pedido do usuário de 16/12/2026: importou por engano uma pasta com notas de outro CPF)."""

import os
import shutil
import sqlite3
from collections.abc import Callable, Sequence
from datetime import datetime
from pathlib import Path

import pytest
from sqlalchemy import func, select
from typer.testing import CliRunner

from coir import referencias
from coir.cli import app
from coir.config import VAR_DADOS
from coir.db import repositorio as repo
from coir.db.modelos import ArquivoImportado, Conta, NotaCorretagem
from coir.db.sessao import conectar, fazer_backup
from coir.erros import BancoError, ImportacaoError
from coir.parsing.extrair import ResultadoExtracao
from coir.parsing.paginas import TESOURO_DIRETO
from coir.servicos import cadastros, lote, manutencao
from coir.servicos.b3 import conferir_planilhas, importar_planilhas
from coir.servicos.estado import Estado
from coir.servicos.importacao import RelatorioImportacao, por_arquivo
from tests.apoio import cpf_de_teste
from tests.unit.test_importador_b3 import movimentacao
from tools import notas_ficticias
from tools.banco_demo import FIXTURES, extrator

AGORA = datetime(2026, 12, 16, 10, 32, 5)
DEPOIS = datetime(2026, 12, 16, 11, 0, 0)
REFS = referencias.carregar()
MEU, OUTRO, TERCEIRO = (cpf_de_teste(b) for b in ("529982247", "111444777", "123456789"))
XP, RICO, BTG = "xp_2026_08_bovespa", "rico_2015_11_bovespa", "btg_2023_11_bmf"
Ler = Callable[[Path], ResultadoExtracao]


class Leitor:
    """O extrator das fixtures com um CPF por arquivo, contando as leituras."""

    def __init__(self, **cpfs: str) -> None:
        self.cpfs = cpfs
        self.lidos: list[str] = []

    def __call__(self, caminho: Path) -> ResultadoExtracao:
        self.lidos.append(caminho.name)
        return extrator(self.cpfs[caminho.stem])(caminho)


@pytest.fixture
def estado(tmp_path: Path) -> Estado:
    e = Estado(tmp_path / "dados" / "coir.db")
    e.agora = lambda: AGORA
    e.preparar(AGORA)
    return e


def _pasta(estado: Estado, *nomes: str) -> list[Path]:
    estado.pasta_notas.mkdir(exist_ok=True)
    return [Path(shutil.copy(FIXTURES / f"{n}.txt", estado.pasta_notas / f"{n}.pdf"))
            for n in nomes]  # fmt: skip


def _ler(
    estado: Estado, arquivos: Sequence[Path], leitor: Ler, reprocessar: bool = False
) -> lote.LoteLido:
    return lote.ler(estado.banco, arquivos, REFS, AGORA, extrator=leitor, reprocessar=reprocessar)


def _gravar(
    estado: Estado, lido: lote.LoteLido, recusados: Sequence[lote.TitularNovo] = ()
) -> RelatorioImportacao:
    return lote.importar(estado.banco, lido, REFS, AGORA, recusados)


def _conteudo(banco: Path) -> list[str]:
    """Tudo o que há no banco (esquema e linhas)."""
    con = sqlite3.connect(banco)
    try:
        return list(con.iterdump())
    finally:
        con.close()


def _quantas(banco: Path) -> dict[str, int]:
    with conectar(banco) as fabrica, fabrica() as s:
        return {m.__tablename__: s.scalar(select(func.count()).select_from(m)) or 0
                for m in (NotaCorretagem, ArquivoImportado, Conta)}  # fmt: skip


# -------------------------------------------------------------------------- o que a pasta tem
def test_conferir_a_pasta_separa_novos_importados_e_incompletos(estado: Estado) -> None:
    cadastros.adicionar_titular(estado.banco, MEU, "Eu")
    xp, rico, btg = _pasta(estado, XP, RICO, BTG)
    assert lote.conferir_pdfs(estado.banco, [xp, rico, btg]) == lote.Conferencia(3, 0)
    leitor = Leitor(**{XP: MEU, RICO: MEU})
    _gravar(estado, _ler(estado, [xp, rico], leitor))
    with conectar(estado.banco) as fabrica, fabrica.begin() as s:  # uma nota dele foi recusada
        s.scalars(select(ArquivoImportado).where(ArquivoImportado.nome == rico.name)).one(
            ).completo = False  # fmt: skip
    c = lote.conferir_pdfs(estado.banco, [xp, rico, btg])
    assert (c.novos, c.importados, c.incompletos, c.total, c.a_importar) == (1, 1, 1, 3, 2)


def test_conferir_sem_banco_e_com_arquivo_que_sumiu(tmp_path: Path) -> None:
    nota = tmp_path / "a.pdf"
    nota.write_bytes(b"x")
    assert lote.conferir_pdfs(tmp_path / "nao-existe.db", [nota]) == lote.Conferencia(1, 0)
    with pytest.raises(ImportacaoError, match=r"não foi possível ler sumiu\.pdf"):
        lote.conferir_pdfs(tmp_path / "nao-existe.db", [tmp_path / "sumiu.pdf"])


def test_conferir_planilhas_conta_a_parte_o_que_nao_e_da_b3(estado: Estado, tmp_path: Path) -> None:
    dono = cadastros.adicionar_titular(estado.banco, MEU, "Eu")
    planilha = movimentacao(tmp_path)
    estranha = tmp_path / "outra.xlsx"
    estranha.write_bytes(b"nao e planilha")
    antes = conferir_planilhas(estado.banco, [planilha, estranha])
    assert (antes.novos, antes.importados, antes.estranhos) == (1, 0, 1)
    importar_planilhas(estado.banco, [planilha, estranha], dono, AGORA)
    depois = conferir_planilhas(estado.banco, [planilha, estranha])
    assert (depois.novos, depois.importados, depois.estranhos) == (0, 1, 1)
    assert depois.a_importar == 0


def test_planilha_ja_importada_nao_gasta_backup(estado: Estado, tmp_path: Path) -> None:
    dono = cadastros.adicionar_titular(estado.banco, MEU, "Eu")
    planilha = movimentacao(tmp_path)
    primeira = importar_planilhas(estado.banco, [planilha], dono, AGORA)
    assert primeira.backup is not None and primeira.backup.is_file()
    assert importar_planilhas(estado.banco, [planilha], dono, DEPOIS).backup is None
    estranha = tmp_path / "outra.xlsx"
    estranha.write_bytes(b"nao e planilha")
    assert importar_planilhas(estado.banco, [planilha, estranha], dono, DEPOIS).backup is None
    with pytest.raises(ImportacaoError, match="não cadastrado"):
        importar_planilhas(estado.banco, [movimentacao(tmp_path, "nova.xlsx", [[]])], 99, DEPOIS)
    assert len(manutencao.backups(estado.banco)) == 1


# ------------------------------------------------------------------------------ titular novo
def test_ler_nao_grava_nada_e_diz_quem_seria_criado(estado: Estado) -> None:
    cadastros.adicionar_titular(estado.banco, MEU, "Eu")
    arquivos = _pasta(estado, XP, RICO)
    antes = _conteudo(estado.banco)
    lido = _ler(estado, arquivos, Leitor(**{XP: MEU, RICO: OUTRO}))
    [novo] = lido.novos
    assert lido.perguntar
    assert (novo.nome, novo.cpf, novo.arquivos, novo.notas) == (
        "FULANO DE TAL", cadastros.mascarar_cpf(OUTRO), 1, 1)  # fmt: skip
    assert OUTRO not in repr(lido) and OUTRO not in repr(novo)
    # desistir aqui não deixa nada: nem no banco, nem backup
    assert _conteudo(estado.banco) == antes
    assert manutencao.backups(estado.banco) == []


def test_criar_o_titular_importa_tudo_com_uma_leitura_so(estado: Estado) -> None:
    cadastros.adicionar_titular(estado.banco, MEU, "Eu")
    leitor = Leitor(**{XP: MEU, RICO: OUTRO})
    rel = _gravar(estado, _ler(estado, _pasta(estado, XP, RICO), leitor))
    assert leitor.lidos == [f"{XP}.pdf", f"{RICO}.pdf"]  # cada PDF lido uma vez
    assert (rel.notas_gravadas, rel.notas_fora) == (2, 0)
    assert rel.titulares_criados == ["id 2"] and len(estado.titulares()) == 2


def test_deixar_de_fora_grava_so_as_outras_e_pergunta_de_novo_depois(estado: Estado) -> None:
    cadastros.adicionar_titular(estado.banco, MEU, "Eu")
    arquivos = _pasta(estado, XP, RICO)
    leitor = Leitor(**{XP: MEU, RICO: OUTRO})
    lido = _ler(estado, arquivos, leitor)
    rel = _gravar(estado, lido, lido.novos)
    assert (rel.notas_gravadas, rel.notas_fora, rel.arquivos_fora) == (1, 1, [f"{RICO}.pdf"])
    assert [t.nome for t in estado.titulares()] == ["Eu"]
    assert _quantas(estado.banco) == {"nota_corretagem": 1, "arquivo_importado": 1, "conta": 1}
    assert {(x.arquivo, x.situacao) for x in por_arquivo(rel)} == {
        (f"{XP}.pdf", "gravado"), (f"{RICO}.pdf", "fora")}  # fmt: skip
    # a pasta continua com ele como novo, e a próxima importação pergunta outra vez
    assert lote.conferir_pdfs(estado.banco, arquivos) == lote.Conferencia(1, 1)
    assert [t.cpf for t in _ler(estado, arquivos, leitor).novos] == [cadastros.mascarar_cpf(OUTRO)]


def test_so_notas_de_fora_nao_grava_nem_gasta_backup(estado: Estado) -> None:
    cadastros.adicionar_titular(estado.banco, MEU, "Eu")
    antes = _conteudo(estado.banco)
    lido = _ler(estado, _pasta(estado, RICO), Leitor(**{RICO: OUTRO}))
    rel = _gravar(estado, lido, lido.novos)
    assert not rel.mudou and rel.backup is None and rel.notas_fora == 1
    assert _conteudo(estado.banco) == antes and manutencao.backups(estado.banco) == []


def _dois_titulares_num_pdf(caminho: Path) -> ResultadoExtracao:
    """Um PDF com a nota da XP (minha) e a da Rico (de outro CPF)."""
    res = ResultadoExtracao()
    for nome, cpf in ((XP, MEU), (RICO, OUTRO)):
        parte = extrator(cpf)(FIXTURES / f"{nome}.txt")
        notas = [n.model_copy(update={"arquivo": caminho.name}) for n in parte.notas]
        res.juntar(ResultadoExtracao(notas=notas, clientes=parte.clientes))
    return res


def test_pdf_com_notas_de_dois_titulares_grava_so_as_aceitas(estado: Estado) -> None:
    """O arquivo fica incompleto: aceitar depois traz a nota que faltou, sem duplicar a outra."""
    cadastros.adicionar_titular(estado.banco, MEU, "Eu")
    arquivos = _pasta(estado, XP)
    lido = _ler(estado, arquivos, _dois_titulares_num_pdf)
    rel = _gravar(estado, lido, lido.novos)
    assert (rel.notas_gravadas, rel.notas_fora, rel.arquivos_fora) == (1, 1, [])
    [linha] = por_arquivo(rel)
    assert linha.situacao == "aviso" and "fora da importação" in linha.detalhes[-1]
    assert lote.conferir_pdfs(estado.banco, arquivos).incompletos == 1
    assert len(estado.titulares()) == 1
    rel = _gravar(estado, _ler(estado, arquivos, _dois_titulares_num_pdf))
    assert (rel.notas_gravadas, rel.notas_ja_no_banco) == (1, 1)
    assert lote.conferir_pdfs(estado.banco, arquivos) == lote.Conferencia(0, 1)


def test_primeiro_uso_com_um_cpf_nao_pergunta_e_com_varios_pergunta(estado: Estado) -> None:
    arquivos = _pasta(estado, XP, RICO)
    um = _ler(estado, arquivos[:1], Leitor(**{XP: MEU}))
    assert um.primeiro_uso and len(um.novos) == 1 and not um.perguntar
    varios = _ler(estado, arquivos, Leitor(**{XP: MEU, RICO: OUTRO}))
    assert varios.perguntar and [t.notas for t in varios.novos] == [1, 1]
    rel = _gravar(estado, varios, varios.novos[1:])
    assert rel.notas_gravadas == 1 and len(estado.titulares()) == 1


def test_nao_pergunta_por_quem_nao_seria_criado(estado: Estado) -> None:
    """Conta que já é de outro titular e nota com ativo sem cadastro são recusadas na importação, e
    ninguém é criado por elas: a pergunta seria falsa."""
    cadastros.adicionar_titular(estado.banco, MEU, "Eu")
    [rico] = _pasta(estado, RICO)
    _gravar(estado, _ler(estado, [rico], Leitor(**{RICO: MEU})))
    rico.write_bytes(rico.read_bytes() + b"\n")  # outro arquivo, mesma conta, outro CPF
    assert _ler(estado, [rico], Leitor(**{RICO: OUTRO})).novos == []

    def sem_cadastro(caminho: Path) -> ResultadoExtracao:
        res = extrator(OUTRO)(caminho)
        res.notas = [n.model_copy(update={"negocios_bovespa": tuple(
            x.model_copy(update={"especificacao": "EMPRESA INEXISTENTE ON"})
            for x in n.negocios_bovespa)}) for n in res.notas]  # fmt: skip
        return res

    [xp] = _pasta(estado, XP)
    lido = _ler(estado, [xp], sem_cadastro)
    assert lido.novos == []
    assert len(_gravar(estado, lido).rejeitadas) == 1 and len(estado.titulares()) == 1


def test_nota_sem_cpf_da_mesma_conta_segue_a_do_titular_recusado(estado: Estado) -> None:
    """Sem isto, a nota sem CPF da conta recusada iria para o único titular do banco."""
    cadastros.adicionar_titular(estado.banco, MEU, "Eu")
    arquivos = _pasta(estado, RICO, XP)

    def ler(caminho: Path) -> ResultadoExtracao:
        res = extrator(OUTRO)(FIXTURES / f"{RICO}.txt")
        nota = res.notas[0].model_copy(update={"arquivo": caminho.name})
        if caminho.stem == XP:  # outra nota da mesma conta, sem CPF legível
            return ResultadoExtracao(notas=[nota.model_copy(update={"numero": "999"})])
        return ResultadoExtracao(notas=[nota], clientes=res.clientes)

    lido = _ler(estado, arquivos, ler)
    [novo] = lido.novos
    assert (novo.notas, novo.arquivos) == (2, 2)
    assert _gravar(estado, lido, [novo]).notas_gravadas == 0


def test_com_titular_explicito_ninguem_e_criado(estado: Estado) -> None:
    cadastros.adicionar_titular(estado.banco, MEU, "Eu")
    lido = lote.ler(estado.banco, _pasta(estado, RICO), REFS, AGORA, MEU, Leitor(**{RICO: OUTRO}))
    assert not lido.perguntar
    rel = _gravar(estado, lido)
    assert "--titular" in rel.rejeitadas[0].motivo and len(estado.titulares()) == 1


def test_arquivo_que_mudou_entre_a_leitura_e_a_resposta_cancela(estado: Estado) -> None:
    cadastros.adicionar_titular(estado.banco, MEU, "Eu")
    [xp] = _pasta(estado, XP)
    lido = _ler(estado, [xp], Leitor(**{XP: MEU}))
    antes = _conteudo(estado.banco)
    xp.write_bytes(xp.read_bytes() + b"\n")
    with pytest.raises(ImportacaoError, match="mudou depois de lido"):
        _gravar(estado, lido)
    assert _conteudo(estado.banco) == antes
    assert manutencao.backups(estado.banco) == []  # não gasta uma das 10 vagas


# ------------------------------------------------------------------------------ PDFs enviados
def _enviados(*nomes: str) -> list[tuple[str, bytes]]:
    return [(f"{n}.pdf", (FIXTURES / f"{n}.txt").read_bytes()) for n in nomes]


def test_enviados_so_vao_para_a_pasta_depois_da_resposta(estado: Estado) -> None:
    cadastros.adicionar_titular(estado.banco, MEU, "Eu")
    leitor = Leitor(**{XP: MEU, RICO: OUTRO})
    lido = lote.ler_enviados(estado.banco, _enviados(XP, RICO), estado.pasta_notas, REFS, AGORA,
                             leitor)  # fmt: skip
    assert not estado.pasta_notas.exists()  # desistir não deixa o PDF de outra pessoa na pasta
    assert [p.name for p in estado.dados.iterdir() if p.name.startswith("_lendo")] == []
    rel = _gravar(estado, lido, lido.novos)
    assert rel.notas_gravadas == 1 and len(leitor.lidos) == 2
    assert [p.name for p in estado.pasta_notas.iterdir()] == [f"{XP}.pdf"]


def test_pasta_que_mudou_antes_da_resposta_nao_recebe_nenhuma_copia(estado: Estado) -> None:
    cadastros.adicionar_titular(estado.banco, MEU, "Eu")
    lido = lote.ler_enviados(estado.banco, _enviados(RICO, XP), estado.pasta_notas, REFS, AGORA,
                             Leitor(**{XP: MEU, RICO: MEU}))  # fmt: skip
    estado.pasta_notas.mkdir()
    (estado.pasta_notas / f"{XP}.pdf").write_bytes(b"chegou depois")
    with pytest.raises(ImportacaoError, match="pasta das notas mudou"):
        _gravar(estado, lido)
    assert [p.name for p in estado.pasta_notas.iterdir()] == [f"{XP}.pdf"]


def test_copia_temporaria_esquecida_e_apagada_e_a_recente_fica(estado: Estado) -> None:
    cadastros.adicionar_titular(estado.banco, MEU, "Eu")
    velha, recente = estado.dados / "_lendo-velha", estado.dados / "_lendo-recente"
    for pasta in (velha, recente):
        pasta.mkdir()
        (pasta / "nota.pdf").write_bytes(b"x")
    os.utime(velha, (0, 0))
    os.utime(recente, (AGORA.timestamp(), AGORA.timestamp()))
    lote.ler_enviados(estado.banco, _enviados(XP), estado.pasta_notas, REFS, AGORA,
                      Leitor(**{XP: MEU}))  # fmt: skip
    assert not velha.exists() and recente.exists()


def test_enviado_com_nome_de_outro_arquivo_ganha_sufixo(estado: Estado) -> None:
    cadastros.adicionar_titular(estado.banco, MEU, "Eu")
    estado.pasta_notas.mkdir()
    (estado.pasta_notas / f"{XP}.pdf").write_bytes(b"outro conteudo")
    lido = lote.ler_enviados(estado.banco, _enviados(XP), estado.pasta_notas, REFS, AGORA,
                             lambda p: extrator(MEU)(p))  # fmt: skip
    rel = _gravar(estado, lido)
    assert rel.arquivos_lidos == [f"{XP}-2.pdf"] and rel.notas_gravadas == 1
    assert (estado.pasta_notas / f"{XP}.pdf").read_bytes() == b"outro conteudo"


# ---------------------------------------------------------------------------------- desfazer
def _importar(estado: Estado, leitor: Ler, *nomes: str) -> RelatorioImportacao:
    rel = _gravar(estado, _ler(estado, _pasta(estado, *nomes), leitor))
    eventos = estado.lancar_eventos_automaticos(todos=True)
    estado.importou(rel.backup, "notas", rel.o_que_entrou(len(eventos.ids)))
    return rel


def test_desfazer_volta_o_banco_exatamente_ao_de_antes(estado: Estado) -> None:
    """Titular novo, notas, contas, séries e eventos automáticos saem; os PDFs ficam."""
    cadastros.adicionar_titular(estado.banco, MEU, "Eu")
    antes = _conteudo(estado.banco)
    _importar(estado, Leitor(**{XP: MEU, RICO: OUTRO}), XP, RICO)
    feita = estado.importacao
    assert feita is not None and feita.texto.startswith("2 notas gravadas")
    assert "1 titular criado" in feita.texto
    assert manutencao.por_que_nao_desfaz(estado.banco, feita) is None
    estado.titular = 2
    estado.desfazer_importacao(feita)
    assert _conteudo(estado.banco) == antes
    assert estado.importacao is None and estado.titular == 1
    assert sorted(p.name for p in estado.pasta_notas.iterdir()) == [f"{RICO}.pdf", f"{XP}.pdf"]
    # o banco de antes de desfazer também ficou guardado
    assert len(manutencao.backups(estado.banco)) == 2


def test_desfazer_leva_junto_os_eventos_automaticos(estado: Estado) -> None:
    """Evento gravado pela própria importação, antes de ``importou``: não impede e sai junto."""
    cadastros.adicionar_titular(estado.banco, MEU, "Eu")
    antes = _conteudo(estado.banco)
    rel = _gravar(estado, _ler(estado, _pasta(estado, XP), Leitor(**{XP: MEU})))
    cadastros.renomear_titular(estado.banco, 1, "Gravado pela própria importação")
    estado.importou(rel.backup, "notas", rel.o_que_entrou(1))
    assert estado.importacao is not None
    assert estado.importacao.texto == "1 nota gravada e 1 evento automático"
    estado.desfazer_importacao(estado.importacao)
    assert _conteudo(estado.banco) == antes


def test_desfazer_usa_o_backup_da_importacao_e_nao_o_mais_recente(estado: Estado) -> None:
    cadastros.adicionar_titular(estado.banco, MEU, "Eu")
    antes = _conteudo(estado.banco)
    rel = _importar(estado, Leitor(**{XP: MEU}), XP)
    recente = fazer_backup(estado.banco, DEPOIS)  # "Fazer backup agora": não muda o banco
    assert recente is not None and manutencao.backups(estado.banco)[0].caminho == recente
    feita = estado.importacao
    assert feita is not None and feita.backup == rel.backup != recente
    estado.desfazer_importacao(feita)
    assert _conteudo(estado.banco) == antes


def test_gravacao_posterior_impede_o_desfazer(estado: Estado) -> None:
    cadastros.adicionar_titular(estado.banco, MEU, "Eu")
    _importar(estado, Leitor(**{XP: MEU}), XP)
    feita = estado.importacao
    assert feita is not None
    cadastros.renomear_titular(estado.banco, 1, "Mudou depois")
    motivo = manutencao.por_que_nao_desfaz(estado.banco, feita)
    assert motivo is not None and "16/12/2026 10:32:05" in motivo
    agora = _conteudo(estado.banco)
    with pytest.raises(BancoError, match="algo mais foi gravado"):
        estado.desfazer_importacao(feita)
    assert _conteudo(estado.banco) == agora


def test_backup_descartado_impede_o_desfazer(estado: Estado) -> None:
    cadastros.adicionar_titular(estado.banco, MEU, "Eu")
    _importar(estado, Leitor(**{XP: MEU}), XP)
    feita = estado.importacao
    assert feita is not None
    for _ in range(10):  # só os 10 mais recentes ficam
        fazer_backup(estado.banco, DEPOIS)
    assert "descartado" in str(manutencao.por_que_nao_desfaz(estado.banco, feita))
    with pytest.raises(BancoError, match="descartado"):
        estado.desfazer_importacao(feita)


def test_sem_nada_pendente_nao_ha_o_que_desfazer(estado: Estado) -> None:
    cadastros.adicionar_titular(estado.banco, MEU, "Eu")
    leitor = Leitor(**{XP: MEU})
    arquivos = _pasta(estado, XP)
    _gravar(estado, _ler(estado, arquivos, leitor))
    rel = _gravar(estado, _ler(estado, arquivos, leitor))
    assert rel.backup is None and rel.arquivos_ignorados == [f"{XP}.pdf"]
    assert leitor.lidos == [f"{XP}.pdf"]  # o já importado não é relido
    estado.importou(rel.backup, "notas", rel.o_que_entrou())
    assert estado.importacao is None


def test_trocar_a_pasta_de_dados_esquece_a_importacao(estado: Estado, tmp_path: Path) -> None:
    cadastros.adicionar_titular(estado.banco, MEU, "Eu")
    _importar(estado, Leitor(**{XP: MEU}), XP)
    assert estado.importacao is not None
    estado.trocar_dados(tmp_path / "outra", AGORA, salvar=lambda _: None)
    assert estado.importacao is None


# ---------------------------------------------------------------------------- linha de comando
runner = CliRunner()


@pytest.fixture
def dados(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> Path:
    """Pasta de dados com um titular e, na pasta das notas, o PDF fictício de outro CPF."""
    monkeypatch.setenv(VAR_DADOS, str(tmp_path))
    estado = Estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    cadastros.adicionar_titular(estado.banco, TERCEIRO, "Titular do Banco")
    estado.pasta_notas.mkdir()
    nome, texto = notas_ficticias.textos(notas_ficticias.carregar())[0]
    notas_ficticias.pdf(texto, estado.pasta_notas / f"{nome}.pdf")
    return tmp_path


def _titulares(dados: Path) -> list[str]:
    with conectar(dados / "coir.db") as fabrica, fabrica() as s:
        return [t.cpf for t in repo.titulares(s)]


def test_cli_em_script_recusa_o_titular_novo_sem_travar(dados: Path) -> None:
    r = runner.invoke(app, ["importar"])  # a entrada não é um terminal
    assert r.exit_code == 1, r.output
    assert "Titular não cadastrado" in r.output and "--titular-novo criar" in r.output
    assert cpf_de_teste() not in r.output
    assert _titulares(dados) == [TERCEIRO] and _quantas(dados / "coir.db")["nota_corretagem"] == 0
    r = runner.invoke(app, ["importar", "--titular-novo", "recusar"])  # foi pedido: não é erro
    assert r.exit_code == 0, r.output


def test_cli_cria_o_titular_quando_pedido(dados: Path) -> None:
    r = runner.invoke(app, ["importar", "--titular-novo", "criar"])
    assert r.exit_code == 0, r.output
    assert "Titular criado" in r.output and sorted(_titulares(dados)) == sorted(
        [TERCEIRO, cpf_de_teste()])  # fmt: skip


@pytest.mark.parametrize(("resposta", "quantos"), [("s", 2), ("sim", 2), ("n", 1), ("", 1)])
def test_cli_pergunta(dados: Path, resposta: str, quantos: int) -> None:
    r = runner.invoke(app, ["importar", "--titular-novo", "perguntar"], input=f"{resposta}\n")
    assert r.exit_code == 0, r.output
    assert len(_titulares(dados)) == quantos


def test_cli_banco_sem_titular_cria_sem_perguntar(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setenv(VAR_DADOS, str(tmp_path))
    (tmp_path / "_notas-corretagens").mkdir()
    nome, texto = notas_ficticias.textos(notas_ficticias.carregar())[0]
    notas_ficticias.pdf(texto, tmp_path / "_notas-corretagens" / f"{nome}.pdf")
    r = runner.invoke(app, ["importar"])
    assert r.exit_code == 0, r.output
    assert _titulares(tmp_path) == [cpf_de_teste()]


def test_pdf_so_de_tesouro_direto_nao_se_aplica() -> None:
    """Arquivo só com nota de Tesouro Direto: "não se aplica", e não "gravado com aviso"."""
    rel = RelatorioImportacao(arquivos_lidos=["td.pdf", "misto.pdf"],
                              avisos=[f"td.pdf p. 1: {TESOURO_DIRETO}",
                                      f"misto.pdf p. 2: {TESOURO_DIRETO}"])  # fmt: skip
    rel.gravadas_por_arquivo["misto.pdf"] = 1
    assert {(x.arquivo, x.situacao) for x in por_arquivo(rel)} == {
        ("td.pdf", "nao_se_aplica"), ("misto.pdf", "aviso")}  # fmt: skip


def _copia(original: Path) -> Path:
    """O mesmo PDF baixado duas vezes: "nota.pdf" e "nota (1).pdf"."""
    return Path(shutil.copy(original, original.with_name(f"{original.stem} (1).pdf")))


@pytest.mark.parametrize("motivo", ["sem cadastro", "titular recusado"])
def test_copia_identica_com_nota_de_fora_e_relida_na_proxima(estado: Estado, motivo: str) -> None:
    """Varredura de 26/12/2026: as duas cópias têm um registro só, e a nota recusada ficava com o
    nome de uma. A outra marcava o arquivo como completo: ele nunca mais era lido, e a nota sumia
    sem aviso nas importações seguintes."""
    cadastros.adicionar_titular(estado.banco, MEU, "Eu")
    [xp] = _pasta(estado, XP)
    arquivos = sorted([xp, _copia(xp)])
    base = Leitor(**{XP: MEU if motivo == "sem cadastro" else OUTRO})
    sem_cadastro = [motivo == "sem cadastro"]

    def ler(caminho: Path) -> ResultadoExtracao:
        res = base(xp)
        for i, n in enumerate(res.notas):
            negocios = n.negocios_bovespa
            if sem_cadastro[0]:
                negocios = tuple(x.model_copy(update={"especificacao": "EMPRESA QUE NAO EXISTE ON"})
                                 for x in negocios)  # fmt: skip
            res.notas[i] = n.model_copy(update={"arquivo": caminho.name,
                                                "negocios_bovespa": negocios})  # fmt: skip
        return res

    lido = _ler(estado, arquivos, ler)
    rel = _gravar(estado, lido, lido.novos)
    assert rel.notas_gravadas == 0
    c = lote.conferir_pdfs(estado.banco, arquivos)
    assert c.importados == 0
    sem_cadastro[0] = False  # a tabela ganhou o ativo, ou o titular foi aceito
    assert _gravar(estado, _ler(estado, arquivos, ler)).notas_gravadas == 1
    assert lote.conferir_pdfs(estado.banco, arquivos).importados == 2


def test_aviso_vai_so_para_o_arquivo_de_que_fala() -> None:
    """ "1.pdf" também está dentro de "nota 1.pdf" e de "11.pdf"."""
    rel = RelatorioImportacao(arquivos_lidos=["1.pdf", "11.pdf", "nota 1.pdf"])
    rel.avisos.append("nota 57 de 11.pdf: confira o total")
    rel.avisos.append("nota 58 de nota 1.pdf: confira o total")
    assert {r.arquivo: len(r.detalhes) for r in por_arquivo(rel)} == {
        "1.pdf": 0, "11.pdf": 1, "nota 1.pdf": 1}  # fmt: skip
