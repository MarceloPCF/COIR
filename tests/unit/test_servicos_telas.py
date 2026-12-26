"""F6: serviços das telas de importação, notas e operações (banco temporário, notas anonimizadas
das fixtures no lugar dos PDFs)."""

import re
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from decimal import Decimal
from pathlib import Path

import pytest
from reportlab.pdfgen.canvas import Canvas

from coir import referencias
from coir.config import VAR_CONFIG, VAR_DADOS, arquivo_config, dados_dir, salvar_dados_dir
from coir.erros import ConfiguracaoError, ExtracaoError, ImportacaoError
from coir.parsing.texto_pdf import paginas
from coir.servicos import cadastros, notas, operacoes
from coir.servicos.estado import Estado
from coir.servicos.importacao import copiar_para_pasta, importar_lista, por_arquivo
from tests.apoio import cpf_de_teste
from tools.banco_demo import criar, extrator

AGORA = datetime(2026, 10, 16, 12, 0, 0)
FIXTURES = Path(__file__).parents[1] / "fixtures" / "notas"


@pytest.fixture(scope="module")
def demo(tmp_path_factory: pytest.TempPathFactory) -> Path:
    return criar(tmp_path_factory.mktemp("demo"))


# ------------------------------------------------------------------------------ configuração
def test_pasta_escolhida_na_interface_vale_sem_a_variavel(tmp_path: Path) -> None:
    ambiente = {VAR_CONFIG: str(tmp_path / "config.json")}
    salvar_dados_dir(tmp_path / "dados", ambiente)
    assert dados_dir(ambiente=ambiente) == tmp_path / "dados"
    # a variável de ambiente continua mandando
    assert dados_dir(ambiente={**ambiente, VAR_DADOS: str(tmp_path / "x")}) == tmp_path / "x"


def test_configuracao_fica_no_appdata() -> None:
    assert arquivo_config({"APPDATA": "C:/u"}) == Path("C:/u") / "COIR" / "config.json"
    assert arquivo_config({}) is None


def test_configuracao_ilegivel_falha_alto(tmp_path: Path) -> None:
    arquivo = tmp_path / "config.json"
    arquivo.write_text("{quebrado", encoding="utf-8")
    with pytest.raises(ConfiguracaoError, match="ilegível"):
        dados_dir(ambiente={VAR_CONFIG: str(arquivo)})


def test_trocar_pasta_de_dados_grava_e_zera_a_escolha(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setenv(VAR_CONFIG, str(tmp_path / "config.json"))  # sem a pasta de notas escolhida
    gravadas: list[Path] = []
    estado = Estado(tmp_path / "a" / "coir.db")
    estado.titular, estado.ano = 1, 2026
    estado.trocar_dados(tmp_path / "b", AGORA, salvar=gravadas.append)
    assert estado.banco == tmp_path / "b" / "coir.db" and estado.existe  # banco criado antes
    assert gravadas == [tmp_path / "b"] and estado.titular is None
    assert estado.pasta_notas == tmp_path / "b" / "_notas-corretagens"


def test_pasta_de_dados_nunca_dentro_de_um_repositorio(tmp_path: Path) -> None:
    from coir.config import RAIZ_REPOSITORIO

    gravadas: list[Path] = []
    estado = Estado(tmp_path / "coir.db")
    with pytest.raises(ConfiguracaoError, match="repositório"):
        estado.trocar_dados(RAIZ_REPOSITORIO / "dados", AGORA, salvar=gravadas.append)
    assert gravadas == [] and estado.banco == tmp_path / "coir.db"


def test_pasta_que_falha_nao_fica_gravada(tmp_path: Path) -> None:
    gravadas: list[Path] = []
    estado = Estado(tmp_path / "coir.db")
    arquivo = tmp_path / "nao-e-pasta"
    arquivo.write_text("x", encoding="utf-8")
    with pytest.raises(OSError):
        estado.trocar_dados(arquivo, AGORA, salvar=gravadas.append)
    assert gravadas == []


# --------------------------------------------------------------------------------- cadastros
def test_cadastrar_titular_confere_o_cpf(tmp_path: Path) -> None:
    estado = Estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    with pytest.raises(ImportacaoError, match="CPF inválido"):
        cadastros.adicionar_titular(estado.banco, "111.111.111-11", "Fulano")
    with pytest.raises(ImportacaoError, match="nome"):
        cadastros.adicionar_titular(estado.banco, cpf_de_teste(), "  ")
    cpf = cpf_de_teste()
    id_ = cadastros.adicionar_titular(
        estado.banco, f"{cpf[:3]}.{cpf[3:6]}.{cpf[6:9]}-{cpf[9:]}", " Fulano "
    )
    assert [(t.id, t.nome) for t in estado.titulares()] == [(id_, "Fulano")]
    assert estado.pronto


# ------------------------------------------------------------------------- cópia e importação
def test_copiar_para_pasta_nao_duplica_nem_sobrescreve(tmp_path: Path) -> None:
    pasta = tmp_path / "_notas-corretagens"
    a = copiar_para_pasta([("nota.pdf", b"um")], pasta)
    b = copiar_para_pasta([("nota.pdf", b"um"), ("nota.pdf", b"dois")], pasta)
    assert a == [pasta / "nota.pdf"]
    assert b == [pasta / "nota.pdf", pasta / "nota-2.pdf"]
    assert (pasta / "nota.pdf").read_bytes() == b"um"
    assert (pasta / "nota-2.pdf").read_bytes() == b"dois"


@pytest.mark.parametrize("nome", ["nota.txt", "..\\..\\fora.pdf", "../fora.pdf"])
def test_copiar_para_pasta_nunca_sai_da_pasta(tmp_path: Path, nome: str) -> None:
    pasta = tmp_path / "notas"
    if nome.endswith(".txt"):
        with pytest.raises(ImportacaoError, match="não é PDF"):
            copiar_para_pasta([(nome, b"x")], pasta)
        return
    [destino] = copiar_para_pasta([(nome, b"x")], pasta)
    assert destino.parent == pasta


def test_importar_lista_informa_progresso_e_resultado_por_arquivo(tmp_path: Path) -> None:
    banco = tmp_path / "coir.db"
    estado = Estado(banco)
    estado.preparar(AGORA)
    cpf = cpf_de_teste()
    cadastros.adicionar_titular(banco, cpf, "Titular")
    origens = [FIXTURES / "xp_2026_08_bovespa.txt", FIXTURES / "rico_2015_11_bovespa.txt"]
    copias = copiar_para_pasta(
        [(o.stem + ".pdf", o.read_bytes()) for o in origens], estado.pasta_notas
    )
    passos: list[tuple[int, int, str]] = []
    rel = importar_lista(
        banco,
        copias,
        referencias.carregar(),
        AGORA,
        None,
        extrator(cpf),
        lambda *p: passos.append(p),
    )
    assert passos[0] == (0, 2, "xp_2026_08_bovespa.pdf") and passos[-1] == (2, 2, "")
    linhas = por_arquivo(rel)
    assert [(x.arquivo, x.situacao) for x in linhas] == [
        ("xp_2026_08_bovespa.pdf", "gravado"),
        ("rico_2015_11_bovespa.pdf", "gravado"),
    ]
    assert all(x.notas >= 1 for x in linhas)
    # de novo: arquivos completos são ignorados
    rel2 = importar_lista(banco, copias, referencias.carregar(), AGORA, None, extrator(cpf))
    assert {x.situacao for x in por_arquivo(rel2)} == {"repetido"}


def test_rejeicao_conhecida_e_marcada(tmp_path: Path) -> None:
    from coir.parsing.extrair import Rejeitada
    from coir.servicos.importacao import RelatorioImportacao

    data = datetime(2026, 8, 3).date()
    rel = RelatorioImportacao(
        arquivos_lidos=["a.pdf"],
        rejeitadas=[Rejeitada("a.pdf", (2,), "nota 9: líquido", "9", data)],
    )
    [linha] = por_arquivo(rel, frozenset({("9", data)}))
    assert linha.situacao == "rejeitado" and linha.conhecida
    assert linha.detalhes == ("pág. 2: nota 9: líquido",)


# ------------------------------------------------------------------------- notas e operações
def test_lista_e_detalhe_da_nota_conciliada(demo: Path) -> None:
    lista = notas.listar(demo, 1, 2026)
    assert lista and all(n.data.year == 2026 for n in lista)
    assert lista == sorted(lista, key=lambda n: (n.data, n.id), reverse=True)
    d = notas.detalhe(demo, demo.parent, lista[0].id)
    assert d.conciliada and d.motivo == ""
    assert all(c.confere for c in d.conferencias)
    assert d.pdf is None  # as fixtures são texto: não há PDF na pasta das notas
    assert d.operacoes and d.resumo.numero == lista[0].numero


def test_detalhe_acha_o_pdf_na_pasta_das_notas(demo: Path, tmp_path: Path) -> None:
    nota = notas.listar(demo, 1, None)[0]
    (tmp_path / notas.PASTA_NOTAS).mkdir()
    (tmp_path / notas.PASTA_NOTAS / nota.arquivo).write_bytes(b"%PDF")
    pasta = tmp_path / notas.PASTA_NOTAS
    assert notas.detalhe(demo, pasta, nota.id).pdf == pasta / nota.arquivo


def test_pagina_do_pdf_em_png(tmp_path: Path) -> None:
    pdf = tmp_path / "nota.pdf"
    tela = Canvas(str(pdf))
    tela.drawString(72, 720, "NOTA DE CORRETAGEM")
    tela.showPage()
    tela.drawString(72, 720, "pagina 2")
    tela.save()
    png = notas.pagina_png(pdf, 2, largura=300)
    assert png.startswith(b"\x89PNG")
    with pytest.raises(ExtracaoError, match="página 3"):
        notas.pagina_png(pdf, 3)


def test_paginas_desenhadas_e_lidas_em_varias_threads(tmp_path: Path) -> None:
    """O PDFium não é thread-safe; sem a trava global isto derruba o processo (heap corrompido)."""
    pdf = tmp_path / "nota.pdf"
    tela = Canvas(str(pdf))
    for i in range(1, 4):
        tela.drawString(72, 720, f"pagina {i}")
        tela.showPage()
    tela.save()
    esperado = {p: notas.pagina_png(pdf, p, largura=400) for p in range(1, 4)}
    tarefas = [1 + i % 3 for i in range(60)]
    with ThreadPoolExecutor(max_workers=8) as grupo:
        pngs = list(grupo.map(lambda p: notas.pagina_png(pdf, p, largura=400), tarefas))
        textos = list(grupo.map(lambda _: paginas(pdf), range(20)))
    assert pngs == [esperado[p] for p in tarefas]
    assert all(t == textos[0] for t in textos) and "pagina 3" in textos[0][2]


def test_livro_rateia_os_custos_como_o_motor(demo: Path) -> None:
    linhas = operacoes.livro(demo, 1, 2026)
    assert linhas
    for nota in notas.listar(demo, 1, 2026):
        if nota.segmento != "bovespa":
            continue
        custos = [o.custos for o in linhas if o.nota == nota.numero and o.data == nota.data]
        assert sum((c or Decimal(0) for c in custos), Decimal(0)) == nota.custos


def test_estado_guarda_notas_e_livro_ate_o_banco_mudar(demo: Path) -> None:
    estado = Estado(demo)
    estado.titular, estado.ano = 1, 2026
    assert estado.lista_notas() is estado.lista_notas()
    assert estado.livro() is estado.livro()


def test_entradas_do_motor_reaproveitadas_ate_o_banco_mudar(tmp_path: Path) -> None:
    """As telas recalculam pelo motor a partir das mesmas entradas (notas e eventos já lidos do
    banco); gravada uma mudança (a tela chama ``invalidar``), as entradas são lidas de novo."""
    from datetime import date

    from sqlalchemy import select

    from coir.db import repositorio as repo
    from coir.db.modelos import NotaCorretagem
    from coir.db.sessao import conectar
    from coir.domain.fiscal import Visao

    banco = criar(tmp_path / "demo")
    estado = Estado(banco)
    ate = date(2026, 10, 16)
    primeira = estado.entradas()
    estado.carteira(ate, Visao.TITULAR)
    estado.termos(ate)
    estado.apuracao(ate)
    assert estado.entradas() is primeira
    with conectar(banco) as fabrica, fabrica.begin() as s:
        nota = s.scalars(select(NotaCorretagem).order_by(NotaCorretagem.id)).first()
        assert nota is not None
        repo.remover_nota(s, nota, "teste", "conteúdo", AGORA)
    estado.invalidar()
    assert len(estado.entradas()[0]) == len(primeira[0]) - 1


def test_gravacao_que_nao_mexe_nas_notas_aproveita_a_leitura(tmp_path: Path) -> None:
    """Pagar um DARF ou mudar um nome não relê nem recalcula o livro inteiro; lançar um evento
    relê só os eventos; tabelas novas refazem tudo."""
    from datetime import date

    from sqlalchemy import select

    from coir.db.modelos import Conta, EventoCorporativo, Operacao, Titular
    from coir.db.sessao import conectar

    banco = criar(tmp_path / "demo")
    estado = Estado(banco)
    primeira = estado.entradas()

    def gravar(modelo: type, **campos: object) -> None:
        with conectar(banco) as fabrica, fabrica.begin() as s:
            linha = s.scalars(select(modelo)).first()
            assert linha is not None
            for campo, valor in campos.items():
                setattr(linha, campo, valor)
        estado.invalidar()

    gravar(Titular, nome="Outro Nome")
    assert estado.entradas() is primeira
    with conectar(banco) as fabrica, fabrica.begin() as s:
        op = s.scalars(select(Operacao)).first()
        conta = s.scalars(select(Conta)).first()
        assert op is not None and conta is not None
        s.add(EventoCorporativo(
            chave="x", data=date(2024, 5, 2), conta_id=conta.id, ativo_id=op.ativo_id,
            tipo="BONIFICACAO", cv="C", quantidade=Decimal(1), valor=Decimal(1), observacao="",
            origem="manual"))  # fmt: skip
    estado.invalidar()
    segunda = estado.entradas()
    assert segunda is not primeira and segunda[0] is primeira[0]
    assert date(2024, 5, 2) in {e.data for e in segunda[1]}
    gravar(Operacao, quantidade=Decimal(7777))
    terceira = estado.entradas()
    assert 7777 in {o.quantidade for n in terceira[0] for o in n.operacoes}
    estado.recarregar_referencias()
    estado.refs, estado.fiscais = estado.refs.model_copy(), estado.fiscais.model_copy()
    assert estado.entradas() is not terceira


def test_calculo_em_andamento_ao_invalidar_nao_fica_guardado(tmp_path: Path) -> None:
    """Uma tela calculava (numa thread) quando outra gravou e chamou ``invalidar``: o resultado
    que terminou depois, feito com o banco ou as tabelas de antes, não pode ficar guardado. Com
    a marca do banco igual (gravação sem mudar tamanho e data, ou tabelas trocadas sem gravar no
    banco), ele servia todas as telas até a próxima gravação."""
    from threading import Event

    estado = Estado(tmp_path / "coir.db")
    estado._marca = lambda: (1,)  # type: ignore[method-assign]
    comecou, liberar = Event(), Event()
    valores = iter(["antigo", "novo"])

    def calcular() -> str:
        valor = next(valores)
        if valor == "antigo":
            comecou.set()
            liberar.wait(10)
        return valor

    with ThreadPoolExecutor(1) as executor:
        em_andamento = executor.submit(estado._guardado, ("x",), calcular)
        assert comecou.wait(10)
        estado.invalidar()
        liberar.set()
        assert em_andamento.result() == "antigo"  # quem pediu antes recebe o que pediu
    assert estado._guardado(("x",), calcular) == "novo"


def test_nota_de_origem_de_cada_movimento() -> None:
    from coir.servicos.carteira import nota_de

    mapa = {12: 3, 7: 2}
    assert nota_de("op:12,13", mapa) == 3
    assert nota_de("termo:7", mapa) == 2
    assert nota_de("nota:4", mapa) == 4
    assert nota_de("evento:9", mapa) is None
    assert nota_de("vencimento", mapa) is None


def test_posicoes_e_trilha_do_titular(demo: Path) -> None:
    from datetime import date

    from coir.domain.fiscal import Visao
    from coir.servicos.carteira import posicoes, trilha

    estado = Estado(demo)
    ate = date(2026, 10, 16)
    carteira, contas = estado.carteira(ate, Visao.TITULAR)
    linhas = posicoes(carteira, contas, 1)
    assert linhas and all(p.quantidade != 0 and p.corretora == "" for p in linhas)
    passos = trilha(estado.movimentos(ate, Visao.TITULAR), 1, linhas[0], ate)
    assert passos and passos[-1].quantidade_apos == linhas[0].quantidade
    assert passos[-1].custo_apos == linhas[0].custo


# ------------------------------------------------------- registro, preferências e backups
def test_registro_de_atividades_nunca_grava_cpf(tmp_path: Path) -> None:
    import logging

    from coir.config import configurar_registro, ler_registro

    arquivo = configurar_registro(tmp_path)
    try:
        cpf = cpf_de_teste()
        formatado = f"{cpf[:3]}.{cpf[3:6]}.{cpf[6:9]}-{cpf[9:]}"
        logging.getLogger("coir.teste").info("nota do CPF %s importada", formatado)
        logging.getLogger("coir.teste").info("outro %s no texto", cpf)
        pontos = f"{cpf[:3]}.{cpf[3:6]}.{cpf[6:9]}.{cpf[9:]}"  # formato das notas antigas
        try:
            raise ValueError(f"falhou com {pontos} [parameters: ('{formatado}', 'Fulano')]")
        except ValueError:
            logging.getLogger("coir.teste").exception("erro no traceback")
        for h in logging.getLogger().handlers:
            h.flush()
        linhas = ler_registro(tmp_path)
        assert arquivo == tmp_path / "logs" / "coir.log"
        assert any("nota do CPF *** importada" in x for x in linhas)
        texto = "\n".join(linhas)
        # sem o carimbo de hora (",247" nos milissegundos) e os números de linha do traceback,
        # que podem repetir por acaso um pedaço do CPF
        sem_numeros = re.sub(r"line \d+", "line N", re.sub(r"(?m)^\S+ \S+,\d{3} ", "", texto))
        assert cpf[6:9] not in sem_numeros and "Fulano" not in texto
        assert "[parameters: ***]" in texto and "erro no traceback" in texto
    finally:
        raiz = logging.getLogger()
        for h in [h for h in raiz.handlers if getattr(h, "baseFilename", "") == str(arquivo)]:
            raiz.removeHandler(h)
            h.close()


def test_registro_legivel_para_a_tela(tmp_path: Path) -> None:
    """O arquivo cru (com tracebacks) vira entradas com tipo, área e mensagem em português, a mais
    recente primeiro; o erro de uma tela aponta a tela e a última linha do traceback."""
    from coir.servicos.manutencao import registro

    (tmp_path / "logs").mkdir()
    (tmp_path / "logs" / "coir.log").write_text(
        "2026-10-21 14:30:47,100 INFO coir.servicos.importacao: importação: 3 notas gravadas\n"
        "2026-10-21 15:22:15,998 ERROR nicegui: <TipoProvento.ATUALIZACAO: 'ATUALIZACAO'>\n"
        "Traceback (most recent call last):\n"
        '  File "E:\\COIR\\coir\\ui\\telas\\proventos.py", line 79, in carregar\n'
        "KeyError: <TipoProvento.ATUALIZACAO: 'ATUALIZACAO'>\n"
        "2026-10-21 15:30:00,000 WARNING coir.db.sessao: backup lento\n",
        encoding="utf-8",
    )
    aviso, erro, info = registro(tmp_path)
    assert (info.tipo, info.area, info.detalhe) == ("Informação", "Importação de notas", "")
    assert (erro.tipo, erro.area) == ("Erro", "Tela Proventos")
    assert erro.mensagem == "Erro inesperado: KeyError: <TipoProvento.ATUALIZACAO: 'ATUALIZACAO'>"
    assert "proventos.py" in erro.detalhe
    assert (aviso.tipo, aviso.area, aviso.problema) == ("Aviso", "Banco e backups", True)
    assert not info.problema
    assert registro(tmp_path / "vazia") == []


def test_preferencia_de_tema_fica_na_configuracao(tmp_path: Path) -> None:
    from coir.config import ler_preferencia, salvar_preferencia

    ambiente = {VAR_CONFIG: str(tmp_path / "config.json")}
    assert ler_preferencia("tema", ambiente) is None
    salvar_preferencia("tema", "escuro", ambiente)
    salvar_dados_dir(tmp_path / "dados", ambiente)  # não apaga a preferência
    assert ler_preferencia("tema", ambiente) == "escuro"


def test_backup_restaurar_volta_o_banco_e_guarda_o_atual(tmp_path: Path) -> None:
    from coir.erros import BancoError
    from coir.servicos import manutencao

    estado = Estado(tmp_path / "coir.db")
    with pytest.raises(BancoError, match="ainda não há banco"):
        manutencao.fazer_agora(estado.banco, AGORA)
    estado.preparar(AGORA)
    cadastros.adicionar_titular(estado.banco, cpf_de_teste(), "Antes")
    copia = manutencao.fazer_agora(estado.banco, AGORA)
    cadastros.renomear_titular(estado.banco, 1, "Depois")
    depois = datetime(2026, 10, 16, 13, 0, 0)
    atual = manutencao.restaurar(estado.banco, copia, depois)
    assert [t.nome for t in cadastros.titulares(estado.banco)] == ["Antes"]
    assert atual is not None and [b.feito_em for b in manutencao.backups(estado.banco)] == [
        depois, AGORA]  # fmt: skip
    with pytest.raises(BancoError, match="desconhecido"):
        manutencao.restaurar(estado.banco, tmp_path / "outro.db", depois)


def test_cadastros_mostra_contas_e_tickers(demo: Path) -> None:
    [titular] = cadastros.titulares(demo)
    assert titular.cpf == "***.***.247-**" and "XP 0" in titular.contas
    contas = cadastros.contas(demo)
    assert sum(c.notas for c in contas) == len(notas.listar(demo, None, None))
    assert any(t.ticker == "CSMG3" for t in cadastros.tickers(demo))


def test_restaurar_backup_de_esquema_antigo_guarda_o_banco_atual(tmp_path: Path) -> None:
    """Revisão B1: restaurar um backup da revisão 0002 não pode apagar a cópia do banco atual
    (antes, a migração do restaurado sobrescrevia o backup feito no mesmo segundo)."""
    import sqlite3

    from alembic import command

    from coir.db.sessao import _config_alembic, criar_engine  # pyright: ignore[reportPrivateUsage]
    from coir.servicos import manutencao

    estado = Estado(tmp_path / "coir.db")
    estado.preparar(AGORA)
    cadastros.adicionar_titular(estado.banco, cpf_de_teste(), "Antigo")
    engine = criar_engine(estado.banco)
    with engine.begin() as c:
        config = _config_alembic()
        config.attributes["connection"] = c
        command.downgrade(config, "0002")
    engine.dispose()
    antigo = manutencao.fazer_agora(estado.banco, AGORA)  # backup na revisão 0002
    estado.preparar(AGORA)  # volta à última revisão (faz outro backup no mesmo segundo)
    cadastros.renomear_titular(estado.banco, 1, "Atual")
    atual = manutencao.restaurar(estado.banco, antigo, AGORA)  # o mesmo segundo de novo
    assert atual is not None and atual != antigo
    assert [t.nome for t in cadastros.titulares(estado.banco)] == ["Antigo"]
    copia = sqlite3.connect(atual)
    try:
        assert copia.execute("select nome from titular").fetchall() == [("Atual",)]
    finally:
        copia.close()
    assert len({b.caminho for b in manutencao.backups(estado.banco)}) == 3


def test_nota_inexistente_e_erro_de_dominio(demo: Path) -> None:
    from coir.erros import BancoError

    with pytest.raises(BancoError, match="não existe"):
        notas.detalhe(demo, demo.parent, 99999)


def test_divergencias_conhecidas_lidas_do_csv(tmp_path: Path) -> None:
    from datetime import date

    from coir.servicos.importacao import divergencias_conhecidas

    assert divergencias_conhecidas(tmp_path) == frozenset()
    (tmp_path / "gabarito").mkdir()
    (tmp_path / "gabarito" / "divergencias-conhecidas.csv").write_text(
        "nota,data,papel,motivo\n9,2026-08-03,,teste\n", encoding="utf-8"
    )
    assert divergencias_conhecidas(tmp_path) == frozenset({("9", date(2026, 8, 3))})


def test_ativo_que_parou_de_negociar_avisa_e_diz_o_que_houve(tmp_path: Path) -> None:
    """Rede para o que a tabela de trocas ainda não tem: não muda custo nem quantidade."""
    from coir.domain.fiscal import PosicaoAtivo, TipoAtivo
    from coir.servicos import saidas

    referencias.definir_fonte_b3("local", tmp_path)  # as tabelas da bolsa do teste
    (tmp_path / "nomes_pregao_b3.csv").write_text(
        "nome_pregao,ticker,desde,ate,tipo\n"
        "AMBEV ON,AMBV3,2008-01-02,2013-11-08,\n"
        "SEM INFO ON,SINF3,2008-01-02,2020-01-02,\n"
        "VALE ON,VALE3,2008-01-02,2026-11-06,\n"
        "POUCO ON,POUC3,2008-01-02,2026-09-01,\n"
        "POUQUINHO ON,POQU3,2008-01-02,2026-09-01,\n",
        encoding="utf-8",
    )
    (tmp_path / "saidas_b3.csv").write_text(
        "ticker,ultimo_negocio,situacao,destino,relacao,dinheiro_por_acao,confianca,fonte,"
        "observacao\n"
        "AMBV3,2013-11-08,INCORPORACAO,ABEV3,5,,alta,CVM,\n"
        "POUC3,2026-09-01,OPA_CANCELAMENTO,,,10.50,media,CVM,\n",
        encoding="utf-8",
    )

    def posicao(ticker: str, quantidade: int, tipo: TipoAtivo = TipoAtivo.ACAO) -> PosicaoAtivo:
        return PosicaoAtivo(titular=1, corretora=None, conta=None, ativo=1, ticker=ticker,
                            tipo=tipo, vencimento=None, quantidade=Decimal(quantidade),
                            custo=Decimal(100))  # fmt: skip

    carteira = [posicao("AMBV3", 100), posicao("SINF3", 10), posicao("VALE3", 10),
                posicao("POUC3", 10), posicao("POQU3", 10), posicao("NOVO3", 10),
                posicao("SINF3", 0)]  # fmt: skip
    [ambev, pouco, sem_info] = saidas.ativos_que_sairam(carteira, 1, tmp_path)
    assert "R$ 10.50" in pouco.texto and "confiança media" in pouco.texto  # conhecida: não espera
    assert ambev.ticker == "AMBV3" and "incorporada" in ambev.texto
    assert "ABEV3, 5 por ação" in ambev.texto
    assert sem_info.ticker == "SINF3" and "Veja o que aconteceu" in sem_info.texto
    assert saidas.ativos_que_sairam(carteira, 2, tmp_path) == []
    # dispensado, some do sino
    restantes = saidas.ativos_que_sairam(carteira, 1, tmp_path, {sem_info.chave})
    assert [a.ticker for a in restantes] == ["AMBV3", "POUC3"]
    # vendida a descoberto: o resultado nunca sairia, e antes não havia aviso nenhum
    [vendida] = saidas.ativos_que_sairam([posicao("AMBV3", -50)], 1, tmp_path)
    assert "50 vendidas a descoberto" in vendida.texto and "virou ABEV3" in vendida.texto
    assert "apure à parte" in vendida.texto and "lance o evento" not in vendida.texto
