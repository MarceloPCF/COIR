from pathlib import Path

import pytest
from typer.testing import CliRunner

from coir import __version__, cli
from coir.cli import app
from coir.config import VAR_DADOS
from coir.erros import CoirError, ConfiguracaoError

runner = CliRunner()


def test_versao() -> None:
    resultado = runner.invoke(app, ["versao"])
    assert resultado.exit_code == 0
    assert resultado.output.strip() == f"COIR {__version__}"


def test_config_mostra_pasta(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv(VAR_DADOS, str(tmp_path))
    resultado = runner.invoke(app, ["config"])
    assert resultado.exit_code == 0
    assert str(tmp_path) in resultado.output
    assert "[existe]" in resultado.output


def test_config_pasta_inexistente(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv(VAR_DADOS, str(tmp_path / "nao-existe"))
    resultado = runner.invoke(app, ["--verbose", "config"])
    assert resultado.exit_code == 0
    assert "[NÃO existe]" in resultado.output


def test_main_converte_erro_de_dominio(
    monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    def falha() -> None:
        raise ConfiguracaoError("pasta ausente")

    monkeypatch.setattr(cli, "app", falha)
    with pytest.raises(SystemExit) as saida:
        cli.main()
    assert saida.value.code == 1
    assert capsys.readouterr().err.strip() == "Erro: pasta ausente"


def test_banco_titular_e_importar_pasta_vazia(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from tests.apoio import cpf_de_teste

    monkeypatch.setenv(VAR_DADOS, str(tmp_path))
    assert runner.invoke(app, ["banco", "migrar"]).exit_code == 0
    assert (tmp_path / "coir.db").is_file()
    cpf = cpf_de_teste()
    r = runner.invoke(app, ["titular", "adicionar", cpf, "--nome", "Titular de Teste"])
    assert r.exit_code == 0 and cpf not in r.output and "id 1" in r.output
    assert "Titular de Teste" in runner.invoke(app, ["titular", "listar"]).output
    (tmp_path / "_notas-corretagens").mkdir()
    r = runner.invoke(app, ["importar"])
    assert r.exit_code == 0, r.output
    assert "Notas gravadas: 0" in r.output
    r = runner.invoke(app, ["titular", "renomear", "1", "--nome", "Outro Nome"])
    assert r.exit_code == 0 and "Titular 1: Outro Nome" in r.output
    (tmp_path / "eventos.csv").write_text(
        "data,corretora,conta,ticker,tipo,cv,quantidade,valor,corretora_destino,conta_destino,"
        "observacao,origem\n",
        encoding="utf-8",
    )
    r = runner.invoke(app, ["eventos", "importar"])
    assert r.exit_code == 0 and "Eventos novos: 0" in r.output, r.output
    r = runner.invoke(app, ["apurar", "2024-05"])
    assert r.exit_code == 0 and "nada apurado" in r.output, r.output
    assert runner.invoke(app, ["apurar", "2024-13"]).exit_code != 0
    r = runner.invoke(app, ["carteira", "2024-05-31"])
    assert r.exit_code == 0 and "PM fiscal por titular" in r.output, r.output
    r = runner.invoke(app, ["carteira", "2024-05-31", "--visao", "corretora"])
    assert r.exit_code == 0 and "não é o PM do imposto" in r.output, r.output
    ruim = runner.invoke(app, ["carteira", "--visao", "banco"])
    assert ruim.exit_code != 0 and "visão desconhecida: banco" in ruim.output
    ruim = runner.invoke(app, ["carteira", "2026-02-30"])
    assert ruim.exit_code != 0 and "data inválida: 2026-02-30" in ruim.output


@pytest.mark.parametrize(
    ("argumentos", "mensagem"),
    [
        (["exportar", "--ano", "2026", "--destino", "{arquivo}"], "não foi possível usar a pasta"),
        (["titular", "listar", "--banco", "{arquivo}"], "não é um banco do COIR"),
        (["banco", "migrar", "--banco", "{arquivo}"], "não é um banco do COIR"),
        (["notas", "extrair", "--origem", "{nada}", "--destino", "{saida}"],
         "pasta de notas não encontrada"),
        (["eventos", "importar", "{nada}"], "não foi possível ler"),
        (["eventos", "importar", "{binario}"], "não é um CSV em UTF-8"),
        (["titular", "adicionar", "{cpf}", "--nome", " "], "informe o nome do titular"),
    ],
)  # fmt: skip
def test_entradas_erradas_viram_erro_de_dominio(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, argumentos: list[str], mensagem: str
) -> None:
    """Caminho errado, arquivo que não é banco ou CSV e nome vazio: mensagem curta (CoirError,
    que o ``main`` mostra como "Erro: ..."), nunca o traceback do Python (varredura de 11/2026)."""
    from coir.erros import CoirError

    dados = tmp_path / "dados"
    dados.mkdir()
    monkeypatch.setenv(VAR_DADOS, str(dados))
    assert runner.invoke(app, ["banco", "migrar"]).exit_code == 0
    from tests.apoio import cpf_de_teste

    outro = cpf_de_teste("111444777")
    assert runner.invoke(app, ["titular", "adicionar", outro, "--nome", "T"]).exit_code == 0
    arquivo = tmp_path / "texto.csv"
    arquivo.write_text("isto não é banco nem pasta\n", encoding="utf-8")
    binario = tmp_path / "planilha.csv"
    binario.write_bytes(b"\xff\xfe\x00\x81\x9d" * 50)
    caminhos = {"arquivo": arquivo, "nada": tmp_path / "nao-existe", "saida": dados / "saida",
                "binario": binario, "cpf": cpf_de_teste()}  # fmt: skip
    resultado = runner.invoke(app, [a.format(**caminhos) for a in argumentos])
    assert isinstance(resultado.exception, CoirError), resultado.exception
    assert mensagem in str(resultado.exception)


def test_ordem_dos_comandos_e_grupos_na_ajuda() -> None:
    """Os comandos se registram ao importar os arquivos de coir/cli, e a ajuda os lista nessa
    ordem: o __init__ importa as partes numa ordem fixa (``# isort: off``)."""
    from coir.cli import app as aplicativo

    comandos = [c.name or (c.callback.__name__ if c.callback else "")
                for c in aplicativo.registered_commands]  # fmt: skip
    grupos = [g.name for g in aplicativo.registered_groups]
    assert comandos == ["versao", "config", "validar-gabarito", "importar", "apurar", "carteira",
                        "exportar", "ui"]  # fmt: skip
    assert grupos == ["gabarito", "notas", "banco", "titular", "tabelas-b3", "eventos", "b3"]


@pytest.mark.parametrize(
    ("argumentos", "trecho"),
    [
        (["apurar", "0000-01"], "mês"),
        (["apurar", "--ano", "0"], "--ano"),
        (["exportar", "--ano", "99999"], "--ano"),
        (["exportar", "--ano", "2026", "--formato", ""], "ao menos um formato"),
        (["exportar", "--ano", "2026", "--relatorio", ""], "ao menos um relatório"),
        (["exportar", "--ano", "2026", "--relatorio", " , "], "ao menos um relatório"),
    ],
)
def test_ano_impossivel_e_escolha_vazia_dizem_o_que_esta_errado(
    argumentos: list[str], trecho: str, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Antes: erro interno do Python no ano, e "0 arquivos" com sucesso na escolha vazia."""
    monkeypatch.setenv(VAR_DADOS, str(tmp_path))
    assert runner.invoke(app, ["banco", "migrar"]).exit_code == 0
    destino = ["--destino", str(tmp_path / "saida")] if argumentos[0] == "exportar" else []
    r = runner.invoke(app, [*argumentos, *destino])
    assert r.exit_code != 0
    assert isinstance(r.exception, CoirError | SystemExit)
    assert trecho in f"{r.output} {r.exception}"


def test_nome_do_titular_tem_o_mesmo_limite_da_tela(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from tests.apoio import cpf_de_teste

    monkeypatch.setenv(VAR_DADOS, str(tmp_path))
    r = runner.invoke(app, ["titular", "adicionar", cpf_de_teste(), "--nome", "X" * 5000])
    assert r.exit_code != 0 and isinstance(r.exception, CoirError)
    r = runner.invoke(app, ["titular", "adicionar", cpf_de_teste(), "--nome", "  Ana   Lima "])
    assert "Titular cadastrado: Ana Lima (id 1)" in r.output
    r = runner.invoke(app, ["titular", "renomear", "1", "--nome", "X" * 5000])
    assert r.exit_code != 0 and isinstance(r.exception, CoirError)
