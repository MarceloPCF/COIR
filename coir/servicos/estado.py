"""Estado da interface: o banco, as referências carregadas uma vez e o cache dos cálculos.

A interface só apresenta: tudo o que ela mostra sai daqui (ou de outros serviços), já calculado
pelo motor. O cache é refeito quando o arquivo do banco muda (importação, evento, pagamento de
DARF, ou a CLI gravando por fora com o app aberto).
"""

import logging
import os
from collections.abc import Callable, Iterable, Sequence
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from pathlib import Path
from threading import Lock, Thread
from typing import TypeVar

from sqlalchemy import func, select

from coir import referencias
from coir.coleta import b3 as consultas_b3
from coir.config import (
    CHAVE_SEM_VERSAO_ANTERIOR,
    CHAVE_VERSAO_VERIFICADA,
    AutorizacaoB3,
    autorizacao_b3,
    coletar_ao_abrir,
    dados_da_variavel,
    dados_dir,
    dados_escolhida,
    dentro_do_repositorio,
    ler_preferencia,
    mesma_pasta,
    modo_fonte_b3,
    salvar_dados_dir,
    salvar_preferencia,
)
from coir.db import repositorio as repo
from coir.db.modelos import EventoCorporativo, NotaCorretagem, Titular
from coir.db.sessao import (
    NOME_BANCO,
    Migracao,
    conectar,
    integro,
    limpar_sobras,
    listar_backups,
    migrar,
)
from coir.domain.carne_leao import MesCarneLeao
from coir.domain.fiscal import Apuracao, Movimento, PosicaoAtivo, TermoAberto, Visao
from coir.domain.formato import quantos
from coir.domain.irpf import FichasIrpf, MapeamentoIrpf
from coir.domain.parametros import ReferenciasFiscais
from coir.domain.proventos import Provento
from coir.domain.referencias import Referencias, codigo_atual
from coir.domain.relatorio import DadosRelatorio
from coir.erros import (
    AtualizacaoError,
    BancoError,
    CoirError,
    ConfiguracaoError,
    ExportacaoError,
)
from coir.parsing.texto_pdf import senhas_do_cpf
from coir.reports.irpf import fichas
from coir.servicos import (
    acesso,
    atualizacao,
    carteira,
    coleta_b3,
    conciliacao,
    darf,
    declaracao,
    derivativos,
    em_dia,
    etiquetas,
    etiquetas_resultado,
    eventos,
    fiis,
    historico_b3,
    manutencao,
    nota_manual,
    notas,
    operacoes,
    outros_custos,
    proventos_por_ativo,
    resultados,
    resumo_mes,
    saidas,
    termo_informado,
    valor_mercado,
)
from coir.servicos import carne_leao as servico_carne_leao
from coir.servicos.apuracao import (
    Entradas,
    apurar_banco,
    carteira_banco,
    carteiras_banco,
    ler_entradas,
    movimentos_banco,
    termos_banco,
)
from coir.servicos.b3 import PASTA_B3
from coir.servicos.importacao import Extrator, aplicar_tabelas
from coir.servicos.proventos import informar_creditos, proventos_banco
from coir.servicos.relatorios import dados_banco, info_ativos
from coir.servicos.segundo_plano import SegundoPlano
from coir.servicos.versao import VersaoRemota
from coir.servicos.versao import nova as versao_nova

log = logging.getLogger(__name__)
# o que fica sem cobertura com a fonte da bolsa desligada (configuração fontes.b3)
SEM_FONTE_B3 = {
    "eventos": (
        "Fonte da bolsa desligada (configuração fontes.b3): as propostas vêm só dos documentos da "
        "CVM. Ficam de fora os eventos que só a bolsa lista, a restituição de capital e o aviso de "
        "ativo que parou de negociar. Confira os avisos aos acionistas das suas empresas."
    ),
    "proventos": (
        "Fonte da bolsa desligada (configuração fontes.b3): a data do crédito do JCP sai só da "
        "sua correção ou da alíquota retida, e a origem do reembolso de aluguel de ações não é "
        "identificada pelo valor."
    ),
}  # fmt: skip
SEM_FONTE_B3_FORMATO_2 = (
    "Fonte da bolsa desligada (configuração fontes.b3) com tabelas de referência antigas: sem "
    "propostas de eventos. Atualize as tabelas (tela Atualizações) para ter os eventos dos "
    "documentos da CVM, ou lance os eventos pelos avisos aos acionistas das suas empresas."
)
PACOTE_DANIFICADO = (
    "As tabelas de referência baixadas estão danificadas, e o COIR está usando as que vieram com o "
    "programa. Baixe-as de novo na tela Atualizações."
)
BANCO_DANIFICADO = (
    "O arquivo do banco está danificado (disco com defeito ou sincronização interrompida). "
    "Restaure um backup em Configurações antes de continuar. Até lá as importações ficam "
    "bloqueadas, e o que você lançar pode se perder."
)
ILEGIVEL = (CoirError, ValueError, ArithmeticError, LookupError, OSError)  # tabela estragada
T = TypeVar("T")


@dataclass(frozen=True)
class Pendencia:
    """Um item das pendências do titular (Painel e sino do topo): quantos, o quê e a tela."""

    quantidade: int
    texto: str  # já no singular ou no plural, sem o número
    rota: str
    ano: int | None = None  # ano a escolher ao abrir a tela (o item pode ser de outro ano)
    darf: tuple[int, int] | None = None  # (ano, mês) da DARF em atraso mais antiga
    contar: bool = True  # False: o texto já diz tudo ("Falta a Selic de 12/2026")

    @property
    def rotulo(self) -> str:
        if not self.contar:
            return self.texto
        return quantos(self.quantidade, self.texto, self.texto)


FUTURA = "com data depois de hoje: confira o relógio do computador e a data da nota"
SEM_INFORME = "de BDR sem o informe do depositário (carnê-leão)"


def _pendencia(quantidade: int, um: str, varios: str, rota: str, anos: Sequence[int] = (), *,
               ano: int | None = None,
               darf: tuple[int, int] | None = None) -> Pendencia:  # fmt: skip
    """A pendência com o texto no número certo; ``anos``: os que vão entre parênteses no fim."""
    texto = um if quantidade == 1 else varios
    if anos:
        texto += f" ({', '.join(map(str, anos))})"
    return Pendencia(quantidade, texto, rota, ano, darf)


@dataclass(frozen=True)
class TitularResumo:
    id: int
    nome: str


@dataclass(frozen=True)
class PastaEscolhida:
    """A última pasta de dados escolhida no programa, quando não é a que está em uso."""

    pasta: Path
    problema: str = ""  # por que não dá para passar a usá-la agora (vazio: dá)


class Estado:
    """Um por processo (o app é local e de um usuário só)."""

    def __init__(
        self, banco: Path | None = None, refs: Referencias | None = None,
        fiscais: ReferenciasFiscais | None = None,
    ) -> None:  # fmt: skip
        self.banco = banco or dados_dir() / NOME_BANCO
        self._fixas = refs is not None or fiscais is not None  # testes passam as tabelas
        self.aviso_fonte_b3: str | None = None
        self.fonte_b3 = self._aplicar_fonte_b3()
        self.aviso_pacote: str | None = None  # tabelas baixadas danificadas
        self.aviso_banco: str | None = None  # banco danificado, que ainda abre
        # tabelas em uso (eventos e instrumentos da B3 também): o pacote baixado, se mais novo
        self.pasta_refs, tabelas, fiscais_lidos = self._carregar_tabelas()
        self.refs = refs or tabelas
        self.fiscais = fiscais or fiscais_lidos
        self.titular: int | None = None
        self.aviso_tabelas: str | None = None  # erro ao aplicar data/ ao abrir (preparar)
        self.migracao: Migracao | None = None  # banco atualizado nesta abertura (o Painel avisa)
        self.ano: int | None = None
        self.agora: Callable[[], datetime] = datetime.now  # relógio (fixo nos testes)
        self.extrator: Extrator | None = None  # None: lê os PDFs (textos nos testes)
        self.senhas_informadas: list[str] = []  # senhas de PDF desta execução (nunca gravadas)
        self.baixar: atualizacao.Baixar = atualizacao.baixar  # GitHub (falso nos testes)
        self.baixar_b3: consultas_b3.Baixar = consultas_b3.baixar  # bolsa (falso nos testes)
        self.perguntou_b3 = False  # a autorização da bolsa já foi pedida nesta abertura
        self.remoto: atualizacao.PacoteRemoto | None = None  # última verificação do pacote
        self.verificado = False
        self.segundo_plano = SegundoPlano()  # o que a barra do topo mostra em andamento
        self.trocou_tabelas = False  # a troca ao abrir já foi tentada nesta execução
        self._trava_tabelas = Lock()  # o Painel e a tela Atualizações podem baixar ao mesmo tempo
        self.versao_nova: VersaoRemota | None = None  # última verificação do programa
        self.versao_verificada = False
        self.darf_escolhida: tuple[int, int] | None = None  # o Painel abre a DARF desta competência
        self.apuracao_escolhida: tuple[int, int] | None = None  # e, na Apuração, este mês
        self.aba_carteira: str | None = None  # Proventos abre a Carteira nesta aba
        self.importacao: manutencao.ImportacaoFeita | None = None  # a última, para desfazer
        self.exige_senha = False  # a janela pergunta pela senha ao abrir um banco sem ela
        self.quer_senha = False  # o usuário pediu para criar a senha, em Configurações
        self._usado_em: datetime | None = None  # o último uso da janela (ver ``sem_uso``)
        self.erro_abertura: str | None = None  # por que o banco não abriu (a janela explica)
        self.outra_pasta: PastaEscolhida | None = None  # conferir_pasta_escolhida
        self._cache: dict[tuple[object, ...], object] = {}
        self._entradas: Entradas | None = None  # a última leitura das notas (ver ``entradas``)
        self._geracao = 0  # muda a cada invalidar(): cálculo de antes não fica guardado
        self._trava = Lock()
        self._travas: dict[tuple[object, ...], Lock] = {}

    # ----------------------------------------------------------------------------- banco
    @property
    def existe(self) -> bool:
        return self.banco.is_file()

    @property
    def dados(self) -> Path:
        """Pasta de dados: a do banco (as notas, backups e relatórios ficam ao lado dele)."""
        return self.banco.parent

    @property
    def pasta_notas(self) -> Path:
        """Onde ficam os PDFs das notas: a pasta escolhida em Importar ou, sem ela,
        ``<dados>/_notas-corretagens``."""
        return self._pasta("pasta_notas", notas.PASTA_NOTAS)

    @property
    def pasta_b3(self) -> Path:
        """Onde ficam as planilhas da Área do Investidor B3 (escolhida ou a padrão)."""
        return self._pasta("pasta_b3", PASTA_B3)

    def _pasta(self, chave: str, padrao: str) -> Path:
        try:
            escolhida = ler_preferencia(chave)
        except ConfiguracaoError:
            escolhida = None
        return Path(escolhida) if escolhida else self.dados / padrao

    def escolher_pasta(self, chave: str, pasta: Path | None) -> None:
        """Grava a pasta das notas ou da B3 (``None``: volta à padrão, dentro da pasta de dados).
        Fica na configuração deste computador, como a pasta de dados."""
        if chave not in ("pasta_notas", "pasta_b3"):
            raise ConfiguracaoError(f"pasta desconhecida: {chave}")
        if pasta is not None and not pasta.is_dir():
            raise ConfiguracaoError(f"pasta não encontrada: {pasta}")
        salvar_preferencia(chave, str(pasta.resolve()) if pasta else "")

    @property
    def pronto(self) -> bool:
        """Banco criado e ao menos um titular: senão, a interface abre o assistente."""
        return self.existe and bool(self.titulares())

    # ------------------------------------------------------------------------ senha (ADR 0007)
    @property
    def bloqueado(self) -> bool:
        return acesso.situacao(self.banco) is acesso.Situacao.BLOQUEADO

    @property
    def falta_senha(self) -> bool:
        """O banco não tem senha, e é hora de oferecê-la: o usuário ainda não escolheu usar sem ela,
        ou pediu para criá-la."""
        if acesso.situacao(self.banco) is not acesso.Situacao.SEM_SENHA:
            return False
        return self.quer_senha or (
            self.exige_senha and not acesso.sem_senha_por_escolha(self.banco)
        )

    def usado(self) -> None:
        self._usado_em = self.agora()

    def sem_uso(self) -> timedelta:
        """Há quanto tempo ninguém mexe no COIR, pela hora do computador."""
        agora = self.agora()
        if self._usado_em is None or self._usado_em > agora:  # acertaram o relógio para trás
            self._usado_em = agora
        return agora - self._usado_em

    def bloquear(self) -> None:
        """Esquece a chave e tudo o que já foi lido do banco; só a senha traz de volta."""
        acesso.bloquear(self.banco)
        self._esquecer_dados()
        log.info("COIR bloqueado")

    def desbloquear(self, senha: str) -> None:
        # tiraram a senha por outra janela ou pela linha de comando com esta tela parada: é só abrir
        if acesso.situacao(self.banco) is not acesso.Situacao.SEM_SENHA:
            acesso.desbloquear(self.banco, senha)
        self._abrir_protegido()

    def proteger(self, senha: str, chave: acesso.ChaveNova) -> list[Path]:
        """Põe a senha no banco em uso; ele continua aberto. Devolve o que ficou sem ela."""
        self._esperar_tarefas()
        abertos = acesso.proteger(self.banco, senha, chave, self.agora())
        self.quer_senha = False
        self.invalidar()
        return abertos

    def usar_sem_senha(self) -> None:
        """O COIR não pergunta de novo nesta pasta. Se a escolha não puder ser gravada, vale só até
        fechar o programa."""
        self.quer_senha = False
        try:
            acesso.usar_sem_senha(self.banco, self.agora())
        except ConfiguracaoError as erro:
            log.warning("a escolha de usar sem senha não foi gravada: %s", erro)
            self.exige_senha = False

    def tirar_senha(self, senha: str) -> list[Path]:
        """Tira a senha do banco em uso e dos backups. Devolve os que continuam com ela."""
        self._esperar_tarefas()
        restam = acesso.tirar_senha(self.banco, senha, self.agora())
        self.invalidar()
        return restam

    def _esperar_tarefas(self) -> None:
        """A conversão troca o arquivo do banco: ninguém pode estar gravando nele."""
        if (tarefa := self.segundo_plano.atual) is not None:
            raise BancoError(f"Aguarde terminar o que está em andamento ({tarefa.texto}) e tente "
                             "de novo.")  # fmt: skip

    def recuperar_acesso(self, chave: str, nova: str) -> None:
        """Senha nova pela chave de recuperação (esqueceu a senha, ou o arquivo dela sumiu)."""
        acesso.recuperar(self.banco, chave, nova)
        self._abrir_protegido()

    def _abrir_protegido(self) -> None:
        """Depois da senha: o que a abertura do programa faz com um banco sem ela. O banco que não
        abre fica em ``erro_abertura``, com a chave na memória para poder voltar a um backup."""
        self._esquecer_dados()
        self.erro_abertura = self.falha_ao_abrir()
        if self.erro_abertura is not None or not self.existe:
            return
        try:
            self.preparar(self.agora())
        except (CoirError, OSError) as erro:
            log.exception("o banco não abriu")
            self.erro_abertura = str(erro)
            return
        acesso.proteger_copias(self.banco)  # backup aberto que alguém pôs de volta na pasta

    def _esquecer_dados(self) -> None:
        self.titular = self.ano = None
        self.importacao = None
        self.darf_escolhida = self.apuracao_escolhida = self.aba_carteira = None
        self.senhas_informadas.clear()
        self.invalidar()
        self._entradas = None  # depois de invalidar: ver ``entradas``

    def falha_ao_abrir(self) -> str | None:
        """Por que não abrir como se fosse o primeiro uso (None: siga). A pasta escolhida que sumiu
        e o banco que saiu do lugar não podem virar, calados, um banco vazio."""
        try:
            escolhida = dados_dir() if dados_escolhida() or dados_da_variavel() else None
        except ConfiguracaoError:
            escolhida = None
        if not self.dados.is_dir() and (
            (escolhida is not None and mesma_pasta(escolhida, self.dados))
            or not Path(self.dados.anchor).exists()
        ):
            return (
                f"A pasta de dados {self.dados} não foi encontrada: a unidade pode estar "
                "desconectada, ou a pasta foi apagada ou mudou de lugar. Se for uma unidade "
                "externa ou de rede, conecte-a e abra o COIR de novo"
            )
        if not self.existe and listar_backups(self.banco):
            return (
                f"O banco {NOME_BANCO} não está na pasta de dados, mas há backups dele. O arquivo "
                "pode ter sido movido, apagado ou ainda não ter sido sincronizado"
            )
        return None

    def trocar_dados(
        self, pasta: Path, agora: datetime, salvar: Callable[[Path], object] = salvar_dados_dir
    ) -> None:
        """Passa a usar outra pasta de dados: cria ou migra o banco nela e só então a grava na
        configuração (pasta que falha não fica gravada). Nunca dentro de um repositório.
        Escolher a pasta que já está em uso só a grava se a última escolhida era outra."""
        if dentro_do_repositorio(pasta):
            raise ConfiguracaoError(f"a pasta de dados não pode ficar num repositório: {pasta}")
        banco = pasta / NOME_BANCO
        if not mesma_pasta(pasta, self.dados):
            pasta.mkdir(parents=True, exist_ok=True)
            # com senha, o banco só é migrado depois de desbloqueado
            sem_chave = acesso.sem_chave(banco)
            trancado = sem_chave or acesso.situacao(banco) is acesso.Situacao.BLOQUEADO
            migracao = None if trancado else migrar(banco, agora)
            salvar(pasta)
            acesso.bloquear(self.banco)  # voltar à pasta anterior pede a senha dela
            self.migracao = migracao  # a anterior era do banco da outra pasta
            self.banco = banco
            self.quer_senha = False
            self._esquecer_dados()  # o backup da última importação também é da outra pasta
            self.outra_pasta = None
            self.recarregar_referencias()
            if sem_chave:  # a tela do erro pede a chave de recuperação
                self.erro_abertura = acesso.SEM_CHAVE
                return
        elif self.outra_pasta is not None:
            self.manter_pasta(salvar)
        if not self.bloqueado:
            self.preparar(agora)
        self.erro_abertura = None

    def conferir_pasta_escolhida(self) -> PastaEscolhida | None:
        """Confere se a pasta em uso é a última escolhida no programa: com ``COIR_DADOS`` apontando
        para outra, o COIR abre na da variável. Lê o disco (unidade de rede fora do ar demora):
        chamar fora do laço da interface."""
        banco = self.banco
        outra = self._outra_pasta_escolhida()
        if self.banco == banco:  # senão, o usuário trocou a pasta durante a conferência
            self.outra_pasta = outra
        return self.outra_pasta

    def _outra_pasta_escolhida(self) -> PastaEscolhida | None:
        try:
            escolhida = dados_escolhida()
        except ConfiguracaoError as erro:
            log.warning("pasta escolhida não conferida: %s", erro)
            return None
        if escolhida is None or mesma_pasta(escolhida, self.dados):
            return None
        problema = ""
        if not os.path.isdir(escolhida):  # falso também para a unidade desconectada ou sem acesso
            problema = (
                "O COIR não encontrou essa pasta: a unidade pode estar desconectada, ou a pasta "
                "foi apagada ou mudou de lugar."
            )
        elif not os.path.isfile(escolhida / NOME_BANCO):  # trocar criaria um banco vazio
            problema = f"Essa pasta não tem mais o banco do COIR ({NOME_BANCO})."
        return PastaEscolhida(escolhida, problema)

    def manter_pasta(self, salvar: Callable[[Path], object] = salvar_dados_dir) -> None:
        """A pasta em uso passa a ser a escolhida: o aviso das duas pastas não volta."""
        salvar(self.dados.absolute())
        self.outra_pasta = None

    def _aplicar_fonte_b3(self) -> bool:
        """Liga ou desliga a fonte da bolsa pela configuração (``fontes.b3``); valor inválido
        fica no padrão (``local``), com aviso."""
        local = referencias.pasta_b3_local(self.dados)
        try:
            return referencias.definir_fonte_b3(modo_fonte_b3(), local)
        except ConfiguracaoError as erro:
            self.aviso_fonte_b3 = f"{erro}; vale o padrão (local)"
            log.warning("%s", self.aviso_fonte_b3)
            return referencias.definir_fonte_b3("local", local)

    def _carregar_tabelas(self) -> tuple[Path, Referencias, ReferenciasFiscais]:
        """As tabelas do pacote baixado ou, se ele estiver danificado, as da instalação, com aviso:
        um arquivo estragado não pode impedir o programa de abrir."""
        embutida = referencias.pasta_efetiva(None)
        pasta = referencias.pasta_efetiva(self.dados)
        self.aviso_pacote = None
        if pasta == embutida and referencias.pacote_danificado(self.dados):
            self.aviso_pacote = PACOTE_DANIFICADO
        try:
            return pasta, referencias.carregar(pasta), referencias.carregar_fiscais(pasta)
        except ILEGIVEL as erro:
            log.warning("tabelas de referência ilegíveis: %r", erro)
        # o estrago pode estar no pacote baixado ou nas tabelas da bolsa coletadas aqui
        try:
            lidas = embutida, referencias.carregar(embutida), referencias.carregar_fiscais(embutida)
        except ILEGIVEL:
            if not (self.fonte_b3 and coleta_b3.separar_danificada(self.dados)):
                raise
            return self._carregar_tabelas()
        self.aviso_pacote = PACOTE_DANIFICADO
        return lidas

    def sem_fonte_b3(self, tela: str) -> str | None:
        """O aviso do que a tela perde com a fonte da bolsa desligada (None com ela ligada)."""
        if self.fonte_b3:
            return None
        if tela == "eventos" and not (self.pasta_refs / "eventos_cvm.csv").is_file():
            return SEM_FONTE_B3_FORMATO_2  # pacote antigo: os eventos da CVM estão na tabela junta
        return SEM_FONTE_B3[tela]

    def recarregar_referencias(self) -> None:
        """Depois de atualizar as tabelas (ou trocar a pasta de dados): relê o pacote em uso."""
        self.fonte_b3 = self._aplicar_fonte_b3()
        if not self._fixas:
            self.pasta_refs, self.refs, self.fiscais = self._carregar_tabelas()
        self.invalidar()

    def preparar(self, agora: datetime) -> None:
        """Cria ou migra o banco (com backup antes de migrar um banco existente) e aplica as
        tabelas de data/ que mudaram depois da importação (ex.: troca de ticker nova)."""
        self.banco.parent.mkdir(parents=True, exist_ok=True)
        limpar_sobras(self.banco)
        # o programa fechou no meio da troca das pastas; ou é a primeira vez nesta versão, e as
        # tabelas da bolsa da anterior passam a valer antes de qualquer coleta
        if coleta_b3.recuperar(self.dados) or (
            self.fonte_b3 and coleta_b3.usar_semente(self.dados)
        ):
            self.recarregar_referencias()
        self.migracao = migrar(self.banco, agora) or self.migracao
        self.aviso_banco = None if integro(self.banco) else BANCO_DANIFICADO
        self._aplicar_tabelas(agora)
        self.invalidar()

    def _aplicar_tabelas(self, agora: datetime) -> None:
        self.aviso_tabelas = None
        try:
            aplicar_tabelas(self.banco, self.refs, agora)
        except CoirError as erro:  # o app abre; a próxima importação mostra o erro de novo
            log.warning("tabelas de data/ não aplicadas ao banco: %s", erro)
            self.aviso_tabelas = f"As tabelas de referência não foram aplicadas ao banco: {erro}"

    # ------------------------------------------------------------- coleta da bolsa (ADR 0006)
    def coletar_b3(
        self,
        anos_nomes: Iterable[int] = (),
        avisar: Callable[[str], None] | None = None,
        avancar: coleta_b3.Avancar | None = None,
    ) -> coleta_b3.Resultado | None:
        """Coleta as tabelas da bolsa dos emissores do banco (None com a fonte desligada) e relê as
        tabelas se mudaram. Sem internet ou resposta ruim: ColetaB3Error, e nada muda."""
        if not self.fonte_b3:
            return None
        resultado = coleta_b3.coletar(self.dados, self.banco, self.agora(), obter=self.baixar_b3,
                                      anos_nomes=anos_nomes, avisar=avisar,
                                      avancar=avancar)  # fmt: skip
        if resultado.mudou:
            self.recarregar_referencias()
        return resultado

    def importar_cadastro_b3(self, conteudo: bytes,
                             nome: str = "") -> coleta_b3.CadastroImportado:  # fmt: skip
        """O Cadastro de Instrumentos que o usuário baixou da bolsa; relê as tabelas se mudaram."""
        resultado = coleta_b3.importar_cadastro(self.dados, conteudo, self.agora().date(), nome)
        if resultado.mudou:
            self.recarregar_referencias()
        return resultado

    def trazer_historico_b3(self, achado: historico_b3.Achado) -> coleta_b3.Trazidas:
        """Junta às tabelas em uso as da versão anterior que o usuário mostrou, e as relê."""
        trazidas = coleta_b3.trazer(self.dados, achado.tabelas, achado.rotulo)
        self.recarregar_referencias()
        return trazidas

    def dispensar_historico_b3(self, sim: bool) -> None:
        """O usuário não tem versão anterior: o aviso do histórico antigo não volta."""
        salvar_preferencia(CHAVE_SEM_VERSAO_ANTERIOR, "sim" if sim else "")

    def sem_versao_anterior(self) -> bool:
        try:
            return ler_preferencia(CHAVE_SEM_VERSAO_ANTERIOR) == "sim"
        except ConfiguracaoError:
            return False

    # ------------------------------------------------------------------------- atualizações
    def verificar_versao(self) -> VersaoRemota | None:
        """Consulta se há versão nova do programa e guarda o dia. Sem resposta: AtualizacaoError, e
        o dia da última que respondeu continua."""
        try:
            self.versao_nova = versao_nova(obter=self.baixar)
        finally:
            self.versao_verificada = True
        try:
            salvar_preferencia(CHAVE_VERSAO_VERIFICADA, self.agora().date().isoformat())
        except (ConfiguracaoError, OSError) as erro:
            log.warning("dia da verificação da versão não gravado: %s", erro)
        return self.versao_nova

    def versao_verificada_em(self) -> date | None:
        """O dia em que o COIR soube pela última vez se havia versão nova (None: nunca)."""
        try:
            return date.fromisoformat(ler_preferencia(CHAVE_VERSAO_VERIFICADA) or "")
        except (ConfiguracaoError, ValueError):
            return None

    def verificar_tabelas(self) -> bool:
        """Consulta o pacote público (CVM e Banco Central): há um mais novo que o em uso? Sem
        resposta: AtualizacaoError, e nada muda."""
        try:
            self.remoto = atualizacao.verificar(self.baixar)
        finally:
            self.verificado = True
        return atualizacao.mais_novo(self.dados, self.remoto)

    def baixar_tabelas(self) -> atualizacao.Mudancas:
        """Baixa e confere o pacote que ``verificar_tabelas`` achou, ainda sem usar: demora o que a
        internet demorar, e o programa segue com as tabelas de antes."""
        if self.remoto is None:
            raise AtualizacaoError("nenhum pacote para baixar (verifique de novo)")
        with self._trava_tabelas:
            return atualizacao.preparar(self.dados, self.remoto, self.baixar)

    def usar_tabelas(self) -> None:
        """Passa a usar o pacote baixado e refaz os cálculos; o anterior fica guardado."""
        with self._trava_tabelas:
            atualizacao.aplicar(self.dados)
        self.recarregar_referencias()
        self.preparar(self.agora())  # renormaliza as notas, se preciso

    def voltar_tabelas(self) -> None:
        with self._trava_tabelas:
            atualizacao.voltar(self.dados)
        self.recarregar_referencias()
        self.preparar(self.agora())

    def atualizacoes(self) -> em_dia.Atualizacoes:
        """O que está em dia e o que está velho (tela Atualizações, sino e Painel)."""
        hoje = self.agora().date()
        remoto = self.remoto if atualizacao.mais_novo(self.dados, self.remoto) else None
        programa = em_dia.programa(
            hoje, atualizacao.situacao(self.dados).instalacao, self.versao_verificada_em(),
            self.versao_nova.versao if self.versao_nova else None,
        )  # fmt: skip
        publicas = em_dia.publicas(hoje, self.fiscais.selic, remoto.data if remoto else None)
        if not self.fonte_b3:
            return em_dia.Atualizacoes(programa, publicas)
        s = coleta_b3.situacao(self.dados)
        historico = em_dia.historico(s.semente, self.sem_versao_anterior())
        return em_dia.Atualizacoes(programa, publicas, em_dia.bolsa(hoje, s), historico)

    def coletar_b3_ao_abrir(self) -> Thread | None:
        """Ao abrir, em segundo plano e só com a autorização: coleta se a última tem mais de alguns
        dias (desligável em ``fontes.b3_coletar_ao_abrir``). Sem internet, o app segue com a última
        coleta boa."""
        if not (self.fonte_b3 and autorizacao_b3() is AutorizacaoB3.AUTORIZADO
                and coletar_ao_abrir()
                and coleta_b3.precisa_coletar(self.dados, self.agora().date())):  # fmt: skip
            return None

        def rodar() -> None:
            try:
                with self.segundo_plano.tarefa("Atualizando os dados da B3") as t:
                    # se cair num erro, é este o aviso
                    t.terminar("A consulta à B3 não terminou: valem os dados de antes, e o COIR "
                               "tenta de novo na próxima abertura.", deu_certo=False)  # fmt: skip
                    r = self.coletar_b3(avancar=t.avancar)
                    if r is not None and r.mudou and self.existe:
                        self._aplicar_tabelas(self.agora())  # nome e troca de código nas notas
                        self.invalidar()
                    if r is not None and r.fontes:
                        faltou = coleta_b3.aviso_fontes(r.fontes)
                        t.terminar(f"Dados da B3 atualizados em parte. Não vieram: {faltou}",
                                   deu_certo=False)  # fmt: skip
                    elif r is not None and r.mudou:
                        t.terminar("Dados da B3 atualizados. A próxima tela que você abrir já usa "
                                   "os novos.")  # fmt: skip
                    else:
                        t.terminar("Dados da B3 conferidos: nada mudou.")
            except CoirError as erro:  # sem rede, bolsa fora do ar: tenta na próxima abertura
                log.info("coleta da bolsa ao abrir não terminou: %s", erro)
            except Exception:  # defeito: ao registro, com a pilha (a thread não avisa ninguém)
                log.exception("coleta da bolsa ao abrir falhou")
                raise

        tarefa = Thread(target=rodar, name="coleta-b3", daemon=True)
        tarefa.start()
        return tarefa

    def situacao_b3(self) -> str | None:
        """A frase das telas de DARF e IRPF: de quando são os dados da bolsa em uso (None com a
        fonte desligada)."""
        if not self.fonte_b3:
            return None
        s = coleta_b3.situacao(self.dados)
        if s.data is None and s.data_semente is not None:
            return (
                f"Dados da B3 de {s.data_semente:%d/%m/%Y}, da versão anterior do COIR: eventos e "
                "proventos mais novos podem faltar (veja a tela Atualizações)"
            )
        if s.data is None:
            return ("Dados da B3 ainda não coletados neste computador: eventos e proventos da "
                    "bolsa podem faltar (veja a tela Atualizações)")  # fmt: skip
        faltam = f"; {len(s.falhas)} sem resposta" if s.falhas else ""
        if s.fontes:
            faltam += f"; não vieram na última tentativa: {', '.join(s.fontes)}"
        cadastro = coleta_b3.cadastro(self.dados, self.banco)
        if cadastro.faltam:
            faltam += (f"; {quantos(len(cadastro.faltam), 'ativo', 'ativos')} fora do cadastro da "
                       "B3: podem faltar eventos")  # fmt: skip
        return f"Dados da B3 de {s.data:%d/%m/%Y}{faltam}"

    def _marca(self) -> tuple[int, ...]:
        """Muda sempre que o SQLite grava (arquivo principal ou o journal WAL)."""
        marca: list[int] = []
        for arquivo in (self.banco, self.banco.with_name(self.banco.name + "-wal")):
            if arquivo.exists():
                st = arquivo.stat()
                marca += [st.st_mtime_ns, st.st_size]
        return tuple(marca)

    def invalidar(self) -> None:
        with self._trava:
            self._cache.clear()
            self._geracao += 1

    def _guardado(self, chave: tuple[object, ...], calcular: Callable[[], T]) -> T:
        """Calcula uma vez por marca do banco; telas que pedem a mesma chave ao mesmo tempo
        esperam o primeiro cálculo (uma trava por chave). Entradas de marcas antigas saem. O
        cálculo que começou antes de um ``invalidar`` (gravação, tabelas novas) devolve o valor a
        quem pediu, mas não fica guardado: a marca do banco pode não ter mudado."""
        marca = self._marca()
        with self._trava:
            geracao = self._geracao
            chave = (*chave, marca, geracao)
            if chave in self._cache:
                return self._cache[chave]  # type: ignore[return-value]
            trava = self._travas.setdefault(chave, Lock())
        with trava:
            with self._trava:
                if chave in self._cache:
                    return self._cache[chave]  # type: ignore[return-value]
            valor = calcular()
            with self._trava:
                self._travas.pop(chave, None)
                if self._geracao == geracao:
                    for velha in [k for k in self._cache if k[-2] != marca]:
                        del self._cache[velha]
                    self._cache[chave] = valor
        return valor

    # ------------------------------------------------------------------------- consultas
    def titulares(self) -> list[TitularResumo]:
        if not self.existe:
            return []

        def ler() -> list[TitularResumo]:
            with conectar(self.banco) as fabrica, fabrica() as s:
                return [TitularResumo(t.id, t.nome) for t in repo.titulares(s)]

        return self._guardado(("titulares",), ler)

    def anos(self, hoje: date) -> list[int]:
        """Anos com nota ou evento, do mais recente ao mais antigo (inclui o ano corrente)."""
        if not self.existe:
            return [hoje.year]

        def ler() -> list[int]:
            with conectar(self.banco) as fabrica, fabrica() as s:
                datas = [
                    *s.execute(select(func.min(NotaCorretagem.data_pregao),
                                      func.max(NotaCorretagem.data_pregao))).one(),
                    *s.execute(select(func.min(EventoCorporativo.data),
                                      func.max(EventoCorporativo.data))).one(),
                ]  # fmt: skip
            validas = [d for d in datas if d is not None]
            inicio = min([hoje.year, *(d.year for d in validas)])
            fim = max([hoje.year, *(d.year for d in validas)])
            return list(range(fim, inicio - 1, -1))

        return self._guardado(("anos", hoje.year), ler)

    def escolher_padrao(self, hoje: date) -> None:
        """Titular único (ou o primeiro) e o ano mais recente com dados, até o corrente (uma nota
        com data depois de hoje não pode abrir as telas num ano sem relatórios)."""
        titulares = self.titulares()
        if self.titular not in {t.id for t in titulares}:
            self.titular = titulares[0].id if titulares else None
        anos = self.anos(hoje)
        if self.ano not in anos:
            self.ano = next((a for a in anos if a <= hoje.year), anos[0])

    def entradas(self) -> Entradas:
        """Notas e eventos do banco prontos para o motor, lidos uma vez por marca do banco: cada
        tela (apuração, carteira, propostas, relatórios) recalcula pelo motor, mas sem reler e
        validar todas as notas de novo. Não alterar as listas."""

        def ler() -> Entradas:
            # depois de uma gravação que não mexe em notas nem eventos (um DARF pago, por exemplo),
            # a leitura anterior continua valendo, com o que o motor já percorreu
            geracao = self._geracao
            lidas = ler_entradas(self.banco, self.refs, self.fiscais, self._entradas)
            with self._trava:
                if self._geracao == geracao:  # senão, o COIR pode ter sido bloqueado no meio
                    self._entradas = lidas
            return lidas

        return self._guardado(("entradas",), ler)

    def apuracao(self, ate: date) -> Apuracao:
        """Apuração de todos os titulares até `ate` (o motor recalcula do livro inteiro)."""
        return self._guardado(
            ("apuracao", ate),
            lambda: apurar_banco(self.banco, self.refs, self.fiscais, ate, base=self.entradas()),
        )

    def lista_notas(self) -> list[notas.ResumoNota]:
        """Notas do titular e ano escolhidos."""
        if not self.existe:
            return []
        titular, ano = self.titular, self.ano
        return self._guardado(("notas", titular, ano), lambda: notas.listar(
            self.banco, titular, ano, codigo_atual(self.refs)))  # fmt: skip

    def livro(self, todos_os_anos: bool = False) -> list[operacoes.LinhaOperacao]:
        """Livro de operações do titular e ano escolhidos (ou de todos os anos)."""
        if not self.existe or self.ano is None:
            return []
        titular, ano = self.titular, None if todos_os_anos else self.ano
        return self._guardado(("operacoes", titular, ano),
                              lambda: operacoes.livro(self.banco, titular, ano))  # fmt: skip

    def carteira(self, ate: date, visao: Visao) -> tuple[list[PosicaoAtivo], dict[int, str]]:
        """Posições de todos os titulares no fim de `ate`, na visão pedida."""
        return self._guardado(
            ("carteira", ate, visao),
            lambda: carteira_banco(
                self.banco, self.refs, self.fiscais, ate, visao, base=self.entradas()
            ),
        )

    def setores(self, tickers: frozenset[str]) -> dict[str, str]:
        """Ticker -> setor da companhia (cadastro da CVM, no grupo do COIR), para a rosca da
        Carteira; o ticker sem setor fica de fora. Lê as tabelas em uso: trocar o pacote
        (``recarregar_referencias``) descarta o guardado."""
        return self._guardado(
            ("setores", tickers),
            lambda: carteira.setores(tickers, self.refs, self.fiscais, self.pasta_refs),
        )

    def termos(self, ate: date) -> list[TermoAberto]:
        """Compras a termo ainda não liquidadas no fim de `ate` (fora da carteira e do PM)."""
        return self._guardado(
            ("termos", ate),
            lambda: termos_banco(self.banco, self.refs, self.fiscais, ate, base=self.entradas()),
        )

    def movimentos(self, ate: date, visao: Visao) -> list[Movimento]:
        return self._guardado(
            ("movimentos", ate, visao),
            lambda: movimentos_banco(
                self.banco, self.refs, self.fiscais, ate, visao, base=self.entradas()
            ),
        )

    def resultados(self, todos_os_anos: bool = False) -> resultados.Resultados | None:
        """Resultado realizado do titular no ano escolhido, ou do início até hoje (tela
        Resultados)."""
        if not self.existe or self.titular is None:
            return None
        titular = self.titular
        ate = self.agora().date() if todos_os_anos else self.fim_do_ano()
        ano = None if todos_os_anos else ate.year

        def calcular() -> resultados.Resultados:
            apuracao = self.apuracao(ate)
            info = info_ativos(resultados.tickers(apuracao, titular), self.refs, self.fiscais,
                               self.pasta_refs)  # fmt: skip
            nomes = {t: i.razao_social or i.emissor for t, i in info.items()}
            marcaveis = self._guardado(
                ("marcaveis", titular), lambda: etiquetas.operacoes_marcaveis(self.banco, titular)
            )
            nas_etiquetas = etiquetas_resultado.atribuir(
                apuracao.movimentos, titular, marcaveis, self.entradas()[1]
            )
            return resultados.periodo(apuracao, titular, ano, nomes, nas_etiquetas)

        return self._guardado(("resultados", titular, ate, ano), calcular)

    def resumo_meses(self, todos_os_anos: bool = False) -> list[resumo_mes.ResumoMes]:
        """Compras, vendas, custos por taxa, IRRF, proventos e o que sobra em cada mês do ano
        escolhido, ou do início até hoje."""
        if not self.existe or self.titular is None:
            return []
        titular = self.titular
        ate = self.agora().date() if todos_os_anos else self.fim_do_ano()
        ano = None if todos_os_anos else (self.ano or ate.year)

        def calcular() -> list[resumo_mes.ResumoMes]:
            recebidos, _ = self.proventos_de(titular)
            return resumo_mes.meses(
                self._guardado(("notas-por-mes", titular),
                               lambda: resumo_mes.das_notas(self.banco, titular)),
                recebidos, outros_custos.listar(self.banco, titular),
                [m for m in self.apuracao(ate).meses if m.titular == titular], ate, ano,
            )  # fmt: skip

        return self._guardado(("resumo-meses", titular, ate, ano), calcular)

    def proventos_por_ativo(self, todos_os_anos: bool = False) -> proventos_por_ativo.PorAtivo:
        """Quem mais pagou proventos no ano escolhido, ou em todos os anos."""
        lista, _ = self.proventos()
        return proventos_por_ativo.por_ativo(lista, codigo_atual(self.refs),
                                             None if todos_os_anos else self.ano)  # fmt: skip

    def notas_das_operacoes(self) -> dict[int, int]:
        return self._guardado(("op->nota",), lambda: carteira.notas_das_operacoes(self.banco))

    def fim_do_ano(self) -> date:
        """Data de referência do ano escolhido: 31/12 ou hoje, o que vier antes."""
        hoje = self.agora().date()
        ano = self.ano or hoje.year
        return min(date(ano, 12, 31), hoje)

    def dados_relatorio(self) -> DadosRelatorio:
        """Dados dos relatórios do titular e ano escolhidos (gerados hoje)."""
        if self.ano is None:
            raise ExportacaoError("escolha o ano")
        agora, titular, ano = self.agora(), self.titular, self.ano
        return self._guardado(
            ("relatorios", titular, ano, agora.date()),
            lambda: dados_banco(
                self.banco,
                self.refs,
                self.fiscais,
                ano,
                agora,
                titular,
                pasta_refs=self.pasta_refs,
                base=self.entradas(),
                apuracao_ate=self.apuracao,  # a das telas Apuração e DARF, se já calculada
                proventos_de=self.proventos_de,
            ),
        )

    def darfs(self) -> list[darf.LinhaDarf]:
        """DARFs do titular e ano escolhidos, com situação e multa até hoje."""
        if not self.existe or self.titular is None or self.ano is None:
            return []
        hoje, titular, ano = self.agora().date(), self.titular, self.ano
        ate = min(date(ano, 12, 31), hoje)

        def calcular() -> list[darf.LinhaDarf]:
            meses = [m for m in self.apuracao(ate).meses
                     if m.titular == titular and m.ano == ano]  # fmt: skip
            linhas = darf.darfs(meses, darf.pagamentos(self.banco, titular), hoje, self.fiscais,
                                ano)  # fmt: skip
            return _ordenadas(linhas + self._darfs_carne_leao(titular, hoje, ano))

        return self._guardado(("darfs", titular, ano, hoje), calcular)

    def darfs_todos_os_anos(self) -> list[darf.LinhaDarf]:
        """DARFs do titular em todos os anos (pendências do painel), com a multa até hoje."""
        if not self.existe or self.titular is None:
            return []
        hoje, titular = self.agora().date(), self.titular

        def calcular() -> list[darf.LinhaDarf]:
            meses = [m for m in self.apuracao(hoje).meses if m.titular == titular]
            linhas = darf.darfs(meses, darf.pagamentos(self.banco, titular), hoje, self.fiscais)
            return _ordenadas(linhas + self._darfs_carne_leao(titular, hoje))

        return self._guardado(("darfs-todos", titular, hoje), calcular)

    def carne_leao(self) -> list[MesCarneLeao]:
        """Carnê-leão do dividendo de BDR do titular escolhido (todos os anos)."""
        if not self.existe or self.titular is None:
            return []
        return self._carne_leao(self.titular)

    def _carne_leao(self, titular: int) -> list[MesCarneLeao]:
        """Com o titular dado: o escolhido no topo pode mudar no meio de um cálculo que o usa."""

        def calcular() -> list[MesCarneLeao]:
            lista, _ = self.proventos_de(titular)
            return servico_carne_leao.calcular(self.banco, titular, lista, self.fiscais)

        return self._guardado(("carne-leao", titular), calcular)

    def _darfs_carne_leao(
        self, titular: int, hoje: date, ano: int | None = None
    ) -> list[darf.LinhaDarf]:
        meses = [m for m in self._carne_leao(titular) if ano is None or m.ano == ano]
        pagos = darf.pagamentos(self.banco, titular, darf.CARNE_LEAO)
        return darf.darfs_carne_leao(meses, pagos, hoje, self.fiscais, ano)

    # ------------------------------------------------------------- declaração anual (tela 14)
    def fichas_irpf(self) -> tuple[FichasIrpf | None, MapeamentoIrpf | None]:
        """As fichas do IRPF do titular e ano escolhidos (None se o exercício não tem
        mapeamento em data/irpf)."""
        d = self.dados_relatorio()
        return fichas(d), d.irpf

    def lancados(self) -> set[str]:
        if not self.existe or self.titular is None or self.ano is None:
            return set()
        return declaracao.lancados(self.banco, self.titular, self.ano)

    def marcar_lancado(self, chave: str, lancado: bool) -> None:
        if self.titular is None or self.ano is None:
            raise ExportacaoError("escolha o titular e o ano")
        declaracao.marcar(self.banco, self.titular, self.ano, chave, lancado, self.agora())

    def conferir_dirpf(self) -> declaracao.Conferencia | None:
        """Comparação com a DIRPF entregue do ano (PDF em <dados>/_dirpf), se houver."""
        escolhido = self.titular  # pode mudar enquanto as fichas são calculadas
        f, mapa = self.fichas_irpf()
        if f is None or mapa is None:
            return None
        cpf = self._cpf(escolhido)
        return declaracao.conferir(self.dados, f, mapa, codigo_atual(self.refs), cpf)

    def _cpf(self, escolhido: int | None) -> str:
        """CPF do titular (só para casar a DIRPF certa; sem recalcular relatórios)."""
        if escolhido is None:
            raise ExportacaoError("escolha o titular")
        with conectar(self.banco) as fabrica, fabrica() as s:
            titular = s.get(Titular, escolhido)
            if titular is None:
                raise ExportacaoError("titular não encontrado")
            return titular.cpf

    def propor_creditos_dirpf(self) -> tuple[list[declaracao.PropostaCredito], list[str]]:
        """JCP cujo crédito, pelas DIRPF entregues em <dados>/_dirpf (99.07), foi no ano anterior
        ao pagamento; o usuário confirma na tela de Proventos."""
        escolhido = self.titular  # pode mudar enquanto a consulta anda
        lista, _ = self.proventos()
        if not lista:
            return [], []
        info = info_ativos({p.codigo for p in lista}, self.refs, self.fiscais, self.pasta_refs)
        cnpjs = {t: i.cnpj for t, i in info.items() if i.cnpj}
        lidas, avisos = declaracao.declaracoes_lidas(self.dados, self._cpf(escolhido))
        return declaracao.propor_creditos(lista, cnpjs, lidas), avisos

    def confirmar_creditos(self, propostas: list[declaracao.PropostaCredito]) -> None:
        informar_creditos(self.banco, [(p.chave, p.credito) for p in propostas], self.agora())

    def proventos(self) -> tuple[list[Provento], list[str]]:
        """Proventos do titular escolhido (todos os anos) e os avisos."""
        if not self.existe or self.titular is None:
            return [], []
        return self.proventos_de(self.titular)

    def proventos_de(self, titular: int) -> tuple[list[Provento], list[str]]:
        """Proventos de um titular (todos os anos) e os avisos, guardados como os da tela."""
        return self._guardado(
            ("proventos", titular),
            lambda: proventos_banco(self.banco, self.fiscais, titular, self.pasta_refs),
        )

    def pendencias(self) -> list[Pendencia]:
        """O que o titular escolhido tem de resolver, em todos os anos (não depende do ano
        escolhido; só os itens com quantidade): DARF em atraso, arquivo com nota rejeitada, ativo
        fora do cálculo até hoje, proposta de evento a conferir e avisos da apuração; e, por
        último, programa ou tabelas desatualizados (tela Atualizações). Os arquivos rejeitados
        contam para todos: um arquivo rejeitado pode não ter titular conhecido."""
        if not self.existe or self.titular is None:
            return []
        titular = self.titular
        apuracao = self.apuracao(self.agora().date())
        atrasadas = [x for x in self.darfs_todos_os_anos()
                     if x.situacao is darf.Situacao.EM_ATRASO]  # fmt: skip
        anos = sorted({x.ano for x in atrasadas})
        antiga = min(((x.ano, x.mes) for x in atrasadas), default=None)
        avisos = apuracao.avisos_de(titular)
        anos_avisos = sorted({a for a in map(Apuracao.ano_do_aviso, avisos) if a is not None})
        itens = [
            _pendencia(len(atrasadas), "DARF em atraso", "DARFs em atraso", "/darf",
                       anos, ano=antiga[0] if antiga else None, darf=antiga),
            _pendencia(notas.depois_de(self.banco, titular, self.agora().date()),
                       f"nota {FUTURA}", f"notas {FUTURA}", "/notas"),
            _pendencia(len(notas.arquivos_incompletos(self.banco)), "arquivo com nota rejeitada",
                       "arquivos com nota rejeitada", "/importar"),
            _pendencia(len(nota_manual.sobrepostas(self.banco, titular)),
                       "nota manual com nota do PDF no mesmo dia",
                       "notas manuais com nota do PDF no mesmo dia", "/notas"),
            _pendencia(termo_informado.sem_contrato(self.banco, titular),
                       "data de termo sem a nota do contrato", "datas de termo sem a nota do "
                       "contrato", "/cadastros"),
            _pendencia(len({i.ativo for i in apuracao.isolados if i.titular == titular}),
                       "ativo fora do cálculo (falta evento)",
                       "ativos fora do cálculo (falta evento)", "/eventos"),
            _pendencia(sum(p.a_conferir for p in self.propostas()),
                       "proposta de evento para conferir", "propostas de evento para conferir",
                       "/eventos"),
            _pendencia(len(eventos.bonificacoes_sem_custo(self.banco, titular)),
                       "bonificação sem custo atribuído", "bonificações sem custo atribuído",
                       "/eventos"),
            _pendencia(len(self.ativos_que_sairam()), "ativo na carteira que parou de negociar",
                       "ativos na carteira que pararam de negociar", "/eventos"),
            _pendencia(sum(len(m.sem_informe) for m in self.carne_leao()),
                       f"dividendo {SEM_INFORME}", f"dividendos {SEM_INFORME}", "/proventos"),
            _pendencia(len(avisos), "aviso da apuração para conferir",
                       "avisos da apuração para conferir", "/apuracao", anos_avisos,
                       ano=anos_avisos[-1] if anos_avisos else None),
            *(Pendencia(1, texto, "/atualizacoes", contar=False)
              for texto in self.atualizacoes().avisos),
        ]  # fmt: skip
        return [p for p in itens if p.quantidade]

    def lancar_eventos_automaticos(self, todos: bool = False) -> eventos.ResultadoLote:
        """Lança os eventos que não pedem nada ao usuário (desdobramento, grupamento e bonificação
        com custo publicado); com ``todos``, de todos os titulares (depois de uma importação)."""
        if not self.existe or (self.titular is None and not todos):
            return eventos.ResultadoLote((), ())
        alvos = [t.id for t in self.titulares()] if todos else [self.titular]
        ids: list[int] = []
        recusadas: list[tuple[str, str]] = []
        for titular in alvos:
            if titular is not None:
                r = eventos.lancar_automaticos(self.banco, titular, self.refs, self.fiscais,
                                               self.pasta_refs, self.agora().date())  # fmt: skip
                ids.extend(r.ids)
                recusadas.extend(r.recusadas)
        if ids:
            self.invalidar()
        return eventos.ResultadoLote(tuple(ids), tuple(recusadas))

    def ativos_que_sairam(self) -> list[saidas.AtivoQueSaiu]:
        """Posições do titular em ativo que parou de negociar na bolsa (falta evento?)."""
        if not self.existe or self.titular is None:
            return []
        posicoes, _ = self.carteira(self.agora().date(), Visao.TITULAR)
        return saidas.ativos_que_sairam(posicoes, self.titular, self.pasta_refs,
                                        eventos.ignoradas(self.banco, self.titular))  # fmt: skip

    def senhas_pdf(self) -> list[str]:
        """Senhas para abrir PDF protegido: as informadas nesta execução (tela Importar) e as
        do começo do CPF dos titulares cadastrados."""
        cpfs: list[str] = []
        if self.existe:
            with conectar(self.banco) as fabrica, fabrica() as s:
                cpfs = [t.cpf for t in repo.titulares(s)]
        return [*self.senhas_informadas, *senhas_do_cpf(cpfs)]

    def importou(self, backup: Path | None, origem: str, texto: str) -> None:
        """Guarda a importação recém-terminada (com os eventos dela) para o botão Desfazer."""
        self.importacao = manutencao.importacao_feita(
            self.banco, backup, origem, texto, self.agora()
        )

    def desfazer_importacao(self, feita: manutencao.ImportacaoFeita) -> None:
        manutencao.desfazer_importacao(self.banco, feita, self.agora())
        self.importacao = None
        self.invalidar()
        self.escolher_padrao(self.agora().date())

    def propostas(self) -> list[eventos.Proposta]:
        """Eventos sugeridos pela movimentação da B3 e pelo pacote público (tela 7); recalcula
        quando o banco muda (lançar ou ignorar grava no banco) ou vira o dia (o evento anunciado
        passa a valer)."""
        if not self.existe or self.titular is None:
            return []
        titular, pasta, hoje = self.titular, self.pasta_refs, self.agora().date()
        return self._guardado(
            ("propostas", titular, pasta, hoje),
            lambda: eventos.propostas(self.banco, titular, self.refs, self.fiscais, pasta,
                                      base=self.entradas(), hoje=hoje),
        )  # fmt: skip

    def conciliacoes(self) -> list[conciliacao.Conciliacao]:
        """B3 x COIR em cada data com posição da B3 importada (titular escolhido)."""
        if not self.existe or self.titular is None:
            return []
        titular = self.titular

        def calcular() -> list[conciliacao.Conciliacao]:
            saida: list[conciliacao.Conciliacao] = []
            anterior = None
            datas = conciliacao.datas_b3(self.banco, titular)
            carteiras = carteiras_banco(self.banco, self.refs, self.fiscais, datas,
                                        Visao.CORRETORA, base=self.entradas())  # fmt: skip
            with conectar(self.banco) as fabrica, fabrica() as s:
                for dia in datas:
                    saida.append(conciliacao.conciliar(
                        self.banco, self.refs, self.fiscais, titular, dia, anterior,
                        carteiras[dia], s))  # fmt: skip
                    anterior = dia
            return saida

        return self._guardado(("conciliacoes", titular), calcular)

    def datas_valor_mercado(self) -> list[date]:
        """As datas com relatório de posição da B3, da mais antiga à mais recente."""
        if not self.existe or self.titular is None:
            return []
        return self._datas_b3(self.titular)

    def _datas_b3(self, titular: int) -> list[date]:
        return self._guardado(("datas-b3", titular),
                              lambda: conciliacao.datas_b3(self.banco, titular))  # fmt: skip

    def carteira_mercado(self, dia: date) -> valor_mercado.CarteiraMercado | None:
        """A carteira pelo preço do relatório da B3 de `dia`; None se não há relatório da data."""
        if not self.existe or self.titular is None:
            return None
        return self._carteira_mercado(self.titular, dia)

    def _carteira_mercado(self, titular: int, dia: date) -> valor_mercado.CarteiraMercado | None:
        """Com o titular dado: o escolhido no topo pode mudar no meio de um cálculo que a usa."""
        if dia not in self._datas_b3(titular):
            return None
        return self._guardado(
            ("valor-mercado", titular, dia),
            lambda: valor_mercado.do_banco(self.banco, self.refs, self.fiscais, titular, dia,
                                           self.carteira(dia, Visao.TITULAR)[0]),
        )  # fmt: skip

    def painel_fiis(self, ate: date) -> fiis.PainelFii | None:
        """FIIs e Fiagros em `ate`: peso, recebido em 12 meses e rendimento sobre o custo."""
        if not self.existe or self.titular is None:
            return None
        titular = self.titular

        def calcular() -> fiis.PainelFii:
            carteiras = carteiras_banco(self.banco, self.refs, self.fiscais, fiis.datas(ate),
                                        Visao.TITULAR, base=self.entradas())  # fmt: skip
            do_titular = {d: [p for p in ps if p.titular == titular] for d, ps in carteiras.items()}
            isolados = {i.ticker for i in self.apuracao(ate).isolados if i.titular == titular}
            return fiis.painel(ate, do_titular, self.proventos_de(titular)[0], self.fiscais.tipos,
                               codigo_atual(self.refs), self._carteira_mercado(titular, ate),
                               isolados)  # fmt: skip

        return self._guardado(("fiis", titular, ate), calcular)

    def opcoes(self) -> list[derivativos.CicloOpcao]:
        """Ciclos das séries de opção do titular até o fim do ano escolhido (ou hoje)."""
        if not self.existe or self.titular is None:
            return []
        ate, titular = self.fim_do_ano(), self.titular

        def calcular() -> list[derivativos.CicloOpcao]:
            posicoes, _ = self.carteira(ate, Visao.TITULAR)
            objetos = derivativos.objetos(self.banco, self.refs)
            return derivativos.ciclos_opcoes(self.movimentos(ate, Visao.TITULAR), posicoes,
                                             titular, objetos, self.refs)  # fmt: skip

        return self._guardado(("opcoes", titular, ate), calcular)

    def futuros(self) -> derivativos.Futuros | None:
        """Futuros do titular até o fim do ano escolhido (ou hoje)."""
        if not self.existe or self.titular is None:
            return None
        ate, titular = self.fim_do_ano(), self.titular
        return self._guardado(
            ("futuros", titular, ate),
            lambda: derivativos.futuros_banco(
                self.banco, self.refs, self.fiscais, titular, ate, base=self.entradas()
            ),
        )


def _ordenadas(linhas: list[darf.LinhaDarf]) -> list[darf.LinhaDarf]:
    """Por competência; no mesmo mês, a de renda variável (6015) antes do carnê-leão (0190)."""
    return sorted(linhas, key=lambda x: (x.ano, x.mes, x.natureza != darf.RENDA_VARIAVEL))
