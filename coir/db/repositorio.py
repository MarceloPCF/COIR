"""Leitura e gravação dos cadastros e fatos. Sem commit: a transação é de quem chama (regra 8)."""

import hashlib
from collections import defaultdict
from collections.abc import Iterable, Iterator, Sequence
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from decimal import Decimal

from sqlalchemy import func, or_, select, tuple_
from sqlalchemy.orm import Session, selectinload

from coir.db.modelos import (
    DARF_RENDA_VARIAVEL,
    ArquivoImportado,
    Ativo,
    Conta,
    Corretora,
    CorretoraEscolhida,
    DarfPagamento,
    Etiqueta,
    NotaAnterior,
    NotaCorretagem,
    NotaCusto,
    Operacao,
    OperacaoEtiquetada,
    SerieOpcao,
    TickerHistorico,
    Titular,
)
from coir.domain.cpf import cpf_valido, so_digitos
from coir.domain.nota import ROTULO_AJUSTE, Cliente, NotaExtraida, OperacaoExtraida, Segmento
from coir.domain.referencias import RE_SERIE_OPCAO, TrocaTicker
from coir.erros import BancoError, ImportacaoError

UM_DIA = timedelta(days=1)


# ------------------------------------------------------------------------------------- titulares
def adicionar_titular(sessao: Session, cpf: str, nome: str) -> Titular:
    digitos = so_digitos(cpf)
    if not nome.strip():
        raise ImportacaoError("informe o nome do titular")
    if not cpf_valido(digitos):
        raise ImportacaoError("CPF inválido")
    if titular_por_cpf(sessao, digitos) is not None:
        raise ImportacaoError("titular já cadastrado com esse CPF")
    titular = Titular(cpf=digitos, nome=nome.strip())
    sessao.add(titular)
    sessao.flush()
    return titular


def titular_por_cpf(sessao: Session, cpf: str) -> Titular | None:
    return sessao.scalar(select(Titular).where(Titular.cpf == so_digitos(cpf)))


def renomear_titular(sessao: Session, id_titular: int, nome: str) -> Titular:
    titular = sessao.get(Titular, id_titular)
    if titular is None:
        raise ImportacaoError(f"titular {id_titular} não existe")
    if not nome.strip():
        raise ImportacaoError("nome vazio")
    titular.nome = nome.strip()
    return titular


def titulares(sessao: Session) -> list[Titular]:
    return list(sessao.scalars(select(Titular).order_by(Titular.nome, Titular.id)))


# ---------------------------------------------------------------------------- corretoras e contas
class ContaRecusada(ImportacaoError):
    """A nota não pode entrar nesta conta/titular (vira rejeição da nota, não do lote)."""


class Contas:
    """Corretoras, contas e titulares do lote, com cache. Nunca mistura CPFs.

    O titular de cada nota é o do CPF impresso nela (criado na hora, com o nome impresso, se
    ainda não existe). Sem CPF válido na nota: o dono da conta; conta nova usa o titular padrão
    (--titular ou o único do banco). Com --titular explícito, nota de outro CPF é recusada.
    """

    def __init__(self, sessao: Session, padrao: Titular | None, explicito: bool = False) -> None:
        self._sessao = sessao
        self._padrao = padrao
        self._explicito = explicito
        self._corretoras: dict[str, Corretora] = {}
        self._contas: dict[tuple[str, str], Conta] = {}
        self._por_cpf: dict[str, Titular] = {}
        self.criados: list[Titular] = []

    def _do_cpf(self, cpf: str) -> Titular | None:
        if cpf not in self._por_cpf:
            titular = titular_por_cpf(self._sessao, cpf)
            if titular is None:
                return None
            self._por_cpf[cpf] = titular
        return self._por_cpf[cpf]

    def _criar(self, cliente: Cliente) -> Titular:
        titular = adicionar_titular(self._sessao, cliente.cpf, cliente.nome or "Titular")
        self._por_cpf[cliente.cpf] = titular
        self.criados.append(titular)
        return titular

    def conta_da_nota(self, corretora: str, numero: str, cliente: Cliente | None) -> Conta:
        """Conta da nota, conferindo o titular (ContaRecusada se o CPF não bate). Titular novo só
        é criado junto com uma conta nova (nota recusada não deixa cadastro)."""
        dono = None if cliente is None else self._do_cpf(cliente.cpf)
        padrao = self._padrao
        outro_cpf = padrao is not None and (dono is None or dono.id != padrao.id)
        if cliente is not None and self._explicito and outro_cpf:
            raise ContaRecusada(f"nota da {corretora} é de outro CPF, não do titular de --titular")
        chave = (corretora, numero)
        conta = self._contas.get(chave) or self._buscar(corretora, numero)
        if conta is None:
            if cliente is not None:
                titular = dono or self._criar(cliente)
            elif padrao is not None:
                titular = padrao
            else:
                raise ContaRecusada(
                    f"conta nova ({corretora}) sem CPF válido na nota e sem titular definido: "
                    "informe --titular"
                )
            conta = Conta(corretora=self.corretora(corretora), numero=numero, titular=titular)
            self._sessao.add(conta)
            self._sessao.flush()
        else:
            esperado = dono if cliente is not None else (padrao if self._explicito else None)
            if (cliente is not None and dono is None) or (
                esperado is not None and conta.titular_id != esperado.id
            ):
                raise ContaRecusada(
                    f"conta da {corretora} já pertence a outro titular; importe esse arquivo no "
                    "titular dono da conta"
                )
        self._contas[chave] = conta
        return conta

    def _buscar(self, corretora: str, numero: str) -> Conta | None:
        c = self.corretora(corretora)
        return self._sessao.scalar(
            select(Conta).where(Conta.corretora_id == c.id, Conta.numero == numero)
        )

    def corretora(self, nome: str) -> Corretora:
        if nome not in self._corretoras:
            existente = self._sessao.scalar(select(Corretora).where(Corretora.nome == nome))
            if existente is None:
                existente = Corretora(nome=nome)
                self._sessao.add(existente)
                self._sessao.flush()
            self._corretoras[nome] = existente
        return self._corretoras[nome]


# ---------------------------------------------------------------------------------------- ativos
class Ativos:
    """Resolução (ticker, data) -> ativo pelo histórico de tickers, com cache do lote.

    Ticker sem vigência que cubra a data cria um ativo novo, com vigência a partir do dia seguinte
    ao último fim conhecido desse ticker (ou em aberto, se o ticker é inédito).
    """

    def __init__(self, sessao: Session) -> None:
        self._sessao = sessao
        self._por_ticker: dict[str, list[TickerHistorico]] = defaultdict(list)
        for linha in sessao.scalars(select(TickerHistorico)):
            self._por_ticker[linha.ticker].append(linha)

    def _novo_ativo(self) -> Ativo:
        ativo = Ativo()
        self._sessao.add(ativo)
        self._sessao.flush()
        return ativo

    def _adicionar(self, ativo: Ativo, ticker: str, inicio: date | None, fim: date | None) -> None:
        self._adicionar_id(ativo.id, ticker, inicio, fim)

    def _cobrindo(self, ticker: str, dia: date) -> TickerHistorico | None:
        linhas = [
            x
            for x in self._por_ticker.get(ticker, [])
            if (x.inicio is None or x.inicio <= dia) and (x.fim is None or dia <= x.fim)
        ]
        if len(linhas) > 1:
            raise BancoError(f"ticker {ticker} com vigências sobrepostas em {dia}")
        return linhas[0] if linhas else None

    def _lacuna(self, ticker: str, dia: date) -> tuple[date | None, date | None]:
        """Vigência livre do ticker em volta de ``dia``: do fim anterior ao início seguinte."""
        linhas = self._por_ticker.get(ticker, [])
        fins = [x.fim for x in linhas if x.fim is not None and x.fim < dia]
        inicios = [x.inicio for x in linhas if x.inicio is not None and x.inicio > dia]
        return (max(fins) + UM_DIA if fins else None, min(inicios) - UM_DIA if inicios else None)

    def ativo_id(self, ticker: str, dia: date) -> int:
        linha = self._cobrindo(ticker, dia)
        if linha is not None:
            return linha.ativo_id
        inicio, fim = self._lacuna(ticker, dia)
        anterior = self._da_troca(ticker, dia, fim)
        if anterior is not None:
            self._adicionar_id(anterior, ticker, inicio, fim)
            return anterior
        ativo = self._novo_ativo()
        self._adicionar(ativo, ticker, inicio, fim)
        return ativo.id

    def _da_troca(self, ticker: str, dia: date, fim: date | None) -> int | None:
        """Código novo usado antes da troca (a nota de 2008 com "ITAUBANCO PN" foi lida como ITUB4,
        mas até 19/05/2009 o código era ITAU4): se a vigência seguinte do ticker começa numa troca
        (outro código do mesmo ativo termina na véspera) e esse código cobre a data, é esse ativo,
        não um novo."""
        if fim is None:
            return None
        seguinte = self._cobrindo(ticker, fim + UM_DIA)
        if seguinte is None or seguinte.inicio is None:
            return None
        outros = (x for linhas in self._por_ticker.values() for x in linhas
                  if x.ativo_id == seguinte.ativo_id and x.ticker != ticker
                  and x.fim == seguinte.inicio - UM_DIA
                  and (x.inicio is None or x.inicio <= dia))  # fmt: skip
        return seguinte.ativo_id if any(outros) else None

    def sincronizar_trocas(self, trocas: Iterable[TrocaTicker]) -> bool:
        """Troca de código (data/trocas_ticker.csv): o ticker antigo até ``ate`` e o novo a partir
        do dia seguinte são o mesmo ativo. Idempotente; aceita troca em cadeia (A->B, depois B->C)
        e troca acrescentada depois de já haver operações gravadas (reatribui o ativo delas).
        Devolve se o histórico mudou."""
        mudou = False
        for t in self._com_series(trocas):
            inicio_novo = t.ate + UM_DIA
            antiga = self._cobrindo(t.ticker_impresso, t.ate)
            if antiga is not None and antiga.fim == t.ate:
                continue  # já sincronizada
            nova = self._cobrindo(t.ticker, inicio_novo)
            if (antiga is not None and antiga.fim is not None) or (
                nova is not None and nova.inicio is not None and nova.inicio != inicio_novo
            ):
                raise BancoError(
                    f"troca {t.ticker_impresso}->{t.ticker} em {t.ate} conflita com o histórico "
                    "de tickers (dois tickers trocados para o mesmo código? use evento corporativo)"
                )
            if antiga is not None:
                ativo_id = antiga.ativo_id
                antiga.fim = t.ate
            else:
                ativo_id = nova.ativo_id if nova is not None else self._novo_ativo().id
                inicio, _ = self._lacuna(t.ticker_impresso, t.ate)
                self._adicionar_id(ativo_id, t.ticker_impresso, inicio, t.ate)
            if nova is not None:
                nova.inicio, nova.ativo_id = inicio_novo, ativo_id
            else:
                _, fim = self._lacuna(t.ticker, inicio_novo)
                self._adicionar_id(ativo_id, t.ticker, inicio_novo, fim)
            mudou = True
        self._sessao.flush()
        if mudou:
            self._reatribuir_operacoes()
        return mudou

    def _com_series(self, trocas: Iterable[TrocaTicker]) -> Iterator[TrocaTicker]:
        """Cada troca do ativo-objeto vale também para as séries de opção já vistas com a raiz
        antiga (EMBRE790 até 31/10/2025 é a EMBJE790 de depois): a série comprada com um código e
        vendida com o outro é a mesma posição. Gerador: numa troca em cadeia, as séries criadas
        pela troca anterior já entram na seguinte."""
        for t in trocas:
            yield t
            antiga, nova = t.ticker_impresso[:4], t.ticker[:4]
            if antiga == nova:
                continue
            for serie in sorted(self._por_ticker):
                if (
                    serie[:4] == antiga
                    and RE_SERIE_OPCAO.match(serie)
                    and self._cobrindo(serie, t.ate)
                ):
                    yield TrocaTicker(ticker_impresso=serie, ticker=nova + serie[4:], ate=t.ate)

    def _adicionar_id(
        self, ativo_id: int, ticker: str, inicio: date | None, fim: date | None
    ) -> None:
        linha = TickerHistorico(ativo_id=ativo_id, ticker=ticker, inicio=inicio, fim=fim)
        self._sessao.add(linha)
        self._por_ticker[ticker].append(linha)

    def _reatribuir_operacoes(self) -> None:
        """O ativo da operação é derivado (ticker impresso + data): recalcula após mudar o
        histórico. O livro (o que a nota diz) não muda."""
        linhas = self._sessao.execute(
            select(Operacao, NotaCorretagem.data_pregao).join(NotaCorretagem)
        ).all()
        for op, dia in linhas:
            op.ativo_id = self.ativo_id(op.ticker_impresso, dia)
        self._sessao.flush()


def ativo_existente(sessao: Session, ticker: str, dia: date) -> int | None:
    """Ativo do ticker na data (vigência que cobre a data), sem criar."""
    for t in sessao.scalars(select(TickerHistorico).where(TickerHistorico.ticker == ticker)):
        if (t.inicio is None or t.inicio <= dia) and (t.fim is None or dia <= t.fim):
            return t.ativo_id
    return None


def ativo_pelo_codigo_antigo(sessao: Session, ticker: str, dia: date) -> int | None:
    """Ativo que usou ``ticker`` até antes de ``dia`` e trocou de código (ex.: VIIAL35, depois
    BHIAL35): o código antigo, escrito depois da troca, ainda é desse ativo."""
    ativos = {
        t.ativo_id
        for t in sessao.scalars(select(TickerHistorico).where(TickerHistorico.ticker == ticker))
        if t.fim is not None and t.fim < dia
    }
    vigentes = {
        t.ativo_id
        for t in sessao.scalars(select(TickerHistorico).where(TickerHistorico.ativo_id.in_(ativos)))
        if (t.inicio is None or t.inicio <= dia) and (t.fim is None or dia <= t.fim)
    }
    return next(iter(vigentes)) if len(vigentes) == 1 else None


# --------------------------------------------------------------------------------- séries de opção
def series(sessao: Session) -> dict[str, str]:
    return {s.serie: s.classe for s in sessao.scalars(select(SerieOpcao))}


def corretoras_escolhidas(sessao: Session) -> dict[str, str]:
    """Chave impressa na nota (código da B3 ou CNPJ) -> corretora escolhida pelo usuário."""
    return {c.chave: c.corretora for c in sessao.scalars(select(CorretoraEscolhida))}


def notas_da_corretora(sessao: Session, nome: str) -> int:
    """Quantas notas estão gravadas em contas da corretora com este nome."""
    consulta = select(func.count()).select_from(NotaCorretagem).join(Conta).join(Corretora)
    return sessao.scalar(consulta.where(Corretora.nome == nome)) or 0


def gravar_series(sessao: Session, novas: dict[str, str]) -> None:
    existentes = series(sessao)
    sessao.add_all(
        SerieOpcao(serie=s, classe=c) for s, c in sorted(novas.items()) if s not in existentes
    )


# ---------------------------------------------------------------------------------- arquivos/notas
CAMPOS_CONTEUDO = {"negocios_bovespa", "negocios_bmf", "resumo_bovespa", "resumo_bmf"}


def arquivo_por_sha(sessao: Session, sha256: str) -> ArquivoImportado | None:
    return sessao.scalar(select(ArquivoImportado).where(ArquivoImportado.sha256 == sha256))


def hash_conteudo(nota: NotaExtraida) -> str:
    """Hash do que a nota diz (negócios e resumo), sem arquivo/páginas: a mesma nota em outro PDF
    tem o mesmo hash."""
    return hashlib.sha256(nota.model_dump_json(include=CAMPOS_CONTEUDO).encode()).hexdigest()


def mesmo_conteudo(a: NotaExtraida, b: NotaExtraida) -> bool:
    """A mesma nota gerada de novo pela corretora em outro layout (ex.: XP, 2024 baixada em 2026):
    mesmos negócios e mesmo resumo; as linhas de custo valem só pelos valores não zerados
    (categoria e valor), sem rótulo, grupo nem ordem."""
    return _sem_layout(a) == _sem_layout(b)


def _sem_layout(nota: NotaExtraida) -> dict[str, object]:
    dados: dict[str, object] = nota.model_dump(include=CAMPOS_CONTEUDO)
    for chave in ("resumo_bovespa", "resumo_bmf"):
        resumo = dados.get(chave)
        if isinstance(resumo, dict):
            custos: list[dict[str, object]] = resumo["custos"]  # type: ignore[assignment]
            resumo["custos"] = sorted(
                (str(c["categoria"]), str(c["valor"]))
                for c in custos
                if c["valor"] != 0 and c["rotulo"] != ROTULO_AJUSTE
            )
    return dados


def nota_por_chave(
    sessao: Session, chave: tuple[str, str, str, date, Segmento]
) -> NotaCorretagem | None:
    corretora, conta, numero, data_pregao, segmento = chave
    return sessao.scalar(
        select(NotaCorretagem)
        .join(Conta)
        .join(Corretora)
        .where(
            Corretora.nome == corretora,
            Conta.numero == conta,
            NotaCorretagem.numero == numero,
            NotaCorretagem.data_pregao == data_pregao,
            NotaCorretagem.segmento == segmento.value,
        )
    )


def em_outra_conta(sessao: Session, nota: NotaExtraida, cpf: str) -> list[NotaCorretagem]:
    """As notas do titular com a mesma corretora, número, data e segmento, em outra conta."""
    consulta = (
        select(NotaCorretagem)
        .join(Conta)
        .join(Corretora)
        .join(Titular)
        .where(
            Corretora.nome == nota.corretora,
            Conta.numero != nota.conta,
            Titular.cpf == cpf,
            NotaCorretagem.numero == nota.numero,
            NotaCorretagem.data_pregao == nota.data_pregao,
            NotaCorretagem.segmento == nota.segmento.value,
        )
        .order_by(NotaCorretagem.id)
    )
    return list(sessao.scalars(consulta))


def gravar_nota(
    sessao: Session,
    nota: NotaExtraida,
    ops: Iterable[OperacaoExtraida],
    arquivo: ArquivoImportado,
    conta: Conta,
    ativos: Ativos,
) -> NotaCorretagem:
    resumo_b, resumo_f = nota.resumo_bovespa, nota.resumo_bmf
    if resumo_b is not None:
        valor, liquido, liquidacao = (
            resumo_b.valor_operacoes,
            resumo_b.liquido,
            resumo_b.data_liquidacao,
        )
        irrf, irrf_dt, custos = resumo_b.irrf, resumo_b.irrf_day_trade, resumo_b.custos
    elif resumo_f is not None:
        valor, liquido, liquidacao = resumo_f.valor_negocios.assinado, resumo_f.liquido, None
        irrf, irrf_dt, custos = resumo_f.irrf, resumo_f.irrf_day_trade, resumo_f.custos
    else:
        raise BancoError(f"nota {nota.numero} sem resumo")
    registro = NotaCorretagem(
        arquivo=arquivo,
        conta=conta,
        numero=nota.numero,
        data_pregao=nota.data_pregao,
        segmento=nota.segmento.value,
        paginas=",".join(map(str, nota.paginas)),
        hash_conteudo=hash_conteudo(nota),
        json_nota=nota.model_dump_json(),
        valor_operacoes=valor,
        custos_total=nota.custos_total,
        irrf=irrf,
        irrf_day_trade=irrf_dt,
        liquido=liquido.assinado,
        data_liquidacao=liquidacao,
        custos=[
            NotaCusto(
                ordem=i,
                rotulo=c.rotulo,
                categoria=str(c.categoria),
                grupo=str(c.grupo),
                valor=c.valor,
            )
            for i, c in enumerate(custos)
        ],
        operacoes=[_linha_operacao(i, o, ativos) for i, o in enumerate(ops)],
    )
    sessao.add(registro)
    return registro


def _linha_operacao(i: int, o: OperacaoExtraida, ativos: Ativos) -> Operacao:
    return Operacao(
        ordem=i,
        categoria=o.categoria,
        cv=o.cv,
        papel=o.papel,
        ticker_impresso=o.ticker_original,
        ativo_id=ativos.ativo_id(o.ticker_original, o.data),
        mercado=o.mercado,
        preco=o.preco,
        quantidade=o.quantidade,
        total=o.total,
        ativo_objeto=o.ativo_objeto,
        prazo_termo_dias=o.prazo_termo_dias,
    )


def notas_gravadas(sessao: Session) -> list[NotaCorretagem]:
    return list(
        sessao.scalars(
            select(NotaCorretagem).options(
                selectinload(NotaCorretagem.operacoes),
                selectinload(NotaCorretagem.conta).selectinload(Conta.corretora),
            )
        )
    )


def operacoes_gravadas(registro: NotaCorretagem) -> list[OperacaoExtraida]:
    return [_operacao(registro, o) for o in registro.operacoes]


PREFIXO_NOTA_MANUAL = "nota manual"  # nome do ArquivoImportado de uma nota digitada à mão


def nota_manual(arquivo: str) -> bool:
    """A nota foi digitada à mão? Pelo nome do ``ArquivoImportado``; um PDF que o usuário chamou de
    "nota manual.pdf" não é."""
    return arquivo.startswith(PREFIXO_NOTA_MANUAL) and not arquivo.lower().endswith(".pdf")


def manuais_no_dia(sessao: Session, conta_id: int, dia: date, segmento: str) -> list[str]:
    """Números das notas manuais da conta no dia e segmento (para avisar a nota do PDF igual)."""
    consulta = (
        select(NotaCorretagem.numero, ArquivoImportado.nome)
        .join(ArquivoImportado)
        .where(
            NotaCorretagem.conta_id == conta_id,
            NotaCorretagem.data_pregao == dia,
            NotaCorretagem.segmento == segmento,
            ArquivoImportado.nome.startswith(PREFIXO_NOTA_MANUAL),
        )
    )
    return [numero for numero, arquivo in sessao.execute(consulta) if nota_manual(arquivo)]


def notas_do_arquivo(sessao: Session, arquivo: ArquivoImportado) -> list[NotaCorretagem]:
    if arquivo.id is None:  # arquivo novo, ainda sem nenhuma nota
        return []
    consulta = select(NotaCorretagem).where(NotaCorretagem.arquivo_id == arquivo.id)
    return list(sessao.scalars(consulta))


def remover_nota(
    sessao: Session, registro: NotaCorretagem, motivo: str, mudou: str, agora: datetime
) -> "EtiquetasDaNota":
    """Só no reprocessamento pedido pelo usuário: guarda a versão atual em ``nota_anterior`` e
    apaga a nota, os custos e as operações. Devolve as etiquetas dela, para quem gravar a versão
    nova as levar (``levar_etiquetas``)."""
    etiquetas = etiquetas_da_nota(sessao, registro)
    sessao.add(
        NotaAnterior(
            arquivo_id=registro.arquivo_id, conta_id=registro.conta_id, numero=registro.numero,
            data_pregao=registro.data_pregao, segmento=registro.segmento,
            paginas=registro.paginas, json_nota=registro.json_nota, motivo=motivo, mudou=mudou,
            alterada_em=agora,
        )
    )  # fmt: skip
    for filho in (*registro.custos, *registro.operacoes):
        sessao.delete(filho)
    sessao.flush()
    sessao.delete(registro)
    sessao.flush()
    return etiquetas


def versoes_anteriores(sessao: Session, registro: NotaCorretagem) -> list[NotaAnterior]:
    """O que esta nota já foi, da versão mais recente à mais antiga: as trocadas têm a mesma
    chave; as removidas (lidas com outra chave) estão nas mesmas páginas do mesmo arquivo, no
    mesmo segmento."""
    mesma_chave = (
        (NotaAnterior.conta_id == registro.conta_id)
        & (NotaAnterior.numero == registro.numero)
        & (NotaAnterior.data_pregao == registro.data_pregao)
        & (NotaAnterior.segmento == registro.segmento)
    )
    consulta = (
        select(NotaAnterior)
        .where(or_(mesma_chave, NotaAnterior.arquivo_id == registro.arquivo_id))
        .options(selectinload(NotaAnterior.arquivo))
        .order_by(NotaAnterior.alterada_em.desc(), NotaAnterior.id.desc())
    )
    paginas = set(registro.paginas.split(","))
    # a nota manual tem um registro de arquivo só dela: toda versão dele é dela (corrigida com
    # outro número ou data, inclusive)
    manual = nota_manual(registro.arquivo.nome)
    return [
        v
        for v in sessao.scalars(consulta)
        if (v.conta_id, v.numero, v.data_pregao, v.segmento)
        == (registro.conta_id, registro.numero, registro.data_pregao, registro.segmento)
        or (manual and v.arquivo_id == registro.arquivo_id)
        or (
            v.motivo == "removida"
            and v.arquivo_id == registro.arquivo_id
            and v.segmento == registro.segmento
            and paginas & set(v.paginas.split(","))
        )
    ]


def darfs_pagas_desde(sessao: Session, titular: int, ano: int, mes: int) -> int:
    """Quantas DARFs de renda variável (6015) do titular foram pagas com competência em
    ``mes/ano`` ou depois (a DARF 0190 do carnê-leão não depende das notas)."""
    consulta = (
        select(func.count())
        .select_from(DarfPagamento)
        .where(
            DarfPagamento.titular_id == titular,
            DarfPagamento.codigo == DARF_RENDA_VARIAVEL,
            or_(
                DarfPagamento.ano > ano,
                (DarfPagamento.ano == ano) & (DarfPagamento.mes >= mes),
            ),
        )
    )
    return sessao.scalar(consulta) or 0


def substituir_operacoes(
    sessao: Session, registro: NotaCorretagem, ops: Iterable[OperacaoExtraida], ativos: Ativos
) -> None:
    """Operações são derivadas da nota (json_nota + data/): regrava quando a normalização muda."""
    etiquetas = etiquetas_da_nota(sessao, registro)
    for antiga in registro.operacoes:
        sessao.delete(antiga)
    sessao.flush()
    sessao.expire(registro, ["operacoes"])
    registro.operacoes.extend(_linha_operacao(i, o, ativos) for i, o in enumerate(ops))
    sessao.flush()
    levar_etiquetas(sessao, etiquetas, [registro])


# -------------------------------------------------------------------------------------- etiquetas
# conta, número, pregão, segmento, ticker impresso, C/V e categoria (ver OperacaoEtiquetada)
ChaveOperacao = tuple[int, str, date, str, str, str, str]


def chave_da_marca(marca: OperacaoEtiquetada) -> ChaveOperacao:
    return (marca.conta_id, marca.numero, marca.data_pregao, marca.segmento, marca.ticker,
            marca.cv, marca.categoria)  # fmt: skip


def _chave_operacao(nota: NotaCorretagem, o: Operacao) -> ChaveOperacao:
    return (nota.conta_id, nota.numero, nota.data_pregao, nota.segmento, o.ticker_impresso, o.cv,
            o.categoria)  # fmt: skip


@dataclass(frozen=True)
class EtiquetasDaNota:
    """As marcas de uma nota que vai ser regravada e, para cada uma, os negócios (sentido, preço e
    quantidade) que ela marcava."""

    marcas: tuple[tuple[OperacaoEtiquetada, frozenset[tuple[str, Decimal, Decimal]]], ...] = ()


def etiquetas_da_nota(sessao: Session, registro: NotaCorretagem) -> EtiquetasDaNota:
    marcas = sessao.scalars(
        select(OperacaoEtiquetada).where(
            OperacaoEtiquetada.conta_id == registro.conta_id,
            OperacaoEtiquetada.numero == registro.numero,
            OperacaoEtiquetada.data_pregao == registro.data_pregao,
            OperacaoEtiquetada.segmento == registro.segmento,
        )
    )
    return EtiquetasDaNota(tuple(
        (m, frozenset((o.cv, o.preco, o.quantidade) for o in registro.operacoes
                      if _chave_operacao(registro, o) == chave_da_marca(m)))
        for m in marcas
    ))  # fmt: skip


def levar_etiquetas(
    sessao: Session, etiquetas: EtiquetasDaNota, novas: Sequence[NotaCorretagem]
) -> None:
    """Passa as marcas da versão antiga da nota para a nova, quando a releitura mudou o que as
    identifica (conta, número, data, código ou day trade): pela mesma operação ou, se o código era
    outro, pelo negócio de mesmo sentido, preço e quantidade. A que não acha a operação continua
    gravada: a tela mostra, e ela volta a valer se a operação voltar."""
    if not etiquetas.marcas:
        return
    sessao.flush()
    # a de mesma categoria escolhe primeiro; a que mudou de comum para day trade, o que sobrar
    tipos = {(o.ticker_impresso, o.cv, o.categoria) for n in novas for o in n.operacoes}
    em_ordem = sorted(etiquetas.marcas, key=lambda x: (
        x[0].ticker, x[0].cv, x[0].categoria) not in tipos)  # fmt: skip
    for marca, negocios in em_ordem:
        if not negocios:  # já estava sem operação antes: não passa para outra
            continue
        titular = sessao.scalar(select(Etiqueta.titular_id).where(Etiqueta.id == marca.etiqueta_id))
        pares = [(n, o) for n in novas if n.conta.titular_id == titular for o in n.operacoes]
        mesmas = [(n, o) for n, o in pares
                  if (o.ticker_impresso, o.cv) == (marca.ticker, marca.cv)]  # fmt: skip
        achadas = (
            [(n, o) for n, o in mesmas if o.categoria == marca.categoria]
            or mesmas
            or [(n, o) for n, o in pares if (o.cv, o.preco, o.quantidade) in negocios]
        )
        if len({o.ticker_impresso for _, o in achadas}) > 1:
            continue  # negócios iguais de dois ativos: não há como saber qual era
        chaves = list(dict.fromkeys(_chave_operacao(n, o) for n, o in achadas))
        if not chaves or chave_da_marca(marca) in chaves:
            continue
        colunas = tuple_(
            OperacaoEtiquetada.conta_id, OperacaoEtiquetada.numero, OperacaoEtiquetada.data_pregao,
            OperacaoEtiquetada.segmento, OperacaoEtiquetada.ticker, OperacaoEtiquetada.cv,
            OperacaoEtiquetada.categoria,
        )  # fmt: skip
        ocupadas = {chave_da_marca(m) for m in sessao.scalars(
            select(OperacaoEtiquetada).where(colunas.in_(chaves)))}  # fmt: skip
        for i, chave in enumerate(c for c in chaves if c not in ocupadas):
            alvo = marca if i == 0 else OperacaoEtiquetada(etiqueta_id=marca.etiqueta_id)
            (alvo.conta_id, alvo.numero, alvo.data_pregao, alvo.segmento, alvo.ticker, alvo.cv,
             alvo.categoria) = chave  # fmt: skip
            sessao.add(alvo)
        sessao.flush()


def _operacao(nota: NotaCorretagem, o: Operacao) -> OperacaoExtraida:
    return OperacaoExtraida.model_validate(
        dict(
            corretora=nota.conta.corretora.nome,
            conta=nota.conta.numero,
            nota=nota.numero,
            data=nota.data_pregao,
            categoria=o.categoria,
            cv=o.cv,
            papel=o.papel,
            mercado=o.mercado,
            preco=o.preco,
            quantidade=o.quantidade,
            total=o.total,
            ativo_objeto=o.ativo_objeto,
            prazo_termo_dias=o.prazo_termo_dias,
            ticker_impresso=o.ticker_impresso if o.ticker_impresso != o.papel else None,
        )
    )


def carregar_notas(
    sessao: Session, titular: int | None = None, ano: int | None = None
) -> list[tuple[NotaExtraida, list[OperacaoExtraida]]]:
    """Notas gravadas (como extraídas) e suas operações, na ordem de pregão e de gravação;
    opcionalmente só as de um titular e de um ano."""
    consulta = (
        select(NotaCorretagem)
        .options(
            selectinload(NotaCorretagem.operacoes),
            selectinload(NotaCorretagem.conta).selectinload(Conta.corretora),
        )
        .order_by(NotaCorretagem.data_pregao, NotaCorretagem.id)
    )
    if titular is not None:
        consulta = consulta.join(Conta).where(Conta.titular_id == titular)
    if ano is not None:
        consulta = consulta.where(
            NotaCorretagem.data_pregao >= date(ano, 1, 1),
            NotaCorretagem.data_pregao <= date(ano, 12, 31),
        )
    notas = sessao.scalars(consulta)
    return [
        (NotaExtraida.model_validate_json(n.json_nota), [_operacao(n, o) for o in n.operacoes])
        for n in notas
    ]


def contagens(sessao: Session) -> dict[str, int]:
    """Linhas por tabela (para conferir que a reimportação não mudou nada)."""
    tabelas = (Titular, Corretora, Conta, Ativo, TickerHistorico, SerieOpcao, ArquivoImportado,
               NotaCorretagem, NotaCusto, Operacao)  # fmt: skip
    return {
        t.__tablename__: sessao.scalar(select(func.count()).select_from(t)) or 0 for t in tabelas
    }
