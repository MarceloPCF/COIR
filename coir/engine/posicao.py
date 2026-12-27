"""Posição de um ativo pelo custo médio ponderado (IN RFB 1.585/2015 art. 58: custo médio de
aquisição; custos da compra integram o custo, os da venda reduzem a alienação).

Posição comprada: quantidade > 0 e custo > 0. Vendida (venda a descoberto, lançamento de opção):
quantidade < 0 e custo < 0 (= receita da venda); o resultado sai na recompra ou no vencimento.
A venda não muda o PM; a posição zerada não guarda resto de custo.

Ações de PME (IN 1.585 art. 69-A §4º): a posição guarda à parte a quantidade e o custo do lote
isento; o lote tributado é a diferença. Cada lote tem o seu PM até o fim da isenção.
"""

from dataclasses import dataclass, field
from datetime import date
from decimal import ROUND_CEILING, ROUND_FLOOR, Decimal

from coir.domain.fiscal import ZERO

CASAS_QUANTIDADE = Decimal("1E-8")


def proporcao_isenta(quantidade: Decimal, isenta: Decimal, total: Decimal) -> Decimal:
    """As ações isentas de `quantidade`, tiradas de um `total` com `isenta` delas: com 8 casas,
    arredondada para baixo (não sobra isenção a mais)."""
    if quantidade == total:
        return isenta
    return (quantidade * isenta / total).quantize(CASAS_QUANTIDADE, rounding=ROUND_FLOOR)


@dataclass
class Baixa:
    resultado: Decimal = ZERO
    custo_baixa: Decimal = ZERO  # parte do custo (ou da receita, se vendida) que saiu


@dataclass
class Posicao:
    quantidade: Decimal = ZERO
    custo: Decimal = ZERO
    descoberto_desde: date | None = None  # venda a descoberto que abriu a posição vendida
    # quantidade vendida a descoberto em cada mês (1º dia do mês), para o limite de isenção da
    # recompra: cada mês decide a parte dele (critério proporcional, decisão de 01/12/2026)
    descoberto_meses: dict[date, Decimal] = field(default_factory=dict[date, Decimal])
    # mês da custódia inicial de posição vendida -> as vendas ficaram no limite de isenção? (o que o
    # usuário informou: essas vendas não estão no livro)
    descoberto_declarado: dict[date, bool] = field(default_factory=dict[date, bool])
    pme_ate: date | None = None  # lote isento de PME: vendas isentas até a data
    pme_media: Decimal | None = None  # média dos 30 pregões do fim da isenção (Lei 13.043 art. 17)
    isento_quantidade: Decimal = ZERO  # parte da posição no lote isento de PME
    isento_custo: Decimal = ZERO

    @property
    def pm(self) -> Decimal:
        return ZERO if self.quantidade == 0 else self.custo / self.quantidade

    def _parte(self, quantidade: Decimal) -> Decimal:
        """Custo proporcional de `quantidade` (em módulo) da posição atual."""
        if quantidade == abs(self.quantidade):
            return self.custo
        return self.custo * quantidade / abs(self.quantidade)

    def _sair(self, quantidade: Decimal, custo: Decimal) -> None:
        self.quantidade -= quantidade if self.quantidade > 0 else -quantidade
        self.custo = ZERO if self.quantidade == 0 else self.custo - custo

    def comprar(self, quantidade: Decimal, valor: Decimal) -> Baixa:
        """Compra de `quantidade` por `valor` (bruto + custos). Cobre vendida antes de abrir."""
        baixa = Baixa()
        if self.quantidade < 0:
            cobre = min(quantidade, -self.quantidade)
            receita = self._parte(cobre)  # negativa
            custo_cobertura = valor if cobre == quantidade else valor * cobre / quantidade
            baixa = Baixa(resultado=-receita - custo_cobertura, custo_baixa=-receita)
            self._sair(cobre, receita)
            quantidade, valor = quantidade - cobre, valor - custo_cobertura
        if quantidade:
            self.quantidade += quantidade
            self.custo += valor
        return baixa

    def _meses_em(self, vendida: Decimal) -> None:
        """Reescala a quantidade de cada mês para somar `vendida` (a posição vendida real): um
        evento ou uma transferência muda a quantidade sem passar por aqui, e a proporção entre os
        meses é o que vale."""
        total = sum(self.descoberto_meses.values(), ZERO)
        if vendida <= 0 or total <= 0:
            self.descoberto_meses.clear()
        elif total != vendida:
            for mes, q in self.descoberto_meses.items():
                self.descoberto_meses[mes] = vendida * q / total

    def abrir_descoberto(self, dia: date, antes: Decimal) -> None:
        """Depois de uma venda: a parte que aumentou a posição vendida fica no mês da venda."""
        self._meses_em(max(-antes, ZERO))  # comprada antes: posição vendida nova, nada herdado
        nova = -self.quantidade - max(-antes, ZERO)
        if nova > 0:
            mes = date(dia.year, dia.month, 1)
            self.descoberto_meses[mes] = self.descoberto_meses.get(mes, ZERO) + nova

    def abrir_vendida_da_custodia(self, dia: date, antes: Decimal, no_limite: bool) -> None:
        """Depois de somar a posição vendida da custódia inicial: a parte dela não segue a soma das
        vendas do mês, que o livro não tem, e sim o que o usuário informou. Duas contas com
        respostas diferentes: fora do limite (leitura conservadora)."""
        mes = date(dia.year, dia.month, 1)
        self.abrir_descoberto(dia, antes)
        self.descoberto_desde = self.descoberto_desde or dia
        self.descoberto_declarado[mes] = self.descoberto_declarado.get(mes, True) and no_limite

    def cobrir_descoberto(self, quantidade: Decimal) -> dict[date, Decimal]:
        """Antes de uma compra: a fração de cada mês na posição vendida (a recompra se reparte
        assim) e o que resta de cada mês depois dela, na mesma proporção. Vazio se não está
        vendida ou se não há venda registrada por mês."""
        vendida = -self.quantidade
        total = sum(self.descoberto_meses.values(), ZERO)
        if vendida <= 0 or total <= 0:
            self.descoberto_meses.clear()
            return {}
        partes = {mes: q / total for mes, q in self.descoberto_meses.items()}
        restante = vendida - min(quantidade, vendida)
        self.descoberto_meses = {mes: restante * f for mes, f in partes.items()} if restante else {}
        return partes

    def vender(self, quantidade: Decimal, valor: Decimal) -> Baixa:
        """Venda de `quantidade` por `valor` (bruto - custos). Zera comprada antes de vender a
        descoberto."""
        baixa = Baixa()
        if self.quantidade > 0:
            fecha = min(quantidade, self.quantidade)
            custo = self._parte(fecha)
            alienacao = valor if fecha == quantidade else valor * fecha / quantidade
            baixa = Baixa(resultado=alienacao - custo, custo_baixa=custo)
            self._sair(fecha, custo)
            quantidade, valor = quantidade - fecha, valor - alienacao
        if quantidade:
            self.quantidade -= quantidade
            self.custo -= valor
        return baixa

    def vender_lote(self, quantidade: Decimal, valor: Decimal, custo: Decimal) -> Baixa:
        """Venda de um lote com custo próprio de dentro da posição comprada (ação do termo vendida
        na data da liquidação, pelo preço a termo: IN 1.585 art. 62 I); o resto da posição fica com
        o custo que sobra."""
        self._sair(quantidade, custo)
        return Baixa(resultado=valor - custo, custo_baixa=custo)

    def baixar_sem_resultado(self, quantidade: Decimal) -> Decimal:
        """Tira `quantidade` (em módulo) da posição e devolve o custo correspondente (com sinal):
        opção exercida (o prêmio vai para o ativo-objeto) e transferência entre contas."""
        custo = self._parte(quantidade)
        self._sair(quantidade, custo)
        return custo

    def ajustar(self, quantidade: Decimal, custo: Decimal) -> None:
        """Evento corporativo: soma quantidade e custo (com sinal), sem resultado."""
        self.quantidade += quantidade
        self.custo = ZERO if self.quantidade == 0 else self.custo + custo

    # ------------------------------------------------------------------ lote isento de PME
    def isento_em(self, dia: date) -> bool:
        return self.isento_quantidade > 0 and self.pme_ate is not None and dia <= self.pme_ate

    def somar_isento(self, quantidade: Decimal, custo: Decimal, ate: date,
                     media: Decimal | None) -> None:  # fmt: skip
        """Marca como isenta uma parte que já entrou na posição."""
        self.isento_quantidade += quantidade
        self.isento_custo += custo
        self.pme_ate, self.pme_media = ate, self.pme_media or media

    def parte_isenta(self, quantidade: Decimal) -> Decimal:
        """Quanto de `quantidade` é do lote isento, na proporção dele. Em 8 casas: com a dízima
        da divisão, os dois lotes deixariam de somar a posição."""
        return proporcao_isenta(quantidade, self.isento_quantidade, self.quantidade)

    def _limpar_isento(self) -> None:
        if self.isento_quantidade == 0:
            self.isento_custo, self.pme_ate, self.pme_media = ZERO, None, None

    def tirar_isento(self, quantidade: Decimal) -> Decimal:
        """Tira `quantidade` do lote isento e devolve o custo dela (a posição não muda aqui)."""
        if quantidade == self.isento_quantidade:
            custo = self.isento_custo
        else:
            custo = self.isento_custo * quantidade / self.isento_quantidade
        self.isento_quantidade -= quantidade
        self.isento_custo -= custo
        self._limpar_isento()
        return custo

    def custo_do_termo(self, lote: "Posicao", quantidade: Decimal) -> Decimal:
        """Tira `quantidade` do `lote` do termo liquidado no dia e devolve o custo que sai desta
        posição com ela (quem chama dá a baixa, por ``vender_lote``).

        Custo: o preço a termo (IN 1.585 art. 62 I), nunca acima do que resta na posição, e todo o
        que resta se a venda a zera. O exercício e a venda a termo do dia saem antes, pelo PM, e já
        levaram parte do custo do termo: o mesmo custo não é baixado duas vezes, nem some.

        Lote isento de PME: a compra a termo na janela entrou nele também, e as ações vendidas aqui
        (tributadas na linha do termo) saem dele, com o custo que levaram (art. 69-A §4º, controle
        separado). Termo elegível e não elegível no mesmo dia: proporcional, com a parte tirada do
        lote isento arredondada para cima (não sobra isenção a mais)."""
        isento = isento_custo = ZERO
        if lote.isento_quantidade:
            inteira = quantidade == quantidade.to_integral_value()
            parte = (quantidade * lote.isento_quantidade / lote.quantidade).quantize(
                Decimal(1) if inteira else CASAS_QUANTIDADE, rounding=ROUND_CEILING
            )
            isento = min(parte, quantidade, lote.isento_quantidade)
            isento_custo = lote.tirar_isento(isento)
        custo = min(lote.baixar_sem_resultado(quantidade), self.custo)
        if quantidade == self.quantidade:
            custo = self.custo
        if self.isento_quantidade:
            # depois da baixa, o lote isento não passa da posição, em quantidade nem em custo
            fica, fica_custo = self.quantidade - quantidade, self.custo - custo
            isento = max(min(isento, self.isento_quantidade), self.isento_quantidade - fica)
            isento_custo = max(min(isento_custo, self.isento_custo), self.isento_custo - fica_custo)
            if self.isento_quantidade - isento == fica:  # só resta o lote isento: o custo é dele
                isento_custo = self.isento_custo - fica_custo
            self.isento_quantidade -= isento
            self.isento_custo -= isento_custo
            self._limpar_isento()
        return custo

    def vender_isento(self, quantidade: Decimal, valor: Decimal) -> Baixa:
        return self.vender_lote(quantidade, valor, self.tirar_isento(quantidade))

    def vender_tributado(self, quantidade: Decimal, valor: Decimal) -> Baixa:
        """Venda de dentro do lote tributado, pelo PM dele, com o lote isento na mesma posição."""
        tem = self.quantidade - self.isento_quantidade
        total = self.custo - self.isento_custo
        custo = total if quantidade == tem else total * quantidade / tem
        return self.vender_lote(quantidade, valor, custo)

    def lote_ficaria_negativo(self, custo: Decimal) -> bool:
        """A redução de capital (`custo` negativo), repartida pela quantidade, passa do custo de um
        dos lotes, sem zerar o da posição inteira?"""
        if not self.isento_quantidade or custo >= 0 or self.custo + custo == 0:
            return False
        isento = self.isento_custo + custo * self.isento_quantidade / self.quantidade
        return min(isento, self.custo + custo - isento) < -CASAS_QUANTIDADE

    def repartir_isento(self, quantidade: Decimal, custo: Decimal) -> None:
        """Desdobramento, grupamento e redução de capital atingem os dois lotes pela quantidade.
        Chamar antes de `ajustar`."""
        if self.isento_quantidade and self.quantidade:
            if self.custo + custo == 0:  # custo zerado: nenhum lote fica com custo do outro
                self.isento_custo = ZERO
            else:
                self.isento_custo += custo * self.isento_quantidade / self.quantidade
            self.isento_quantidade = self.parte_isenta(self.quantidade + quantidade)

    def fim_da_isencao(self) -> Decimal:
        """Lei 13.043/2014 art. 17 §6º: o lote isento sobe ao maior entre o custo pago e quantidade
        x média dos 30 pregões, e os lotes se fundem num PM só (art. 58). Devolve o aumento."""
        media = self.pme_media
        aumento = ZERO
        if media is not None:
            aumento = max(self.isento_quantidade * media - self.isento_custo, ZERO)
        self.custo += aumento
        self.isento_quantidade = ZERO
        self._limpar_isento()
        return aumento

    def virar_po(self) -> Baixa:
        """Vencimento sem exercício: titular perde o custo; lançador ganha a receita."""
        baixa = Baixa(resultado=-self.custo, custo_baixa=self.custo)
        self.quantidade, self.custo = ZERO, ZERO
        return baixa
