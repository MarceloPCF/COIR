# Proventos

![Proventos (banco de demonstração)](../imagens/proventos.png)

Dividendos, JCP, rendimentos de FII, reembolsos de BTC e atualizações pela Selic, lidos da movimentação da B3 (Importar › Planilhas da B3) e separados como no IRPF (isentos, código 09; tributação exclusiva, código 10). O JCP creditado num ano e pago no seguinte entra no ano do crédito (data com da B3, ou a data que você informar). Reembolsos de BTC sem origem identificada podem ser marcados como dividendo ou JCP.

**Data do crédito do JCP:** o JCP é declarado no ano do crédito, que pode ser o anterior ao do pagamento. A data vem da B3 quando ela cobre o pagamento; sem ela, o COIR só percebe o crédito no ano anterior pela mudança de alíquota. Corrija pela data do informe de rendimentos da empresa, ou use **Propor pela DIRPF**, que compara com o JCP a receber (99.07) das declarações entregues, em PDF, na subpasta `_dirpf` da pasta de dados.

**Gráfico do ano:** as barras empilham, mês a mês, o valor líquido de cada espécie de provento, cada uma com a sua cor; a legenda lista só as espécies que o ano tem. Clique numa barra para ver nos cartões e na tabela só aquele mês, e em **Ver o ano todo** para voltar. O gráfico acompanha o tema claro ou escuro.

**Rendimentos de ETF:** o rendimento distribuído por ETF de renda fixa, e por ETF de ações desde 2024, tem imposto retido na fonte e vai para a ficha de tributação exclusiva, código 06, pelo valor líquido que a B3 creditou. O informe do administrador do fundo prevalece. O rendimento de ETF de ações de antes de 2024 fica só listado, com aviso.

**Fundos sem isenção dos rendimentos:** o rendimento de FII e Fiagro é isento só se o fundo tem o mínimo de cotistas (50 até 2023, 100 desde 2024), as cotas são negociadas só em bolsa e você não tem 10% ou mais das cotas ou dos rendimentos (e, desde 2024, as pessoas ligadas a você não somam 30% ou mais). Sem esses requisitos, o fundo retém 20% de imposto e o rendimento vai para a ficha de tributação exclusiva, código 06, pelo valor líquido e com o CNPJ do fundo. O COIR faz isso sozinho quando a movimentação da B3 mostra o imposto retido e com o Fiagro anterior a 11/06/2021. Quando você sabe que não cumpre um requisito, marque o fundo na seção **Fundos sem isenção dos rendimentos**: escolha o fundo, a data inicial (a do primeiro rendimento anunciado quando o requisito já não era cumprido), a final se houver, e o motivo. Se o fundo marcado pagou sem reter, o COIR avisa o imposto que devia ter sido retido: quem responde por ele é o fundo; procure o administrador. Você não paga DARF. O ganho na venda das cotas não muda.

**Dividendo de BDR (carnê-leão):** não é isento. É rendimento do exterior: vai ao carnê-leão no mês do recebimento (DARF 0190) e à declaração anual. A B3 mostra só o valor líquido em R$, já sem o imposto retido no exterior, o IOF e a tarifa do banco depositário. Por isso a seção **Dividendos de BDR · carnê-leão** pede, para cada crédito, o **bruto** e o **imposto retido** em US$, como estão no informe do banco depositário, e o país da fonte (EUA ou outro país com acordo ou reciprocidade, ou país sem acordo). Enquanto falta o informe de um crédito, o mês fica sem cálculo, e as Pendências avisam.

Com os informes, cada mês mostra o carnê-leão, a DARF 0190 e o vencimento (último dia útil do mês seguinte). Abra o mês para ver **Como foi calculado**:

1. a soma em US$ do mês e o dólar de compra do último dia útil da 1ª quinzena do mês anterior;
2. a tabela mensal, com o desconto simplificado desde 05/2023 e a redução da Lei 15.270 desde 2026;
3. o imposto pago no exterior compensado, até o imposto do mês, quando o país tem acordo ou reciprocidade. A sobra passa para os meses seguintes do mesmo ano e depois para a declaração.

A DARF abaixo de R$ 10 acumula para o mês seguinte. Se no mesmo mês você teve outros rendimentos do carnê-leão (aluguel, pensão, trabalho sem vínculo), informe o total em **Outros rendimentos do carnê-leão no mês (R$)**: a DARF 0190 é uma só por mês e sai com tudo. O campo aparece só nos meses com dividendo de BDR; o carnê-leão de um mês sem BDR fica no Carnê-Leão Web. O COIR usa só o desconto simplificado. Com outras deduções (dependentes, pensão paga, previdência, livro-caixa), use o Carnê-Leão Web da Receita. O pagamento é registrado na tela [DARF](darf.md), na linha do código 0190. Carnê-leão devido e não pago está sujeito à multa isolada de 50%. Desde 2024 há quem defenda 15% na declaração anual (Lei 14.754/2023). O COIR segue o carnê-leão e mostra essa leitura só como aviso.

**Dividendo pago em bens:** quando a empresa paga o dividendo com ações ou cotas de outra empresa, lance o evento **Dividendo pago em bens** na tela [Eventos](eventos.md). O valor atribuído aos bens aparece aqui como dividendo isento.

## Por ativo

A aba **Por ativo** mostra quem mais pagou, do maior para o menor, com uma coluna por ano e a parte de cada um no total. **Desde o início** soma todos os anos; com mais de oito, os mais antigos vão juntos na primeira coluna. No ano escolhido no topo, a tabela mostra quantos pagamentos houve. Clique num ativo para ver os pagamentos dele.

O valor é o líquido; o dividendo pago em ações de outra empresa entra pelo valor do evento lançado. O JCP conta no ano do crédito, como na declaração. A restituição de capital e a amortização que reduz o custo ficam de fora, porque não são rendimento. A empresa que trocou de código aparece com o atual.

Para ver quanto cada FII ou Fiagro rendeu sobre o que você investiu, clique em **Ver quanto cada FII rendeu sobre o custo**, na aba **Do ano**: ele abre a aba FIIs da [Carteira](carteira.md).

[Voltar ao índice do manual](../README.md)
