# Carteira e preço médio

![Carteira e preço médio (banco de demonstração)](../imagens/carteira.png)

A tela tem três abas: **Posição e preço médio**, **Valor de mercado** e **FIIs**.

## Posição e preço médio

A posição numa data, com quantidade, preço médio e custo. A visão **Titular (fiscal)** é a que vale para o IR (um custo médio por ativo, somando corretoras e contas; IN RFB 1.585/2015 art. 58); as visões por corretora e conta servem para conferir a custódia. Escolha um ativo para ver a **trilha do preço médio** (cada compra, venda e evento). Exportar esta posição grava a planilha.

**Distribuição pelo custo:** a rosca acima da grade reparte a carteira da data escolhida pelo **custo de aquisição**, o mesmo da grade, sem preço de mercado. Agrupe por **Ativo**, **Tipo**, **Setor** ou **Corretora**. O centro mostra o custo total, e a legenda, o percentual de cada parte. Os dez maiores aparecem separados e o resto fica em "Outros". Ficam fora as posições vendidas (a descoberto ou opções lançadas), os termos a liquidar e as posições com custo zero (direito recebido ou bonificação sem valor atribuído), e o aviso abaixo da rosca diz quantas são. Por ativo, tipo e setor vale o custo fiscal. Por corretora vale o custo médio de cada uma (visão Corretora), e a soma pode diferir do custo fiscal.

**Por setor:** cada ação e unit vai para o setor de atividade da companhia, tirado do cadastro de companhias abertas da CVM (dados abertos). O COIR junta os setores da CVM em 15 grupos curtos, como "Finanças e seguros" ou "Energia elétrica", e a holding entra no grupo do setor dela. FII, Fiagro, ETF, BDR, FI-Infra, opções e direitos de subscrição não têm setor no cadastro da CVM e aparecem pelo tipo. O custo de uma opção ou de um direito é um prêmio, e não a ação, por isso eles não entram no setor da empresa. A ação cuja companhia não está no cadastro vai para "Sem setor", e o aviso abaixo da rosca diz quantas são. O setor chega com o pacote de referências, junto com as outras tabelas da CVM.

**Vendas no mesmo pregão que passam de zero:** quando você vende, no mesmo dia, mais do que tinha, vale a ordem dos negócios da nota. As primeiras vendas zeram a posição, com resultado pelo preço médio de compra; o que vem depois abre uma venda a descoberto pelo preço de cada negócio, e o resultado dessa parte sai na recompra. A corretora costuma mostrar o preço médio das vendas do dia, que é só uma forma de exibir: o resultado de cada parte pode ficar diferente do dela, mas a soma das duas é a mesma. Exemplo: 3.000 ações a 7,50; venda de 3.000 a 8,10 e depois de mais 3.000 a 8,20; recompra de 3.000 a 8,00. No COIR, a primeira venda dá 1.800,00 e a segunda, 600,00 na recompra. Pela média do dia (8,15) seriam 1.950,00 e 450,00. Nos dois casos, 2.400,00.

Uma **compra a termo ainda não liquidada** aparece numa linha própria, logo abaixo do ativo, com a data da liquidação. Ela não entra na posição, no preço médio nem no total até liquidar (no vencimento ou antes, pela movimentação da B3), como na B3; ao clicar, o painel mostra a nota da compra.

Uma **venda a termo ainda não liquidada** também aparece numa linha própria, com a data da entrega. Até lá as ações continuam na carteira e no preço médio. Na data da liquidação elas saem pelo preço médio desse dia, e o ganho entra na apuração do mês, sem isenção. Se o contrato foi liquidado antes do vencimento, no todo ou em parte, o COIR usa a data da liquidação que aparece na movimentação da B3 importada (linha "Liquidação Termo"). Se a ordem foi executada em vários negócios a preços diferentes e a B3 mostra só uma parte liquidada, sem dizer de qual negócio, o COIR reparte essa parte na proporção da quantidade que falta em cada um, e a Apuração avisa quando isso pode mudar o resultado. Sem essa planilha, vale a data que você informar em [Cadastros › Termo](cadastros.md) e, sem ela, o vencimento. Na compra a termo isso é o normal: as ações entram na carteira pelo preço a termo, sem precisar de outra nota e sem aviso. A Apuração avisa, uma vez por contrato, quando há algo a conferir: na venda a termo, porque é o comprador quem pode antecipar a liquidação, e na compra quando houve venda à vista do ativo antes do vencimento ou quando a posição já estava vendida antes da compra a termo e a data da liquidação pode mudar o mês do imposto. Avisa também quando a movimentação da B3 importada cobre todo o contrato e não mostra a liquidação. O aviso é mais forte quando uma venda à vista deixou a posição vendida antes da compra a termo liquidar: a entrega dessa venda exigiu a liquidação antecipada, e o aviso mostra o resultado em jogo e o mês provável.

## Valor de mercado

Mostra quanto a carteira valia na data de um **relatório consolidado da B3** que você importou, e quanto você ganharia ou perderia em cada ativo sobre o preço médio. O COIR não baixa cotação: usa o preço de fechamento e o valor que a B3 imprimiu no relatório, e só para a data dele. Escolha a data em **Relatório da B3 de**; a aba abre no último relatório até o fim do ano escolhido no topo.

- **Valor das posições compradas:** a soma do que a B3 imprimiu para cada ativo. Opções lançadas e ações vendidas a descoberto aparecem à parte, em **Recomprar as vendidas custaria**.
- **Ganho ou perda não realizado:** o valor menos o custo. Não paga imposto, porque só existe quando você vende. Para o imposto de uma venda, use a [Simulação](simulacao.md).
- **Sem preço:** o ativo que o relatório traz sem preço aparece assim, sem valor. Ele não conta como zero, e nem o custo nem o valor dele entram nos totais.
- **Sem comparação:** se a quantidade no COIR é diferente da que está na B3, o ganho não é calculado, e um aviso diz quais são os ativos. Veja a [Conciliação com a B3](conciliacao.md). Uma compra ou venda feita até a data e liquidada depois também dá diferença, e o aviso explica.

Futuros e compras a termo em aberto ficam de fora. Se o COIR disser que o relatório está sem os preços, importe o mesmo arquivo de novo: as versões anteriores à 3.3.0 não guardavam o preço.

## FIIs

Mostra quanto cada FII ou Fiagro pesa e quanto pagou nos 12 meses até a data.

- **Peso:** a parte de cada fundo no valor de mercado dos seus FIIs. Sem relatório da B3 na data, ou se algum fundo está sem preço ou com quantidade diferente, o peso de todos é pelo custo, e a tela avisa.
- **Recebido:** o valor líquido que a B3 creditou, pela movimentação importada. A amortização fica de fora, porque devolve parte do custo.
- **Sobre o custo médio:** o recebido dividido pela média do custo no fim dos meses em que você tinha o fundo. Exemplo: quem recebeu 1.180,00 e teve 9.602,88 investidos em um mês e 11.503,46 nos nove seguintes tem custo médio de 11.313,40 e rendimento de 10,43%. O COIR não projeta para um ano: o fundo que você tem há seis meses mostra o que rendeu em seis meses.
- **Fora da carteira:** o fundo que você vendeu, mas que pagou no período, continua na lista.

O rendimento é um critério do COIR para comparar os seus fundos; ele não entra no imposto nem na declaração.

[Voltar ao índice do manual](../README.md)
