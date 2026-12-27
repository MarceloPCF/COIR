# Cadastros

![Cadastros (banco de demonstração)](../imagens/cadastros.png)

Abas: **Titulares**, **Contas e corretoras**, **Ativos e tickers** (nomes de pregão e trocas de ticker), **Parâmetros fiscais** (alíquotas, limites e critérios, cada um com a fonte legal; os que admitem escolha podem ser mudados), **Saldos iniciais** (custódia em 31/12 e prejuízos a compensar por categoria, para quem começa o histórico das notas depois de já ter posições) e **Termo** (data em que um contrato a termo foi liquidado antes do vencimento).

## Saldos iniciais: a custódia em 31/12

Uma linha por ativo que estava aberto no fim do dia. O que preencher no valor depende do que é:

- **Ação, FII, ETF ou BDR comprado:** a quantidade e o custo total, o mesmo dos Bens e Direitos da declaração.
- **Opção:** o código da série e o prêmio total. Comprada: o que você pagou, com os custos. Lançada (vendida): o que recebeu, menos os custos. O vencimento sai do código; preencha só se a série vence mais de um ano depois. As ações que cobrem a opção lançada entram numa linha própria.
- **Contrato futuro:** o código (ex.: WINJ26), a quantidade, o vencimento e a soma dos ajustes diários desde a abertura, menos os custos, com sinal de menos se for perda. Informe só a parte ainda aberta. O resultado entra no mês em que a posição encerra.
- **Vendido a descoberto:** a quantidade e o valor recebido, menos os custos. O resultado sai na recompra.

**Vendas do mês no limite?** aparece na ação vendida a descoberto. A isenção de R$ 20 mil depende das vendas do mês em que você vendeu, que o COIR não tem. Responda **Sim** só se, em todos os meses em que vendeu a descoberto, a soma das suas vendas de ações à vista, em todas as corretoras, ficou no limite. Em **Não** ou **Não sei**, o ganho da recompra é tributado. O prejuízo é compensado nas três respostas.

**Comprado numa conta e vendido em outra:** lance só o que sobra. O preço médio é um só por CPF.

Se as notas importadas já dão a posição do ativo em 31/12, o COIR não grava a custódia, porque ela somaria em dobro. Se faltam notas mais antigas, lance a posição em 31/12 do ano anterior à primeira nota.

**Termo em aberto** não entra na custódia: importe ou digite a nota do contrato. Na venda a termo, as ações que você ainda tinha em 31/12 entram.

## Termo: a data da liquidação

O custo e o resultado do termo dependem da data em que o contrato foi liquidado. O COIR lê essa data na planilha de movimentação da B3 (linha "Liquidação Termo"). Se você não tem a planilha e o contrato foi liquidado antes do vencimento, clique nele e informe a data. Vale o dia em que as ações entraram ou saíram da custódia, e não o do pedido. Se foi só uma parte, informe também a quantidade: o resto fica no vencimento.

A coluna **De onde veio** diz de onde saiu a data usada: movimentação da B3, informada por você ou vencimento. Se a B3 mostra a liquidação, vale a dela, e a Apuração mensal avisa quando a sua é diferente. **Apagar** volta ao vencimento.

[Voltar ao índice do manual](../README.md)
