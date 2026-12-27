# Resultados

![Resultados (banco de demonstração)](../imagens/resultados.png)

Quanto cada ativo deu em cada mês, onde você ganha e onde perde, quanto rendeu cada mercadoria de
futuro e o que você comprou, vendeu, pagou e recebeu no mês. A tela soma o que a apuração já calculou: não muda imposto, DARF nem carteira.

O valor é o **resultado realizado**: o que saiu de uma venda, do encerramento de um futuro ou do
vencimento de uma opção. Os custos das notas já estão descontados, e o ganho isento entra. É o valor
antes da compensação de prejuízos. Posições ainda abertas ficam fora, e os proventos só aparecem no
**Resumo do mês**.

## Período e filtros

- **O ano escolhido no topo ou desde o início**: no ano, uma coluna por mês; desde o início, uma por
  ano, até hoje, qualquer que seja o ano do topo.
- **Corretora, Categoria e Mercado** valem para todas as abas, menos o **Resumo do mês**. A corretora é a do encerramento: o preço
  médio é um só por titular, mesmo com contas em corretoras diferentes. "Mais de uma" é o resultado
  de operações de contas em corretoras diferentes, calculadas juntas.
- Em **Categoria**, escolha **Todas, somadas** (uma linha por ativo, com comum e day trade juntos),
  **Todas, separadas** (o day trade ganha linha própria, com o selo "DT" ao lado do código) ou uma só.

## Ativo por mês

Uma linha por ativo ou, em **Por empresa**, uma por companhia, que soma as ações, as opções e os
direitos cadastrados nela. O fundo azul é ganho e o laranja é perda, mais forte quanto maior o valor.

- **Clique num valor** para ver as operações que o formam; clicar numa delas abre a nota. Clicar no
  nome do ativo ou no total mostra as do período todo.
- **Confere com a Apuração mensal**: o COIR compara o total da tabela com o da tela Apuração mensal e
  avisa se houver diferença. Com filtro, não há o que comparar.
- **Pendente**: falta um evento do ativo, e as operações dele estão fora do cálculo. Clique para
  resolver em Eventos.
- **Outros custos lançados**: os que você informou em Outros custos, numa linha própria. O custo de um
  mês anterior à sua primeira nota não entra, porque a apuração também não o usa; a tela avisa.
- **ETF de renda fixa e fundo de alíquota zero** aparecem na tabela, com o selo "fora" quando as
  categorias estão separadas: eles não passam pela Apuração mensal, e a conferência os desconta.
- Quando há valores a partir de R$ 10 mil, ou mais de 12 anos, a tabela mostra só os reais, para os 12 meses caberem na
  janela. Pare o mouse sobre um valor para ver os centavos.

## Ganhos e perdas

A soma dos ganhos, a das perdas e quantas operações deram lucro. Uma operação é o encerramento de um
ativo num dia: a venda feita em vários negócios conta uma vez. Taxa e ajuste de futuro sem
encerramento entram no valor, mas não na contagem.

Os gráficos separam por tipo de ativo, por mercado e por dia da semana (o do encerramento). O número
à direita é o resultado de cada grupo, e clicar numa barra mostra as operações dele. Embaixo, os
cinco ativos com maior ganho e os cinco com maior perda.

O prêmio da opção exercida entra no resultado da ação, como na apuração. Os custos lançados fora das
notas não entram nesta aba.

## Futuros por mercadoria

Os contratos somados por mercadoria (mini-índice, dólar, milho, bitcoin...), com o day trade separado
do comum. O resultado sai no encerramento ou no vencimento; o de day trade, no dia.

**Custos do encerramento** já estão descontados do resultado. Os da abertura também estão, mas não
aparecem à parte. As posições abertas e os ajustes dia a dia estão na tela Futuros.

## Resumo do mês

Uma linha por mês com nota, provento ou custo lançado (desde o início, uma por ano): compras, vendas,
futuros, custos, IRRF, proventos, o que **entrou ou saiu** e o resultado da Apuração mensal. As colunas
**Futuros** e **Capital devolvido** só aparecem para quem tem. Os filtros da tela não valem aqui, porque
custo, IRRF e líquido são da nota inteira.

Clique numa linha para ver a conta dela:

- **A conta**: vendas, menos compras, custos das notas, IRRF e os custos que você lançou em Outros custos,
  mais futuros, proventos e capital devolvido. Algumas corretoras imprimem
  o IRRF na nota e não o descontam do líquido; quando acontece, há uma linha própria para isso.
- **Custos por taxa**: corretagem, liquidação, emolumentos, ISS e as outras, somadas de todas as notas,
  com os custos lançados em Outros custos numa linha própria.
- **Proventos por tipo**: o líquido creditado no mês do pagamento. O dividendo pago em ações de outra
  empresa não entra, porque não é dinheiro.

Não é o extrato da corretora. Vale a data do pregão, e o dinheiro da nota entra ou sai da conta dias
depois. A operação **a termo** só é paga no vencimento e aparece à parte. Transferências, depósitos e a
amortização de fundo que não reduz o custo ficam de fora.

Se o mês tem um ativo fora do cálculo por falta de um evento, a tela avisa que o resultado dele é
provisório.

## Por etiqueta

Quanto rendeu cada estratégia, para quem põe [etiquetas](operacoes.md) nas operações. Cada resultado
entra em uma etiqueta só, e a soma é o total da tela. Clique numa barra ou numa linha para ver as operações.

- **A etiqueta da compra acompanha a posição até ela zerar.** Se a venda tiver a sua, vale a da venda.
  O vencimento de opção e de futuro segue a etiqueta de quem abriu a posição.
- **A definir**: a posição foi aberta com etiquetas diferentes, ou só parte das compras tem uma. O preço
  médio é um só, e não há como saber de qual compra saiu a venda. Ponha a etiqueta na venda para resolver.
- **Day trade**: basta marcar a compra ou a venda do dia.
- **Exercício de opção**: o prêmio entra no resultado da ação, como na apuração, e segue a etiqueta dela.
- **Outros custos lançados** ficam numa linha própria, fora das etiquetas.

[Voltar ao índice do manual](../README.md)
