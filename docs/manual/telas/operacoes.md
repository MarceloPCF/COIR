# Operações

![Operações (banco de demonstração)](../imagens/operacoes.png)

O livro de operações (uma linha por negócio, já com ticker, mercado, categoria e custos rateados), com filtros e exportação. Clique numa linha para abrir a nota de origem.

Os custos da nota são repartidos entre as operações pelo valor de cada uma. No BM&F, eles entram no resultado do dia. A exceção é a **Tarifa de Transferência de Ativos**, que a B3 cobra desde 08/2025 só do que não é day trade: ela é repartida só entre as operações comuns e os exercícios de opção.

## Etiquetas de estratégia

A etiqueta separa o resultado por estratégia, como "longo prazo", "giro" ou "venda coberta". Ela não
muda o livro, o preço médio nem o imposto.

1. Clique em **Criar etiqueta** e dê um nome, com até 40 letras. Cada titular tem as suas.
2. Marque as operações na tabela. A caixa do título marca todas as que os filtros mostram.
3. Escolha a etiqueta e clique em **Pôr etiqueta**. **Tirar** deixa as operações marcadas sem etiqueta.

Cada operação tem no máximo uma etiqueta. As do mesmo ativo, no mesmo sentido e na mesma nota ficam
juntas, porque a corretora costuma dividir uma ordem em vários negócios; day trade e comum são separados.

**Basta marcar a compra**: a etiqueta acompanha a posição até ela zerar. Marque também a venda quando ela
for de outra estratégia. O resultado aparece em [Resultados](resultados.md), na aba **Por etiqueta**.

Em **Etiquetas...** você cria, renomeia e apaga. Reprocessar as notas não apaga as marcações. Se a nota
sair do livro, as dela ficam listadas ali, em "sem operação no livro", e voltam a valer se a nota voltar.

[Voltar ao índice do manual](../README.md)
