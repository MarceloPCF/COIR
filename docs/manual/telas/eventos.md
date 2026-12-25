# Eventos

![Eventos (banco de demonstração)](../imagens/eventos.png)

O que muda a sua posição sem passar por uma nota de corretagem. Cada evento é conferido com as suas operações antes de ser gravado: se não fechar, ele não entra e a tela diz por quê.

## A conferir

O que a B3 mostra e ainda não está no seu histórico, vindo das tabelas públicas da B3 e da movimentação importada.

Desdobramentos, grupamentos e bonificações com custo publicado pela companhia na CVM **entram sozinhos** para as ações que estavam em carteira na data, ao importar notas e ao abrir esta tela. A tela mostra quantos entraram, com **Desfazer**; o que você apagar não volta. Eventos depois da sua última nota ficam de fora até você importar as notas seguintes, porque o COIR não sabe se você ainda tinha o ativo. Evento já anunciado para uma data que ainda não chegou aparece só como aviso, com o ativo e a data: a proposta não pode ser lançada antes, porque uma compra ou venda até lá mudaria a quantidade.

No alto da aba podem aparecer avisos:

- **Movimentação da B3 ausente ou incompleta:** sem a planilha de movimentação do período das notas, subscrições, restituições e ofertas não aparecem. Importe-a em Importar › Planilhas da B3.
- **Bonificação sem custo atribuído:** já lançada, mas sem o custo, o preço médio da venda sai errado. **Corrigir** abre o evento na aba Lançados.
- **Ativo que parou de negociar:** posição em ativo sem negócio na bolsa há mais de 90 dias, com o que houve, quando se sabe (falta um evento?). **Ignorar** tira o aviso daqui e do sino.

Dois casos pedem atenção na lista:

- **Quantidade mudou:** o COIR tinha lançado o evento e depois você importou notas de antes dele. A proposta traz a quantidade nova, e **Gravar** corrige o evento que já existe. Se a quantidade antiga estava certa, use **Ignorar proposta**. A quantidade que você mudou ao gravar uma proposta não é questionada.
- **Venda a descoberto:** a ação estava vendida a descoberto na data. Confira primeiro se falta nota de compra, transferência de custódia ou evento; nesse caso, não lance. Se a venda foi mesmo a descoberto, você passa a dever ao doador a quantidade ajustada, e a receita da venda não muda. Confira a quantidade no contrato de empréstimo, porque o COIR descarta a fração. Com ações em outra corretora, o evento das duas contas entra junto, e excluir um exclui o outro. Na cisão, na subscrição, na bonificação em outra classe e na restituição de capital, a linha só avisa: não há norma para esse caso, e o COIR não lança.

Entre as propostas também vêm a **restituição de capital** em dinheiro (proposta como redução de capital, só com o valor) e o **direito não exercido**: o direito, recibo ou bônus de subscrição comprado que venceu sem ser exercido nem vendido vira perda em operações comuns na data do fim do prazo de subscrição. A caixa **mostrar lançadas, ignoradas e posteriores** mostra o resto da lista.

Aqui fica o que depende de você:

- **Uma a uma:** clique numa proposta, confira os campos e use **Gravar**, ou **Ignorar proposta** se ela não vale para você. A movimentação da B3 traz a data do crédito; troque pela data ex (primeiro pregão sem o direito).
- **De uma vez:** **Lançar as seguras** só aparece se algum lançamento automático não tiver entrado, com o motivo na tela.

Ficam de fora das seguras o que pede algo seu (bonificação sem custo publicado, subscrição, cisão, incorporação), os ajustes de séries de opção, o evento que entrega outra classe da ação, e o grupamento muito forte, que costuma vir seguido de desdobramento no mesmo dia.

## Lançados

Todos os eventos do titular. Clique num deles para corrigir ou excluir. Aqui também entram os que não têm aba própria: desdobramento, grupamento, bonificação, redução de capital, leilão de fração, direito não exercido e dividendo pago em bens.

**Amortização de cotas de FIP:** a tela propõe uma redução de capital pela linha "Amortização" da movimentação da B3. Troque o valor pela **parcela de custo** que o informe do administrador mostra: desde 2024 só essa parcela devolve custo, e o restante é rendimento já tributado na fonte. Se você lançar o valor inteiro, o custo fica menor e o imposto na venda, maior; a Apuração avisa.

**Dividendo pago em bens:** a empresa pagou o dividendo (ou parte dele) com ações ou cotas de outra empresa. Informe a empresa que pagou, a data da entrega, o ativo e a quantidade recebidos, o **valor atribuído** a eles no aviso aos acionistas e o **valor de mercado na entrega** (a quantidade vezes a cotação de fechamento do dia). O valor atribuído é o dividendo: vai para os rendimentos isentos, na tela Proventos e na Declaração. O ativo recebido entra na carteira pelo menor dos dois valores; quando é o de mercado, a Apuração avisa. A parte do dividendo paga em dinheiro não é lançada aqui: ela já vem na movimentação da B3.

## Subscrições

Direitos de subscrição que você recebeu e ações novas que comprou com eles. São três lançamentos, e a movimentação da B3 propõe cada um na aba **A conferir**:

- **Direito de subscrição recebido:** os direitos que a companhia ou o fundo creditou para você, sem custo, na data do crédito. O direito comprado em bolsa não é lançado aqui: ele já vem na nota de corretagem.
- **Subscrição com direito (exercício):** você usou os direitos para subscrever. Informe os direitos usados, o recibo recebido e o **valor pago** (a B3 não informa esse valor: é a quantidade vezes o preço de subscrição). O custo dos direitos comprados soma ao valor pago, e o exercício não gera imposto.
- **Recibo que virou ação:** quando as ações são creditadas, o recibo vira ação com o mesmo custo. Esse lançamento fica na aba **Conversões**. Até lá, as ações novas não entram no preço médio das antigas, e o recibo vendido antes é tributado como direito (15%, sem isenção).

A opção **Subscrição** simples (ações subscritas e valor pago, direto na ação) continua valendo para quem não tem o direito nem o recibo na movimentação. Use-a também para ações de pequenas e médias empresas subscritas até 2023 dentro da isenção: pela conversão do recibo, as ações entram como tributadas.

Se você vender um direito recebido sem ter lançado o crédito, o COIR o considera com custo zero na própria venda. Quando também há direitos comprados, ele avisa: sem a data do crédito, o custo médio dos direitos sai errado.

## Transferências

Ativos que você levou de uma corretora para outra. Informe a data, a origem, o destino e o ativo. Deixe a quantidade vazia para mover toda a posição. Não muda o preço médio nem gera imposto.

## Conversões

Quando um ativo vira outro: conversão de classe, incorporação, fusão, cisão ou ajuste de série de opção. Informe o ativo e a quantidade que saem e o ativo e a quantidade que entram. Na cisão, informe também o percentual do custo que está no aviso aos acionistas.

## Ofertas (IPO)

Compras em IPO ou follow-on, que não aparecem em nota de corretagem. Informe a data da liquidação, a conta, o ativo, as ações compradas e o valor pago. A compra entra no preço médio como qualquer outra. Se você vendeu nos dias antes da liquidação, a compra entra no dia da venda, e o ganho fica no mês da venda. Ações de pequena ou média empresa (PME) da lista da B3 têm a isenção considerada.

[Voltar ao índice do manual](../README.md)
