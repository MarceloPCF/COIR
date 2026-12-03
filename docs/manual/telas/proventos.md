# Proventos

![Proventos (banco de demonstração)](../imagens/proventos.png)

Dividendos, JCP, rendimentos de FII, reembolsos de BTC e atualizações pela Selic, lidos da movimentação da B3 (Importar › Planilhas da B3) e separados como no IRPF (isentos, código 09; tributação exclusiva, código 10). O JCP creditado num ano e pago no seguinte entra no ano do crédito (data com da B3, ou a data que você informar). Reembolsos de BTC sem origem identificada podem ser marcados como dividendo ou JCP.

**Gráfico do ano:** as barras empilham, mês a mês, o valor líquido de cada espécie de provento, cada uma com a sua cor; a legenda lista só as espécies que o ano tem. Clique numa barra para ver nos cartões e na tabela só aquele mês, e em **Ver o ano todo** para voltar. O gráfico acompanha o tema claro ou escuro.

**Rendimentos de ETF:** o rendimento distribuído por ETF de renda fixa, e por ETF de ações desde 2024, tem imposto retido na fonte e vai para a ficha de tributação exclusiva, código 06, pelo valor líquido que a B3 creditou. O informe do administrador do fundo prevalece. O rendimento de ETF de ações de antes de 2024 fica só listado, com aviso.

**Fundos sem isenção dos rendimentos:** o rendimento de FII e Fiagro é isento só se o fundo tem o mínimo de cotistas (50 até 2023, 100 desde 2024), as cotas são negociadas só em bolsa e você não tem 10% ou mais das cotas ou dos rendimentos (e, desde 2024, as pessoas ligadas a você não somam 30% ou mais). Sem esses requisitos, o fundo retém 20% de imposto e o rendimento vai para a ficha de tributação exclusiva, código 06, pelo valor líquido e com o CNPJ do fundo. O COIR faz isso sozinho quando a movimentação da B3 mostra o imposto retido e com o Fiagro anterior a 11/06/2021. Quando você sabe que não cumpre um requisito, marque o fundo na seção **Fundos sem isenção dos rendimentos**: escolha o fundo, a data inicial (a do primeiro rendimento anunciado quando o requisito já não era cumprido), a final se houver, e o motivo. Se o fundo marcado pagou sem reter, o COIR avisa o imposto que devia ter sido retido: quem responde por ele é o fundo; procure o administrador. Você não paga DARF. O ganho na venda das cotas não muda.

**Dividendo de BDR:** não é isento. É rendimento do exterior, e pela leitura literal da lei fica sujeito ao carnê-leão e ao ajuste anual. O COIR lista com aviso e não calcula; confira o informe do banco depositário.

**Dividendo pago em bens:** quando a empresa paga o dividendo com ações ou cotas de outra empresa, lance o evento **Dividendo pago em bens** na tela [Eventos](eventos.md). O valor atribuído aos bens aparece aqui como dividendo isento.

[Voltar ao índice do manual](../README.md)
