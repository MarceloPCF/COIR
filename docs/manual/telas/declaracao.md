# Declaração anual

![Declaração anual (banco de demonstração)](../imagens/declaracao.png)

As fichas de renda variável do ano na ordem do programa da Receita: **Bens e Direitos** (um item por ativo, com código, CNPJ, situação em 31/12 dos dois anos e discriminação pronta), Dívidas e ônus reais (posição vendida), Rendimentos isentos, Tributação exclusiva, Renda variável (mês a mês, comuns/day trade e FII), **Rendimentos de PF/Exterior** (dividendo de BDR: coluna Exterior do mês do recebimento, em R$, e coluna Carnê-Leão com o principal da DARF 0190 que você registrou como paga) e Imposto pago (com o imposto pago no exterior sobre o dividendo de BDR; o programa da Receita aplica o limite anual). Cada valor tem botão de copiar; marque **lançado** para acompanhar o que já passou para o programa. **Conferir com a DIRPF** lê o PDF da declaração entregue e aponta as diferenças.

**Anos anteriores**: as fichas saem desde o exercício 2018 (ano-calendário 2017), cada ano com os códigos do programa da Receita daquele exercício. Até o exercício 2021 a ficha Bens e Direitos tinha um código só, sem grupo: 31 para ações e units, 47 para opções, 73 para FII e 74 para ETF e FIP. Desde 2022 vale o grupo e o código, mas até 2024 o ETF fica no 07.09 e o FIP no 07.06. Nos rendimentos isentos, o "Outros" (rendimentos de FII, reembolso de aluguel de ações) era o 26 até o exercício 2022 e passou a ser o 99. Quando o programa daquele ano não tem código próprio para um ativo, a ficha não inventa: aparece um aviso, com os valores dos dois 31/12, para declarar à mão. Isso vale para BDR, direito de subscrição, ETF de renda fixa, FIP-IE, FI-Infra e JCP a receber até 2021, e para o FI-Infra até 2024. Para retificar uma declaração antiga, confira antes o prazo: depois de 5 anos o imposto decai.

**Cotas de FIP desde o exercício 2025**: saem no 07.06, o código do fundo que é entidade de investimento, com um aviso. A lista da B3 não diz se o fundo é desse tipo: se o informe do administrador mostrar tributação periódica (come-cotas, em maio e novembro), use o 07.01. O FIP de infraestrutura (FIP-IE) continua no 07.07.

Os motivos já analisados das diferenças da conferência ficam em `gabarito/dirpf-explicadas.csv`, com o ano-calendário de cada linha (coluna `ano`), para que a explicação de um ano não esconda a diferença de outro. Se o seu arquivo é de uma versão anterior e não tem essa coluna, a conferência para e avisa: abra o arquivo, crie a coluna `ano` e ponha em cada linha o ano-calendário da declaração a que o motivo se refere.

[Voltar ao índice do manual](../README.md)
