# Atualizações

![Atualizações (banco de demonstração)](../imagens/atualizacoes.png)

Mostra se o programa e as tabelas usadas nos cálculos estão em dia. Cada parte tem um selo: **Em dia** ou o que falta. O que precisa de atenção também aparece no **sino** no topo da janela e nas **pendências** do [Painel](painel.md); clicar no aviso abre esta tela.

| Aviso | Quando aparece |
|---|---|
| Versão nova do COIR | há uma versão mais nova, ou faz mais de 30 dias que o COIR não consegue verificar |
| Falta a Selic | falta a Selic de um mês já encerrado (ela entra nos juros da DARF em atraso) |
| Tabelas da B3 | não há coleta, ou os dados em uso têm mais de 30 dias |
| Histórico antigo da B3 | as tabelas de uma versão anterior ainda não foram trazidas |

## Programa

**Verificar agora** consulta se há versão nova e guarda o dia da consulta. Nada é baixado nem instalado sozinho: o aviso traz os links para ver o que mudou e [como atualizar](../atualizacao.md). Com **Verificar ao abrir** ligado, o COIR consulta sozinho, uma vez a cada abertura, a versão do programa e as tabelas públicas.

## CVM e Banco Central

Eventos dos documentos da CVM, CNPJ das companhias e dos fundos, setores, Selic e dólar, do pacote público do COIR. **Atualizar tabelas** mostra o que há de novo antes de aplicar, e **Voltar à anterior** desfaz.

## B3, coletada neste computador

Os eventos, os proventos e os nomes de pregão que o COIR consulta nas páginas públicas da B3.

- **Autorização**: o COIR só consulta a B3 se você autorizar. Ele pergunta uma vez, e aqui dá para **Autorizar** ou **Retirar a autorização** quando quiser. Vão para a B3 os códigos das empresas e dos fundos das suas notas e planilhas (de todos os titulares, inclusive os já vendidos, com o código antigo ou novo de quem trocou), o nome de pregão das empresas e, quando uma nota traz um nome desconhecido, o ano dela; nesse caso o COIR também consulta todos os ETFs de renda fixa da B3, seus ou não. Como em qualquer site, a B3 vê o endereço de internet do computador. Não vão CPF, nome, corretora, conta, quantidades, preços nem valores.
- **Sem autorização**, o COIR usa os dados que já tem e mostra de quando são; eventos mais novos podem faltar.
- **Coletar agora** faz a consulta na hora, e **Voltar à anterior** desfaz a última mudança. Se a B3 não responde a uma parte, o COIR avisa qual foi e nela valem os dados de antes.
- **Importar cadastro de ativos (.csv)**: o arquivo que diz de que ativo é cada evento. Você baixa no site da B3 e escolhe aqui; não depende da autorização. Veja como abaixo.

### Como baixar o cadastro de ativos

A B3 não entrega esse arquivo a programas, só pelo navegador. Você precisa dele quando o COIR avisar que há ativos das suas notas fora do cadastro. Numa instalação nova, sem versão anterior, isso acontece uma vez no começo.

1. Abra o [Boletim Diário do Mercado](https://www.b3.com.br/pt_br/market-data-e-indices/servicos-de-dados/market-data/consultas/boletim-diario/boletim-diario-do-mercado/), no site da B3.
2. Vá em **Renda variável › Resumo de ações**.
3. Na tabela **Cadastro de instrumentos**, baixe o arquivo em CSV. A tabela de mesmo nome em Derivativos não serve.
4. Nesta tela, clique em **Importar cadastro de ativos (.csv)** e escolha o arquivo.

Não abra o arquivo no Excel nem mude o nome dele: a data do cadastro só está no nome. Se já tiver mudado, baixe de novo. Arquivo cortado, sem data ou mais antigo que o em uso é recusado, e o cadastro anterior continua valendo.

## Histórico antigo da B3

A B3 só lista o último evento de cada tipo e os proventos mais recentes. Os antigos vinham nas tabelas do COIR até a versão 3.1.9. Sem eles, um desdobramento ou grupamento antigo pode faltar no preço médio.

Se você ainda tem uma versão anterior (da 3.1.1 à 3.1.9) neste computador:

1. Clique em **Escolher a pasta ou o zip**.
2. Escolha a pasta do programa antigo (a que tem o `COIR.exe`) ou o `.zip` que você baixou dela. Também dá para colar o caminho e apertar Enter.
3. Confira a data e a quantidade de eventos e proventos encontrados e clique em **Trazer**.

Só as tabelas da B3 são lidas. As notas e o que você lançou não mudam, e nada do que está em uso é apagado: entra só o que falta. Se um evento antigo contradiz um mais novo da B3, vale o mais novo. **Voltar à anterior**, na parte da B3, desfaz.

Quem já abriu a versão 3.1.9 neste computador não precisa fazer nada: ela deixou uma cópia dessas tabelas na pasta de dados, e o COIR a usa sozinho.

Se você não tem versão anterior, marque **Não tenho versão anterior** e o aviso não volta. Nesse caso, confira os desdobramentos, grupamentos e bonificações antigos das suas ações pelos avisos aos acionistas e lance os que faltarem na tela [Eventos](eventos.md).

[Voltar ao índice do manual](../README.md)
