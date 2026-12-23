# Importar

![Importar (banco de demonstração)](../imagens/importar.png)

Duas abas:

- **Notas de corretagem (PDF)**: escolha os PDFs (ou arraste) ou importe a pasta das notas inteira. Cada nota é conferida, com os centavos de arredondamento na linha "Ajuste de arredondamento" (negócios, custos e líquido) antes de ser gravada; a que não fecha não entra e o motivo aparece na lista. Importar o mesmo arquivo de novo não duplica nada. Um PDF pode ter várias notas e várias folhas.
- **Reprocessar notas já importadas**: marque antes de escolher os PDFs ou a pasta para o COIR ler tudo de novo e ficar com a releitura. Serve quando ele leu algo errado ou quando a corretora corrigiu a nota. O banco ganha um backup antes; a nota que mudou é trocada, o registro antigo de uma nota lida com outra conta, número ou data é removido, e a nota que a releitura não confirma (página recusada ou pulada) continua como está. A versão anterior fica guardada e pode ser vista na tela Notas. Depois, confira a apuração do mês citado na lista. Uma nota alterada pode mudar também os meses seguintes, pelo preço médio e pelo prejuízo: se houver DARF paga desse mês em diante, a lista avisa, e a tela DARF mostra a diferença em cada mês.
- **PDF com senha** (notas enviadas por e-mail): o COIR tenta sozinho o começo do CPF dos titulares já cadastrados. Na primeira importação, ou se a senha for outra, digite-a no campo **Senha dos PDFs** antes de escolher os arquivos; ela vale para todo o lote e fica só na memória até fechar o programa (nunca é gravada). Pela linha de comando: `coir importar --senha 123`.
- **Planilhas da B3 (xlsx)**: as planilhas da Área do Investidor (movimentação, negociação, posição/consolidado mensal). A movimentação traz os proventos e os eventos; o consolidado serve à conciliação com a B3.

**Importar a pasta:** o botão não importa na hora. Primeiro o COIR mostra o caminho completo da pasta, quantos arquivos são novos e quantos já foram importados. Confira se a pasta é a certa e clique em **Importar**, em **Trocar a pasta** ou em **Cancelar**. Se não houver nada novo, ele só avisa. Com **Reprocessar notas já importadas** marcado, ele diz quantos arquivos serão lidos de novo. Na aba das planilhas da B3, a pergunta mostra também o titular escolhido no topo da janela, porque a planilha não traz o CPF.

**Consulta à B3:** com a sua autorização, o COIR busca na B3 os eventos e proventos das empresas das notas. Depois da primeira importação de notas ele pergunta se pode; sem autorizar, as notas entram do mesmo jeito. Veja o que é enviado em [Atualizações](atualizacoes.md).

**Titular novo:** o titular sai do CPF impresso na nota. Se esse CPF não estiver cadastrado, o COIR lê as notas, não grava nada e pergunta, mostrando o nome, parte do CPF e quantas notas são dele:

- **Criar o titular e importar as notas dele**: depois, confira o nome em Cadastros.
- **Deixar as notas dele de fora**: as outras notas entram normalmente. Se os mesmos arquivos forem importados de novo, o COIR pergunta outra vez.
- **Cancelar a importação**: nada é gravado, nem as notas dos outros titulares.

Isso vale para a pasta e para os PDFs escolhidos ou arrastados. No primeiro uso, sem nenhum titular cadastrado e com notas de uma pessoa só, o COIR cria o titular sem perguntar.

**Nota que já está em outra conta:** a corretora pode imprimir o número da conta de outro jeito (com ou sem o dígito, uma conta nova depois de uma fusão), e a mesma nota entraria de novo, com as operações contadas duas vezes na carteira e no imposto. Antes de gravar, o COIR procura, entre as notas do mesmo titular, as que têm a mesma corretora, o mesmo número, a mesma data e as mesmas operações, mas em outra conta. Se achar, ele mostra quantas são, o período, a conta em que já estão e a conta em que entrariam, e pergunta para cada conta:

- **Não importar as repetidas** (já vem marcado): as outras notas entram normalmente. O COIR lembra da escolha e não pergunta de novo por esses arquivos. Se mudar de ideia, marque **Reprocessar notas já importadas** e importe outra vez.
- **Importar mesmo assim**: as notas entram também na outra conta, e as operações contam duas vezes. Use só se forem mesmo duas operações diferentes.
- **Cancelar a importação**: nada é gravado.

A mesma pergunta aparece quando a nota já está gravada com um nome genérico de corretora, como "CORRETORA 077": é a nota de uma corretora que o COIR ainda não conhecia e leu pelo layout padrão. Quando uma versão nova passa a conhecer essa corretora, a nota lida de novo chega com o nome certo. Para trocar a gravada pela nova, importe de novo o mesmo PDF com **Reprocessar notas já importadas** marcado.

A conferência também acha a repetição entre os arquivos do mesmo lote. Ela não mexe no que já está gravado: se a mesma nota já entrou em duas contas antes, o COIR não apaga nenhuma.

**Desfazer esta importação:** depois de importar notas ou planilhas, uma faixa na tela diz o que entrou e traz o botão **Desfazer esta importação**. Ele pede confirmação e volta o banco a como estava antes: saem as notas, o titular criado e os eventos lançados sozinhos por causa dessa importação. Só o banco muda: os PDFs e as planilhas continuam na pasta, e tudo entra outra vez se você importar a pasta de novo. Por isso, se a pasta estava errada, troque a pasta antes de importar outra vez.

O botão vale para a última importação e some quando você grava qualquer outra coisa (um evento, um pagamento, um titular), para não apagar o que veio depois, e quando você fecha o COIR. Nesses casos, use o backup feito antes da importação, em [Configurações](configuracoes.md), sabendo que tudo o que foi gravado depois dele se perde.

**Corretora que o COIR ainda não conhece:** ele tenta ler a nota pelos layouts padrão. Se os totais fecharem, a nota entra com um aviso para você conferir as operações, gravada com um nome provisório ("CORRETORA 308", pelo código da corretora na B3, ou "CORRETORA CNPJ ...", pelo CNPJ). Se algo estiver errado, mande a nota pela tela [Suporte](suporte.md). Se os totais não fecharem, a nota é recusada com o motivo, e nada dela é gravado.

Depois de gravar, o bloco **Corretora não identificada** mostra o código ou o CNPJ impresso e o botão **Dizer qual é**. Escolha uma das corretoras que o COIR conhece ou **Outra (nenhuma destas)**. A escolha fica guardada e vale a partir da próxima importação: as notas dessa corretora passam a ser lidas pelo jeito dela, e a conferência dos totais continua a mesma. Notas já gravadas ficam como entraram. Se já houver notas gravadas com o nome provisório, o COIR não aceita uma corretora conhecida, porque, lidas de novo com outro nome, elas ficariam em dobro: desfaça a importação que as gravou e escolha de novo, ou deixe como **Outra**. Pelo mesmo motivo, depois que a escolha de uma corretora conhecida grava notas, ela não pode mais ser trocada nem esquecida. Para ver ou esquecer as escolhas, use [Configurações](configuracoes.md).

**Notas não lidas, por corretora e layout:** as notas recusadas na leitura aparecem numa tabela, uma linha para cada grupo de notas do mesmo jeito (mesma corretora, mesmo segmento e o layout que mais se aproxima), com o que faltou. Clique na linha para ver o detalhe: cada campo da primeira nota (corretora, número, data do pregão, folha, conta e CPF, negócios, cada custo e o líquido) aparece como lido, não lido ou "lido, mas não fecha". Das outras notas do grupo aparece só o que muda. A conta, o CPF e o CNPJ nunca são mostrados, só se foram lidos (o CNPJ impresso pode ser o de um cliente pessoa jurídica). Página que não tem cara de nota, como um informe de rendimentos ou um extrato, aparece só com o motivo, sem o detalhe, e não faz o COIR perguntar a corretora. O detalhe não muda nada na gravação: a nota que não fecha continua recusada.

No detalhe, **Preparar esqueleto para o suporte** monta um arquivo pequeno com só as linhas dos campos com problema e algumas vizinhas. Nele ficam apenas os rótulos das notas (como "Data pregão" ou "Valor líquido das operações"); cada dígito vira 9 e qualquer outra palavra vira x. Nome, CPF, conta, endereço, e-mail e telefone não saem, nem as palavras dos dados que você cadastrou para o titular. O COIR mostra o arquivo inteiro antes; **Gravar e abrir o e-mail** grava o arquivo na pasta `suporte`, dentro da pasta de dados, e abre a mensagem para o suporte no seu programa de e-mail. Você anexa o arquivo e envia: nada sai sozinho.

**Nome de pregão que vale para dois códigos:** a nota traz o nome do ativo, não o código, e às vezes o mesmo nome valia para dois códigos na data (dois BDR da mesma companhia, por exemplo). O COIR não escolhe no palpite. Se a planilha de negociação da B3 do período já estiver importada, ele acha o código pelo negócio (mesmo dia, compra ou venda, quantidade e preço). Se não, a nota é recusada e a tela pergunta **Qual é o código do ativo?**: confira no extrato da corretora ou na Área do Investidor, marque o código e clique em **Gravar a escolha e importar de novo**. A escolha fica guardada para as notas dessa conta naquele pregão (os dois códigos podem ter sido negociados em dias diferentes, por isso a pergunta vem uma vez por dia). Nota já gravada fica com o código com que entrou; se mais tarde a planilha da B3 mostrar outro código, vale a planilha.

**Código do ativo impresso na nota:** algumas corretoras (a BB, desde 2026) imprimem o código depois do nome do ativo, como em "AMBEV S/A ON - ABEV3". O COIR usa esse código e confere com o nome: o código tem de estar nas tabelas do COIR e, se o nome também estiver, os dois têm de ser do mesmo ativo naquela data. Se o código não estiver nas tabelas, ou se nome e código forem de ativos diferentes, a nota é recusada com o motivo. Atualize as tabelas em [Configurações](configuracoes.md) e importe de novo; se continuar, mande a nota pela tela [Suporte](suporte.md). Quando o nome valia para dois códigos na data, o código impresso decide, sem a pergunta acima.

**Nota de Tesouro Direto:** a "Nota de Negociação de Títulos Públicos" fica fora do COIR, de qualquer corretora. O arquivo aparece na lista como **não se aplica**, com o aviso "nota de Tesouro Direto (títulos públicos): fora do escopo do COIR; não é preciso importar". Nada é gravado, e ela não entra nas notas não lidas. Se o mesmo PDF tiver notas de ações, elas são lidas normalmente.

Depois de importar notas, os desdobramentos, grupamentos e bonificações com custo publicado das ações em carteira entram sozinhos, e um aviso diz quantos; veja a tela [Eventos](eventos.md).

**Pela linha de comando:** `coir importar` pergunta antes de criar um titular novo. Com `--titular-novo criar` ele cria sem perguntar, e com `--titular-novo recusar` deixa essas notas de fora. Num script, sem essa opção, as notas do titular novo ficam de fora e o comando termina com o código 1. Para as notas que já estão em outra conta, a opção é `--nota-repetida importar` ou `--nota-repetida recusar`. Num script, sem ela, essas notas ficam de fora, o comando termina com o código 1 e o COIR volta a conferir na próxima importação.

Também na linha de comando, as notas recusadas na leitura aparecem agrupadas por corretora e layout, com os campos que faltaram. A corretora não identificada é perguntada depois de gravar (num script, o comando só diz como responder). Para dizer antes de ler: `coir importar --corretora 308=XP` (pelo código da B3) ou `--corretora 00000000000191=OUTRA` (pelo CNPJ); repita a opção para várias.

[Voltar ao índice do manual](../README.md)
