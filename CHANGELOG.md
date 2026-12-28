# Histórico de versões

Este projeto segue o [Versionamento Semântico](https://semver.org/lang/pt-BR/) (`MAIOR.MENOR.CORREÇÃO`):

* **MAIOR** – mudança que quebra a compatibilidade (ex.: novo formato da planilha de resultado);
* **MENOR** – funcionalidade nova que continua compatível;
* **CORREÇÃO** – correção de erro, sem funcionalidade nova.

O formato deste arquivo segue o [Keep a Changelog](https://keepachangelog.com/pt-BR/).

## [Não lançado]

### Alterado
- **Saldos iniciais: prejuízo de FII**: a tela e o manual agora explicam que o prejuízo de FII e Fiagro, inclusive em day trade, vai em "FII e Fiagro". Vale para quem traz os saldos de outro programa ou da versão 2 do COIR, que podem somar esse prejuízo às operações comuns ou ao day trade. O cálculo não mudou.
- **Ativos que saíram da bolsa**: o aviso de ativo parado agora diz o que houve com AXIA7 (convertida em AXIA3 ou resgatada em dinheiro), com os ETFs BXPO11, BDOM11 e SCVB11 (viraram BNKS11) e com os FIIs OUJP11 e VCJR11 (em liquidação). Vale para quem tem um deles na carteira; o COIR não lança nada sozinho.

## [3.3.0] - 2026-12-28

### Adicionado
- **Tela Resultados**, logo abaixo do Painel. **Ativo por mês** mostra quanto cada ativo (ou empresa) deu em cada mês do ano, ou em cada ano desde o início, com o ganho em azul e a perda em laranja, e diz se o total confere com a Apuração mensal. **Ganhos e perdas** separa por tipo de ativo, mercado e dia da semana, conta as operações com lucro e lista os ativos que mais renderam e os que mais perderam. **Futuros por mercadoria** soma os contratos de cada uma (mini-índice, milho, bitcoin...). Os filtros de corretora, categoria e mercado valem para essas três abas, e clicar num valor abre as operações que o formam. Nenhum imposto muda: a tela soma o que a apuração já calculou.
- **Resultados: resumo do mês**: a quarta aba mostra, em cada mês, quanto você comprou e vendeu, os custos, o IRRF, os proventos e o que entrou ou saiu, ao lado do resultado apurado. Clique num mês para ver a conta dele, com os custos separados por taxa e os proventos por tipo. "Desde o início" mostra uma linha por ano.
- **Etiquetas de estratégia**: em Operações, marque as operações e ponha uma etiqueta, como "longo prazo" ou "giro". Basta marcar a compra: a etiqueta acompanha a posição até ela zerar. A aba **Por etiqueta**, em Resultados, mostra quanto cada estratégia rendeu, e a soma é o total da tela. Não muda imposto, preço médio nem o livro, e as marcações continuam depois de reprocessar as notas.
- **Proventos: por ativo**: a aba nova mostra quem mais pagou, ano a ano, e quanto cada ativo pesa no total. Clique num ativo para ver os pagamentos dele.
- **Notas: filtro por ativo**: digite o código, ou parte dele, para ver só as notas em que o ativo foi negociado. Valem também as opções sobre a ação, o código antigo de quem trocou de nome e o contrato futuro que só teve ajuste no dia.
- **Painel: do gráfico para a apuração**: clique num mês do gráfico de resultado para abrir a memória de cálculo dele, inclusive num mês de outro ano, em "Desde o início".
- **"Novo" no menu**: a tela que acabou de chegar leva esse aviso até a próxima versão com novidades. Nesta, Resultados e Atualizações.
- **Senha para abrir o COIR, com o banco criptografado (opcional)**: na primeira abertura, o COIR pergunta se você quer criar uma senha, o que recomendamos, ou usar sem ela. Com a senha, o banco e os backups ficam guardados com criptografia: sem ela, nenhuma tela abre e o arquivo copiado não se lê. Antes de proteger, o COIR mostra a **chave de recuperação**, a única saída para quem esquece a senha: guarde-a fora do computador. O banco que você já tem é convertido uma vez, com backup e conferência; se algo falhar, nada muda. Em **Configurações › Senha e proteção**, dá para criar a senha depois, trocá-la ou tirá-la.
- **Bloqueio, para quem usa senha**: o cadeado no topo fecha o COIR na hora, e ele se bloqueia sozinho depois de 15 minutos sem uso (mude em **Configurações › Senha e proteção**). Os PDFs das notas, as planilhas da B3 e os relatórios exportados continuam sem senha, e o COIR avisa.
- **Senha na linha de comando**: se o banco tiver senha, `coir-cli` a pede. Os comandos novos são `banco proteger`, `banco trocar-senha`, `banco tirar-senha` e `banco recuperar`. Para tarefa agendada, a senha vem da variável `COIR_SENHA`.
- **Futuros de S&P 500 e de criptoativos**: o COIR passa a ler as notas com o micro de S&P 500 (WSP), o S&P 500 (ISP), o bitcoin (BIT, em reais, e BTC, em dólar), o ether (ETR) e a solana (SOL). Antes, a nota era recusada com "contrato futuro sem cadastro". Quem tinha bitcoin futuro aberto em 13/06/2025 vê a quantidade multiplicada por 10 a partir de 16/06/2025, como fez a B3 ao reduzir o contrato de 0,1 para 0,01 bitcoin; o resultado não muda. Na declaração, o S&P 500 vai em "Mercado futuro - índices" e os criptoativos em "Mercado futuro - outros".
- **Notas de corretora ou layout que o COIR não conhece**: cada corretora grava os textos no PDF numa ordem, mas o formulário impresso é quase o mesmo em todas. Quando a ordem do texto não deixa ler, o COIR agora remonta a página pela posição de cada campo e tenta de novo, em Bovespa e BM&F. Vale para corretora sem cadastro e para corretora conhecida que mudou o layout. Os totais continuam tendo de fechar: a nota lida assim entra com um aviso para você conferir as operações, e a que não fecha continua recusada. A posição não é usada para a nota que o COIR já sabe ler e que não fechou.
- **Carteira: valor de mercado**: a aba nova mostra quanto a carteira valia na data de um relatório consolidado da B3 que você importou, e o ganho ou a perda de cada ativo sobre o preço médio. O COIR não baixa cotação: usa o preço de fechamento e o valor impressos pela B3. Ativo sem preço no relatório aparece assim, nunca como zero. Para ver os relatórios que você já tinha importado, importe os mesmos arquivos de novo: o COIR completa os preços.
- **Carteira: FIIs**: a outra aba nova mostra quanto cada FII ou Fiagro pesa, quanto pagou mês a mês nos últimos 12 meses e quanto isso rendeu sobre o custo médio. A tela Proventos tem um atalho para ela.
- **Termo liquidado antes do vencimento**: em **Cadastros › Termo**, informe a data (e a quantidade, se foi só uma parte) em que o contrato foi liquidado. Serve para quem não tem a planilha de movimentação da B3. Quando a planilha mostra a liquidação, vale a data dela. Sem nenhuma das duas, continua valendo o vencimento.
- **Saldos iniciais com opções, futuros e posição vendida**: a custódia em 31/12 agora aceita opção comprada ou lançada, contrato futuro aberto (com a soma dos ajustes até ali) e ação, unit, ETF, BDR ou FII vendido a descoberto. O imposto sai no encerramento, como nas posições que têm nota. Na ação vendida a descoberto, o COIR pergunta se as vendas daquele mês ficaram no limite de isenção; sem a resposta, considera o ganho tributado e avisa.

### Alterado
- **Custódia inicial em dobro**: se as notas importadas já dão a posição do ativo naquela data, o COIR não grava a custódia, que somaria duas vezes, e explica o que fazer. A que já estava gravada continua valendo, e a Apuração mensal avisa.
- **COIR bem mais rápido**: as telas aproveitam o cálculo umas das outras em vez de refazer tudo. Num banco com muitos anos de notas, já com a criptografia, abrir as 14 telas leva um quarto do tempo a menos, e voltar ao Painel depois de gravar algo caiu de 4 para 1 segundo. Nenhum resultado mudou.
- **Ações de PME com isenção compradas a termo**: agora só são isentas se a compra e a liquidação estiverem dentro do prazo de aquisição da isenção. Antes bastava a data da compra. A lei não diz qual data vale, e esta é a leitura mais segura. Se você tem um contrato que atravessou o fim do prazo, o COIR avisa, e o imposto da venda dessas ações pode mudar.
- **Versões antigas do COIR não abrem o banco com senha**: elas dizem que o arquivo está danificado. Se criar a senha, use só esta versão ou mais novas. Quem usa sem senha não é afetado.
- **Cores mais sóbrias**: no tema claro, o fundo é um branco gelo acinzentado e os cartões, tabelas e janelas deixam o branco puro; no escuro, o azul forte dá lugar a um azul quase preto. O marinho do menu, os botões e os gráficos acompanham.
- **Telas de senha**: o símbolo do COIR e um cartão no centro da janela, com um botão principal largo, para desbloquear, criar a senha e usar a chave de recuperação.
- **Interface revista nos dois temas**: o menu destaca a tela aberta; a borda dos campos e o interruptor desligado ficaram visíveis no tema claro; as cores dos gráficos têm versão própria para o tema escuro, onde seis delas quase sumiam no fundo; o verde e o âmbar deixaram de ser vizinhos, para quem não distingue bem as cores. O total de compras e vendas da tela Operações, que saía cortado, passou para cima da tabela.
- **Mensagens mais claras**: "1 DARF em atraso" no lugar de "1 DARF(s) em atraso", em todas as telas; valor ou data que o COIR não entende agora diz qual é o campo e como digitar. Quem usa leitor de tela ouve o nome de cada campo em Outros custos e na Simulação.
- **Tela Futuros**: o grupo "Commodity" passa a se chamar "Outros", o nome da linha na declaração.
- **Esqueleto para o suporte**: o arquivo diz também o motivo da recusa por categoria, a página da nota no PDF e quanto cada layout conseguiu ler. Continua sem nenhum valor nem dado pessoal.

### Corrigido
- **Nota que ficava de fora sem aviso**: com duas cópias idênticas do mesmo PDF na pasta, se uma nota dele não entrasse, o COIR podia dar o arquivo como importado por completo e não voltar a lê-lo.
- **Valor digitado com ponto**: "0.125" e "12.3456" viravam 125 e 123.456. O ponto agora só separa milhar em grupos de três ("1.234" continua mil duzentos e trinta e quatro), e "1,234.56" é recusado. O mesmo vale para os números em texto das planilhas da B3.
- **BDR, FII, Fiagro e ETF no relatório consolidado da B3**: quando o relatório traz esses ativos em abas próprias (BDR, Fundos e ETF), o COIR não as lia nem avisava, e a Conciliação mostrava diferença neles. Se foi o seu caso, importe o mesmo relatório de novo: o COIR completa a posição. Se aparecer uma aba de posição que ele não conhece, agora avisa.
- **Venda no dia em que uma compra a termo liquida**: se no mesmo dia houvesse também exercício de opção ou venda a termo do mesmo ativo, o custo da venda à vista saía errado (parte dele era descontada duas vezes ou sumia) ou o cálculo parava. Quem teve esse caso pode ver mudar o resultado e o imposto do mês.
- **Ações de PME com isenção compradas a termo**: vendidas no dia da liquidação, continuavam contando como isentas, e uma venda seguinte saía com quantidade ou resultado errado. Se essa venda no dia der perda, ela compensa outros ganhos, e o COIR avisa que há outra leitura da lei. Em casos raros, vender tudo depois de um desdobramento parava o cálculo.
- **Transferência para uma conta com o ativo vendido a descoberto**: na visão por conta, a posição se fechava sem mostrar o resultado. Se só parte das ações cobre a venda, a isenção de PME das que sobram é mantida. O imposto não muda.
- **DARF de um titular na lista de outro**: ao trocar de titular enquanto o COIR calculava, a lista podia mostrar a DARF do carnê-leão (0190) da outra pessoa, ou deixar de mostrar a sua, até a próxima gravação.
- **Pagamento de DARF que sumia da tela**: se uma nota ou um evento lançado depois zerasse o imposto do mês, o pagamento registrado desaparecia. Agora ele continua na lista, com a explicação. Corrigir um pagamento também não apaga mais a observação.
- **Redução de capital com ações de PME isentas**: quando a redução passa do custo de um dos lotes (isento ou tributado), o COIR deixava o lote com custo negativo. Agora ele não calcula o ativo e diz o motivo, porque nenhuma norma diz como repartir o que passa.
- **Nota de futuros da BTG sem a conta legível**: o COIR podia tomar o telefone do rodapé pela conta. Agora a nota é recusada, com o motivo.
- **Botão "Procurar..."**: pastas com acento no nome voltavam trocadas quando o COIR abre no navegador.
- **Crédito do JCP pela declaração**: com muitos pagamentos no ano, a busca podia travar por horas.
- **PDF chamado "nota manual..."**: era tratado como nota digitada à mão.
- **Importar pela janela e pela linha de comando ao mesmo tempo**: a segunda importação parava com um erro técnico. Agora ela espera a primeira terminar, por até dois minutos, e pula o que já entrou. Vale para as notas e para as planilhas da B3. O banco não era afetado.
- **Planilha da B3 importada em outro titular**: o COIR respondia só "já importado"; agora diz que foi em outro titular.
- **Eventos em CSV**: linha com mais colunas que o cabeçalho é recusada com o número da linha, em vez de erro técnico.
- **Linha de comando**: ano ou data impossível, visão que não existe e lista vazia em `--formato` ou `--relatorio` dizem o que está errado, e o nome do titular tem o mesmo limite da tela.
- **Textos e datas cortados**: a data, o tipo e a conta em Eventos aparecem inteiros; a linha da ordem na Simulação não empurra mais a página para o lado; um aviso com endereço comprido não sai da caixa.
- **Relatório de IRRF**: o ano saía como "2.025", na tela e nos arquivos exportados.
- **Futuros: negócio que o COIR não reconhece**: a linha com ajuste zero e o nome da mercadoria fora do padrão podia ficar de fora sem aviso, porque não muda nenhum total. Agora a nota é recusada, com o motivo.
- **Nota de corretora sem cadastro em duas vias**: se o PDF do e-mail e o do portal davam nomes diferentes à corretora ("CORRETORA 999" e "CORRETORA CNPJ ..."), a mesma nota entrava duas vezes. O COIR agora reconhece que é a mesma e, por padrão, não importa a repetida.
- **Nota da Inter com corretagem cobrada**: era recusada com "líquido não fecha", porque o COIR lia a linha "IR Sobre Corretagem 0,00" no lugar da corretagem.
- **Nota de futuros com quantidade zero**: o COIR passa a recusar a nota, com o motivo. Antes ela entrava sem aviso e, se houvesse posição aberta no mesmo contrato, a apuração parava com um erro técnico em todos os meses.
- **Futuros cotados em dólar (café, soja, S&P 500, bitcoin em dólar, ether e solana)**: a nota, do PDF ou digitada, é recusada quando o ajuste em reais não corresponde ao dólar da época, como no sinal trocado ou na vírgula fora do lugar. Antes o COIR aceitava o valor sem conferir quando não havia outra linha com que comparar. A conferência depende do preço de ajuste do dia ou de compra e venda que se fecham no dia: a nota que só abre posição, sem a linha de ajuste, continua sem ela. As notas já importadas não mudam; reprocessar mostra as que não passam na conferência, mas não as retira.

## [3.2.2] - 2026-12-25

### Adicionado
- **"Atualizar tudo" na tela Atualizações**: um clique consulta a versão do programa, baixa e passa a usar as tabelas novas da CVM e do Banco Central e, com a sua autorização, consulta a B3. O resultado de cada parte aparece ali mesmo, e uma que falha não impede as outras. Antes eram três botões, e as tabelas pediam um segundo clique para valer.
- **Tabelas em dia sem intervenção**: na mesma tela, escolha se, ao abrir, o COIR não consulta nada (o padrão), só avisa ou atualiza sozinho as tabelas da CVM e do Banco Central. O programa continua só avisando que há versão nova. Se você voltar às tabelas anteriores, a opção passa a "só avisar", para não trazê-las de novo na próxima abertura. Quem já tinha ligado "Verificar ao abrir" continua como estava: só avisa.
- **Andamento no topo da janela**: enquanto o COIR consulta a B3 ao abrir ou baixa tabelas novas em segundo plano, o topo mostra em qualquer tela o que está sendo atualizado, quanto já foi ("12 de 45") e uma barra de progresso. Quando a consulta à B3 termina, um aviso diz se deu certo. Antes ela rodava sem nenhum sinal.
- **Restaurar um backup quando o banco não abre**: se o arquivo do banco estiver danificado, vazio ou tiver sumido da pasta, a tela de erro mostra os backups mais recentes e restaura com um clique; também deixa escolher outra pasta de dados ou começar um banco vazio, guardando os backups antigos à parte. Antes, a mensagem mandava restaurar, mas não havia por onde, e um banco que sumiu ou ficou com 0 bytes abria como se fosse o primeiro uso.
- **Conferência do banco ao abrir**: o COIR confere se o arquivo do banco está inteiro (leva centésimos de segundo) e avisa se não estiver.

### Alterado
- **Textos mais curtos nas telas**: as explicações do alto das telas ficaram com o essencial, e o detalhe está no manual, no botão **Como faço?**. Os avisos longos do cálculo (Declaração anual, Apuração, Proventos, Futuros, Conciliação e Importar) aparecem em uma linha, com **Ler tudo**.
- **Relatórios sem colunas vazias**: nas tabelas largas, as colunas sem valor no ano começam escondidas, a tela diz quantas são e o botão **Colunas** as mostra. Os arquivos exportados não mudam. Na Apuração mensal, a coluna "PME (isento)" só aparece para quem tem esse resultado.
- **O programa abre mais rápido**: as bibliotecas de Excel e de PDF só são carregadas ao importar planilhas ou exportar.
- **Menu lateral mais compacto**: a altura das linhas acompanha a da janela, e todas as telas aparecem sem rolar o menu, também em notebooks com tela de 1366 × 768. "Carteira e preço médio" fica numa linha só, as setas dos grupos ficam alinhadas e a linha inteira responde ao clique.

### Corrigido
- **Evento que faltava na segunda corretora**: com ações do mesmo ativo em duas corretoras e as notas importadas em momentos diferentes, o desdobramento, o grupamento ou a bonificação já lançado numa conta era dado como lançado também na outra, e a quantidade e o preço médio ficavam errados sem aviso. Agora cada conta recebe o seu. Se você lançou a soma das contas num evento só, ele continua valendo. Se tinha apagado de propósito o de uma das contas, ele pode voltar uma vez: apague de novo, e o COIR não o traz mais.
- **Evento com a quantidade de antes**: se você importa notas antigas depois que o COIR lançou o evento, a posição daquela data muda e o evento ficava com a quantidade velha. Agora ele volta para **A conferir** como "quantidade mudou", já com o número novo, e **Gravar** corrige o mesmo evento. A quantidade que você mesmo mudou ao gravar não é questionada.
- **Dois eventos do mesmo ativo em poucos dias**: lançado o primeiro, o segundo sumia da lista como se já estivesse lançado. Agora ele continua em **A conferir**, com o aviso de que há outro por perto.
- **Ação vendida a descoberto**: o desdobramento, o grupamento e a bonificação de uma ação vendida a descoberto eram ignorados em silêncio, e a recompra dava um resultado errado. Agora aparecem em **A conferir**, com a quantidade que passa a ser devida, e nunca entram sozinhos. Para cisão, subscrição, outra classe e restituição de capital, que não têm norma nesse caso, o COIR avisa e diz o que conferir. Também passou a avisar quando a ação vendida a descoberto deixa de ser negociada na bolsa.
- **Comprado numa corretora e vendido a descoberto em outra**: o evento das duas contas entra e sai junto, e o cálculo soma os dois sobre a posição do titular. Antes o COIR recusava um deles, conforme a ordem.
- **Cisão de companhia nova**: se o COIR não reconhecia o código da empresa que nasceu da cisão, a proposta sumia. Agora ela aparece e pede o código.
- **FII comprado ou vendido a termo**: o resultado entrava nas operações comuns, a 15%. Agora vai para FII, a 20%, e o prejuízo só compensa ganho de FII. Só muda para quem operou cota de FII a termo.
- **Obrigatoriedade de declarar**: o aviso somava só parte das vendas. Agora conta o valor bruto de todas as vendas do ano: day trade, exercício de opções, termo e leilão de frações.
- **Evento lançado errado mudava o resultado sem aviso**: um evento que zerava a posição e deixava custo sobrando, uma bonificação ou um desdobramento lançados como entrada numa posição vendida e um evento de direito de subscrição lançado na ação em vez do direito davam um número errado. Agora o COIR isola o ativo, diz o que está errado e como lançar.
- **Centavo a mais ou a menos**: quando o preço médio era uma dízima, um resultado que terminava exatamente em meio centavo podia arredondar para baixo.
- **Centavo do rateio dos custos**: quando duas operações da nota empatavam na sobra de um centavo, ele podia ir para qualquer uma. Agora vai sempre para a primeira. Pode mudar um centavo no custo de algumas operações; o total da nota é o mesmo.
- **Tabelas da CVM e do Banco Central que não chegavam**: a coleta semanal juntava a Selic e o dólar novos, mas o pacote que o programa baixa não era publicado, e eles só vinham com a versão seguinte do COIR.
- **Planilha da B3 com defeito**: um arquivo cortado, protegido, de outro tipo ou com data ou número impossível parava a importação com "Erro inesperado". Agora só esse arquivo é recusado, com o motivo, e os outros entram. Linha com dados e sem data ou código não é mais ignorada em silêncio.
- **Valores impossíveis nos lançamentos à mão**: data no ano 0202, quantidade quebrada, preço absurdo ou texto enorme passavam em alguns campos e quebravam outras telas depois. Agora cada campo recusa na hora e explica. Nota com data futura gera um aviso para conferir o relógio do computador.
- **Backup que não terminava**: com o banco preso por outro programa, o COIR ficava esperando para sempre. Agora desiste em alguns segundos, diz o motivo e não grava nada.
- **Backup de banco danificado**: a cópia estragada entrava na lista e, com o tempo, empurrava os backups bons para fora. Agora cada backup é conferido antes de entrar na lista.
- **Atualização do banco interrompida**: se o computador desligasse durante a passagem para uma versão nova, o banco podia ficar pela metade. Agora a mudança vale inteira ou não vale.
- **Programa que não abria por causa de um arquivo estragado**: com as tabelas baixadas ou a configuração danificadas no disco, o COIR não abria, às vezes sem mensagem nenhuma. Agora ele usa as tabelas que vieram no programa ou a cópia da configuração e avisa.
- **Pasta de dados fora do ar**: com o HD externo ou a rede desconectados, o COIR abria como se fosse o primeiro uso. Agora diz que a pasta não foi encontrada.
- **Resposta estranha da internet**: página de aviso do provedor, download cortado ou pacote incompleto no lugar das tabelas davam "Erro inesperado". Agora o COIR recusa, explica e segue com as tabelas de antes.
- **Títulos de coluna cortados**: o título maior que a coluna agora quebra a linha. Em telas de 1366 × 768, a Apuração mensal mostrava "Vendas de ações…" e "Imposto dev…".
- **"Falta a Selic" nos primeiros dias do mês**: a Selic do mês que acabou só chega às tabelas alguns dias depois, e o sino avisava já no dia 1º. Agora só avisa depois do dia 10.
- **Selo do histórico antigo da B3**: para quem marcou que não tem versão anterior, o selo dizia "Falta" em verde. Agora diz "Dispensado".
- **Leitor de tela**: os botões que só têm ícone (menu, olho, sino, tema, copiar, excluir) ganharam nome.
- **Registro de atividades**: um erro nas telas Eventos, Simulação, Suporte ou no carnê-leão aparecia sem o nome da tela.
- **PDF cortado na pasta das notas**: se o computador desligasse durante a cópia, o arquivo podia ficar pela metade. Agora ele só aparece na pasta depois de gravado inteiro.
- **"Acesso negado" ao atualizar as tabelas da B3 com a pasta de dados no Dropbox ou no OneDrive**: esses programas, e às vezes o antivírus, seguram por instantes cada arquivo que o COIR acabou de gravar, e a coleta parava com "Erro inesperado: PermissionError: [WinError 5]". O COIR agora insiste por alguns segundos até o arquivo ser solto. Se ninguém soltar, a tela diz o motivo, as tabelas em uso continuam e a coleta segue de onde parou na próxima tentativa. Vale também para as tabelas da CVM e do Banco Central, as configurações e a limpeza dos backups antigos.

### Segurança
- **A janela só responde ao próprio computador, também pelo nome**: ela já aceitava conexão só deste computador. Agora recusa o pedido que chega com o nome de um site, um truque (DNS rebinding) que uma página maliciosa aberta no navegador poderia usar para ler as telas do COIR.

## [3.2.1] - 2026-12-24

### Corrigido
- **Cadastro de ativos da B3 recusado com "cabeçalho inesperado"**: a B3 mudou o arquivo de lugar e de formato, e a 3.2.0 só lia o antigo. O COIR agora lê os dois, e a tela Atualizações mostra o caminho certo: no site da B3, Boletim Diário do Mercado > Renda variável > Resumo de ações, tabela **Cadastro de instrumentos**, em CSV. A data do cadastro passou a vir só no nome do arquivo, então importe com o nome que a B3 dá; sem a data, o COIR recusa e explica. A tabela de mesmo nome em Derivativos não é usada, e o COIR avisa se for ela. O passo a passo está no manual da tela Atualizações.

## [3.2.0] - 2026-12-24

### Adicionado
- **Tela Atualizações**: a versão do programa, as tabelas da CVM e do Banco Central e as da B3 saem de Configurações e ganham tela própria no menu Sistema, com um selo que diz se cada uma está em dia.
- **Aviso do que está desatualizado**: o sino e o Painel avisam quando as tabelas da B3 têm mais de 30 dias, quando falta a Selic de um mês já encerrado, quando há versão nova do programa ou faz mais de 30 dias que ela não é verificada, e quando falta o histórico antigo da B3.
- **Histórico antigo da B3**: quem ainda tem a pasta ou o zip de uma versão da 3.1.1 à 3.1.9 traz dela os eventos e proventos que a B3 não lista mais. Só entra o que falta: nada do que está em uso é apagado. Quem já abriu a 3.1.9 não precisa fazer nada, porque a cópia que ela deixou entra em uso sozinha.

### Alterado
- **Consulta à B3 só com a sua autorização**: antes da primeira consulta, o COIR pergunta uma vez e explica o que vai para a B3 (só os códigos das empresas e dos fundos das suas notas e planilhas, com o antigo ou o novo de quem trocou, o nome de pregão das empresas e, com nome desconhecido, o ano da nota) e o que não vai (CPF, nome, corretora, conta, quantidades, preços e valores). A pergunta não segura a abertura nem a importação, e fechar sem responder não autoriza. Quem recusa continua com os dados que já tem. Dá para autorizar ou retirar a autorização na tela **Atualizações** ou por `coir tabelas-b3 autorizar`.
- **Tabelas da B3 coletadas no seu computador**: o cadastro de ativos, os nomes de pregão, os tipos de ativo, os emissores, os eventos e os proventos da B3 deixam de vir no programa e no pacote público. O próprio COIR consulta as páginas públicas da B3 e grava as tabelas na sua pasta de dados (`b3_local`). A consulta acontece ao importar notas, ao abrir o programa quando a última coleta tem alguns dias (dá para desligar) e pelo botão da tela Atualizações. Vão à B3 as listas gerais e o código de 4 letras das empresas e dos fundos das suas notas e relatórios, de todos os titulares, inclusive posições já encerradas. Nenhum CPF, quantidade ou valor sai do computador. Se a nota traz um nome de pregão que o COIR não conhece, a tela Importar oferece **Baixar nomes de AAAA e tentar de novo**, que baixa o arquivo de cotações só do ano dessa nota e importa o arquivo de novo. As telas DARF e Declaração anual mostram de quando são os dados da B3 em uso. A tabela nova só entra depois de conferida e de uma vez: falha no meio, sem internet ou resposta fora do formato deixa a anterior em uso, e **Voltar à anterior** desfaz a última coleta. Uma coleta interrompida continua de onde parou. Empresas, fundos e cotações são independentes: se a B3 não responde a uma, as outras entram, o COIR avisa qual faltou e nela valem os dados de antes; pedido recusado pela B3 só é tentado de novo no outro dia. Na primeira vez, o COIR aproveita as tabelas de um pacote já baixado.
- **Cadastro de ativos da B3 por arquivo**: a B3 recusa o pedido automático do Cadastro de Instrumentos, então você o baixa pelo navegador e importa na tela Atualizações (ou com `coir tabelas-b3 importar-cadastro`). Só é preciso quando o COIR avisar, em DARF e Declaração anual, que há ativos das suas notas fora do cadastro: sem ele, um desdobramento ou grupamento desses ativos pode não aparecer. Arquivo cortado, mais antigo que o em uso ou salvo de novo por outro programa é recusado, e o cadastro anterior continua valendo.
- **Pacote público**: agora só traz os eventos dos documentos da CVM, os cadastros da CVM, a Selic e o dólar do Banco Central e a curadoria do COIR. As tabelas da B3 de um pacote baixado antes são ignoradas. Ele passa ao formato 4: as versões até a 3.1.9 não o usam, avisam para atualizar o COIR e continuam com as tabelas que já têm.

### Corrigido
- **Notas da Clear de 2020 com FII recusadas com "ativo não encontrado"**: nessas notas o código do fundo vem no meio da especificação, entre o nome e a classe ("FII BCFFII BCFF11 CI", "FII KINEA KNRI11 CI ER"), e o COIR procurava o nome com o código junto. Agora, em qualquer corretora, um código no meio da especificação é usado e conferido como o código impresso depois de " - ": ele tem de estar nas tabelas e, se o nome sem ele também estiver, ser o do mesmo ativo na data. Se não estiver nas tabelas, se nome e código forem de ativos diferentes ou se houver mais de um pedaço com forma de código sem que exatamente um deles esteja nas tabelas, a nota é recusada com o motivo. Nomes de pregão que já trazem um pedaço parecido com código ("ISHARE SP500 CI", "BB FIXA11 CI") continuam lidos pelo nome.

### Segurança
- **Biblioteca orjson retirada do programa**: ela vinha junto com a interface e tem quatro falhas de segurança divulgadas em dezembro de 2026, uma delas crítica, sem versão corrigida pelo autor. O COIR passa a usar no lugar dela o leitor de JSON do próprio Python. As telas recebem os mesmos dados, e nada muda nos cálculos.
- **Parte do Pillow com falha fora do pacote**: a biblioteca de imagens tem uma falha na função ImageMath, que o COIR nunca usou. O módulo deixa de ir no programa até sair a versão corrigida.

## [3.1.9] - 2026-12-23

### Adicionado
- **Cópia das tabelas da B3 na pasta de dados**: ao abrir, o COIR guarda ali, em `b3_local`, as tabelas de eventos e proventos que está usando, para uma versão futura não perder o histórico antigo. São cerca de 1,5 MB, e nada muda nos cálculos.

### Corrigido
- **Notas da BB de 2026 recusadas com "ativo não encontrado"**: desde 2026, a BB imprime o código depois do nome do ativo ("AMBEV S/A ON - ABEV3", "FII ALIANZA CI - ALZR11"), e o COIR procurava o nome com o código junto. Agora, em qualquer corretora, o código impresso depois de " - " é usado e conferido: ele tem de estar nas tabelas e, se o nome também estiver, ser o do mesmo ativo na data. Se não estiver nas tabelas ou se nome e código forem de ativos diferentes, a nota é recusada com o motivo. O fracionário (final F) vale como o lote padrão; na opção, o código tem de ser o da série ou o do ativo-objeto. Quando o nome valia para dois códigos na data, o código impresso decide.
- **Nota de compra da Inter DTVM recusada**: em notas de compra, a Inter imprime o valor líquido das operações, o "Total A" e o líquido com sinal de menos além do D ("-1.234,56 D"). O COIR só aceitava esse formato no total da Bolsa e recusava a nota com "resumo Inter: valor líquido não fecha com vendas e compras". Agora o sinal de menos é tratado como débito em todos esses totais, e a conferência dos totais continua a mesma. Um valor negativo com C, nunca visto, continua recusando a nota.
- **Nota de Tesouro Direto**: a "Nota de Negociação de Títulos Públicos" era recusada com "EASYNVEST: perfil sem gramática para bovespa", como se faltasse algo no COIR. Agora ela é reconhecida, de qualquer corretora, e aparece na tela Importar como **não se aplica**, com o aviso "nota de Tesouro Direto (títulos públicos): fora do escopo do COIR; não é preciso importar". Ela não é recusada nem entra nas notas não lidas, e as notas de ações do mesmo PDF são lidas normalmente.
- **Evento anunciado para uma data futura**: um grupamento ou desdobramento já publicado, mas com a data ex ainda por vir, podia ser lançado antes da hora com a quantidade de hoje; se você comprasse ou vendesse até lá, ela ficava errada. Para o titular sem nenhuma nota, só com a custódia inicial, ele podia até entrar sozinho. Agora essa proposta não é lançada antes da data ex, nem sozinha nem pelo botão Gravar: a tela Eventos mostra o ativo e a data anunciada, e a quantidade é calculada quando ela chegar. O aviso não conta nas pendências.
- **PDF que não é nota não pergunta mais a corretora**: um informe de rendimentos ou um extrato junto com as notas trazia o CNPJ da corretora, e a tela Importar perguntava "Qual é a corretora?" por causa dele, além de oferecer o esqueleto para o suporte de um arquivo que nem era nota. Agora só as páginas com cara de nota (número da nota, data do pregão ou linhas de negócio) fazem o COIR perguntar a corretora e ganham o detalhe campo a campo. O PDF que não é nota continua aparecendo como não lido, com o motivo.
- **CNPJ oculto no detalhe das notas não lidas**: o detalhe na tela Importar e na linha de comando mostrava o CNPJ impresso na nota, que pode ser o de um cliente pessoa jurídica. Agora ele aparece só como "não mostrado", como no esqueleto. A pergunta da corretora continua mostrando o CNPJ, para você saber de qual corretora se trata.
- **Cabeçalho fora do lugar não acusa mais os três campos**: quando o número da nota, a folha e a data do pregão estavam todos na nota, com o valor ao lado, mas fora da posição que o layout lê, o detalhe dizia que nenhum dos três tinha sido lido. Agora aparece um item só, "cabeçalho (número, folha e data)", explicando que o problema é a posição.

### Atualizado
- **Tabelas de referência (FIIs e eventos de outubro a dezembro de 2026)**: trocas de código APXM11 → VIML11 e VCRR11 → STAY11; incorporações de LVBI11 (HGLG11) e EMAE3/EMAE4 (SBSP3) no aviso de ativo que parou de negociar; tipo de STAY11, TUDO11 e BDEV11; Selic de novembro de 2026.
- **Grupamentos de janeiro de 2027 e saída da ARND3**: conferidos nos documentos da CVM. Grupamento da Renova (RNEW3 e RNEW4, 4 ações viram 1, negociação agrupada a partir de 12/01/2027) e da Paranapanema (PMAM3, 10 viram 1, a partir de 22/01/2027); até lá, a quantidade e o preço médio não mudam. No aviso de ativo que parou de negociar, entrou a Arandu (ARND3, resgate a R$ 0,78 por ação, fora da bolsa desde 23/11/2026), e o da EMAE3/EMAE4 passou a citar o fato relevante da companhia em vez da imprensa.
- **Biblioteca docutils**: versão 0.23.1, de manutenção; nada muda no uso do programa.

## [3.1.8] - 2026-12-21

### Adicionado
- **Notas que o COIR não leu, campo a campo**: antes, a nota recusada na leitura (corretora sem perfil, layout diferente, rótulo fora do padrão) trazia só uma mensagem geral. Agora a tela Importar mostra uma tabela com um grupo por linha: notas da mesma corretora, do mesmo segmento e do layout mais próximo ficam juntas, com o que faltou ("código 999 na B3, 14 notas: não leu data do pregão"). Clicando no grupo, aparece cada campo da primeira nota como lido, não lido ou "lido, mas não fecha": corretora, número, data do pregão, folha, conta e CPF (sem mostrar os valores), negócios, cada custo e o líquido. Das outras notas do grupo aparece só o que muda. A leitura continua depois do primeiro campo que falha, mas nada muda na gravação: a nota que não fecha continua recusada. A linha de comando mostra os mesmos grupos.
- **Esqueleto da nota para o suporte**: no detalhe do grupo, o botão **Preparar esqueleto para o suporte** monta um arquivo pequeno só com as linhas dos campos com problema e algumas vizinhas. Ficam apenas os rótulos das notas; cada dígito vira 9 e qualquer outra palavra vira x. O COIR não procura os dados pessoais para apagar: só deixa passar o que está numa lista fixa de palavras das notas, e confere de novo no fim. Assim, nome, CPF, conta, endereço, e-mail e telefone não saem, nem as palavras dos dados cadastrados do titular. O arquivo aparece inteiro antes de ser gravado; depois o COIR abre a mensagem para o suporte, e você anexa e envia.
- **Qual é a corretora?**: quando nenhuma corretora conhecida bate com o nome, o CNPJ e o código impressos, a tela Importar avisa depois de gravar e pergunta qual é (as conhecidas ou "Outra"). A resposta fica guardada pelo código da B3 ou pelo CNPJ e vale a partir da próxima importação, com a mesma conferência dos totais. Se já houver notas gravadas com o nome provisório ("CORRETORA 308"), o COIR não aceita uma corretora conhecida, para essas notas não ficarem em dobro; pelo mesmo motivo, a escolha que já gravou notas não pode ser trocada nem esquecida. As escolhas aparecem em Configurações, com o botão **Esquecer**. Na linha de comando: `coir importar --corretora 308=XP`. O banco ganha uma tabela nova, criada sozinha na abertura, com backup antes.
- **Aviso da compra a termo que fecha uma posição já vendida**: quando o ativo já estava vendido antes da compra a termo, a liquidação fecha essa posição, e a data dela decide o mês do ganho e da DARF. Sem a movimentação da B3, o COIR usa o vencimento, e a liquidação antecipada passava sem aviso. Agora a Apuração mostra a posição vendida, o resultado e o mês em que ele ficou, e pede para conferir a data no extrato da corretora. Também avisa quando outra compra fechou a posição antes do vencimento, porque a ordem das duas pode mudar o resultado e a isenção. Não avisa quando a data não mudaria nada. Nenhum cálculo muda.
- **Aviso na abertura quando a pasta de dados não é a última que você escolheu**: quem tem a variável `COIR_DADOS` no Windows podia escolher uma pasta no programa, reabrir e continuar lançando em outra, sem perceber. Agora uma faixa no topo de todas as telas mostra a pasta em uso e a última escolhida, com dois botões: **Usar a pasta escolhida**, que troca na hora e vale até fechar o programa, e **Continuar na pasta em uso**, que grava a pasta atual como a escolhida. Se a pasta escolhida não for encontrada ou não tiver mais o banco, a faixa avisa e não oferece a troca. Sem divergência, nada aparece. A variável continua valendo mais, e o COIR não a altera.
- **Aviso de nota repetida em outra conta**: se a corretora imprime o número da conta de outro jeito, a mesma nota entrava duas vezes, uma em cada conta, e as operações contavam em dobro na carteira e no imposto. Agora, antes de gravar, o COIR procura as notas do mesmo titular com a mesma corretora, número, data e operações em outra conta, mostra quantas são, onde estão e onde entrariam, e pergunta o que fazer. **Não importar** já vem marcado, e o COIR lembra da escolha. Vale para o que já está no banco e para os arquivos do mesmo lote. Nada do que já foi gravado é apagado nem corrigido.
- **Desfazer a importação**: depois de importar notas ou planilhas da B3, a tela Importar mostra o que entrou e o botão **Desfazer esta importação**. Com a sua confirmação, o banco volta a como estava antes: saem as notas, o titular criado e os eventos lançados sozinhos por causa dela. Os PDFs e as planilhas continuam na pasta. O botão some quando algo mais é gravado depois, para não apagar o que veio em seguida; nesse caso, o backup continua em Configurações.
- **Notas da BB Investimentos (Bovespa)**: o COIR reconhece a nota da BB pelo nome e pelo CNPJ da corretora e lê o número da nota ("DDMMAAAA/número"), a conta com pontos e os totais do CBLC, da Bolsa e das despesas, que a nota imprime sem D/C (o sentido vem da compra). A conciliação confere a nota ao centavo. Validado com uma nota de FII de 2020; notas da BB com opções, termo ou day trade ainda precisam ser enviadas para conferência.
- **Notas da Inter DTVM (Bovespa)**: reconhecidas pelo nome e pelo CNPJ da corretora, com cabeçalho em linha única, mercado "VIS", notas de rodapé nos rótulos e total da Bolsa negativo. A conciliação confere a nota ao centavo. Validado com uma nota de 2020 (vista); opções, termo e day trade ainda precisam de nota para conferência.
- **Conferência dos arquivos do programa ao abrir**: se a pasta do COIR ficou incompleta (zip extraído pela metade, arquivo levado pelo antivírus, cópia de outra versão por cima), o programa não abria e mostrava um erro técnico como "No module named ...". Agora o `COIR.exe` e o `coir-cli.exe` conferem os arquivos antes de tudo e, se faltar algum ou se um deles não for o da versão, mostram quais são e como resolver: baixar o zip de novo, conferir o SHA256 e extrair numa pasta nova e vazia. A conferência leva cerca de 0,2 segundo.

### Alterado
- **Importar a pasta pede confirmação**: antes de importar, o COIR mostra o caminho completo da pasta, quantos arquivos são novos e quantos já foram importados, com os botões **Importar**, **Trocar a pasta** e **Cancelar**. Se não houver nada novo, ele avisa em vez de importar. Vale para as notas e para as planilhas da B3.
- **Titular novo só entra com a sua confirmação**: antes, uma nota com CPF não cadastrado criava o titular sozinha. Agora o COIR mostra o nome, parte do CPF e quantas notas são dele, e pergunta se deve criar o titular ou deixar essas notas de fora. Também vale para PDFs escolhidos ou arrastados. No primeiro uso, com notas de uma pessoa só, nada muda.
- **Linha de comando**: `coir importar` pergunta antes de criar um titular. **Quem usa o comando em script precisa agir**: sem a opção `--titular-novo criar`, as notas de CPF não cadastrado ficam de fora e o comando termina com o código 1. Com `--titular-novo recusar`, elas ficam de fora e isso não conta como erro. O mesmo vale para a nota que já está em outra conta, com a opção `--nota-repetida importar` ou `--nota-repetida recusar`: num script, sem ela, a nota fica de fora e o comando termina com o código 1.
- **Aviso da variável COIR_DADOS em Configurações**: quem tem essa variável de ambiente no Windows podia trocar a pasta de dados no programa e, ao reabrir, voltar para a pasta da variável, com outro banco, sem nenhum aviso. Agora a seção **Pasta de dados** e o assistente inicial mostram as duas pastas, dizem qual será usada na próxima abertura e como resolver. Se a variável aponta para a pasta em uso, aparece só uma linha. Sem a variável, que é o caso da maioria, nada muda. O COIR não altera nem apaga a variável, e ela continua valendo mais que a pasta escolhida.

### Corrigido
- **Nota em dobro quando a corretora ganha perfil**: a nota de uma corretora sem perfil que o COIR conseguiu ler pelo layout padrão fica gravada com um nome genérico, como "CORRETORA 077". Quando essa corretora ganha perfil (a BB e a Inter nesta versão), a mesma nota lida de novo chegava com o nome certo e entrava outra vez, contando as operações em dobro. Agora o COIR compara a nota com as gravadas com nome genérico, pelo número, pela data e pelas operações, e faz a mesma pergunta da nota repetida em outra conta, dizendo com que nome ela já está gravada; por padrão, ela não entra. Para trocar a nota antiga pela lida com o nome certo, importe de novo o mesmo PDF com **Reprocessar notas já importadas** marcado.
- **Um perfil de corretora com erro não impede mais a importação**: um arquivo de perfil inválido na pasta do programa fazia toda importação falhar com "Erro inesperado", mesmo para as notas de outras corretoras. Agora esse perfil fica de fora, as outras notas entram normalmente, e só a nota que ele deveria reconhecer é recusada, com o nome do arquivo a corrigir. Isso aparecia quando alguém copiava arquivos de outra versão para dentro da pasta do COIR.
- **Anonimização das cópias de notas de corretora não reconhecida e de notas da BB**: a cópia deixava à mostra a conta com pontos e dígito (como "1.234.567-8"), a agência e a conta corrente bancárias, e a linha com o nome do cliente depois do CPF, que a leitura não achava (e, sem ela, o bloco de endereço não era trocado). Agora essas linhas e o "CEP CIDADE - UF" do endereço são trocados, em qualquer corretora. O endereço e o número da casa de uma corretora desconhecida continuam dependendo dos dados que o titular informou (Suporte > Dados para ocultar).
- **Aviso da compra a termo**: a compra a termo que vence no ano seguinte gerava um aviso na Apuração mesmo sem nada a conferir. As ações entram na carteira no vencimento, pelo preço a termo, e isso é o normal do contrato: não precisa de outra nota nem de aviso. Agora a compra a termo só avisa quando há algo a conferir: houve venda à vista do mesmo ativo antes do vencimento, a posição já estava vendida antes dela, ou a movimentação da B3 importada cobre todo o contrato e não mostra a liquidação. A venda a termo sem a movimentação da B3 continua avisando, porque quem pode antecipar a liquidação é o comprador.
- **Um aviso por contrato a termo**: a ordem executada em vários negócios da mesma nota repetia o aviso, um para cada negócio. Agora sai um aviso só, com a soma das ações e, quando ele mostra o resultado em jogo, com a soma dos resultados no mês que o aviso cita (antes, a parte já liquidada em outro mês entrava na soma). Nenhum cálculo muda: as datas, o preço médio, o ganho e a DARF são os mesmos.
- **Termo executado em vários negócios**: quando uma ordem a termo saía em vários negócios da mesma nota e havia outro contrato do mesmo ativo na mesma corretora, o COIR podia ligar a linha "Liquidação Termo" da movimentação da B3 ao contrato errado, o que mudava a data da liquidação, o preço médio e o ganho. Exemplo: um contrato de 1.000 ações em 600 + 400 e outro de 300. Agora a linha da B3 é comparada com a soma do contrato. Quando ela é de um negócio só, o preço e a quantidade da linha dizem qual. Se a B3 mostra uma parte liquidada sem indicar o negócio, o COIR reparte as ações na proporção da quantidade que falta em cada um (nenhuma norma trata disso; é critério do COIR) e avisa quando os preços são diferentes e a repartição pode mudar o resultado. Contratos de um negócio só continuam como antes.
- **Botões e avisos mais legíveis, principalmente no tema escuro**: no tema escuro, os botões sem fundo ("Trocar a pasta", "Como faço?", "Apagar"), as caixas marcadas e os campos com erro usavam as cores do tema claro e quase sumiam no fundo. Agora cada tema tem as suas, com o contraste mínimo de 4,5 para 1 recomendado pela norma de acessibilidade WCAG. Nos dois temas, o botão **Fechar** dos avisos, que saía azul sobre vermelho, ficou branco, e o âmbar, o cinza dos gráficos, os links e o contador do sino ganharam um tom um pouco mais forte. Só as cores mudam.
- **Registro de atividades depois de trocar a pasta de dados**: ao trocar a pasta de dados com o programa aberto (pelo assistente, pela faixa da abertura ou por Configurações), o registro de atividades (`logs/coir.log`) continuava gravando também na pasta anterior, e o arquivo dela ficava preso até fechar o programa. Agora cada linha vai só para a pasta em uso e o arquivo da pasta anterior é fechado na troca, podendo ser movido ou apagado. O registro de auditoria, que pode ir ao suporte, já trocava de pasta corretamente; agora também não recomeça a sessão quando a mesma pasta é escolhida de novo escrita de outro jeito. Nenhum cálculo muda.

## [3.1.7] - 2026-12-16

### Adicionado
- **Carnê-leão do dividendo de BDR**: o dividendo de BDR é rendimento do exterior e não é isento. Até aqui o COIR só avisava. Agora a tela Proventos ganhou a seção **Dividendos de BDR · carnê-leão**, onde você digita, para cada crédito da B3, o bruto e o imposto retido em US$ do informe do banco depositário (a B3 mostra só o líquido em R$). O COIR converte pelo dólar de compra do último dia útil da 1ª quinzena do mês anterior e calcula o carnê-leão do mês pela tabela mensal. Ele aplica o desconto simplificado desde 05/2023 e a redução da Lei 15.270 desde 2026. Compensa o imposto pago nos EUA (ou em outro país com acordo ou reciprocidade) até o imposto do mês, e a sobra passa para os meses seguintes do ano. Cada mês mostra **Como foi calculado**, passo a passo. A DARF 0190 aparece na tela DARF ao lado da 6015, com vencimento, multa e juros de mora e o acúmulo abaixo de R$ 10. O pagamento é registrado separado. Na tela Declaração entra a ficha **Rendimentos de PF/Exterior** (coluna Exterior e coluna Carnê-Leão com a DARF paga) e o imposto pago no exterior na ficha Imposto pago. Os outros rendimentos do carnê-leão do mesmo mês (aluguel, pensão, trabalho sem vínculo) podem ser informados para a DARF sair com o total. Com outras deduções, use o Carnê-Leão Web da Receita. Sem o informe de um crédito, o mês fica sem cálculo e aparece nas Pendências. O pacote de referências ganha duas tabelas: o dólar de compra de cada quinzena (Banco Central) e a tabela mensal do IRPF desde 2008.
- **Declaração de anos anteriores**: a tela Declaração e a exportação agora geram as fichas dos exercícios 2018 a 2024 (anos-calendário 2017 a 2023), para conferir ou retificar declarações antigas. Antes só saíam a partir do exercício 2025. Cada ano usa os códigos do programa da Receita daquele exercício, conferidos nas tabelas e na ajuda do próprio programa. Até 2021 a ficha Bens e Direitos tinha um código só (31 ações, 47 opções, 73 FII, 74 ETF e FIP); de 2022 a 2024 o ETF fica no 07.09 e o FIP no 07.06; o "Outros" dos isentos era o 26 até 2022. Ativo sem código próprio naquele programa (por exemplo, BDR e JCP a receber até 2021) sai em aviso, com os valores, para declarar à mão, em vez de um código adivinhado.
- **Site: vídeo, mensagens e depoimentos**: a página inicial de coir.com.br mostra, ao lado da apresentação, o vídeo "primeiros passos" do canal @coirapp. Até o clique em **Assistir**, a página mostra só a capa guardada no próprio site, sem carregar nada do YouTube. A seção **Fale com o COIR** recebe dúvidas, sugestões e elogios, com o aviso para não mandar CPF, conta, notas nem valores; o e-mail é opcional e nunca é publicado. Depoimentos só aparecem no site com a autorização expressa de quem escreveu, com nome curto ou iniciais; enquanto não houver nenhum, a seção fica de fora.

### Alterado
- **Declaração mais rápida**: a carteira de 31/12 do ano e a do ano anterior saem de uma passada só do cálculo, em vez de uma para cada data, e a tela aproveita a apuração e os proventos que as outras telas já calcularam. Com cerca de 2 mil notas, a tela abre em cerca de 70% do tempo de antes, e em cerca de 35 a 60% quando vem do Painel. A conferência com a B3 também faz uma passada só para todas as datas. Os números e os arquivos exportados são os mesmos de antes, byte a byte.
- **Tarifa de transferência de ativos fora do day trade**: desde 01/08/2025 a B3 cobra a Tarifa de Transferência de Ativos (TTA), impressa na nota, só nas operações que não são day trade. O COIR continua deduzindo a tarifa, mas agora a reparte só entre as operações comuns da nota (e os exercícios de opção), pelo valor de cada uma, como a B3 cobra. Antes ela era repartida pela nota inteira e uma parte caía no day trade. A diferença é de centavos e só aparece em nota com day trade e operação comum juntos. Se a nota trouxer a tarifa e só tiver day trade, em que a B3 não a cobra, a tarifa fica fora dos custos, com um aviso para conferir a nota. Notas anteriores a 08/2025 não mudam.
- **Calendário de feriados até 2031**: o calendário de dias úteis e de pregões ia até 2028 e agora vai até 2031. Assim a DARF, a multa, o vencimento de opções (inclusive as de prazo longo), o termo e a tela Simulação seguem funcionando nesses anos. 2027 foi conferido dia a dia com o calendário publicado pela B3. De 2028 a 2031 as datas seguem as mesmas regras (feriados nacionais, Carnaval, Sexta-feira Santa, Corpus Christi, véspera de Natal e último dia útil do ano), conferidas com a lista de feriados nacionais da ANBIMA, e ficam marcadas como projeção até a B3 publicar cada ano. Uma data depois de 2031 continua dando erro, agora com a orientação de instalar a versão mais nova do COIR.
- **Dividendo de BDR em Proventos**: tem cartão e cor próprios no gráfico e na tabela, como "Dividendo de BDR (carnê-leão)", também no relatório de patrimônio.
- **Tela DARF**: ganhou a coluna Código (6015 ou 0190).
- **Motivos da conferência com a DIRPF separados por ano**: o arquivo em que você anota os motivos já analisados das diferenças, `gabarito/dirpf-explicadas.csv` na sua pasta de dados, agora exige a coluna `ano`, com o ano-calendário da declaração. Assim a explicação de um ano não esconde a diferença de outro. **Só quem já criou esse arquivo precisa agir**: abra-o, crie a coluna `ano` e preencha em cada linha o ano-calendário. Sem a coluna, a conferência para e avisa; o resto do programa funciona normalmente.
- **Aviso de versão nova leva ao site**: no Painel e em Configurações, o aviso agora abre o site do COIR em vez da página da versão no GitHub. **Ver o que mudou** mostra as novidades da versão nova, e **Como atualizar sem perder os dados** abre o passo a passo do manual, com o link para baixar.

### Corrigido
- **Código do FIP em Bens e Direitos**: nos exercícios 2025, 2026 e 2027 a cota de FIP comum saía no 07.07, que é só do FIP de infraestrutura (FIP-IE) e do FIP-PD&I. Agora sai no 07.06, como na tabela do programa da Receita ("FIP - Entidade de investimento"). Um aviso pede para conferir o informe do administrador: se o fundo tiver tributação periódica (come-cotas, em maio e novembro), o código é o 07.01 (Lei 14.754/2023 art. 26). O valor do bem e o imposto não mudam. Quem já declarou um FIP comum no 07.07 pode corrigir o código com uma declaração retificadora.
- **Opção semanal W5 em mês com só 4 sextas-feiras**: a tela Opções parava com "Não foi possível calcular: vencimento de opções: sem 5ª ocorrência em 04/2026". Quando a sexta-feira seguinte é feriado (01/05/2026, 01/01/2027), a B3 antecipa o vencimento para o pregão anterior e a série fica com o mês de antes: a W5 de abril/2026 vence em 30/04/2026 e a W5 de dezembro/2026 em 30/12/2026. O COIR agora calcula essas datas. Uma semanal cuja data recuaria para o mês anterior não recebe mais uma data inventada (a W1 de janeiro/2027 dava 30/12/2026, e o resultado da opção que vira pó caía no ano errado): o COIR usa a data publicada pela B3 (08/01/2027) e, sem ela, avisa em vez de adivinhar.
- **Clique duplo em botão que grava**: clicar duas vezes em **Gravar** na tela Eventos podia mostrar um erro, mesmo com o evento já gravado certo. Agora, enquanto a gravação está em andamento, o segundo clique no mesmo botão é ignorado, em todas as telas que gravam. O evento nunca chegou a ser gravado em dobro.
- **Nota anonimizada recusada sem motivo**: na tela Suporte, a troca dos nomes por letras sorteadas podia formar, por acaso, um pedaço igual a um dado seu, e a cópia da nota era recusada. Agora o COIR sorteia de novo. A conferência que impede um dado pessoal de sair na cópia continua a mesma.

## [3.1.6] - 2026-12-03

### Adicionado
- **Esconder os valores**: o olho no topo da janela troca os valores em R$ de todas as telas por `•••••` (cartões, tabelas, totais, avisos e os números dos gráficos), para mostrar a tela a alguém ou gravar um vídeo. Quantidades, preço médio, preços e percentuais continuam à mostra. Outro clique mostra de novo, e a escolha fica gravada para as próximas aberturas. Nada muda no cálculo, nos relatórios exportados, no PDF da DARF nem no que os botões de copiar da Declaração copiam. Os campos que já vêm com um valor (valor pago da DARF, outros custos, saldos iniciais) mostram pontos até receberem o clique.
- **Resultado acumulado no Painel**: o gráfico mês a mês agora empilha o resultado de cada categoria (comum, day trade, FII), com o ganho isento à parte (ações até o limite e PME), e traz a linha do resultado acumulado. Escolha **Ano escolhido** ou **Desde o início** (todos os anos). Clique na legenda para esconder ou mostrar uma série. O gráfico acompanha o tema claro ou escuro, inclusive quando ele é trocado com a tela aberta.
- **Distribuição da carteira**: a tela Carteira ganhou uma rosca que reparte a carteira pelo **custo de aquisição**, o mesmo da grade. Ela agrupa por ativo, tipo, setor ou corretora. Os dez maiores aparecem separados e o resto fica em "Outros". Posições vendidas, termos a liquidar e posições com custo zero (direito recebido ou bonificação sem valor atribuído) ficam fora do gráfico, com aviso. Não usa cotação de mercado. A rosca também acompanha o tema claro ou escuro.
- **Partes da recompra de venda a descoberto na Apuração**: a memória de cálculo do mês ganhou o quadro **Recompras de venda a descoberto**, quando a recompra cobre vendas a descoberto de outro mês. Cada linha é um mês da venda, com a quantidade e o resultado dessa parte, as vendas de ações daquele mês (a soma do limite de R$ 20 mil) e se a parte saiu isenta ou tributável. Assim se vê de onde vem a marca **isento em parte** da coluna Isenção. Nada muda no cálculo.
- **Setor das companhias**: o agrupamento por setor usa o setor de atividade do cadastro de companhias abertas da CVM (dados abertos), juntado em 15 grupos curtos do COIR, como "Finanças e seguros" e "Energia elétrica". A holding entra no grupo do setor dela. Fundos, ETF, BDR, opções e direitos aparecem pelo tipo. A ação sem setor encontrado fica em "Sem setor", com aviso. O pacote de referências ganha duas tabelas: o setor de cada companhia, pela CVM, e os grupos do COIR.

### Alterado
- **Simulação aceita venda a descoberto**: uma ordem de venda maior que a posição do titular, ou de um ativo que ele não tem, passa a ser apurada como nas notas reais, em vez de recusada. O resultado só sai na recompra; o valor da venda de ações já conta no limite de R$ 20 mil do mês da venda, que decide a isenção do ganho da recompra; a recompra no mesmo dia e na mesma corretora é day trade. A tela avisa quantas ações ficaram vendidas, quando o limite da recompra é o de outro mês e quando a posição fica vendida em 31/12 (Dívidas e ônus reais). Lembra também que a taxa do aluguel não reduz o ganho. Venda acima da posição de uma conta, coberta por ações do titular em outra conta, é venda comum pelo preço médio do titular, com um aviso sobre a entrega das ações. Ficam fora a venda a descoberto de direito de subscrição e o evento corporativo sobre a posição vendida antes da recompra.
- **Interface sobre a NiceGUI 4.1** (Quasar 2.35, AG Grid 36, Vue 3.5.44), a base das telas. Nenhum cálculo muda. Um aviso de fim de gravação (por exemplo, "Pagamento registrado") não se perde mais quando a tela é trocada enquanto a gravação termina.

### Corrigido
- **Vendas a descoberto em meses diferentes antes da recompra**: o ganho da recompra usava só o limite de R$ 20 mil do mês da primeira venda. Se esse mês ficou dentro do limite e um mês seguinte passou dele, o ganho inteiro saía isento, com imposto a menos. Agora o resultado da recompra (ganho ou perda) se reparte entre os meses das vendas, na proporção da quantidade vendida a descoberto em cada mês, e cada parte é isenta ou tributada pelo limite do seu mês. Também na recompra parcial. Com as vendas a descoberto num mês só, nada muda.
- **Marca "isento" na recompra de venda a descoberto**: a coluna Obs. de Operações finalizadas (na tela e no Excel, CSV e PDF) e a memória de cálculo da Apuração marcavam "isento" pelo mês da recompra. Agora a marca segue o limite de R$ 20 mil do mês da venda a descoberto: "isento" quando o ganho saiu todo isento e **isento em parte** quando, com vendas em meses diferentes, só algumas partes ficaram isentas. O imposto e a DARF já estavam certos; só a marca muda.
- **Rendimento de FII ou Fiagro sem isenção**: todo rendimento de FII e Fiagro ia para os rendimentos isentos. Agora vai para a tributação exclusiva (código 06), pelo valor líquido e com o CNPJ do fundo, quando a B3 mostra imposto retido, quando é de Fiagro anterior a 11/06/2021 (antes da isenção) ou quando você marca o fundo como sem isenção. A tela Proventos ganhou a seção **Fundos sem isenção dos rendimentos**: escolha o fundo, o período e o motivo (10% ou mais das cotas, pessoas ligadas com 30% ou mais, fundo com menos cotistas que o mínimo, cotas fora de bolsa ou outro). Se o fundo marcado pagou sem reter o imposto, o COIR avisa o valor que devia ter sido retido: quem responde por ele é o fundo, e você não paga DARF. O ganho na venda das cotas não muda.
- **Gráfico de Proventos no tema escuro**: os meses, os valores, a legenda e a dica do gráfico usavam as cores do tema claro e ficavam apagados no escuro. Agora o gráfico acompanha o tema claro ou escuro, como os do Painel e da Carteira, inclusive quando ele é trocado com a tela aberta.
- **Números do eixo do gráfico de Proventos**: os valores saem no formato brasileiro (1.000 em vez de 1,000), como no Painel.
- **Rendimentos de ETF no gráfico de Proventos**: os rendimentos de ETF e de ETF de renda fixa apareciam nos cartões e na tabela, mas ficavam fora das barras do gráfico. Agora cada um aparece com a sua cor, na legenda e nas barras. A legenda lista só as espécies de provento que o ano tem.

## [3.1.5] - 2026-11-26

### Adicionado
- **Nota manual**: a tela Notas ganhou **Nova nota manual**, para a nota de corretagem que se perdeu ou de corretora que não dá nota em PDF. A nota é digitada inteira, Bovespa ou BM&F: operações, custos e IRRF. Ela entra no cálculo como as notas lidas do PDF, com as mesmas regras de day trade, rateio dos custos, IRRF e preço médio. **Corrigir** e **Remover** fazem backup antes e guardam a versão anterior. Se o PDF da mesma nota for importado depois, o COIR avisa na importação e no sino, porque as operações contariam duas vezes. Digitada com outro número numa conta e pregão que já têm nota, do PDF ou manual, ela só é gravada depois de o COIR mostrar a nota existente e os negócios iguais e de você confirmar.

### Alterado
- **Restituição de capital maior que o custo**: em ação e unit, o custo e o preço médio vão a zero e o ativo continua no cálculo. Antes, o ativo inteiro saía da apuração. O excedente não entra na apuração mensal da bolsa: o COIR avisa que, na leitura dele, é ganho de capital fora de bolsa, a apurar no programa GCAP no mês em que o dinheiro foi creditado, isento até R$ 35 mil recebidos no mês. Não há norma expressa; o parâmetro `restituicao_capital_acima_do_custo` volta ao comportamento anterior. BDR e os demais tipos sem norma continuam fora do cálculo nesse caso, agora com o motivo explicado.
- **Amortização de cotas de FII e Fiagro**: a tela Eventos passa a propor, pela movimentação da B3, a amortização como redução do custo das cotas. Antes ela era ignorada, e o custo ficava maior que o real, com imposto a menos na venda. Não há norma expressa; o COIR segue a analogia com os outros fundos (parâmetro `fii_amortizacao`). Confira no informe do administrador se o valor é devolução de capital.
- **Amortização de ETF de ações desde 2024**: segue a regra do FIP. Só a parcela de custo que o informe do administrador mostra reduz o custo, e o COIR avisa para lançá-la (Lei 14.754/2023).
- **Telas mais rápidas**: as telas passam a reaproveitar as notas já lidas do banco entre uma consulta e outra, em vez de ler e conferir todas as notas de novo a cada tela. Com cerca de 2 mil notas, o Painel abre em 2,4 s (antes, 8,7 s), e as propostas da tela Eventos saem em 3 s (antes, 7 s). Os resultados são os mesmos.
- **Importação de muitos PDFs mais rápida**: com 8 notas novas ou mais, a leitura dos PDFs roda em paralelo, um processo por núcleo do computador (menos um). A gravação continua numa transação só e na mesma ordem, com o mesmo resultado da leitura um a um. Com 330 PDFs, a importação cai de 35 s para 11 s.
- **Tabelas de fundos da CVM** atualizadas com os informes de outubro de 2026.
- **Ordem dos negócios no mesmo pregão**: entre notas diferentes do mesmo dia, vale a ordem do número da nota e dos negócios impressos, e não a ordem em que as notas foram importadas. Muda só quem vendeu, em notas diferentes do mesmo dia, mais do que tinha.

### Corrigido
- **Nota aberta pelo endereço**: uma nota de um ano sem outras notas não aparecia na tela Notas.
- **Escolhas feitas depressa nas telas**: trocar duas vezes seguidas a data ou a visão da tela Carteira podia deixar na tela a posição da primeira escolha, com o campo mostrando a segunda; o mesmo valia para a trilha do preço médio ao clicar em duas posições e para as páginas da nota na tela Notas. Agora vale sempre a última escolha.
- **Cliques seguidos que gravam**: marcar e desmarcar depressa "lançado" na tela Declaração, ou trocar depressa a origem de um reembolso ou a data do crédito do JCP na tela Proventos, podia gravar a primeira escolha e mostrar a segunda. Agora as gravações seguem a ordem dos cliques.
- **Tabelas depois de atualizar o pacote de referências**: o último negócio de cada ativo (usado para os ativos que saíram da bolsa) continuava o do pacote anterior até fechar o programa.
- **Resultado velho depois de gravar**: um cálculo que começou antes de uma gravação e terminou depois dela podia continuar aparecendo nas telas até a gravação seguinte.

## [3.1.4] - 2026-11-18

### Adicionado
- **Tela Simulação**: digite ordens de venda ou de compra à vista (várias, com preços diferentes) e veja o efeito no imposto antes de operar. O COIR apura as ordens com as mesmas regras da apuração mensal, sobre a carteira das notas importadas, e mostra lado a lado: sem as ordens, cenário A e cenário B. Cada ordem tem uma data em cada cenário; sem data, fica fora dele (execução parcial), e datas em meses diferentes comparam vender de uma vez ou aos poucos. Aparecem o imposto e a DARF de cada mês, o ganho isento e o limite de R$ 20 mil (que, estourado, tira a isenção de todas as vendas de ações do mês), o prejuízo a compensar que sobra, a quantidade e o custo que ficam na carteira e a parte que vira day trade com compra do mesmo dia na mesma corretora. O IRRF que a corretora reteria aparece como estimativa, sem reduzir o imposto. Nada é gravado, e a tela não sugere operações.

### Alterado
- **Versão só no título da janela**: o número da versão deixa de aparecer também ao lado de "COIR" no topo; continua no título da janela.
- **Menu lateral mais compacto**: os itens dos grupos ficam mais próximos, e o menu inteiro cabe numa tela de altura comum.

## [3.1.3] - 2026-11-18

### Adicionado
- **Versão no topo da janela**: a versão instalada aparece ao lado de "COIR", no topo e na tela de erro do banco, e no título da janela. Ajuda no suporte: as capturas de tela passam a mostrar a versão.
- **Dados abertos da CVM no pacote de referências**: duas tabelas novas vêm da CVM. Uma tem os códigos de negociação das companhias, com o CNPJ e a razão social do formulário cadastral. A outra tem as cotas de FII e Fiagro negociadas em bolsa, pelos informes mensais. Elas completam o CNPJ do Bens e Direitos e o tipo FII ou unit onde as tabelas da bolsa não dizem. Também dão o ticker de eventos de ativos que já saíram da bolsa, quando o ISIN não está em nenhuma tabela.
- **Escolha das fontes de dados**: a chave `fontes.b3` do arquivo de configuração (`config.json`) desliga as tabelas da bolsa (`"desligada"`). Assim, o COIR usa só a curadoria do projeto e os dados abertos da CVM e do Banco Central. As telas Eventos e Proventos dizem o que fica sem cobertura. O padrão (`"pacote"`) não muda nada.
- **Termo liquidado antes do vencimento**: o COIR passa a ler, na movimentação da B3 importada, a linha "Liquidação Termo" e usa a data dela quando a compra ou a venda a termo foi liquidada antes do vencimento, no todo ou em parte. Antes, valia sempre o vencimento, e o ganho, o preço médio e a soma do limite de R$ 20 mil podiam cair no mês errado. Sem a movimentação do período, o COIR continua usando o vencimento e avisa na Apuração: sempre na venda a termo e, na compra, quando houve venda do mesmo ativo antes do vencimento ou o vencimento cai em outro ano. Se essa venda deixou a posição vendida, a entrega exigiu a liquidação antecipada do termo, e o aviso fica mais forte: diz o resultado que o COIR pôs no mês do vencimento e o mês provável da liquidação, de 1 a 3 dias úteis depois da venda.

### Alterado
- **Pacote de referências no formato 3**: cada origem tem os seus arquivos. Os eventos ficam em `eventos_cvm.csv` e `eventos_b3.csv`, e a tabela de saídas passa a se chamar `saidas.csv`. O `pacote.json` lista as fontes e as licenças. O COIR aceita pacotes dos formatos 2 e 3, com o mesmo resultado.

### Corrigido
- **CNPJ de ticker antigo no Bens e Direitos**: quando o código de um ativo antigo passou depois para outra empresa, a declaração saía com o CNPJ da empresa nova. Era o caso de EMBR3 (saía o CNPJ da Embrast, não o da Embraer), JBSS3, TRPL3 e TRPL4 (que ainda saíam como FII) e ENAT3. TUPY3 saía com o CNPJ de uma filial. Agora vale o CNPJ da companhia que declarou o ticker à CVM. Confira a declaração de quem teve esses ativos.

## [3.1.2] - 2026-11-17

### Adicionado
- **"Processando dados, aguarde"**: enquanto o COIR importa notas ou planilhas da B3, confere os eventos, atualiza as tabelas ou restaura um backup, um aviso cobre a janela, mostra o que está sendo feito (na importação, quantos arquivos já foram) e some quando termina. Antes dava para trocar de tela no meio do processamento, e a operação terminava numa tela que já não existia.
- **Venda a termo**: o COIR passa a apurar a venda a termo de ações. Antes, uma nota com venda a termo parava o cálculo do ativo. Agora o ganho entra no mês da liquidação, pelo preço a termo menos o preço médio da posição nesse dia, sem isenção. Até lá, as ações continuam na carteira, e a tela Carteira mostra a venda numa linha própria, com a data da entrega. Compra à vista e venda a termo do mesmo ativo no mesmo pregão geram um aviso de possível operação conjugada, que a Receita trata como renda fixa.
- **Cotas de FIP e de FIDC**: o COIR passa a reconhecer, pela lista de fundos da B3, as cotas de FIP comum (que não é de infraestrutura) e de FIDC. A venda delas não entra mais na soma do limite de R$ 20 mil das ações, o que podia tirar a isenção de um mês sem motivo. O ganho na venda de FIP é apurado a 15%, sem isenção; a amortização reduz o custo pela parcela que o informe do administrador mostra, e a tela Eventos a propõe pela movimentação da B3. O FIDC continua fora do cálculo, agora com o motivo certo: não há norma expressa para a venda em bolsa por pessoa física. Esses tipos entram nas tabelas na próxima atualização delas; até lá, o fundo continua como "sem tipo".
- **Rendimentos de ETF na declaração**: o rendimento distribuído por ETF de renda fixa, e por ETF de ações desde 2024, passa a aparecer na tela Proventos e na ficha de tributação exclusiva (código 06), pelo valor líquido. Antes ficava só como "fora da v3.0". O rendimento de ETF de ações de antes de 2024 continua só listado, com aviso.
- **Dividendo pago em bens**: novo lançamento na tela Eventos (aba Lançados) para o dividendo pago com ações ou cotas de outra empresa. O ativo recebido entra na carteira, e o valor atribuído no aviso aos acionistas vai para os dividendos isentos. O custo fica pelo valor de mercado na data da entrega quando ele for menor que o valor atribuído, com aviso na Apuração.
- **Direito de subscrição recebido, na data do crédito**: a tela Eventos propõe, pela movimentação da B3, o crédito do direito (custo zero), o exercício (pelo crédito do recibo) e a conversão do recibo em ação (pelo crédito das ações). Com o crédito lançado, os direitos recebidos e os comprados formam um custo médio só, como a norma pede. Sem ele, a venda do direito recebido continua com custo zero, e o COIR avisa quando havia direitos comprados. Direito e recibo que não estão nas tabelas têm o tipo reconhecido pelo final do código (1, 2, 9 e 10).

### Alterado
- **Nota na trilha do preço médio**: a tela Carteira e preço médio explica que, em vendas do mesmo pregão que passam de zero, vale a ordem dos negócios da nota, e não o preço médio das vendas do dia que a corretora mostra. O cálculo não mudou; a soma dos resultados é a mesma.
- **Aviso do dividendo de BDR**: o texto passa a explicar que é rendimento do exterior, que não é isento e que fica sujeito ao carnê-leão. O COIR continua sem calcular esse imposto.
- **IRRF de day trade e imposto de fundos imobiliários**: o 1% retido em day trade deixa de abater o imposto de FII e Fiagro na DARF. A ficha de fundos imobiliários do programa da Receita não tem linha para esse IRRF, e a DARF ficava menor que o "a pagar" que o programa calcula. O 1% continua abatendo o imposto de operações comuns e de day trade; o que sobrar segue para os meses seguintes e, em dezembro, vira restituição. O imposto total do ano não muda, só a época. Um mês antigo com day trade de FII pode passar a mostrar DARF maior: confira a Apuração depois de atualizar. O parâmetro `irrf_day_trade_abate_fii` volta ao comportamento anterior.
- **IRRF de 0,005% em nota com opções e fundos imobiliários**: a parte do IRRF que vai para a ficha de fundos imobiliários passa a considerar, nas opções, a soma dos prêmios recebidos e pagos no dia (IN RFB 1.585/2015 art. 63), e não o valor das vendas. Muda centavos entre as duas fichas; a DARF é a mesma.
- **Day trade entre corretoras antes de 28/07/2010**: compra numa corretora e venda em outra no mesmo dia deixa de ser day trade também nesse período, como já era depois dele. Pela norma da época (IN SRF 25/2001 art. 31 §6º), a operação encerrada em outra instituição, com liquidação física, não era day trade. Só afeta meses já decaídos; pode mudar o prejuízo e o preço médio transportados de quem tem notas daquele tempo.

### Corrigido
- **Direito de subscrição exercido**: o custo pago pelo direito comprado em bolsa passa a entrar no custo das ações subscritas (antes ele se perdia, e a venda das ações pagava imposto a mais; o direito ficava para sempre na carteira). O direito usado sai sem resultado, o recibo de subscrição entra pelo valor pago mais o custo dos direitos e, quando as ações são creditadas, o recibo vira ação com o mesmo custo. O recibo vendido antes disso sai com o custo certo, e não mais com custo zero. As ações novas só entram no preço médio das antigas na data em que são creditadas.
- **Nome de pregão usado por dois códigos**: quando o nome impresso na nota valia para mais de um código na data (dois BDR da mesma companhia, por exemplo), o COIR dizia só que o ativo não estava nas tabelas, e a nota não entrava. Agora ele acha o código pela planilha de negociação da B3 já importada (mesmo titular, dia, compra ou venda, quantidade e preço). Sem a planilha, a nota é recusada mostrando os códigos possíveis, e a tela Importar pergunta qual deles foi negociado, guarda a escolha para as notas da conta naquele pregão e importa a nota de novo. Uma nota já gravada não muda de código por uma escolha nova. O COIR continua sem escolher no palpite.
- **Venda de direito de subscrição com o preço no nome**: a nota imprime o direito como "IRBBRASIL RE DO 6,93" ou "FII ... DM 86,50" (o número é o preço de subscrição), e o COIR dizia que o ativo não estava nas tabelas. Agora ele acha o direito daquela empresa ou fundo negociado na data (IRBR1, por exemplo). Se houver mais de um candidato e a letra da classe não decidir, a nota continua recusada, sem palpite.
- **Notas da Clear de 2018 a 2020 que eram recusadas**: três formas do resumo financeiro passaram a ser lidas. A linha do I.R.R.F. com o seu D/C na coluna dos indicadores (a recusa dizia "6 rótulos para 6 valores soltos e 7 D/C"); a projeção do IRRF de day trade escrita com ponto decimal; e a taxa de transferência de ativos, que nessas notas fica fora do Total CBLC e é descontada no líquido (a recusa mostrava diferença de centavos no Total CBLC).
- **Valores em reais nos avisos no padrão brasileiro**: alguns avisos mostravam "R$ 112626.22" em vez de "R$ 112.626,22". Valia para a obrigatoriedade da declaração e o IR mínimo (Declaração anual), o excedente da amortização de FI-Infra e FIP-IE, o rendimento de Fiagro antes da isenção, os dividendos perto do limite da Lei 15.270/2025, a diferença de centavos ao importar a nota e o dinheiro do resgate de ações. Os valores não mudam, só a forma de escrever.

## [3.1.1] - 2026-11-12

### Adicionado
- **Rótulos das notas escritos de outro jeito**: o COIR passa a reconhecer os rótulos da nota em outras grafias, o que ajuda a ler notas de corretoras que ele ainda não conhece. Valem, por exemplo, "Data do pregão", "Data pregao", "D. pregão", "Dt pregão" e "Datapregão"; "Nº da nota" e "Número da nota"; "Fl."; "Cód. cliente"; e "Tx. liquidação". Também valem acentos e maiúsculas trocados, palavras coladas ou separadas e o rótulo quebrado em duas linhas. As formas aceitas ficam reunidas num só arquivo (`coir/parsing/rotulos.yaml`). Nenhuma delas casa com outro campo: "Data liquidação" não vira data do pregão, e "Taxas BM&F (emol+f.gar)" não vira emolumentos. As notas que o COIR já lia saem iguais.
- **Restituição de capital pelo pacote público**: a coleta guarda as restituições de capital em dinheiro do histórico da B3 (antes só JCP), e a tela Eventos as propõe como redução de capital, só com o valor, para quem não importou a movimentação.
- **Aviso de movimentação da B3 ausente**: a tela Eventos avisa quando a movimentação importada não cobre o período das notas (sem ela, subscrições, restituições e ofertas não aparecem).
- **Eventos em abas:** A conferir, Lançados, Subscrições, Transferências, Conversões e Ofertas (IPO), cada uma com um formulário curto e sem o C/V.
- **Lançar as seguras:** lança de uma vez os desdobramentos e grupamentos das tabelas da B3 que não pedem nada do usuário, com lista para conferir antes e opção de desfazer.
- **Oferta pública (IPO e follow-on):** a compra, que não aparece em nota, entra no preço médio, mesmo em ativo ainda sem nota.
- **Termo em aberto na Carteira:** a compra a termo ainda não liquidada aparece numa linha própria, logo abaixo do ativo, com a data da liquidação; não entra na posição, no PM nem no total até liquidar, como na B3.
- **Direito de subscrição não exercido:** o direito, recibo ou bônus comprado que vence sem ser exercido nem vendido vira perda em operações comuns, como a opção que vira pó, na data do fim do prazo de exercício. A tela Eventos propõe o evento "Direito não exercido" a partir da baixa na movimentação da B3, já com a data do prazo de subscrição das tabelas da B3; ele também pode ser lançado à mão. Os direitos recebidos sem custo não dão resultado.
- **Como faço?:** em cada tela, um botão abre a página do manual ao lado, sem cobrir o que você está preenchendo.
- **Licença e código-fonte em Configurações:** a tela mostra o copyright, a licença (AGPL-3.0-or-later), que o programa vem sem garantia e o link do código-fonte da versão instalada, como a AGPL pede.
- **Histórico de nomes de pregão da B3 desde 2008** (`nomes_pregao_b3.csv`), pela data do negócio, e todos os ETFs de renda fixa listados.
- **RAIZ4 -> RAIZ55, PETZ3 -> AUAU3** (com a repartição do custo do resgate em dinheiro, em Eventos), trocas de nome confirmadas pelo histórico (IMCH3, OGSA3, BRIT3, NINJ3, REAG3, FICT3) e tipo do NFTS11.
- **Aviso de ativo que parou de negociar:** posição em ativo sem negócio há mais de 90 dias aparece no sino e na tela Eventos, com o que houve, quando se sabe.
- A coleta semanal lista no PR todo ativo que saiu do cadastro, para revisão.
- **Operações por ativo, mês a mês:** em Operações finalizadas (também nos arquivos exportados) e na Apuração mensal, uma linha por dia e ativo, com custo médio, preço final, lucratividade e resultado, em blocos por mês e mercado. Clicar numa linha abre as operações dela.
- **Reprocessar notas já importadas**: marque a opção na tela Importar (ou use
  `coir importar --reprocessar`) para ler os PDFs de novo e ficar com a releitura, quando o COIR
  leu algo errado ou a corretora corrigiu a nota. Há backup antes, a lista diz o que mudou e a nota
  que a releitura não confirma continua como está. A versão anterior fica guardada e aparece na
  tela Notas, e a lista avisa quando há DARF paga do mês da nota em diante.
- **Corretora ainda sem perfil**: o COIR tenta ler a nota pelos layouts que já conhece. Se os totais
  da nota fecharem, ela entra com um aviso para você conferir; se não, ela é recusada dizendo o que
  não deu certo, e nada dela é gravado.
- **Registro de auditoria para o suporte**: o COIR registra em `logs/auditoria.jsonl` o que faz
  (importações, notas rejeitadas, conciliação com a B3, propostas de eventos, apuração por mês, DARF
  e erros). Nem no seu computador ele tem CPF, nome, conta, endereço, e-mail, nomes de arquivos,
  textos ou valores exatos; mostra os códigos dos ativos e as datas dos problemas. Tela **Suporte >
  Enviar o registro ao suporte**: grava o arquivo para você conferir e o `.zip`, depois de uma
  conferência de privacidade, e abre o e-mail; você anexa e envia.
- **Instagram e YouTube:** o COIR tem perfil **@coirapp** nas duas redes, com dicas e vídeos de uso.
  Os links estão no alto da tela **Suporte**, no rodapé do site e no manual.

### Alterado
- **Limite de isenção de R$ 20 mil**: a venda de ações em day trade passa a entrar na soma das vendas do mês, como já entravam a venda por exercício de opção e a do termo (Lei 11.033/2004 art. 3º I; IN RFB 1.585/2015 art. 59 I). O ganho do day trade continua sem isenção. Num mês em que só o day trade leva a soma acima de R$ 20 mil, o lucro das vendas comuns passa a ser tributado, e a apuração avisa. A memória de cálculo mostra a soma e as duas parcelas (operações comuns e day trade). É critério do COIR (a lei soma "o valor das alienações"; nenhuma norma diz expressamente se o day trade entra), com o parâmetro `day_trade_na_soma_limite`, e vale para todos os meses: um mês antigo tratado como isento pode passar a ter imposto e aparecer como DARF em atraso; confira a Apuração depois de atualizar.
- **Eventos entram sozinhos:** desdobramento, grupamento e bonificação com custo publicado são lançados automaticamente para as ações em carteira na data, ao importar notas e ao abrir a tela Eventos. O que você apagar não volta. Subscrição, bonificação sem custo, cisão e incorporação continuam na conferência.
- **Eventos depois da última nota** não aparecem como pendência: o COIR não sabe se você ainda tinha o ativo. Com as notas seguintes, eles passam a valer.
- **A janela abre maximizada**, em vez do tamanho fixo que não cabia nas telas menores.
- **Centavos de arredondamento não recusam mais a nota.** A diferença entre os valores impressos vira a linha de custo "Ajuste de arredondamento", e a nota fecha com o líquido impresso. Só o que passar do que o arredondamento explica consome a tolerância de R$ 0,05 por nota, com aviso; acima dela, a nota é recusada.
- **Endereço do site:** o site e o manual passam a ficar em https://coir.com.br; o endereço antigo leva ao novo.
- **Manual:** imagens de todas as telas refeitas com a versão atual, e as páginas de Eventos, Apuração, Carteira, Importar e Configurações descrevem o que entrou nesta versão (avisos e propostas da aba A conferir, soma do limite com o day trade, resultado por ativo, termo em aberto, corretora sem perfil, licença e o botão **Como faço?**).

### Corrigido
- **Avisos de licença de terceiros completos no pacote**: o `AVISOS-DE-TERCEIROS.txt` trazia só nome e licença das bibliotecas, incluía ferramentas de desenvolvimento que não vão no .zip e deixava de fora o que não é pacote Python. Agora traz o texto integral de cada licença, com os avisos de copyright, de tudo o que vai no .zip e só disso: bibliotecas Python, o próprio Python e as bibliotecas que ele incorpora (OpenSSL, SQLite, zlib...), o runtime da Microsoft, o carregador do PyInstaller, o WebView2, os JavaScript e as fontes da interface (Vue, Quasar, AG Grid, ECharts, Material Icons, Roboto...). A montagem do pacote falha se algum arquivo ficar sem licença declarada.
- **Pacote menor e sem o que não usa**: saem do .zip as fontes do reportlab (o PDF usa a Helvetica embutida), os componentes JavaScript do NiceGUI que o COIR não usa (Mermaid, Plotly, three.js, Leaflet, CodeMirror e outros) e o PyInstaller, o pytest e o setuptools, que entravam por engano junto com o pywebview, o anyio e o cffi.
- **COIR parava de responder ("conexão perdida" sem volta) depois de trocar de tela rápido**: quando o navegador derrubava uma conexão antes de o programa terminar de aceitá-la ("Accept failed on a socket", [WinError 64]), o Python 3.13 no Windows fechava a porta do servidor, e a janela não reconectava mais. É um defeito do Python (python/cpython#93821), corrigido só a partir do 3.14; o COIR agora aplica a mesma correção: nesses erros do navegador, o servidor aceita a próxima conexão. Qualquer outra falha no accept continua aparecendo no registro.
- **Erro "ConnectionResetError: [WinError 10054]" no registro de atividades**: trocar de tela rápido faz o navegador derrubar a conexão, e o Windows registrava isso como erro do Sistema ("Exception in callback _ProactorBasePipeTransport._call_connection_lost()"), assim como a conexão abandonada antes de ser aceita ("Task exception was never retrieved"). Não são erros do COIR: essas duas mensagens, e só elas, agora ficam fora do registro e da auditoria (aparecem no console com `--verbose`). Outros erros de conexão continuam aparecendo.
- **Varredura de erros da interface:** valores errados em todos os campos, arquivos fora do padrão em todos os envios e cliques rápidos entre telas, titular e ano não mostram mais "Erro inesperado". Cada caso abaixo virou mensagem na própria tela:
  - planilha .xlsx vazia, corrompida ou de outro tipo enviada como planilha da B3: diz que o arquivo não é uma planilha do Excel válida;
  - exportar os relatórios com a planilha do ano anterior aberta no Excel: pede para fechar o arquivo;
  - exportar para uma unidade que não existe ou para um arquivo: diz qual pasta não pôde ser usada;
  - Relatórios com o campo da pasta vazio volta à pasta padrão; caminho incompleto é recusado (antes os arquivos iam para a pasta onde o COIR foi aberto);
  - Importar: "Usar esta pasta" com o campo vazio ou incompleto pede o caminho completo (antes passava a usar a pasta do programa);
  - Carteira: data fora do intervalo (ex.: ano 1) é recusada (antes a exportação dava erro);
  - números digitados em notação científica ("1e400"), "NaN" ou com 16 dígitos ou mais são recusados (antes o Salvar dos saldos iniciais dava erro);
  - Eventos: ticker sem tipo de ativo não impede mais a tela de abrir; o aviso aparece no lugar da lista de ativos que saíram da bolsa;
  - Configurações: aplicar as tabelas novas e trocar de tela antes de terminar não dá mais erro ao mostrar o aviso;
  - PDF vazio, corrompido ou que não é PDF: a mensagem diz isso, além de "PDF ilegível".
- **Banco corrompido:** se o `coir.db` estiver corrompido (ou outro arquivo tiver esse nome), o COIR abre a tela "o banco não abriu", com o caminho dos backups, em vez de não abrir.
- **Linha de comando:** pasta ou arquivo inexistente, banco que não é do COIR e CSV de eventos fora do UTF-8 dão mensagem curta, sem o erro técnico do Python. `coir titular adicionar` recusa nome vazio, como a tela.
- **Aviso sobre o titular na importação:** fala do titular escolhido na tela; a opção `--titular` aparece só como a forma da linha de comando.
- **Aviso "An element has been deleted but is still being used" no registro de atividades**: trocar o titular ou o ano, ou gravar algo, enquanto o sino de pendências ainda contava fazia a contagem antiga terminar mexendo no sino já refeito. O mesmo podia acontecer em qualquer tela que grava, importa ou exporta numa thread (DARF, Eventos, Importar, Proventos, Configurações, Relatórios, Carteira, Notas, Suporte, Cadastros, Outros custos) quando a tela mudava antes de terminar. Agora o trabalho termina (o que foi gravado continua gravado), e só a parte que mostraria o resultado numa tela que não existe mais é deixada de lado.
- **Erro no Painel ao abrir**: trocar o titular ou o ano, ou a tela se refazer, enquanto o Painel ainda calculava dava "ValueError: list.remove(x): x not in list" no registro de atividades. O cálculo antigo agora termina sem mexer na tela nova; o mesmo vale para Apuração, Conciliação, Futuros, Proventos e Declaração.
- **Restituição de capital e amortização propostas pela B3**: a proposta vinha com a quantidade da linha da B3, que é a posição, e o evento tirava essas ações da carteira; a venda seguinte virava venda a descoberto. Agora a proposta leva só o valor.
- **Direito não exercido sem quantidade**: a linha "não exercido" da B3 vem sem quantidade; o evento sem ela baixa todo o saldo.
- **Notas da Clear de 2018 a 2020:** eram recusadas com "rótulo 'Data pregão' não encontrado". O COIR agora lê esse layout, com negócios "B3 RV LISTADO" e o resumo em blocos, em qualquer corretora.
- **Fundos imobiliários sem tipo:** mais de 300 FII e Fiagro, como HGBS11 e BRCR11, estavam fora da tabela de tipos porque o nome abreviado não dizia "imobiliário". A tabela agora usa a lista oficial de fundos da B3 e o COTAHIST.
- **Direito, recibo e bônus de subscrição:** ficavam sem tipo, e o ganho não era apurado; alguns direitos de FII (BRCR12, XPHT14) estavam como FII, a 20%. Agora são tributados a 15% (20% em day trade), sem isenção e fora do limite de R$ 20 mil (Soluções de Consulta Cosit 145 e 166/2021). O direito vendido sem nota de compra, recebido da empresa ou do fundo, entra com custo zero.
- **FI-Infra e FIP-IE:** ficavam sem tipo. Agora são reconhecidos pela lista de fundos da B3 (41 FI-Infra e 21 FIP-IE) e têm alíquota zero para pessoa física (Lei 12.431/2011 art. 3º; Lei 11.478/2007 art. 2º): ficam fora da apuração mensal, do limite de R$ 20 mil e do DARF, e o prejuízo não compensa outros ganhos. Na declaração, o ganho vai em Tributação exclusiva (código 06) e as cotas em Bens e Direitos 07.10 (FI-Infra) e 07.07 (FIP-IE). O FIP comum continua isolado, porque paga 15%.
- **Rendimentos de FI-Infra e FIP-IE:** desde que esses fundos ganharam tipo próprio, os rendimentos mensais saíam como "fora do escopo"; antes eram somados aos de FII, em isentos, o que também estava errado. Agora vão para Tributação exclusiva, código 06, pelo valor líquido, com aviso se a B3 mostrar imposto retido. A amortização dessas cotas reduz o custo e é proposta na tela Eventos como redução de capital.
- **Aviso de venda maior que a posição:** só falava em evento corporativo; agora lembra também da nota de compra que falta (de outra corretora ou anterior às notas importadas) e da custódia inicial.
- **Ativo sem tipo não para mais o programa:** ele sai do cálculo, com aviso e os meses marcados como incompletos, e o resto da carteira segue apurado. A venda dele conta no limite de R$ 20 mil como se fosse ação, o lado seguro, e o mês em que isso decide a isenção ganha um aviso.
- **Aluguel de ações (BTC):** a tela Outros custos mandava deduzir a taxa de aluguel, que, segundo a Receita, pessoa física não pode abater (Solução de Consulta Cosit 42/2020). Se você lançou essa taxa, revise: ficam só a corretagem e as tarifas da B3 do empréstimo, no mês da recompra. A tela avisa quando a descrição fala em aluguel.
- **Custo em mês de ganho isento:** reduz primeiro o ganho isento, em vez de virar prejuízo a compensar.
- **Subscrição com posição vendida:** agora dá erro, em vez de zerar a posição e perder o ganho da venda.
- **Evento que entrega outra classe:** subscrição e bonificação creditam a classe emitida, não a ação que você tem.
- **Marcas da coluna Obs.:** qualquer combinação e ordem é aceita (`D@`, `D#@`, `@D`...), e vale também a legenda impressa na própria nota. Antes, `D@` e `D#@` travavam a nota.
- **Day trade perdido em silêncio:** em notas com o código do ativo na linha, `PETR4 D@` entrava como operação comum. Quem importou notas desse tipo deve usar "Reprocessar notas já importadas".
- **Day trade parcial:** 500 D x 200 D no mesmo dia são 200 de day trade e 300 comuns, sem aviso (IN RFB 1.585/2015 art. 65).
- **Lote de cotação diferente:** RAIZ55 cota por 100; o valor de quantidade x preço agora aceita fator 1, 10, 100 e 1.000.
- **Coleta das tabelas públicas:** feriado não trava mais a coleta, a falha abre uma issue e o dia seguinte tenta de novo.
- **Mensagem de ativo não encontrado:** diz o que fazer e só sugere nome muito parecido.
- **Tela Importar:** arquivo com parte das notas recusada mostra "N notas gravadas; outras recusadas".
- **Propostas de eventos sumiam:** um ativo que o motor não consegue apurar parava a busca, e os eventos seguintes de toda a carteira deixavam de ser propostos. Agora só as propostas daquele ativo esperam.
- **Ações de PME na Apuração mensal:** o resultado isento (e a perda) agora aparece na coluna própria e na memória de cálculo do mês.
- **Tabela de ações de PME incompleta:** só tinha PRIO3 e AGRO3. Entraram SQIA3 (compras até 05/09/2019), CRDE3, FRTA3, GSHP3, NUTR3 e PRNR3, e a data de corte de AGRO3 passou a 04/02/2021. Vendas dessas ações até 31/12/2023 podem mudar de tributadas para isentas: reprocesse a apuração e confira.
- **Ações de PME com lote isento e tributado:** o COIR agora controla os dois lotes em separado (IN RFB 1.585/2015 art. 69-A §4º), e a custódia inicial e os eventos entram no lote certo. Antes, o ativo saía do cálculo.
- **Ajuste de custo do fim da isenção de PME:** em 01/01/2024, o lote isento sobe à média dos 30 pregões, quando maior que o custo pago (Lei 13.043/2014 art. 17 §6º). Muda o preço médio e o imposto de vendas depois de 2023.
- **Custódia inicial com código antigo:** CNTO3 lançado em 31/12/2019 criava um ativo separado do SBFG3 das notas. Agora a custódia segue a tabela de trocas. Quem já lançou deve apagar a linha e lançar de novo.
- **PDF com senha**: a mensagem agora também ensina o caminho da linha de comando,
  `coir importar --senha`, além do campo "Senha dos PDFs" da tela Importar.
- **Corretora não identificada**: a mensagem mostra o código da B3 também quando ele vem na mesma
  linha do rótulo ("Número da Corretora 88-4 Cliente"), como na CM Capital.
- **Avisos da apuração por titular**: o sino, o Painel e a tela Apuração mostram só os avisos do
  titular escolhido. Os arquivos com nota rejeitada continuam contados para todos, porque um
  arquivo rejeitado pode não ter titular conhecido.

## [3.1.0] - 2026-11-04

### Adicionado
- **Tela Suporte**, para mandar uma nota que o COIR não lê ou lê errado (uma corretora nova,
  por exemplo) sem os seus dados pessoais:
  - **Dados para ocultar**, por titular: nome, CPF e contas vêm do cadastro; você completa com
    endereço, telefones, e-mail, assessor e dados bancários, como saem nas notas. Ficam só no seu
    computador. O COIR procura esses dados em qualquer corretora.
  - **Enviar notas para suporte**: o COIR grava numa pasta o texto de cada nota, com os dados
    pessoais trocados por fictícios do mesmo tamanho, e a imagem de cada página com tarja preta
    sobre eles, mostrando o progresso nota a nota. A cópia só sai se o COIR ler nela o mesmo que
    no original e não sobrar nenhum dado pessoal. Você confere as imagens, grava o `.zip` e o
    botão abre o seu e-mail com a mensagem para o suporte; você anexa e envia.
  - Pela linha de comando: `coir notas anonimizar [--imagens]`.

- **Um evento que falta não trava mais a apuração**: quando o cálculo de um ativo não fecha (em
  geral por um desdobramento, bonificação ou ajuste de série que não foi lançado), só esse ativo
  sai do cálculo a partir do dia do problema; os demais continuam. O Painel mostra quantos
  ativos estão fora, a Apuração diz qual, desde quando e por quê, e a DARF dos meses afetados sai
  como **provisória**, inclusive a dos meses seguintes cujo prejuízo a compensar depende dele. As
  vendas do ativo continuam contando no limite de isenção de R$ 20 mil. Lance o evento na tela
  Eventos e o ativo volta ao cálculo.
- **Aviso de evento possivelmente faltando**: venda maior que a posição comprada que deixa o
  ativo vendido no fim do mês gera um aviso na Apuração (não muda o cálculo).
- **Notas em PDF com senha** (como as enviadas por e-mail): o COIR tenta sozinho o começo do CPF
  dos titulares cadastrados. Para a primeira importação, ou se a senha for outra, informe-a no
  campo **Senha dos PDFs** da tela Importar (vale para todo o lote e fica só na memória até
  fechar o programa; nunca é gravada) ou com `coir importar --senha`. A tela Notas mostra a
  página do PDF protegido, e a tela Suporte também o aceita. Sem senha que sirva, a nota é
  recusada com "PDF protegido por senha", não mais "PDF ilegível".
- **Sino de pendências no topo da janela**, com a quantidade e um atalho para cada uma: DARF em
  atraso, nota rejeitada, ativo fora do cálculo, avisos da apuração e a novidade **propostas de
  evento para conferir**. Vale para todos os anos, não só o escolhido: o atalho abre a tela já no
  ano do item (a DARF em atraso mais antiga, o ano mais recente com aviso). O cartão Pendências do
  Painel mostra a mesma lista.

### Corrigido
- **Notas da Clear de 2026 recusadas** com "página sem perfil de corretora conhecido": o
  cabeçalho traz "CLEAR CTVM S/A" em vez de "Clear Corretora". O COIR agora reconhece também
  esse nome e o CNPJ da Clear.
- **Corretora identificada também pelo código da B3**: sem nome nem CNPJ conhecidos no
  cabeçalho, vale o código da corretora impresso antes da conta do cliente (3 = XP, 85 = BTG,
  308 = Clear, 386 = Rico). Se nada bater, a mensagem diz o código lido e o que foi tentado.
- **Evento lançado na conta errada era aceito** quando já havia outra pendência no livro (por
  exemplo, uma bonificação que faltava em outro ativo): a conferência parava na visão por
  titular e não olhava a visão por conta. Com isso a tela Eventos deixava de propor os eventos
  seguintes. Agora vale a pendência mais antiga das duas visões.
- **Nota fotografada ou escaneada**: a mensagem agora diz que o PDF é só imagem e pede o PDF
  baixado do site da corretora (o COIR lê o texto da nota, não faz OCR).
- **Bonificação proposta com custo zero**: quando o pacote de eventos traz o custo atribuído pela
  companhia (aviso aos acionistas), a proposta da tela Eventos já vem com o custo total. Antes vinha
  zerada e, se o usuário não preenchesse, o preço médio das vendas seguintes ficava errado.
- **Motivo de um ativo fora do cálculo**: uma série de opção que saiu do cálculo junto com o
  ativo-objeto mostrava o motivo de outro ativo do titular; agora mostra o do ativo que a puxou.
- **Ícone da janela**: a barra de título e a barra de tarefas mostram o símbolo do COIR.
- **Nome do titular nas notas da XP e da Rico**: nas notas Bovespa o COIR lia o rótulo
  "Cliente" como nome do cliente (e "Corretora" nas BM&F novas da XP); o titular criado na
  importação ficava com esse nome. Agora lê o nome impresso.
- **Conta das notas BM&F da BTG**: o COIR lia como conta o último número da página, que nas
  notas BTG/Necton pode ser o telefone da ouvidoria. Com isso criava contas que não existem. Nas
  notas de 2025 em diante a última linha é o endereço do banco, e a nota era rejeitada ("conta
  do cliente não encontrada"). Agora a conta é lida depois de "Código cliente". Se em
  Cadastros aparecer uma conta BTG estranha (4 dígitos, como o fim de um telefone), importe as
  notas de novo numa pasta de dados nova. As notas já gravadas não são relidas.
- **Telas travadas por um evento que faltava**: exercício de opção com a quantidade ajustada por
  uma bonificação não lançada (ex.: 1.000 opções vendidas e 1.050 exercidas) parava todas as
  telas. Também impedia lançar o próprio evento que resolveria o problema. Agora a tela de
  eventos propõe os eventos até a data em que o livro parou. Dá para lançar os eventos um por
  vez: um evento só é recusado se criar pendência nova.
- Erro no registro ao sair da tela de opções ou de eventos durante o cálculo.

## [3.0.1] - 2026-10-27

### Corrigido
- **A janela não abria** depois de extrair o `.zip` baixado: o Windows marca cada arquivo
  extraído como "baixado da internet", e com essa marca a DLL da janela não carregava. O
  programa ficava rodando sem janela e sem nenhum aviso. Agora o COIR tira essa marca das próprias
  DLLs ao abrir. Na 3.0.0, o contorno é desbloquear o `.zip` (Propriedades › Desbloquear) antes
  de extrair.

### Adicionado
- Página do manual **Se o COIR não abrir**: aviso do Windows, antivírus que põe o programa em
  quarentena e Controle Inteligente de Aplicativos. Link no LEIA-ME e no rodapé do site.

## [3.0.0] - 2026-10-26

Nova versão escrita do zero, sem dependência do Excel. É um programa para Windows que se baixa,
extrai e abre (`COIR.exe`), sem instalar Python nem Java. Os dados ficam numa pasta sua
(`COIR_DADOS`); nada sai do computador. O código da v2 (2.2.0) fica em `legacy/` como referência.

### Em resumo
- **Telas**: painel do ano, importação de notas e planilhas da B3, notas com o PDF ao lado,
  operações, apuração mensal com memória de cálculo, DARF (com multa e juros de mora, pagamento e
  comprovante), proventos, outros custos, declaração anual ficha a ficha, relatórios, carteira e
  preço médio, eventos corporativos, opções, futuros, conciliação com a B3, cadastros e
  configurações. Tema claro e escuro.
- **Leitura das notas**: um só extrator SINACOR (Bovespa e BM&F) para Ágora, BTG/Necton, Clear,
  Rico e XP, com conciliação ao centavo: nota que não fecha não entra.
- **Imposto**: preço médio por titular, day trade pela marcação da corretora, isenção de
  R$ 20 mil, compensação de prejuízo por categoria, FII, opções (exercício e pó), termo, futuros
  (inclusive em US$), IRRF por ficha, DARF com mínimo de R$ 10 e vencimento no último dia útil.
- **Declaração**: Bens e Direitos (um item por ativo, CNPJ e discriminação prontos), rendimentos
  isentos e exclusivos por fonte pagadora, renda variável mês a mês, conferência com a declaração
  entregue.
- **Tabelas públicas** (eventos, proventos, feriados, Selic) atualizadas pelo botão "Atualizar
  tabelas"; aviso de versão nova do programa (só avisa, não baixa).
- **Atualização segura**: o banco é migrado automaticamente com backup; banco criado por versão
  mais nova é recusado com explicação.
- O que ficou para depois está em [`docs/roteiro-pos-3.0.md`](docs/roteiro-pos-3.0.md).

### Por que meus números mudaram em relação à v2
A v3 refaz o cálculo a partir das notas, pela norma. Diferenças esperadas em relação à planilha
da v2 (todas são correções da v2):
- **Preço médio por titular**, somando todas as corretoras (a v2 usava o PM por conta).
- **Custos da nota inteiros**: a v3 usa o total que concilia com o resumo da nota; a v2 lançava
  parte dos custos.
- **IRRF de day trade (1%) deduzido** no mês; a v2 não o deduzia.
- **Saldo de IRRF transportado** para os meses seguintes do ano; a v2 o perdia no próprio mês.
- **Isenção de R$ 20 mil pelo valor das vendas de ações à vista do mês**; a v2 a inferia pelo IRRF,
  o que falhava com duas ou mais corretoras e podia isentar ETF.
- **Prejuízo de mês isento compensável**; a v2 o descartava.
- **FII como categoria própria** (20%, prejuízo separado); a v2 não tinha FII.
- **DARF**: mínimo de R$ 10 (abaixo disso acumula para o mês seguinte) e vencimento no último dia
  útil do mês seguinte; a v2 não aplicava o mínimo e usava o último dia corrido.
- **Eventos corporativos** (desdobramento, grupamento, bonificação, incorporação, cisão, troca de
  ticker) aplicados pelas tabelas públicas da B3, sem ajuste manual.
- **Exercício de opção** na linha do ativo-objeto, sem isenção; opção que virou pó apurada no
  vencimento.
- **IRRF até R$ 1,00** (dispensado, não retido) não vira crédito.

### Adicionado
- Licença da v3: AGPL-3.0-or-later (a v2 em `legacy/` continua MIT).
- Fase F0 (fundação): projeto uv com Python 3.13, estrutura `coir/`, configuração da pasta de dados (`COIR_DADOS`), CLI mínima, verificador de dados pessoais (pre-commit, pre-push e CI) e testes automatizados em Windows e Linux.
- Fase F8 (declaração anual): fichas do programa IRPF por exercício (`data/irpf/<exercício>.yaml`) com Bens e Direitos (um item por ativo, CNPJ do pacote público da B3, discriminação pronta), Dívidas (posição vendida), rendimentos isentos e exclusivos por fonte pagadora, renda variável mês a mês e imposto pago; tela "Declaração anual" com botão de copiar e marcação do que já foi lançado; leitura e conferência da declaração entregue (PDF do programa); data do crédito do JCP (a mais tarde entre a aprovação e a data com) pela B3, inclusive pelo histórico público de JCP desde 2016 (`data/proventos_historico_b3.csv`), pela declaração entregue ou informada; JCP pago mais de um ano depois do crédito a receber em cada 31/12; origem dos reembolsos de BTC; venda no dia da liquidação do termo pelo preço a termo, com o excedente saindo das ações antigas pelo custo médio; lista gerada das fontes fiscais (`docs/fontes-fiscais.md`).
- Fase F9 (versão 3.0): programa para Windows em pasta (`COIR.exe` e `coir-cli.exe`, PyInstaller) com `tools/empacotar.py` e workflow que cria o release como rascunho; identidade visual da logomarca (topo marinho, menu retrátil); aviso de versão nova; banco mais novo que o programa recusado com tela de erro; day trade pela marcação D da corretora (parâmetro `day_trade_criterio`); saldos iniciais em 31/12 (custódia e prejuízo por categoria); origem do reembolso de BTC informada pelo usuário; leitura da DIRPF 2024; registro de atividades legível; gerador de notas fictícias (`tools/notas_ficticias.py`) e banco de demonstração; capturas de tela automáticas (`tools/capturas.py`); manual do usuário em `docs/manual/`, guia de como adicionar corretora e site novo.

## [2.2.0] - 2026-10-21

Versão da v2 (planilha), em `legacy/`.

Atualização para o Python 3.15 e para as versões atuais das bibliotecas (pandas 3, numpy 2.5, tabula-py 2.10, xlwings 0.37, openpyxl 3.1). Compatibilidade com o pandas atual ([#11](https://github.com/MarceloPCF/COIR/issues/11)), com base na contribuição de [@tommmdl](https://github.com/tommmdl) ([#34](https://github.com/MarceloPCF/COIR/pull/34)).

Os resultados foram comparados com os da versão 2.1.1 em todas as notas de teste (XP, BTG e Rico), valor por valor, e no Excel em uma amostra de notas de todos os anos e corretoras.

### Corrigido
- Preenchimento de células vazias com `fillna(..., inplace=True)` em uma coluna trocado por atribuição. No pandas 3 a forma antiga não altera nada e os valores vazios das taxas continuariam vazios. (@tommmdl)
- Agrupamentos (`agrupar`, `agrupar_btg`, `agrupar_bmf`) usam `'sum'` em vez da função `sum` do Python, depreciada no pandas 2. (@tommmdl)
- `agrupar_operacoes` e `agrupar_operacoes_correcao`: no pandas 3, `groupby(Series)` seguido de `get_group` falha quando o grupo tem uma só linha, e o erro era engolido, descartando a operação sem aviso. Agora o agrupamento é feito pelo nome da coluna.
- Notas XP/Rico/Clear de várias páginas em que algumas linhas trazem só a quantidade (sem marca de observação) davam erro (`TypeError`) ou, no pandas 3, quantidade 0. Exemplo: XP 2024-11.
- Python 3.15 usa UTF-8 por padrão; a saída do `taskkill` (usado para fechar o Excel) é lida agora com tolerância a caracteres inválidos, em vez de interromper a gravação no Excel.

### Alterado
- Python mínimo: 3.12 (exigido pelo numpy 2.5). Pacote para Windows com Python 3.15.
- `requirements.txt` com as versões atuais testadas.
- `tools/montar_pacote.py` passou a calcular as dependências do pacote a partir das bibliotecas instaladas (arquivo `RECORD` de cada uma), em vez de uma lista fixa de arquivos, e aceita a versão do Python embutido informada pelo arquivo `.zip`.

## [2.1.1] - 2026-10-09

Correção de instalação: uma instalação nova da 2.1.0 falhava por incompatibilidade de bibliotecas. Nenhuma alteração no código do programa.

### Corrigido
- `requirements.txt` fixa `numpy==1.23.5` e `setuptools==69.5.1`. Sem isso o pip instalava o numpy 2.x, incompatível com o pandas 1.3.3, e o setuptools 81 ou superior, que não traz o `pkg_resources` usado pelo tabula-py 2.3.0.

### Alterado
- O pacote para Windows passa a levar o **Python 3.9.7 e o Java 17 (Temurin) embutidos**. Não é preciso instalar Python, bibliotecas nem Java: basta extrair o `.zip` e dar dois cliques em `COIR.bat`.
- Estrutura do pacote simplificada: na pasta principal ficam `COIR.bat`, `Entrada`, `Saida`, `Resultado`, `dados`, `modelos` e `sistema` (programa, Python e Java).
- A instalação manual (Python próprio, `pip install -r requirements.txt`) continua possível para quem usa o código-fonte.
- Novo `tools/montar_pacote.py`, que monta o pacote para Windows.
- Planilha-modelo `modelos/COIR.xlsb` revisada: uma linha que estava oculta foi corrigida.

## [2.1.0] - 2026-10-08

Primeira versão do repositório reorganizado. O histórico anterior foi reiniciado (veja "Removido").

### Alterado
- Pastas reorganizadas: código em `coir/` (antes `Utils/`), planilha-modelo em `modelos/`, tabelas auxiliares em `dados/` (antes `Utils/Tickets/`) e capturas de tela em `docs/imagens/` (antes `Utils/Screenshots/`).
- `COIR.py` refatorado: despacho por corretora em uma tabela, validações em funções auxiliares e exigência explícita de Python 3.9.2 ou superior.
- A planilha de resultado passa a ser gravada uma única vez, ao final do processamento de todas as notas: os extratores das corretoras agora devolvem os dados em vez de gravar a cada nota.
- Ajustes nas áreas de leitura dos PDFs das corretoras BTG e XP/Rico/Clear e nas funções comuns (`coir/funcoes.py`).
- `requirements.txt` convertido para UTF-8 (as versões das bibliotecas não foram alteradas).

### Adicionado
- Leitura da conta do cliente por nota, quando um mesmo PDF reúne notas de contas diferentes.
- Correções manuais opcionais em `dados/ajustes_manuais.csv` (mudança de ticker, conta, corretora, quantidade ou preço); modelo em `dados/ajustes_manuais.modelo.csv`.
- Novos tickers em `dados/acoes.csv` (Lojas Renner, Moura Dubeux, PRIO, Porto Seguro).
- Número da versão exibido na abertura do programa (`VERSION` e `coir/__init__.py`).
- `.gitignore` e `.gitattributes`.
- Verificação contra dados pessoais (`tools/verificar_dados_pessoais.py`) e hook de pre-commit em `.githooks/`.
- Este `CHANGELOG.md`.

### Removido
- Executáveis e pacotes `.zip` das versões antigas, que existiam no histórico anterior do repositório.
- Link para um `style.css` inexistente em `index.html`.

## Versões anteriores (histórico reiniciado)

Até 2.0.4 o repositório usava tags fora do padrão e sem Releases. Elas foram removidas quando o histórico foi reiniciado. A tabela abaixo é apenas um registro das datas; os detalhes técnicos de cada uma não foram reconstruídos.

| Tag antiga | Data | Equivale a |
|---|---|---|
| v1.0.0 | 2024-01-05 | 1.0.0 |
| V1.0.1 | 2024-01-07 | 1.0.1 |
| v1.0.2 | 2024-02-08 | 1.0.2 |
| v1.0.3 | 2024-02-13 | 1.0.3 |
| v1.0.4 | 2024-09-19 | 1.0.4 |
| v.2.0 | 2024-11-13 | 2.0.0 (código dividido em pacote com um módulo por corretora) |
| v.2.01 | 2024-11-29 | 2.0.1 (página do projeto no GitHub Pages) |
| v.2.02 | 2024-12-25 | 2.0.2 |
| v2.03 | 2025-04-05 | 2.0.3 |
| v2.04 | 2025-04-05 | 2.0.4 |

Entre abril de 2025 e junho de 2026 houve atualizações sem tag (`xp_rico_clear.py`, `acoes.csv`, `opcoes.csv` e a planilha-modelo); elas estão incorporadas à 2.1.0.

[3.3.0]: https://github.com/MarceloPCF/COIR/releases/tag/v3.3.0
[3.2.2]: https://github.com/MarceloPCF/COIR/releases/tag/v3.2.2
[3.2.1]: https://github.com/MarceloPCF/COIR/releases/tag/v3.2.1
[3.2.0]: https://github.com/MarceloPCF/COIR/releases/tag/v3.2.0
[3.1.9]: https://github.com/MarceloPCF/COIR/releases/tag/v3.1.9
[3.1.8]: https://github.com/MarceloPCF/COIR/releases/tag/v3.1.8
[3.1.7]: https://github.com/MarceloPCF/COIR/releases/tag/v3.1.7
[3.1.6]: https://github.com/MarceloPCF/COIR/releases/tag/v3.1.6
[3.1.5]: https://github.com/MarceloPCF/COIR/releases/tag/v3.1.5
[3.1.4]: https://github.com/MarceloPCF/COIR/releases/tag/v3.1.4
[3.1.3]: https://github.com/MarceloPCF/COIR/releases/tag/v3.1.3
[3.1.2]: https://github.com/MarceloPCF/COIR/releases/tag/v3.1.2
[3.1.1]: https://github.com/MarceloPCF/COIR/releases/tag/v3.1.1
[3.1.0]: https://github.com/MarceloPCF/COIR/releases/tag/v3.1.0
[3.0.1]: https://github.com/MarceloPCF/COIR/releases/tag/v3.0.1
[3.0.0]: https://github.com/MarceloPCF/COIR/releases/tag/v3.0.0
[2.2.0]: https://github.com/MarceloPCF/COIR/releases/tag/v2.2.0
[2.1.1]: https://github.com/MarceloPCF/COIR/releases/tag/v2.1.1
[2.1.0]: https://github.com/MarceloPCF/COIR/releases/tag/v2.1.0
