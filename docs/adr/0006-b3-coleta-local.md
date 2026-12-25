# ADR 0006 — Tabelas da bolsa coletadas em cada computador

- Status: proposto (21/12/2026)

## Contexto
Até a 3.1.8, as tabelas da B3 iam prontas no repositório, no zip do programa e no pacote de
referências (`referencias-AAAA.MM.DD`). São nove arquivos: cadastro de instrumentos, nomes de
pregão, tipos de ativo, emissores, eventos e proventos. Um workflow semanal as coletava das páginas
públicas da bolsa e publicava o pacote.

Os termos de uso da B3 não permitem redistribuir esses dados. Por isso a coleta pública está
desligada. Sem ela, as tabelas da bolsa param no último pacote e o COIR deixa de ver eventos,
proventos e ativos novos.

O usuário típico abre o COIR uma vez por mês. A atualização tem de acontecer sem esforço dele,
tolerar falhas e se corrigir sozinha. Também tem de avisar o que ficou faltando, sem errar o
imposto.

## Decisão
- **Nada da bolsa no que o COIR distribui:**
  - as nove tabelas saem de `data/`, do zip do programa e do pacote público;
  - `tools/procedencia.py`, `tools/referencias/pacote.py` e `tools/empacotar.py` recusam qualquer
    uma delas, e um teste confere o repositório;
  - `instituicoes_b3.csv` fica: é curadoria e só tem "b3" no nome;
  - o pacote público passa a ter só CVM, Banco Central e curadoria, e o pipeline
    (`tools/referencias`) e os workflows geram só esses arquivos;
  - o pacote passa ao formato 4 (o 3 sem as tabelas da bolsa). As versões até a 3.1.9 liam essas
    tabelas do pacote e, com ele, ficariam sem nenhuma: o número novo faz com que o recusem ("atualize
    o COIR") e continuem com as tabelas que têm. Esta versão lê os formatos 2, 3 e 4;
  - os testes usam uma pasta sintética (`tests/fixtures/b3_local`), com só as linhas que usam.
- **Cada computador coleta o que usa (`fontes.b3 = "local"`, o padrão):**
  - o coletor fica no programa (`coir/coleta/`, só biblioteca padrão) e grava em
    `<pasta de dados>/b3_local/`;
  - o provedor da bolsa lê só de lá, então as tabelas da bolsa de um pacote antigo são ignoradas;
  - o valor antigo `"pacote"` vale como `"local"`, e `"desligada"` continua existindo;
  - o motor não muda; a assinatura do cache das tabelas inclui a pasta local.
- **O que vai à B3:**
  - as listas gerais: companhias e fundos de cada tipo;
  - o código de 4 letras dos emissores que aparecem nas notas e nos relatórios da B3 de todos os
    titulares, inclusive posições encerradas, porque o evento antigo ainda muda o custo do que
    foi vendido, com o código antigo e o novo de quem trocou. As trocas de código do pacote, que a
    importação grava no banco para todas as empresas, não entram: só as dos ativos do usuário;
  - com um nome de pregão desconhecido numa nota, o ano dela e a consulta de todos os ETFs de renda
    fixa da B3, do usuário ou não;
  - o nome de pregão da companhia, para a aba de proventos;
  - nenhum CPF, conta, quantidade ou valor;
  - nome de pregão desconhecido numa nota faz baixar o COTAHIST só do ano dela, e o detalhe dos
    ETFs de renda fixa, que o COTAHIST não traz.
- **Autorização do usuário (22/12/2026):**
  - nenhum caminho consulta a B3 sem o "sim" gravado em `fontes.b3_autorizacao`: abertura,
    importação, "Baixar nomes", "Coletar agora" e linha de comando. A trava é uma só, em
    `coleta_b3.coletar`, e é conferida de novo antes de cada pedido: retirar a autorização para a
    coleta em andamento;
  - são três estados: não perguntado (sem a chave, ou configuração ilegível), autorizado e
    recusado. A opção de coletar ao abrir não vale como autorização;
  - a pergunta (`coleta_b3.EXPLICACAO`) diz o que vai, o que não vai, para que serve e onde mudar.
    Aparece uma vez por abertura, sem travar: ao abrir, para quem já tem titular, ou depois de
    gravar a primeira importação de notas. Fechar não é responder; quem recusou só a vê de novo se pedir a
    consulta;
  - quem não autoriza segue com as tabelas que tem, com a data delas nas telas, e pode importar o
    cadastro por arquivo;
  - na linha de comando, a pergunta aparece no terminal; em uso não interativo nada é consultado, e
    a saída diz por quê (`coir tabelas-b3 autorizar`, com `--retirar` para desfazer).
- **Quando coleta** (com a autorização):
  - ao importar notas (o gatilho principal, na tela e na linha de comando): antes de ler, se a
    última coleta não é de hoje; depois de gravar, para os emissores novos. Nota recusada por nome
    desconhecido: a tela oferece baixar os nomes daquele ano e importar de novo;
  - ao abrir o programa, em segundo plano, se a última coleta tem mais de 7 dias. Dá para desligar
    na tela Atualizações (`fontes.b3_coletar_ao_abrir`);
  - pelo botão **Coletar agora** na tela Atualizações (com **Voltar à
    anterior**) e por `coir tabelas-b3 coletar`.
- **Cache, validação e correção:**
  - as respostas brutas ficam em `bruto/<data>/`, compactadas, com o SHA-256 de cada uma;
  - outra coleta no mesmo dia reaproveita as listas gerais e só consulta quem ainda não respondeu,
    então a coleta interrompida continua de onde parou;
  - as tabelas de histórico só crescem;
  - a tabela nova é montada em `novo/` e conferida. Tabela de histórico que encolhe, tabela
    derivada que cai mais de 20% ou linha inválida recusam a coleta;
  - a troca para `atual/` é feita por renomeação de pastas. A anterior fica em `anterior/`
    ("voltar à anterior"), e uma troca interrompida é recomposta na abertura seguinte;
  - a coleta registra, por emissor, a data da última resposta; quem não respondeu é consultado de
    novo na próxima;
  - as fontes automáticas são três e independentes: empresas listadas, fundos listados e
    cotações (COTAHIST). A que falha fica com os dados anteriores, aparece nas telas, e as outras
    entram. Sem uma das duas listas, a data mostrada continua a da última coleta completa;
  - pedido recusado pela B3 (HTTP 4xx) não é repetido nem contornado: a fonte só é procurada de
    novo no outro dia. Depois de 3 falhas seguidas do mesmo tipo de
    consulta (bolsa fora do ar) a fonte também para. Quem ficou sem resposta vai para o fim da
    fila na coleta seguinte: em 22/12/2026, três empresas sem resposta no meio da fila pararam
    duas coletas no mesmo ponto, antes das 80 seguintes. Das demais, vem primeiro a nunca
    consultada e a de consulta mais antiga, para a coleta seguinte completar a que parou;
  - `coir tabelas-b3 refazer` remonta as tabelas sem rede, a partir das respostas guardadas;
  - a correção automática vale só para a coleta: o COIR nunca inventa evento nem ajusta
    quantidade.
- **Cadastro de instrumentos por arquivo (22/12/2026):**
  - na primeira coleta real, a B3 respondeu HTTP 400 ao pedido automático do cadastro em todos os
    dias tentados. Há relatos de que passou a exigir CAPTCHA. O COIR não contorna proteção de site:
    a coleta deixou de pedir esse arquivo;
  - o usuário baixa o CSV pelo navegador e importa na tela Atualizações
    (ou por `coir tabelas-b3 importar-cadastro`);
  - vale a data que está no arquivo. Arquivo cortado, com data futura, mais antigo que o em uso ou
    salvo de novo por outro programa é recusado;
  - em 24/12/2026, com o arquivo real, a 3.2.0 recusou o formato que a B3 publica desde 12/2025
    (a página antiga saiu do ar em 31/03/2026, Comunicado Externo 001/2026-VTEC). O COIR passou a
    ler os dois. No novo, a data só vem no nome do arquivo (que não pode mudar) e o ETF de renda
    fixa vem sem categoria: é reconhecido pela segunda linha, XXXXETF11, de mesmo ISIN. O cadastro
    de Derivativos, de mesmo nome, não é usado: as opções de ações vêm no de Resumo de ações;
  - entra pelo mesmo caminho da coleta (conferência, troca de pastas, "voltar à anterior",
    `refazer`), mas não conta como coleta;
  - o evento vem por ISIN, e é o cadastro que o liga ao ticker. Por isso o COIR avisa, em DARF, IRPF
    e `coir tabelas-b3 situacao`, quando há ativo das notas ou das movimentações, posterior ao
    cadastro em uso, que não está nele. Troca de código de um ativo comprado antes não é detectada
    por esse aviso.
- **Coleta real de 22/12/2026** (cópia do banco, 0,5 s entre consultas): os fundos responderam a
  tudo; a lista de empresas demorou 67 s e veio vazia, então eventos e proventos não foram
  consultados. Nem as páginas dessas fontes nem os termos de uso gerais, lidos nesse dia, proíbem a
  coleta; os termos permitem uso "exclusivamente pessoal".
- **Primeira coleta:** parte das tabelas da bolsa do pacote que o usuário já tinha baixado
  (`referencias/atual`), quando existe. Elas trazem o histórico que a B3 já não lista. A versão
  3.1.9 já deixa essa cópia pronta em `b3_local/semente` ao abrir, a partir das tabelas em uso,
  baixadas ou da instalação. Ela entra em uso na primeira abertura desta versão, sem consulta à B3.
- **Histórico de uma versão anterior (23/12/2026):**
  - quem ainda tem a pasta ou o zip de uma versão da 3.1.1 à 3.1.9 traz as tabelas da bolsa dela pela
    tela Atualizações. É cópia de arquivo que já está no computador do usuário: o COIR não baixa
    nem indica onde baixar versão antiga, o que seria redistribuir esses dados;
  - só acrescenta. Nada do que está em uso sai; evento antigo que a B3 corrigiu depois (mesma ação e
    data com, ou mesmo fator em data próxima) fica de fora, para não dobrar a posição;
  - as tabelas juntadas viram também a semente, para `refazer` partir delas; "voltar à anterior"
    desfaz; não conta como coleta.
- **Avisos de desatualização (23/12/2026):** no sino e no Painel, com a data: tabelas da B3 com mais de
  30 dias, Selic de mês encerrado que falta, versão nova ou não verificada há mais de 30 dias, e
  histórico antigo que falta (o usuário pode dispensar este último).
- **Sem internet:** o app abre com a última coleta boa, e a falha fica no registro do programa.
  As telas de DARF e IRPF mostram de quando são os dados da B3 em uso.

## Situação da coleta pública
O workflow `referencias.yml` foi religado em 23/12/2026, só para CVM e Banco Central. O
`publicar-referencias.yml` foi religado em 24/12/2026, com o formato 4 na `main`. Ele só publica pacote com
data nova, e por isso a coleta semanal grava a data do dia em `pacote.json` quando uma tabela muda. O pacote já tem data nova (2026-12-23), porque existe release com a de
2026-11-11, e release publicado não é trocado.

## Consequências
- Quem atualiza para esta versão sem ter aberto a 3.1.9 nem baixado um pacote perde o histórico que
  só a bolsa tinha:
  - eventos antigos (a B3 lista só o último evento de cada tipo por ISIN);
  - proventos de antes dos meses que a B3 ainda mostra;
  - os nomes de pregão antigos, que voltam ano a ano pelo COTAHIST, quando uma nota precisa deles.

  Os eventos dos documentos da CVM continuam no pacote.
- Quem começa sem pacote baixado não tem cadastro até importar o arquivo: os nomes de pregão vêm do
  COTAHIST do ano da nota, e os eventos de alguns ativos podem não achar o ticker (o aviso acima).
- Cada computador faz algumas centenas de consultas à B3 por coleta, com pausa entre elas, e
  guarda as respostas brutas, que ocupam espaço com o tempo.
- Se as tabelas da bolsa mudarem, notas que antes eram lidas podem deixar de ser renormalizadas na
  abertura. O app abre mesmo assim e mostra o aviso das tabelas.
- Ficam fora desta decisão:
  - conciliação obrigatória entre a coleta e a carteira;
  - mudança no motor.
