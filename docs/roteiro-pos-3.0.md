# O que fica para depois da versão 3.0

Lista do que ficou de fora da 3.0, com a origem de cada item. Ela serve para quem usa saber o que
ainda não existe e para orientar as próximas versões. Ordem dentro de cada grupo: do mais provável
ao menos provável na 3.1.

## Decidido para a 3.1 ou depois

| Item | Situação na 3.0 | Origem |
|---|---|---|
| Registro de auditoria (uma linha por importação, pagamento, evento e restauração, com tela própria) | o registro de atividades mostra importações, backups, migrações e erros | planejamento da F9 |
| Envio de notas e sugestões de dentro do programa | exige um servidor; na 3.0 os pedidos de corretora vão pela página de pedidos (issues) do GitHub | planejamento da F9 |
| Assinatura digital do `COIR.exe` (o Windows deixa de mostrar o aviso do SmartScreen) | sem assinatura, por decisão: volta à pauta se muitos usuários tiverem problema para abrir. A opção gratuita para projeto de código aberto é a SignPath Foundation; o manual ([Se o COIR não abrir](manual/se-nao-abrir.md)) explica o aviso e como conferir o SHA-256 | planejamento da F9; revisto na 3.0.1 |
| Enviar cada pacote novo à Microsoft como falso positivo (formulário de envio de arquivos do Defender), para o antivírus parar de pôr o programa em quarentena | não é feito; o manual ensina a restaurar o arquivo da quarentena | versão 3.0.1 (27/10/2026) |
| Link para os guias na página inicial do site | os guias só aparecem no rodapé e no manual | versão 3.0.1 (27/10/2026) |
| Nota de corretagem digitada à mão (nota perdida ou corretora sem nota em PDF) | feita depois da 3.1.4: tela Notas, "Nova nota manual" | pedido do mantenedor (24/11/2026) |
| Troca do nome do programa | continua COIR | decisão do mantenedor |
| Importar a planilha de resultado da v2 (`.xlsb`) como ponto de partida | a v3 refaz tudo a partir dos PDFs (os mesmos da pasta `Entrada` da v2); quem não tem as notas antigas informa a custódia e o prejuízo em 31/12 em Cadastros › Saldos iniciais | rodada do beta (26/10/2026) |
| Vídeo narrado do programa no site | desde a 3.1.7 o topo do site traz o vídeo "primeiros passos" do canal @coirapp (legendas e trilha, sem narração), carregado do YouTube só no clique; a narração continua de fora | rodada do beta (26/10/2026) |
| Formulário de mensagens no site e espaço para publicar elogios e depoimentos | feito na 3.1.7: seção "Fale com o COIR" no site (com a caixa de autorização para publicar). Os depoimentos vêm de `tools/site/depoimentos.json`, só com autorização expressa de quem escreveu; sem nenhum, a seção fica de fora | rodada de uso (25/10/2026) |
| Tela de simulação: vendas e compras hipotéticas (por exemplo, em parcelas com preços diferentes) sobre a posição atual, com o efeito no imposto, no prejuízo a compensar, no limite de R$ 20 mil do mês e no day trade. Só leitura: nada é gravado | feita na 3.1.4 (tela Simulação). A nota do dia ainda sem fechamento (número 0, custos provisórios) não entra, nem como cenário: decisão do mantenedor | pedido de usuário (17/11/2026) |

## Pendências fiscais e do motor

Registradas também em [`regras-fiscais.md`](regras-fiscais.md).

| Item | Situação na 3.0 |
|---|---|
| Rateio dos custos de futuros por contrato e por categoria, configurável | decidido em 16/11/2026: fica pelo valor financeiro, o único critério escrito (IN RFB 1.585/2015 art. 56 §4º); a soma dos custos é a mesma |
| Day trade entre corretoras antes de 28/07/2010 | feito na 3.1.2: compra e venda em corretoras diferentes não é day trade, como na norma da época |
| Lote de ação de PME isento separado do tributado (IN RFB 1.585/2015 art. 69-A §4º) | feito em 08/11/2026 |
| Venda a termo | feita na 3.1.2 (apurada na liquidação); desde a 3.1.3 a liquidação antecipada vem da movimentação da B3 (linha "Liquidação Termo"); sem ela, vale o vencimento, com aviso quando há algo a conferir |
| Feriados depois de 2028 | feito na 3.1.7: `data/feriados.csv` vai até 2031 (2027 conferido com o calendário da B3; 2028 a 2031 como projeção) |
| Dividendos de BDR e de ETF, rendimentos pagos em ações | na 3.1.2 o rendimento de ETF vai para a tributação exclusiva; o dividendo de BDR, só com aviso até a 3.1.6, tem desde a 3.1.7 o carnê-leão calculado (DARF 0190), com o informe do banco depositário digitado na tela Proventos |
| Dividendo pago em ativo de outra empresa (GSHP 2019: cotas do FII Top Center) | desde a 3.1.2 há o lançamento "dividendo em bens" na tela Eventos; o evento continua fora do pacote (`tools/referencias/eventos_excluidos.csv`), com o custo do aviso (R$ 9,2089623 por cota; ver [`fontes-dados.md`](fontes-dados.md)) |

## Conferência contra o gabarito

O comando `validar-gabarito` compara as notas lidas com uma planilha externa já conferida. Na
3.0.1 o IRRF passou a ir só para as vendas tributáveis (sem exercício de opção e sem as ações de
PME isentas); sobraram estas diferenças, que não são erros do cálculo:

| Item | Situação na 3.0.1 |
|---|---|
| Isenção de PME julgada pela data da venda, não pelo lote | a ferramenta de conferência não separa o lote isento do tributado; o motor já separa desde 08/11/2026 |
| 16 diferenças de IRRF (na 3.1.2): notas com day trade e operação comum juntas, notas de futuros em que a planilha externa põe o IRRF na compra e notas com venda de dois ativos em que o IRRF é repartido de outro jeito | revistas em 17/11/2026: a soma de cada nota é igual; muda só a repartição entre as linhas, e o imposto não muda (ver [`regras-fiscais.md`](regras-fiscais.md)) |
| 151 diferenças de custos por operação (na 3.1.6): 149 em notas de futuros (147 da XP, de 2022 a 2024, e 2 da BTG) e 2 em opções da BTG, em 70 notas | revistas em 07/12/2026: a soma de cada nota é igual; muda só a repartição entre as linhas. O COIR reparte pelo valor financeiro (ver "Rateio dos custos de futuros" acima); a planilha reparte por contrato em 41 notas, por contrato separando mercadoria e categoria (day trade mais barato) em 28, e em partes iguais ou em bloco nas 2 da BTG. Nas 23 notas de milho (uma também com boi gordo) com day trade e operação comum, isso desloca custo entre as duas categorias (menos de R$ 100 de 2022 a 2024); o motor segue o valor financeiro. Explicadas só no campo `custos` (coluna `campo` do CSV de divergências conhecidas), para a soma da nota, o valor, o IRRF e a rejeição dessas notas continuarem conferidos. Desde então o teste golden da extração compara também cada operação (custos e IRRF): sem essas linhas no CSV da pasta de dados ele fica vermelho, sem ser regressão do motor |

## Fora do escopo da versão 3

- Imposto de renda de ativos no exterior.
- Opção flexível (o leitor reconhece a nota e avisa; não calcula).
- Aluguel de ações (BTC) como operação; na 3.0 a corretagem e as tarifas da B3 do empréstimo entram como "outros custos" e o
  reembolso de proventos como rendimento isento.
- Renda fixa e Tesouro Direto.
- Carteira: alocação, balanceamento, rentabilidade e manejo de risco (fase futura, F10).
- Senha para abrir o programa.

## Anonimizador de notas (fidelidade comprovada)

Feito depois da 3.0.1 (28/10/2026), para sair junto com as outras correções.

**Por que.** As cópias anonimizadas de desenvolvimento foram feitas mexendo no PDF, e isso mudou a
ordem do texto: nas notas BM&F da BTG a conta foi parar na última linha. O leitor foi ajustado às
cópias e errou nas notas reais. A regra agora é anonimizar o texto que o COIR lê, não o PDF.

**Como funciona** (`coir/parsing/anonimizar.py`):

- Cada dado pessoal é trocado no próprio lugar por outro do mesmo formato e comprimento: dígito por
  dígito, letra por letra, caixa e pontuação mantidas. Nenhuma linha muda de lugar.
- CPF vira um CPF fictício com dígitos verificadores válidos. A conta vira a conta fictícia do
  mapa, em todas as ocorrências, com ou sem zeros à esquerda. O nome é trocado onde aparecer,
  inclusive com as palavras coladas do layout antigo da XP.
- Também são trocados o bloco de endereço que segue o nome (rua, bairro, CEP, cidade, telefone,
  e-mail), o código do assessor, o CEP solto sob "Cliente" (BTG BM&F) e banco, agência e conta
  corrente.
- O mapa (segredo e contas/CPFs fictícios) fica em `<dados>/_privado/mapa-anonimizacao.json`,
  fora do repositório. A mesma conta real vira sempre a mesma fictícia.

**Três portões.** Qualquer achado recusa a cópia, com a nota e o campo, nunca o valor:

- Forma: mesmo comprimento e, posição a posição, o mesmo caractere ou outro da mesma classe.
- Fidelidade: `extrair_textos` do original e da cópia dão o mesmo resultado (notas, recusas e
  avisos). Só a conta muda, e só pela do mapa.
- Privacidade: cada termo trocado no original (palavras e números de 4 ou mais caracteres) e os
  termos da lista local (`termos-sensiveis.txt`, a mesma do `tools/verificar_dados_pessoais.py`)
  são procurados na cópia. A parte pública (dados da corretora) só vale de páginas em que o bloco
  do cliente foi achado. Assim, uma página em que o nome não foi localizado não esconde um
  endereço esquecido.

**Saída.** É texto no formato das fixtures (páginas separadas por `\f`, fins de linha `\r\n`
preservados). O leitor aceita esse texto como entrada: `texto_pdf.paginas` lê `.txt`, e
`extrair_pasta`/`arquivos_da_pasta` aceitam `sufixo=".txt"`. Assim os testes de desenvolvimento
rodam sobre o mesmo texto que os PDFs originais dariam. Sem pedido, as pastas continuam lendo só
PDF.

**Corretora desconhecida e dados informados (29/10/2026).** O primeiro desenho só achava os dados
pessoais nos layouts conhecidos: numa corretora nova (o motivo principal do envio) o nome, o
endereço e a conta passavam para a cópia, e o portão aceitava. Agora:

- Cada titular informa, na tela Suporte, os dados para ocultar (`DadosPessoais`: nome, CPF e
  contas do cadastro, mais endereço, bairro, cidade, CEP, telefones, e-mail, assessor, dados
  bancários e outros termos). Ficam em `<dados>/_privado/dados-para-ocultar.json`.
- Os valores inteiros (nome, CPF, conta, e-mail, número de 6 ou mais dígitos, frase de várias
  palavras) são trocados em qualquer lugar e em qualquer layout. A palavra solta ou o número
  curto, só nas linhas pessoais (as que já tiveram troca e, na corretora desconhecida, as três
  depois da do nome). Fora delas, na corretora desconhecida, vira alerta: contorno laranja na
  imagem, para o usuário conferir (o bairro "Vale" e a ação VALE ON).
- Na corretora desconhecida também é trocado o que tem formato de e-mail, CEP ou telefone, e o
  bloco de endereço não é procurado (o layout é desconhecido). A cópia é recusada se o CPF
  impresso não tiver dados informados ou se o nome informado não aparecer na nota.
- Nome, CPF, conta e e-mail informados nunca podem sobrar na cópia, sem a exceção do texto da
  corretora.
- A imagem de cada página sai com tarja preta sobre cada caractere trocado
  (`coir/parsing/imagens.py`). A posição vem do próprio PDF, na mesma ordem do texto que o COIR
  lê; se o texto não casar, a imagem não é gerada e a nota é recusada.

**Onde usar:**

- No programa: tela Suporte. O usuário escolhe os PDFs; o programa grava numa pasta nova em
  `<dados>/suporte/<data-hora>` o texto e as imagens de cada nota aceita, com nomes neutros
  (`nota-01.txt`, `nota-01-pagina-1.png`...), e lista de quem é cada nota (pelo CPF), quantos
  trechos foram ocultados e as recusas. O `.zip` só é gravado depois que o usuário marca que
  conferiu as imagens; o botão "Escrever e-mail" abre o programa de e-mail com a mensagem para
  suporte.coir@gmail.com (só a versão e o nome do `.zip` vão no endereço). O usuário anexa e
  envia. Envio direto pelo programa exige servidor e continua fora.
- Na CLI: `coir notas anonimizar <PDFs ou pastas> [--saida] [--mapa] [--imagens]`, com os dados
  para ocultar da pasta de dados; sai com código 1 se alguma nota for recusada.

**Base de desenvolvimento refeita.**

- Origem: as 273 notas reais (2.034 notas). Destino: `COIR_DADOS/_notas-anonimizadas` (`.txt`).
  Todas passaram nos portões.
- Os testes golden passaram a ler dessa pasta. `tests/golden/test_notas_reais_x_anonimizadas.py`
  compara as reais com a base nova e confere a conta pelo mapa.
- O mapa foi semeado com as contas fictícias que o gabarito já usava, para o gabarito continuar
  fechando sem mudança. A segunda conta da XP (BM&F), que não tinha sido anonimizada nas cópias
  antigas, ganhou uma fictícia nova. Ela foi acrescentada com o mesmo pseudônimo no mapa privado
  do gabarito, e o arquivo anterior ficou como `.antes-anonimizador`.
- A pasta antiga `_notas-corretagens` ficou como estava; nenhum teste a lê mais.

**Pendências deste item:**

- A nota de opção flexível da BTG estava só na base antiga: o original não está entre as notas
  reais. Para voltar a cobrir o aviso de opção flexível com nota real, ponha o PDF original na
  pasta das reais e rode `coir notas anonimizar` de novo.
- ~~As fixtures de `tests/fixtures/notas` vieram das cópias antigas. A ordem do texto delas pode não
  ser a do PDF original (a `btg_2023_11_bmf` certamente não é) e precisa ser refeita a partir da
  base nova.~~ Refeitas na 3.1.7: as dez notas foram achadas na base nova (uma só em cada caso) e o
  texto passou a ser o dela. Em todas, o bloco do cliente tinha ido para o fim da página nas cópias
  antigas. Nas linhas pessoais continuam os marcadores genéricos (`FULANO DE TAL`, CPF e contas
  zerados, número da nota fictício). A extração é a mesma das antigas em todos os campos, e os
  `.esperado.json` não mudaram. Detalhes em `tests/fixtures/notas/README.md`.
- ~~`coir.parsing.cliente` devolve "Cliente" como nome do cliente nas notas Bovespa da XP e da
  Rico (e "Corretora" numa BM&F da XP).~~ Corrigido: pula os rótulos soltos depois da ouvidoria
  e, no layout BM&F novo da XP, pega o nome depois da linha do site. Na base nova todas as
  páginas com CPF trazem o nome.
