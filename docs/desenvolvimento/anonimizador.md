# Anonimizador de notas (fidelidade comprovada)

Como funciona a cópia anonimizada da tela Suporte e do comando `coir notas anonimizar`. Desenho de
28/10/2026, publicado na 3.1.0.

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
