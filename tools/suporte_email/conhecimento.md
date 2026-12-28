# Base de conhecimento do suporte por e-mail do COIR

Uso: consulta do agente de suporte por e-mail. Cada item termina com a fonte `[fonte: arquivo#seção]`.
Só vale o que está aqui; o que não estiver, ou estiver marcado **critério do COIR — encaminhar ao
mantenedor**, não se responde com certeza: encaminhar ao mantenedor. Versão atual publicada: a primeira
com data no `CHANGELOG.md` (3.3.0, de 28/12/2026, na última revisão desta base). O que está em "Não
lançado" no `CHANGELOG.md` ainda não chegou aos usuários: não
dizer que já existe. Nunca citar nomes de outros programas ou serviços de IR (dizer "planilha externa" ou
"outro programa"). Sempre lembrar, quando couber: o COIR ajuda a calcular e a conferir; não substitui
a orientação de um contador. [fonte: docs/manual/README.md; site/index.html#duvidas]

Manual público: https://coir.com.br/docs/manual/index.html — páginas gerais
https://coir.com.br/docs/manual/primeiro-uso.html, https://coir.com.br/docs/manual/atualizacao.html,
https://coir.com.br/docs/manual/se-nao-abrir.html; telas em
https://coir.com.br/docs/manual/telas/<tela>.html. Histórico de versões: https://coir.com.br/novidades.html.

## 1. O COIR: requisitos, download, instalação, atualização, dados, backups, internet

### 1.1 O que é
- Programa gratuito para Windows que lê as notas de corretagem e as planilhas da Área do Investidor
  da B3, calcula o preço médio, apura o IR mensal de renda variável, mostra a DARF e prepara as fichas
  da declaração anual (IRPF). [fonte: README.md#COIR]
- Software livre, licença AGPL-3.0-or-later; oferecido sem garantia. A v2 (planilha, `legacy/`)
  continua MIT. [fonte: README.md#Licença; docs/manual/telas/configuracoes.md]
- Roda só no computador do usuário; notas, planilhas e banco ficam numa pasta dele; nada da carteira
  é enviado. [fonte: README.md#COIR; site/index.html#duvidas "Meus dados saem do computador?"]
- Multi-titular: vários CPFs no mesmo banco, com titular e ano escolhidos no topo (valem para todas
  as telas). [fonte: docs/manual/README.md#Telas]
- Não substitui contador: faz as contas e mostra de onde vem cada valor; conferir antes de pagar
  DARF ou entregar a declaração. [fonte: site/index.html#duvidas "O COIR substitui um contador?"]

### 1.2 Requisitos
- Windows 10 ou 11 com o WebView2 (já vem no Windows 11 e no Edge; sem ele, o COIR abre no
  navegador). Não precisa instalar Python, Java nem Excel. [fonte: README.md#Baixar e abrir]
- O site resume: "Nada: só o Windows 10 ou 11". [fonte: site/index.html#duvidas]
- Relatórios em Excel/CSV/PDF não precisam do Excel instalado. [fonte: README.md#O que o COIR faz]

### 1.3 Download e instalação (não há instalador)
1. Baixar o `.zip` pelo botão Baixar do site https://coir.com.br ou na página de versões do GitHub
   (https://github.com/MarceloPCF/COIR/releases/latest). [fonte: docs/manual/primeiro-uso.md#1]
2. Extrair numa pasta do usuário (ex.: `Documentos\COIR`). [fonte: docs/manual/primeiro-uso.md#1]
3. Dar dois cliques em `COIR.exe`. Na primeira vez o assistente pede a pasta de dados e o titular.
   [fonte: README.md#Baixar e abrir]
4. Aviso azul do SmartScreen: "Mais informações" > "Executar assim mesmo" (programa sem assinatura
   digital). [fonte: docs/manual/primeiro-uso.md#1; docs/manual/se-nao-abrir.md#1]
- Conferir o arquivo: comparar o SHA-256 do `.zip` com o arquivo `.sha256` da página de versões.
  PowerShell: `Get-FileHash .\COIR-windows.zip -Algorithm SHA256`; Prompt:
  `certutil -hashfile COIR-<versão>-windows.zip SHA256`. [fonte: docs/manual/se-nao-abrir.md#3; README.md#Baixar e abrir]
- O pacote traz `COIR.exe` (janela), `coir-cli.exe` (linha de comando) e `_internal\`; `LICENSE.txt`
  e `AVISOS-DE-TERCEIROS.txt` ficam na pasta do programa. [fonte: docs/manual/atualizacao.md#Onde fica cada coisa; docs/manual/telas/configuracoes.md]
- A janela abre maximizada desde a 3.1.1. [fonte: CHANGELOG.md#3.1.1 Alterado]

### 1.4 Primeiro uso (assistente "Bem-vindo ao COIR")
1. Pasta de dados: escolher uma pasta fora da pasta do programa (ex.: `Documentos\COIR-dados`). Ela
   guarda banco, backups, relatórios e, por padrão, as notas em PDF. Fica registrada em
   `%APPDATA%\COIR\config.json`. [fonte: docs/manual/primeiro-uso.md#2]
2. Titular: CPF e nome do dono das notas (botão "Cadastrar e continuar"). Nota com
   CPF não cadastrado só cria o titular com a confirmação do usuário (ver 2.2).
   [fonte: docs/manual/primeiro-uso.md#3; docs/manual/telas/importar.md#Titular novo]
3. Notas: importar os PDFs, de preferência todo o histórico desde a primeira compra.
   [fonte: docs/manual/primeiro-uso.md#4]
4. Planilhas da B3 (opcional, recomendado): Importar > Planilhas da B3; a movimentação traz
   proventos e eventos; o consolidado mensal permite a conciliação. [fonte: docs/manual/primeiro-uso.md#5]
5. Histórico incompleto: informar custódia e prejuízos em 31/12 do ano anterior em
   Cadastros > Saldos iniciais. [fonte: docs/manual/primeiro-uso.md#6]
6. Escolher o ano no topo e conferir Painel, Apuração mensal e DARF. [fonte: docs/manual/primeiro-uso.md#7]
- Pastas padrão dentro da pasta de dados (código): notas em `_notas-corretagens`, planilhas da B3 em
  `_relatorios-b3`. [fonte: coir/cli/importacao.py; coir/ui/telas/assistente.py]

### 1.5 Onde fica cada coisa
| O quê | Onde |
|---|---|
| Programa (`COIR.exe`, `coir-cli.exe`, `_internal\`) | pasta onde o `.zip` foi extraído |
| Banco (`coir.db`) | pasta de dados (`COIR_DADOS`), escolhida no primeiro uso |
| Backups automáticos | `COIR_DADOS\backups\` (os 10 mais recentes) |
| Tabelas públicas baixadas | `COIR_DADOS\referencias\atual\` |
| Relatórios exportados | `COIR_DADOS\relatorios\<ano>\` |
| Notas PDF e planilhas da B3 | pastas escolhidas (padrão: dentro de `COIR_DADOS`) |
| Pasta de dados e tema escolhidos | `%APPDATA%\COIR\config.json` |
| Comprovantes de DARF | `<dados>\comprovantes\<ano>\` (nome sem CPF) |
| Registro de auditoria | `<dados>\logs\auditoria.jsonl` |
| Dados para ocultar (Suporte) | `<dados>\_privado` (não vão no envio) |
| Pacotes para o suporte | `<dados>\suporte\` (uma pasta nova por envio) |
[fonte: docs/manual/atualizacao.md#Onde fica cada coisa; docs/regras-fiscais.md#DARF paga em atraso; CHANGELOG.md#3.1.1 Adicionado; docs/manual/telas/suporte.md]

### 1.6 Atualizar para uma versão nova
1. Fechar o COIR. 2. Baixar o `.zip` novo na página de versões. 3. Extrair numa pasta nova (ex.:
`Documentos\COIR-3.1.0`) ou apagar o conteúdo da pasta antiga e extrair por cima. **Não apagar a
pasta de dados.** 4. Abrir o `COIR.exe` novo: ele acha os dados pelo `config.json`. 5. Banco de
versão anterior: o COIR faz backup em `COIR_DADOS\backups\` e migra sozinho antes de abrir as telas.
Depois de conferir, a pasta do programa antigo pode ser apagada. [fonte: docs/manual/atualizacao.md#Passo a passo]
- O programa só avisa que há versão nova (Painel, se a opção estiver ligada em Configurações, ou
  botão "Verificar nova versão"); nada é baixado nem instalado sozinho. [fonte: docs/manual/atualizacao.md#Passo a passo; coir/ui/telas/configuracoes.py]
- Abrir versão mais antiga com banco migrado por versão mais nova: o COIR não abre as telas e explica
  o motivo; o banco não é alterado. Abrir com a versão mais nova ou restaurar, com ela, um backup
  anterior. [fonte: docs/manual/atualizacao.md#Banco de uma versão mais nova]
- O aviso de versão nova traz dois links: **Ver o que mudou** e **Como atualizar sem perder os dados**
  (desde a 3.1.7). [fonte: docs/manual/atualizacao.md#Passo a passo; CHANGELOG.md#3.1.7 Alterado]
- Vindo de versão anterior à 3.1.1: a soma do limite de R$ 20 mil passou a incluir o day trade em
  todos os meses; um mês antigo isento pode virar tributado e aparecer como DARF em atraso; conferir
  a Apuração. [fonte: CHANGELOG.md#3.1.1 Alterado]
- Vindo da v2 (planilha): a v3 não lê a planilha da v2; importar os PDFs desde o início ou usar
  Saldos iniciais. Os números podem mudar (ver 4.14). [fonte: docs/manual/atualizacao.md#Vindo da v2]

### 1.7 Backups
- Automáticos antes de importar (notas e planilhas da B3), de migrar e de reprocessar; ficam os 10
  mais recentes. [fonte: docs/manual/atualizacao.md; docs/manual/telas/importar.md; coir/servicos/importacao.py; coir/servicos/b3.py]
- Configurações > Backups: "Fazer backup agora" e "Restaurar". Antes de restaurar, o banco atual vira
  um backup (dá para desfazer). Restaurar volta o banco à data do backup: o que foi importado ou
  lançado depois some. [fonte: docs/manual/atualizacao.md#Voltar um backup; coir/ui/telas/configuracoes.py]

- Para voltar só a última importação: **Desfazer esta importação**, na tela Importar, enquanto o botão
  aparecer (ver 2.2). [fonte: docs/manual/atualizacao.md#Voltar um backup]

### 1.7a Senha (opcional, desde a 3.3.0)
- Na primeira abertura, o COIR pergunta se a pessoa quer criar uma senha ou usar sem ela. Com senha, o banco e
  os backups ficam criptografados; PDFs, planilhas da B3 e relatórios exportados, não.
  [fonte: docs/manual/telas/configuracoes.md#Senha e proteção]
- **Esqueceu a senha:** só a **chave de recuperação** (28 letras e números, mostrada ao criar a senha) abre o
  banco, em **Esqueci a senha**. Sem as duas, ninguém abre, nem o suporte. Nunca pedir a senha nem a chave por
  e-mail; se a pessoa mandar, dizer para trocar a senha. [fonte: docs/manual/se-nao-abrir.md]
- Criar, trocar ou tirar: Configurações > Senha e proteção. Versões até a 3.2.2 não abrem o banco com senha e
  dizem que ele está danificado. [fonte: docs/manual/atualizacao.md]

### 1.8 O que acessa a internet
- Tabelas públicas e versão nova do programa, quando o usuário pede ou ao abrir, se ligar a opção; e, só com
  a autorização dele, eventos e proventos na B3, pelos códigos das empresas e dos fundos das notas. [fonte: site/index.html#duvidas "Meus dados saem do computador?"]
- Opção na tela Atualizações: até a 3.2.1, "Verificar ao abrir" (só consulta); desde a 3.2.2,
  "Programa, CVM e Banco Central ao abrir": não consultar (padrão), só avisar ou atualizar as tabelas
  sozinho (o programa nunca é trocado sozinho). As consultas vão à área de downloads (páginas de versões do GitHub) do COIR; só baixam
  dados públicos; sem internet vale o pacote em uso. [fonte: coir/ui/telas/atualizacoes.py; coir/servicos/versao.py; coir/servicos/atualizacao.py]
- O botão "Como faço?" abre o manual que vem dentro do programa (funciona sem internet).
  [fonte: coir/ui/ajuda.py]
- Suporte: "Escrever e-mail" só abre o programa de e-mail do usuário; nada sai sem ação dele.
  [fonte: docs/manual/telas/suporte.md]

### 1.9 Contatos oficiais
- E-mail: suporte.coir@gmail.com; site https://coir.com.br; Instagram e YouTube @coirapp (dicas e
  vídeos). [fonte: docs/manual/telas/suporte.md; CHANGELOG.md#3.1.1 Adicionado]
- Pedido de ajuda também pelas issues do GitHub (https://github.com/MarceloPCF/COIR/issues).
  [fonte: docs/manual/se-nao-abrir.md#Ainda não abriu?]
- Site: a seção **Fale com o COIR** recebe dúvidas, sugestões e elogios (sem CPF, conta, notas nem
  valores; e-mail opcional, nunca publicado; depoimento só com autorização expressa).
  [fonte: CHANGELOG.md#3.1.7 Adicionado]
- Site: formulário opcional de aviso de versão nova por e-mail (só avisos de versão; e-mail nunca
  repassado; remoção a pedido, LGPD) e formulário "Suporte e pedido de corretora" (sem nota e sem
  dados pessoais). [fonte: site/index.html#duvidas e seções seguintes]

## 2. Telas (na ordem do menu)

Topo da janela: titular e ano em uso (valem para todas as telas), tema claro/escuro, recolher o menu,
o **sino** de pendências e o **olho**, que troca os valores em R$ das telas por `•••••` (só na tela:
cálculo, relatórios exportados e botões de copiar não mudam; desde a 3.1.6). Em cada tela, o botão **Como faço?** abre a página do manual ao lado.
Menu: Painel | Lançamentos: Importar, Notas, Operações, Simulação | Imposto: Apuração mensal, DARF, Proventos,
Outros custos, Declaração anual, Relatórios | Carteira: Carteira e preço médio, Eventos, Opções,
Futuros, Conciliação com a B3 | Sistema: Cadastros, Configurações, Suporte.
[fonte: docs/manual/README.md#Telas; coir/ui/app.py]

### 2.1 Painel — https://coir.com.br/docs/manual/telas/painel.html
- Resumo do ano escolhido: a **DARF da vez** (próxima a pagar ou a mais antiga em atraso, com multa e
  juros até hoje); **pendências** de todos os anos (DARF em atraso, notas rejeitadas, ativos fora do
  cálculo, propostas de evento para conferir, avisos da apuração) — as mesmas do sino; clicar abre a
  tela já no ano do item; atalhos "Importar notas" e "Exportar relatórios"; totais do ano (resultado
  por categoria, imposto devido, DARFs pagas, prejuízo a compensar em dezembro); gráfico mês a mês
  por categoria (comum, day trade, FII), com o ganho isento à parte e a linha do acumulado (**Ano
  escolhido** ou **Desde o início**). [fonte: docs/manual/telas/painel.md; coir/ui/telas/painel.py]
- Desde a 3.3.0: clicar num mês do gráfico abre a memória de cálculo dele na Apuração mensal.
  [fonte: docs/manual/telas/painel.md]
- Aviso de versão nova aparece aqui se a opção estiver ligada na tela Atualizações (vem
  desligada). [fonte: docs/manual/telas/atualizacoes.md]
- Sino e Painel mostram os avisos da apuração só do titular escolhido; arquivos com nota rejeitada
  contam para todos. [fonte: CHANGELOG.md#3.1.1 Corrigido]

### 2.1a Resultados (desde a 3.3.0) — https://coir.com.br/docs/manual/telas/resultados.html
- Resultado realizado por ativo (ou empresa) e mês, ou por ano desde o início; ganhos e perdas por tipo,
  mercado e dia da semana; futuros por mercadoria. Filtros de corretora, categoria e mercado; clicar num
  valor abre as operações. Só soma o que a apuração calculou e diz se confere com ela; não muda imposto.
  [fonte: docs/manual/telas/resultados.md]
- Aba **Resumo do mês**: compras, vendas, custos por taxa, IRRF, proventos e o que entrou ou saiu em cada
  mês (ou ano); não é o extrato da corretora (termo à parte, vale a data do pregão). Os filtros não valem
  nela. [fonte: docs/manual/telas/resultados.md]
- Aba **Por etiqueta**: quanto cada estratégia rendeu. A etiqueta se põe em Operações, acompanha a posição
  até zerar e não muda imposto nem preço médio. [fonte: docs/manual/telas/resultados.md; docs/manual/telas/operacoes.md]
- Não mostra: posições abertas, cotação de mercado. [fonte: docs/manual/telas/resultados.md]

### 2.2 Importar — https://coir.com.br/docs/manual/telas/importar.html
Abas "Notas de corretagem (PDF)" e "Planilhas da B3 (xlsx)". [fonte: coir/ui/telas/importar.py]
- **Notas (PDF):** escolher os PDFs (ou arrastar) ou "Importar a pasta das notas (N PDFs)". Cada nota
  é conferida antes de gravar; centavos de arredondamento viram a linha "Ajuste de arredondamento";
  a que não fecha não entra e o motivo aparece na lista. Reimportar o mesmo arquivo não duplica. Um
  PDF pode ter várias notas e folhas. [fonte: docs/manual/telas/importar.md]
- **Reprocessar notas já importadas** (caixa de marcar, antes de escolher os PDFs/pasta): relê e fica
  com a releitura; para quando o COIR leu errado ou a corretora corrigiu a nota. Faz backup antes;
  troca a nota que mudou; remove o registro antigo de nota lida com outra conta/número/data; a nota
  que a releitura não confirma continua como está; a versão anterior fica na tela Notas. Conferir a
  apuração do mês citado; meses seguintes podem mudar (PM e prejuízo); se houver DARF paga desse mês
  em diante a lista avisa e a tela DARF mostra a diferença. CLI: `coir importar --reprocessar`.
  [fonte: docs/manual/telas/importar.md; CHANGELOG.md#3.1.1 Adicionado]
- **PDF com senha:** o COIR tenta sozinho o começo do CPF dos titulares cadastrados. Na primeira
  importação ou senha diferente: digitar no campo "Senha dos PDFs (se houver)" antes de escolher os
  arquivos; vale para o lote, fica só na memória até fechar, nunca é gravada. CLI:
  `coir importar --senha 123`. [fonte: docs/manual/telas/importar.md; coir/ui/telas/importar.py]
- **Planilhas da B3 (xlsx):** movimentação, negociação, posição/consolidado mensal da Área do
  Investidor. Movimentação traz proventos e eventos; consolidado serve à conciliação. Botão
  "Importar a pasta da B3 (N planilhas)". [fonte: docs/manual/telas/importar.md; coir/ui/telas/importar_b3.py]
- **Importar a pasta** pede confirmação: mostra o caminho, quantos arquivos são novos e quantos já
  entraram (**Importar**, **Trocar a pasta**, **Cancelar**). [fonte: docs/manual/telas/importar.md#Importar a pasta]
- **Titular novo** (CPF impresso não cadastrado): nada é gravado antes da resposta: criar o titular,
  deixar as notas dele de fora ou cancelar. No primeiro uso, com notas de uma pessoa só, cria sem
  perguntar. [fonte: docs/manual/telas/importar.md#Titular novo]
- **Nota que já está em outra conta** (ou gravada com nome genérico, como "CORRETORA 077"): o COIR
  pergunta; **Não importar as repetidas** já vem marcado. Para trocar a gravada com nome genérico pela
  lida com o nome certo: importar o mesmo PDF com **Reprocessar notas já importadas**.
  [fonte: docs/manual/telas/importar.md#Nota que já está em outra conta]
- **Desfazer esta importação:** volta o banco a como estava antes da última importação; os arquivos
  continuam na pasta. O botão some quando algo mais é gravado ou o COIR é fechado; aí, usar o backup em
  Configurações. [fonte: docs/manual/telas/importar.md#Desfazer esta importação]
- **Corretora ainda sem perfil:** tenta os layouts padrão; se os totais fecharem, entra com aviso para
  conferir; senão é recusada com o motivo e nada é gravado. [fonte: docs/manual/telas/importar.md]
- **Corretora não identificada:** depois de gravar, o botão **Dizer qual é** guarda a corretora para as
  próximas importações; a escolha aparece em Configurações > Corretoras escolhidas (**Esquecer**).
  [fonte: docs/manual/telas/importar.md; docs/manual/telas/configuracoes.md]
- **Notas não lidas:** tabela por corretora e layout; clicar mostra cada campo como lido, não lido ou
  "lido, mas não fecha". **Preparar esqueleto para o suporte** monta um arquivo só com os rótulos das
  linhas com problema (dígitos viram 9, outras palavras viram x), sem dados pessoais; o usuário confere,
  anexa e envia. É o caminho mais curto para nota não lida (desde a 3.1.8).
  [fonte: docs/manual/telas/importar.md#Notas não lidas]
- **Nome de pregão que vale para dois códigos:** a tela pergunta **Qual é o código do ativo?**; com a
  planilha de negociação da B3 importada, o COIR acha sozinho. [fonte: docs/manual/telas/importar.md]
- Depois de importar, desdobramentos, grupamentos e bonificações com custo publicado das ações em
  carteira entram sozinhos, com aviso de quantos. [fonte: docs/manual/telas/importar.md]
- Arquivo com parte das notas recusada mostra "N notas gravadas; outras recusadas".
  [fonte: CHANGELOG.md#3.1.1 Corrigido]

### 2.3 Notas — https://coir.com.br/docs/manual/telas/notas.html
- Lista das notas do ano, com filtros por mês, corretora e número. Ao escolher: resumo impresso ao lado
  do calculado (marca de conciliada), custos, operações lidas e o PDF original (com zoom).
  [fonte: docs/manual/telas/notas.md]
- Desde a 3.3.0: filtro **Ativo**, com o código ou parte dele. [fonte: docs/manual/telas/notas.md]
- Nota alterada por reprocessamento: linha com data e o que mudou; botão **Ver versão anterior**.
  [fonte: docs/manual/telas/notas.md]
- Mostra também a página de PDF protegido por senha. [fonte: CHANGELOG.md#3.1.0 Adicionado]
- **Nova nota manual** (desde a 3.1.5): para nota perdida ou corretora sem nota em PDF; digitada
  inteira, Bovespa ou BM&F, com **Corrigir** e **Remover**. Se o PDF da mesma nota entrar depois, o COIR
  avisa, porque as operações contariam duas vezes. [fonte: CHANGELOG.md#3.1.5 Adicionado; docs/manual/telas/notas.md]

### 2.4 Operações — https://coir.com.br/docs/manual/telas/operacoes.html
- Livro de operações (uma linha por negócio, ticker, mercado, categoria, custos rateados), filtros,
  exportação; clicar abre a nota. [fonte: docs/manual/telas/operacoes.md]

### 2.4a Simulação — https://coir.com.br/docs/manual/telas/simulacao.html
- Ordens hipotéticas de compra ou venda à vista e o efeito no imposto, na DARF, no limite de R$ 20 mil
  e no prejuízo, lado a lado: sem as ordens, cenário A e cenário B. Nada é gravado; não busca cotação e
  não sugere operação. Aceita venda a descoberto (desde a 3.1.6).
  [fonte: docs/manual/telas/simulacao.md; CHANGELOG.md#3.1.4 e #3.1.6]
- Fora: opções, futuros, ETF de renda fixa, fundos de alíquota zero, FIDC. [fonte: docs/manual/telas/simulacao.md#O que fica fora]

### 2.5 Apuração mensal — https://coir.com.br/docs/manual/telas/apuracao.html
- Imposto mês a mês por categoria (comum, day trade, FII): vendas de ações do mês (inclusive day
  trade), ganho isento, resultado, prejuízo anterior, base, imposto, IRRF deduzido e DARF.
  [fonte: docs/manual/telas/apuracao.md]
- Escolher o mês mostra a **memória de cálculo**: cada movimento com a regra aplicada; clicar abre a
  nota. [fonte: docs/manual/telas/apuracao.md]
- Quadro **Limite de isenção**: soma das vendas de ações com as parcelas operações comuns e day
  trade; aviso quando só o day trade leva a soma acima de R$ 20 mil. Vendas de PME em linhas próprias.
  [fonte: docs/manual/telas/apuracao.md]
- **Recompras de venda a descoberto**: o resultado sai na recompra, mas o limite que decide a isenção é o
  do mês da venda; com vendas em meses diferentes, o resultado se reparte e pode sair **isento em
  parte**. **critério do COIR — encaminhar ao mantenedor** se contestado.
  [fonte: docs/manual/telas/apuracao.md#Recompras de venda a descoberto; CHANGELOG.md#3.1.6 Corrigido]
- **Resultado por ativo**: o mês por dia e ativo (custo médio, preço final, lucratividade, resultado);
  clicar filtra os movimentos. [fonte: docs/manual/telas/apuracao.md]
- Ativo fora do cálculo: diz qual, desde quando e por quê. [fonte: CHANGELOG.md#3.1.0 Adicionado]

### 2.6 DARF — https://coir.com.br/docs/manual/telas/darf.html
- DARFs do ano (6015 da renda variável; 0190 do carnê-leão do dividendo de BDR, desde a 3.1.7, com
  pagamento separado): vencimento (último dia útil do mês seguinte), principal, multa, total e
  situação: a pagar, em atraso, paga, acumulada abaixo de R$ 10, em apuração. DARF de mês com ativo
  fora do cálculo sai como **provisória**. [fonte: docs/manual/telas/darf.md; CHANGELOG.md#3.1.0 Adicionado]
- Ao escolher uma: campos como no DARF (período, código, vencimento, principal, multa, juros, total),
  com a explicação de multa e juros (Lei 9.430/1996 art. 61, contagem como o Sicalc da Receita).
  [fonte: docs/manual/telas/darf.md]
- **Registrar o pagamento**: data, "Valor pago (R$)", "Observação" e, se quiser, o comprovante (PDF);
  botão "Salvar o pagamento"; "Desfazer o registro" para desfazer. O pagamento não muda a apuração;
  pago a menor ou a maior: a tela mostra a diferença (complementar ou restituição), sem imputação
  automática. Pagamento em dia não útil vale no próximo dia útil (a tela avisa).
  [fonte: docs/manual/telas/darf.md; coir/ui/telas/darf.py; docs/regras-fiscais.md#DARF paga em atraso]

### 2.7 Proventos — https://coir.com.br/docs/manual/telas/proventos.html
- Dividendos, JCP, rendimentos de FII, reembolsos de BTC e atualizações pela Selic, lidos da
  movimentação da B3 (Importar > Planilhas da B3), separados como no IRPF (isentos código 09;
  tributação exclusiva código 10). [fonte: docs/manual/telas/proventos.md]
- Desde a 3.3.0: aba **Por ativo**, com quem mais pagou, ano a ano, e a parte de cada um no total;
  clicar num ativo mostra os pagamentos. [fonte: docs/manual/telas/proventos.md]
- JCP creditado num ano e pago no seguinte entra no ano do crédito (data com da B3 ou data informada
  no campo "Creditado em"). Reembolso de BTC sem origem identificada pode ser marcado como dividendo
  ou JCP. [fonte: docs/manual/telas/proventos.md; coir/ui/telas/proventos.py]
- **Fundos sem isenção dos rendimentos:** marcar o fundo, o período e o motivo quando a pessoa não
  cumpre os requisitos; o rendimento vai para a tributação exclusiva (código 06). Com imposto retido na
  movimentação da B3, o COIR faz sozinho. [fonte: docs/manual/telas/proventos.md]
- **Dividendos de BDR · carnê-leão** (desde a 3.1.7): digitar o bruto e o imposto retido em US$ do
  informe do banco depositário; o COIR calcula o mês e a DARF 0190. Sem o informe, o mês fica sem
  cálculo e aparece nas pendências. Com outras deduções, usar o Carnê-Leão Web da Receita.
  [fonte: docs/manual/telas/proventos.md#Dividendo de BDR (carnê-leão)]
- Sem a movimentação da B3 importada, a tela não tem proventos. [fonte: docs/manual/telas/proventos.md]

### 2.8 Outros custos — https://coir.com.br/docs/manual/telas/outros-custos.html
- Custos dedutíveis fora das notas. Grade por mês com colunas Comum, Day trade e Descrição: digitar o
  total do mês na categoria; zero apaga; apuração e DARF são refeitas. [fonte: coir/ui/telas/outros_custos.py]
- Caso comum: quem tomou ações emprestadas (BTC) e vendeu lança a corretagem e as tarifas da B3 do
  empréstimo no mês da recompra (sem recompra: mês da liquidação do empréstimo).
  [fonte: docs/manual/telas/outros-custos.md]
- **Não lançar** a remuneração/taxa de aluguel paga ao doador (não dedutível para PF; SC Cosit
  42/2020); nem os custos da venda e da recompra (já estão nas notas). O doador não lança nada (IRRF
  definitivo). A tela avisa se a descrição fala em aluguel. [fonte: docs/manual/telas/outros-custos.md; CHANGELOG.md#3.1.1 Corrigido]
- Em mês de ganho isento, o custo reduz primeiro o ganho isento. [fonte: docs/manual/telas/outros-custos.md]
- Desde 2026 (Lei 15.265/2025) a dedução segue pela regra geral (IN 1.585 art. 56 §3º); tratar
  tarifas da B3 como emolumento é interpretação — **critério do COIR — encaminhar ao mantenedor**.
  [fonte: docs/manual/telas/outros-custos.md; docs/regras-fiscais.md#Outros custos dedutíveis]

### 2.9 Declaração anual — https://coir.com.br/docs/manual/telas/declaracao.html
- Fichas de renda variável na ordem do programa da Receita: **Bens e Direitos** (um item por ativo,
  código, CNPJ, situação em 31/12 dos dois anos, discriminação pronta), Dívidas e ônus reais (posição
  vendida), Rendimentos isentos, Tributação exclusiva, Renda variável (mês a mês, comuns/day trade e
  FII), Rendimentos de PF/Exterior (dividendo de BDR) e Imposto pago. [fonte: docs/manual/telas/declaracao.md]
- Botão de copiar em cada valor; marcar **lançado** para acompanhar. **Conferir com a DIRPF** lê o PDF
  da declaração entregue e aponta as diferenças. [fonte: docs/manual/telas/declaracao.md]
- Anos anteriores: fichas desde o exercício 2018 (ano-calendário 2017), com os códigos do programa de
  cada ano (desde a 3.1.7); ativo sem código próprio naquele ano sai em aviso, para declarar à mão.
  [fonte: docs/manual/telas/declaracao.md#Anos anteriores]
- Há aviso de obrigatoriedade de
  declarar pelos dados de bolsa; IR mínimo (desde 2026) só como total informativo, o COIR não o
  calcula. [fonte: docs/regras-fiscais.md#Perguntas 6 a 20 itens 15 e 20]

### 2.10 Relatórios — https://coir.com.br/docs/manual/telas/relatorios.html
- Relatórios do ano: resumo fiscal, DARFs, renda variável, IRRF, operações finalizadas, prejuízos,
  conferência do preço médio, carteira, bens e direitos, livro de notas; na tela e em Excel, CSV e PDF
  em `COIR_DADOS\relatorios\<ano>`. **Exportar todos** grava todos (botão "Exportar"; "Abrir a pasta").
  [fonte: docs/manual/telas/relatorios.md; coir/ui/telas/relatorios.py]
- Operações finalizadas: vista **Por ativo, mês a mês** (linha por dia e ativo, por corretora e
  categoria) ou **Operação a operação**; a vista por ativo também vai nos arquivos.
  [fonte: docs/manual/telas/relatorios.md]
- CSV com `;` e vírgula decimal; nome e CPF no cabeçalho, nunca no nome do arquivo.
  [fonte: docs/regras-fiscais.md#Relatórios (F5)]
- Erro ao exportar com a planilha aberta no Excel: fechar o arquivo. Campo de pasta vazio volta à
  pasta padrão; caminho incompleto é recusado. [fonte: CHANGELOG.md#3.1.1 Corrigido]

### 2.11 Carteira e preço médio — https://coir.com.br/docs/manual/telas/carteira.html
- Posição numa data: quantidade, PM e custo. Visão **Titular (fiscal)** vale para o IR (um custo médio
  por ativo somando corretoras e contas; IN RFB 1.585/2015 art. 58); visões por corretora e conta
  servem para conferir a custódia (quantidades fecham; o custo pode diferir).
  [fonte: docs/manual/telas/carteira.md; docs/regras-fiscais.md#Decisões da F4 "PM e carteira"]
- Escolher um ativo mostra a **trilha do preço médio** (compras, vendas, eventos). "Exportar esta
  posição" grava a planilha. [fonte: docs/manual/telas/carteira.md; coir/ui/telas/carteira.py]
- **Distribuição pelo custo:** rosca por ativo, tipo, setor (cadastro da CVM) ou corretora, pelo custo de
  aquisição; não usa cotação de mercado (desde a 3.1.6). [fonte: docs/manual/telas/carteira.md]
- Venda a termo não liquidada: linha própria com a data da entrega; as ações continuam na carteira até
  lá. [fonte: docs/manual/telas/carteira.md]
- Compra a termo não liquidada: linha própria abaixo do ativo, com a data da liquidação; não entra
  na posição, no PM nem no total até liquidar ("Abrir a nota da compra"). [fonte: docs/manual/telas/carteira.md]
- Desde a 3.3.0, aba **Valor de mercado**: quanto a carteira valia na data de um relatório consolidado da B3
  importado, pelo preço impresso nele; o COIR não baixa cotação. Relatório importado antes da 3.3.0: importar
  o mesmo arquivo de novo completa os preços. Aba **FIIs**: peso e rendimento de cada fundo em 12 meses.
  [fonte: docs/manual/telas/carteira.md]

### 2.12 Eventos — https://coir.com.br/docs/manual/telas/eventos.html
O que muda a posição sem nota. Cada evento é conferido com as operações antes de gravar; se não fechar,
não entra e a tela diz por quê. Abas: A conferir, Lançados, Subscrições, Transferências, Conversões,
Ofertas (IPO). [fonte: docs/manual/telas/eventos.md]
- **Automáticos:** desdobramentos, grupamentos e bonificações com custo publicado na CVM entram
  sozinhos para ações em carteira na data (ao importar e ao abrir a tela), com **Desfazer**; o que o
  usuário apagar não volta. Eventos depois da última nota ficam de fora até importar as notas
  seguintes. [fonte: docs/manual/telas/eventos.md#A conferir]
- **A conferir — avisos:** "Movimentação da B3 ausente ou incompleta" (importar a movimentação);
  "Bonificação sem custo atribuído" (**Corrigir** abre o evento em Lançados); "Ativo que parou de
  negociar" (sem negócio há mais de 90 dias; **Ignorar** tira o aviso daqui e do sino).
  [fonte: docs/manual/telas/eventos.md#A conferir]
- **"Quantidade mudou":** o COIR tinha lançado o evento e o usuário importou depois notas de antes
  dele; **Gravar** corrige o evento existente. **Venda a descoberto:** desdobramento, grupamento e
  bonificação aparecem para conferir, nunca entram sozinhos; cisão, subscrição, outra classe e
  restituição de capital só avisam. [fonte: docs/manual/telas/eventos.md#A conferir]
- Propostas incluem restituição de capital em dinheiro (como redução de capital, só com o valor) e
  direito não exercido. Caixa "mostrar lançadas, ignoradas e posteriores". [fonte: docs/manual/telas/eventos.md#A conferir]
- **Uma a uma:** clicar na proposta, conferir, **Gravar** ou **Ignorar proposta**. A movimentação da
  B3 traz a data do crédito; trocar pela data ex (primeiro pregão sem o direito).
  [fonte: docs/manual/telas/eventos.md#A conferir]
- **Lançar as seguras:** só aparece se algum lançamento automático não entrou, com o motivo. Ficam
  fora das seguras: bonificação sem custo publicado, subscrição, cisão, incorporação, ajustes de série
  de opção, evento que entrega outra classe, grupamento muito forte. [fonte: docs/manual/telas/eventos.md#A conferir]
- **Lançados:** todos os eventos do titular; clicar para corrigir ou excluir. Aqui entram
  desdobramento, grupamento, bonificação, redução de capital, leilão de fração, direito não exercido e
  dividendo pago em bens. [fonte: docs/manual/telas/eventos.md#Lançados]
- **Subscrições:** três lançamentos, propostos pela movimentação da B3: direito recebido, exercício
  (informar o valor pago) e recibo que virou ação (na aba Conversões). A subscrição simples (ações e
  valor pago) continua para quem não tem o direito nem o recibo na movimentação.
  [fonte: docs/manual/telas/eventos.md#Subscrições]
- **Transferências** (de uma corretora para outra): data, origem, destino, ativo; quantidade vazia
  move toda a posição; não muda PM nem gera imposto. [fonte: docs/manual/telas/eventos.md#Transferências]
- **Conversões** (classe, incorporação, fusão, cisão, ajuste de série de opção): ativo e quantidade que
  saem e que entram; na cisão, o percentual do custo do aviso aos acionistas.
  [fonte: docs/manual/telas/eventos.md#Conversões]
- **Ofertas (IPO/follow-on):** data da liquidação, conta, ativo, ações e valor pago; entra no PM. Venda
  antes da liquidação: a compra entra no dia da venda e o ganho fica no mês da venda. PME da lista da
  B3 tem a isenção considerada. [fonte: docs/manual/telas/eventos.md#Ofertas (IPO)]

### 2.13 Opções — https://coir.com.br/docs/manual/telas/opcoes.html
- Ciclo de cada série (abertas, pó, exercidas, encerradas). Exercício: prêmio vai para o custo ou a
  venda do ativo-objeto; não exercida dá resultado no vencimento. Série > trilha; clicar abre a nota.
  [fonte: docs/manual/telas/opcoes.md]

### 2.14 Futuros — https://coir.com.br/docs/manual/telas/futuros.html
- Resultado (índice, dólar, commodities, inclusive em US$) por dia e contrato, posições abertas e
  ajustes dia a dia; clicar abre a nota. [fonte: docs/manual/telas/futuros.md]

### 2.15 Conciliação com a B3 — https://coir.com.br/docs/manual/telas/conciliacao.html
- Custódia do COIR x posição da B3 (planilhas de posição ou consolidado mensal) numa data, ativo a
  ativo: só na B3, só no COIR, quantidade diferente. [fonte: docs/manual/telas/conciliacao.md]

### 2.16 Cadastros — https://coir.com.br/docs/manual/telas/cadastros.html
- Abas: **Titulares**, **Contas e corretoras**, **Ativos e tickers** (nomes de pregão, trocas de
  ticker), **Parâmetros fiscais** (cada um com a fonte legal; os que admitem escolha podem ser
  mudados) e **Saldos iniciais** (custódia em 31/12 e prejuízos a compensar por categoria; botões
  "Gravar a custódia" e "Salvar"). [fonte: docs/manual/telas/cadastros.md; coir/ui/telas/cadastros.py]
- Desde a 3.3.0: a custódia aceita opções, futuros e posição vendida, e a aba **Termo** recebe a data em que
  um termo foi liquidado antes do vencimento, para quem não tem a movimentação da B3.
  [fonte: docs/manual/telas/cadastros.md]
- Saldo inicial aceita também imposto acumulado abaixo do mínimo da DARF em 31/12.
  [fonte: docs/regras-fiscais.md#Perguntas 6 a 20 item 18]
- Custódia inicial com código antigo segue a tabela de trocas desde a 3.1.1; quem lançou antes (ex.:
  CNTO3 x SBFG3) deve apagar a linha e lançar de novo. [fonte: CHANGELOG.md#3.1.1 Corrigido]

### 2.17 Configurações — https://coir.com.br/docs/manual/telas/configuracoes.html
- Pasta de dados ("Trocar a pasta"), aparência (tema do Windows, claro, escuro), **backups** ("Fazer
  backup agora", "Restaurar") e **registro de atividades**
  (importações, backups, migrações, erros; filtro "Só avisos e erros", "Ler de novo", "Abrir a pasta").
  [fonte: docs/manual/telas/configuracoes.md; coir/ui/telas/configuracoes.py]
- A versão do programa e as tabelas ficam na tela **Atualizações** (menu Sistema, desde a 3.2.0). Até a
  3.2.1: "Verificar agora" (programa), "Atualizar tabelas" e depois "Aplicar" (CVM e Banco Central) e
  "Coletar agora" (B3). Desde a 3.2.2, **Atualizar tudo** faz as três coisas num clique. "Voltar à
  anterior" desfaz a troca das tabelas. Desde a 3.2.2, o topo mostra o andamento da consulta à B3
  ao abrir e do download das tabelas; dá para usar o programa enquanto isso. Tabelas novas refazem a carteira e a apuração.
  [fonte: docs/manual/telas/atualizacoes.md; coir/ui/telas/atualizacoes.py]
- **Variável COIR_DADOS** (só quem a criou no Windows): vale mais que a pasta escolhida no programa. Se
  o COIR abrir em outra pasta, uma faixa no topo oferece **Usar a pasta escolhida** ou **Continuar na
  pasta em uso**; para resolver, corrigir ou apagar a variável no Windows.
  [fonte: docs/manual/telas/configuracoes.md#A variável COIR_DADOS]
- **Licença e código-fonte**: AGPL-3.0-or-later, sem garantia, links do código-fonte da versão
  instalada e da licença. [fonte: docs/manual/telas/configuracoes.md]

### 2.18 Suporte — https://coir.com.br/docs/manual/telas/suporte.html
- Para erro numa tela, resultado estranho ou nota não lida/lida errado. Nada sai do computador sem
  ação do usuário. [fonte: docs/manual/telas/suporte.md]
- **Enviar o registro ao suporte:** "Preparar o registro" grava, numa pasta nova em `suporte`, os
  últimos 30 dias: um `.jsonl` (texto, para conferir) e o `.zip`. "Escrever e-mail" abre mensagem para
  suporte.coir@gmail.com; anexar o `.zip`, contar o que houve, enviar. [fonte: docs/manual/telas/suporte.md#Enviar o registro]
- O registro não tem CPF, nome, conta, endereço, telefone, e-mail, nomes de arquivos/pastas, textos
  das notas nem valores exatos; arquivo/nota/conta/titular viram código irreversível
  (`arq_3fa9c17d20`); valores só como ordem de grandeza (`+1e3` = entre 1 mil e 10 mil); exceção: a
  diferença de nota que não fecha, exata até 100. Mostra códigos de ativos e datas. Linha que não
  passa na conferência fica de fora. [fonte: docs/manual/telas/suporte.md#Enviar o registro]
- **Dados para ocultar:** escolher o titular; nome, CPF e contas vêm do cadastro; completar com
  endereço, bairro, cidade, CEP, telefones, e-mail, assessor, banco/agência/conta corrente e outros
  termos, um por linha (incluir endereços/telefones antigos). Ficam só em `_privado`. Palavra solta
  do endereço só é trocada em linhas que já têm outro dado pessoal. [fonte: docs/manual/telas/suporte.md#Dados para ocultar]
- **Enviar notas para suporte:** escolher os PDFs; para cada nota grava `nota-01.txt` (texto com dados
  trocados por fictícios do mesmo tamanho) e `nota-01-pagina-1.png` (imagem com tarja preta). PDFs não
  são guardados. Nota só fica pronta se: o COIR lê na cópia o mesmo que no original; nenhum dado
  pessoal sobra; em corretora desconhecida, o CPF impresso tem dados para ocultar cadastrados e o nome
  informado aparece na nota. **Ver** abre as imagens; **Abrir a pasta**; contorno laranja = dado seu
  à mostra (conferir). Marcar "Conferi as imagens: nenhum dado pessoal ficou à mostra", **Gravar o
  .zip**, **Escrever e-mail**, anexar e enviar. As operações (ativos, datas, quantidades, valores)
  continuam visíveis. CLI: `coir notas anonimizar <PDFs ou pastas> [--imagens]`.
  [fonte: docs/manual/telas/suporte.md#Enviar notas para suporte; coir/ui/telas/suporte.py]
- Aceita PDF com senha. [fonte: CHANGELOG.md#3.1.0 Adicionado]

### 2.19 Linha de comando (`coir-cli.exe` no pacote)
`coir titular adicionar <CPF> --nome "Nome"`; `coir importar` (opções `--senha`, `--reprocessar`,
`--titular-novo criar|recusar`, `--nota-repetida importar|recusar`, `--corretora 308=XP`; em script, sem as
duas do meio, essas notas ficam de fora e o comando sai com código 1);
`coir apurar AAAA-MM`; `coir carteira AAAA-MM-DD`; `coir exportar --ano AAAA`; `coir ui` (abre a
janela; mostra erros na janela preta). [fonte: README.md#Linha de comando; docs/manual/se-nao-abrir.md; CHANGELOG.md#3.1.1]

## 3. Mercados, corretoras e o que fica fora

### 3.1 Suportado
- Ações, ETF, BDR e units (comum e day trade); FII e Fiagro (ganho e rendimentos); opções (compra,
  lançamento, exercício, pó); termo (compra e, desde a 3.1.2, venda); futuros (minicontratos, índice, dólar, commodities,
  inclusive em US$; S&P 500 (WSP, ISP) e criptoativos (BIT, BTC, ETR, SOL) desde a 3.3.0); proventos; eventos corporativos. [fonte: site/index.html#O que o COIR controla; README.md#O que o COIR faz]
- Direito, recibo e bônus de subscrição (desde 3.1.1); FI-Infra e FIP-IE (alíquota zero, fora da
  apuração mensal); ETF de renda fixa (posição registrada, fora da apuração e do DARF; o COIR não
  calcula esse imposto). [fonte: CHANGELOG.md#3.1.1 Corrigido; docs/regras-fiscais.md#Decisões da F2]
- Cotas de FIP (15%, sem isenção, fora da soma do limite) desde a 3.1.2. FIDC fica fora do cálculo: não
  há norma expressa para a venda em bolsa por pessoa física. [fonte: docs/manual/telas/apuracao.md#Cotas de FIP e de FIDC]
- Oferta pública (IPO/follow-on) lançada na tela Eventos. [fonte: docs/manual/telas/eventos.md#Ofertas]

### 3.2 Fora do escopo da versão 3
- IR de ativos no exterior; opção flexível (o leitor reconhece a nota e avisa, não calcula); BTC como
  operação (só custos em Outros custos e reembolso de proventos); renda fixa e Tesouro Direto;
  alocação/rentabilidade/risco. [fonte: docs/roteiro-pos-3.0.md#Fora do escopo]
- Rendimento de ETF de ações de antes de 2024: só listado, com aviso (o de ETF de renda fixa, e o de ETF
  de ações desde 2024, vai para a tributação exclusiva, código 06). [fonte: docs/manual/telas/proventos.md#Rendimentos de ETF]
- Futuros: entrega física, exercício, opção sobre futuro e contrato sem cadastro falham alto.
  [fonte: docs/regras-fiscais.md#Futuros de commodities]
- OPA ou venda à companhia fora do pregão: não entra (só nota de corretagem); é ganho de capital
  (GCAP), fica com o usuário. [fonte: docs/regras-fiscais.md#Perguntas 6 a 20 item 10]
- Nota escaneada/fotografada: o COIR não faz OCR; usar o PDF baixado do site da corretora.
  [fonte: CHANGELOG.md#3.1.0 Corrigido]

### 3.3 Corretoras e layouts
- Notas SINACOR (Bovespa e BM&F) de Ágora, BTG/Necton, Clear, Rico e XP, conferidas ao centavo.
  Desde a 3.1.8, também BB Investimentos e Inter DTVM (Bovespa), validadas com uma nota de 2020 cada;
  opções, termo e day trade dessas duas ainda precisam de nota para conferência.
  [fonte: CHANGELOG.md#3.1.8 Adicionado]
  Site: "Testado com XP, Clear, Rico, BTG, Necton e Ágora", inclusive PDFs com senha.
  [fonte: README.md#O que o COIR faz; site/index.html (seção de abertura)]
- Corretora identificada pelo nome/CNPJ ou pelo código da B3 antes da conta (3 = XP, 85 = BTG, 308 =
  Clear, 386 = Rico); sem correspondência, a mensagem diz o código lido e o que foi tentado.
  [fonte: CHANGELOG.md#3.1.0 Corrigido]
- Clear "CLEAR CTVM S/A" (2026) reconhecida desde 3.1.0; Clear 2018-2020 ("B3 RV LISTADO", resumo em
  blocos) lida desde 3.1.1. [fonte: CHANGELOG.md#3.1.0 e #3.1.1 Corrigido]
- Rótulos em outras grafias ("Data do pregão", "Dt pregão", "Nº da nota", "Tx. liquidação"...) aceitos
  desde 3.1.1. [fonte: CHANGELOG.md#3.1.1 Adicionado]
- Marcas da coluna Obs. em qualquer ordem (`D@`, `D#@`, `@D`). [fonte: CHANGELOG.md#3.1.1 Corrigido]
- Desde a 3.3.0, quando a ordem do texto no PDF não deixa ler, o COIR remonta a página pela posição dos campos
  (corretora sem cadastro ou layout novo); a nota entra com aviso para conferir. [fonte: CHANGELOG.md#3.3.0 Adicionado]
- **Corretora nova:** o COIR tenta os layouts padrão (entra com aviso se os totais fecharem; senão é
  recusada). Se não ler ou ler errado: tela **Suporte > Enviar notas para suporte** (nota anonimizada),
  ou o esqueleto, no detalhe das notas não lidas da tela Importar (3.1.8), ou, para só avisar, o formulário do site (corretora, segmento e ano, mensagem da importação; sem
  nota e sem dados pessoais). [fonte: docs/manual/telas/importar.md; docs/manual/telas/suporte.md; site/index.html#duvidas]

## 4. Regras fiscais que o COIR aplica (regra geral + fonte)

Fonte principal: docs/regras-fiscais.md (tabela R1–R21 e seções). Não dar opinião; itens marcados
**critério do COIR — encaminhar ao mantenedor** são escolhas do programa ou pontos sem norma expressa.

### 4.1 Categorias e alíquotas
- Operações comuns (ações, units, ETF, BDR, opções, futuros, termo): 15% sobre o ganho líquido do
  mês. [fonte: docs/regras-fiscais.md#R1 — IN RFB 1.585/2015]
- Day trade: 20%; prejuízo só compensa ganho de day trade. [fonte: docs/regras-fiscais.md#R2 — IN RFB 1.585/2015]
- FII/Fiagro: 20%, sem isenção de R$ 20 mil, prejuízo só com ganho de FII; day trade de FII fica em
  FII. [fonte: docs/regras-fiscais.md#R3 e Decisões da F4 — IN RFB 1.585/2015]
- Direito/recibo/bônus de subscrição: 15% (20% em day trade), sem isenção, fora da soma do limite.
  [fonte: docs/regras-fiscais.md#R19 — SC Cosit 145 e 166/2021] Custo zero do direito recebido:
  **critério do COIR — encaminhar ao mantenedor**.
- FI-Infra e FIP-IE: alíquota zero para PF; fora da apuração mensal, do limite e do DARF; ganho em
  Tributação exclusiva código 06; cotas em Bens 07.10 / 07.07. [fonte: docs/regras-fiscais.md#R20 — Lei 12.431/2011 art. 3º; Lei 11.478/2007 art. 2º]
- Dividendo de BDR: rendimento do exterior, não isento; carnê-leão mensal (DARF 0190) e declaração anual.
  Há quem defenda 15% na declaração anual desde 2024: **critério do COIR — encaminhar ao mantenedor**.
  [fonte: docs/manual/telas/proventos.md#Dividendo de BDR (carnê-leão)]
- Sem compensação entre comum e day trade. [fonte: docs/regras-fiscais.md#Decisões da F4 — Lei 9.959/2000 art. 8º §§6º e 7º]

### 4.2 Isenção de R$ 20 mil
- Ganho isento quando a soma das vendas de **ações** no mercado à vista no mês, em todas as corretoras
  e contas do CPF, é até R$ 20.000; a isenção alcança só o ganho das vendas comuns à vista.
  [fonte: docs/regras-fiscais.md#R4 — Lei 11.033/2004 art. 3º I; IN RFB 1.585/2015 art. 59 I e §2º]
- Ficam fora da soma: units, ETF, BDR, FII, direitos e o lote isento de PME. [fonte: docs/regras-fiscais.md#R4, R4a — IN 1.585 art. 67 §3º]
- Venda por exercício de opção e na liquidação de termo: entram na soma, mas o ganho nunca é isento.
  [fonte: docs/regras-fiscais.md#Decisões da F4 — IN 1.585 art. 59 §2º IV]
- Venda em day trade entra na soma (desde 3.1.1; ganho do day trade nunca isento). **critério do COIR
  — encaminhar ao mantenedor** (leitura literal; nenhuma norma diz expressamente; parâmetro
  `day_trade_na_soma_limite`). [fonte: docs/regras-fiscais.md#R4 e Revisão item 5; CHANGELOG.md#3.1.1 Alterado]
- Units fora da isenção: **critério do COIR — encaminhar ao mantenedor** (parâmetro
  `units_na_isencao = false`; coincide com SC Cosit 145/2021). [fonte: docs/regras-fiscais.md#R4a e Decisões de 15/10]
- Leilão de fração entra no limite do mês do crédito: **critério do COIR — encaminhar ao mantenedor**.
  [fonte: docs/regras-fiscais.md#R8; data/parametros_fiscais.csv leilao_fracao_isentavel]
- Ativo sem tipo: a venda conta como ação no limite (lado seguro), com aviso: **critério do COIR —
  encaminhar ao mantenedor**. [fonte: docs/regras-fiscais.md#Ativo isolado; CHANGELOG.md#3.1.1 Corrigido]

### 4.3 PME (Lei 13.043/2014 art. 16)
- Ganho isento, fora do limite, perdas não compensam; tabela em `data/isencao_pme.csv` (PRIO3, AGRO3,
  SQIA3, CRDE3, FRTA3, GSHP3, NUTR3, PRNR3), vendas até 31/12/2023. [fonte: docs/regras-fiscais.md#Ativo isolado "Isenção de PME" — IN arts. 59 III e 66 a 69-A]
- Lote isento e tributado controlados em separado (IN 1.585 art. 69-A §4º); em 01/01/2024 o lote
  isento sobe à média dos 30 pregões se maior (Lei 13.043 art. 17 §6º). [fonte: CHANGELOG.md#3.1.1 Corrigido]
- Ordem de venda entre os lotes (padrão `proporcional`) e soma das vendas de PME no mês: **critério do
  COIR — encaminhar ao mantenedor**. [fonte: docs/regras-fiscais.md#Perguntas 6 a 20 item 11; data/parametros_fiscais.csv]

### 4.4 Compensação de prejuízo
- Por categoria (comum; day trade; FII), transportado para os meses seguintes.
  [fonte: docs/regras-fiscais.md#R1-R3]
- Prejuízo de mês isento continua compensável. [fonte: docs/regras-fiscais.md#R5 — Lei 8.981/1995 art. 72 §4º; Manual MIR 2026]
- Prejuízo compensável é o comprovado pelas notas; o herdado em janeiro é o recalculado pelo COIR,
  com aviso da diferença para o declarado: **critério do COIR — encaminhar ao mantenedor** (casos de
  retificação/decadência). [fonte: docs/regras-fiscais.md#Declaração anual "Prejuízo herdado"]
- Histórico sem notas antigas: informar prejuízo em Cadastros > Saldos iniciais.
  [fonte: docs/manual/primeiro-uso.md#6]

### 4.5 Day trade
- Compra e venda do mesmo ativo no mesmo dia na mesma corretora; vale a marcação "D" da corretora
  quando cobre o day trade do dia; sem marcação suficiente, a ordem impressa nas notas. Excedente vira
  comum (ex.: 500 D x 200 D = 200 de day trade e 300 comuns). Exercício de opção não é day trade.
  [fonte: docs/regras-fiscais.md#Decisões da F4 "Day trade" — IN 1.585 art. 65 §§1º a 3º e §13]
- XP, Clear e Rico são corretoras diferentes para o day trade. Vale também
  antes de 28/07/2010 (corrigido na 3.1.2). [fonte: CHANGELOG.md#3.1.2 Alterado; docs/regras-fiscais.md — IN SRF 25/2001 art. 31 §6º]
- Critério da marcação D (`day_trade_criterio`): **critério do COIR — encaminhar ao mantenedor** em
  caso de contestação. [fonte: docs/regras-fiscais.md#Decisões da F4]

### 4.6 IRRF ("dedo-duro")
- 0,005% sobre vendas comuns (dispensado se até R$ 1; não incide no exercício nem em PME) e 1% sobre
  o ganho de day trade. Só conta o IRRF impresso na nota; o dispensado não vira crédito.
  [fonte: docs/regras-fiscais.md#R6 — Lei 9.959/2000 art. 8º; IN 1.585 arts. 63 e 65]
- Abate o imposto do mês (o de day trade primeiro); o saldo passa aos meses seguintes do mesmo ano,
  não para janeiro; em dezembro o de 0,005% vai para a declaração anual e o de day trade só por
  restituição. [fonte: docs/regras-fiscais.md#R6 e Decisões da F4 "IRRF" — IN 1.585 art. 63 §8º III, art. 65 §§9º e 12; P&R IRPF 2026 perguntas 714 e 715]
- O IRRF de day trade abater o imposto total do mês (página "Retenções" da RFB restringe ao day
  trade; divergência registrada): **critério do COIR — encaminhar ao mantenedor**. [fonte: docs/regras-fiscais.md#R6]
- O 1% de day trade não abate o imposto de FII e Fiagro (desde a 3.1.2); o que sobrar segue para os
  meses seguintes. [fonte: CHANGELOG.md#3.1.2 Alterado]
- DARF usa saldo único de IRRF; a separação por ficha (comuns/day trade e FII) só na declaração.
  [fonte: docs/regras-fiscais.md#Decisões da F4 "IRRF por ficha"]

### 4.7 Custos e preço médio
- Custo de aquisição inclui corretagem, emolumentos e taxas; na venda os custos reduzem a alienação;
  rateio proporcional ao valor da operação na nota. A tarifa de transferência de ativos (TTA) é
  repartida só entre as operações comuns desde 08/2025. Taxa de custódia fora do custo.
  [fonte: docs/regras-fiscais.md#R7 — SC Cosit 227/2018; IN 1.585 art. 56 §§3º e 4º; P&R IRPF 2026 pergunta 708]
- PM fiscal único por titular e ativo, somando todas as corretoras e contas. [fonte: docs/regras-fiscais.md#Decisões da F4 "PM e carteira" — IN 1.585 art. 58]
- Centavos do rateio: maiores restos, somando exatamente a nota (a IN não fixa arredondamento):
  diferenças de centavos para outro controle são esperadas. [fonte: docs/regras-fiscais.md#Comparação com uma planilha externa]
- Futuros: custos rateados pelo volume (rateio por contrato fica para depois).
  [fonte: docs/regras-fiscais.md#Pendências do motor]

### 4.8 Opções, termo, futuros
- Exercício: prêmio integra o custo (titular de call) ou o valor de venda (lançador de call), casos
  simétricos para put; ativo-objeto pelas 4 letras + classe (ON→3, PN→4, PNA→5, PNB→6, UNT→11).
  [fonte: docs/regras-fiscais.md#R9 — IN RFB 1.585/2015]
- Opção que vira pó: prêmio pago = perda, recebido = ganho, no vencimento. [fonte: docs/regras-fiscais.md#R10 — IN RFB 1.585/2015]
- Opções lançadas: resultado no mês do encerramento/vencimento. [fonte: docs/regras-fiscais.md#Decisões da validação do gabarito]
- Vencimento: 3ª segunda-feira até abr/2021; 3ª sexta-feira desde mai/2021; semanais na n-ésima
  sexta. [fonte: docs/regras-fiscais.md#Decisões da F4 "Opções"]
- Termo: entra na carteira na liquidação (pregão + prazo em dias corridos, ou antes, se a
  movimentação da B3 mostrar a "Liquidação Termo"), pelo preço a termo + custos; ganho da venda na liquidação nunca isento. [fonte: docs/regras-fiscais.md#R18 e Decisões da F4 "Termo" — IN 1.585 arts. 59 §2º IV e 62]
  Venda no dia da liquidação consumindo primeiro o lote do termo: **critério do COIR — encaminhar ao
  mantenedor**. [fonte: docs/regras-fiscais.md#Declaração anual "Termo com ações antigas"]
- Futuros: resultado no encerramento ou liquidação = soma dos ajustes desde a abertura − custos;
  encerramento parcial pelo PM; ajustes em R$ da nota (contratos em US$ já vêm em R$).
  [fonte: docs/regras-fiscais.md#R11 e Futuros de commodities — Lei 11.051/2004 art. 32; IN 1.585 art. 61]

### 4.9 Eventos corporativos
- Bonificação soma quantidade com custo atribuído; desdobramento/grupamento só quantidade; redução de
  capital com restituição reduz o custo; incorporação/fusão/cisão/conversão: custo das entregues vai
  para as recebidas, sem resultado; data do evento = data ex.
  [fonte: docs/regras-fiscais.md#R8 — IN RFB 1.585/2015 art. 58; Lei 6.404 arts. 227-229 e 252]
- Restituição de capital maior que o custo (ação e unit): custo vai a zero; o excedente seria ganho de
  capital no GCAP: **critério do COIR — encaminhar ao mantenedor**. [fonte: CHANGELOG.md#3.1.5 Alterado]
- Direito comprado que vence sem exercício nem venda: perda em operações comuns na data do fim do
  prazo; recebido sem custo não dá resultado. **critério do COIR — encaminhar ao mantenedor** (sem
  norma específica). [fonte: docs/regras-fiscais.md#R21]
- Oferta pública: custo = valor pago, sem resultado; data da liquidação e janela de 7 dias para venda
  antes dela: **critério do COIR — encaminhar ao mantenedor**. [fonte: docs/regras-fiscais.md#Oferta pública — IN 1.585 art. 58]
- Resgate em dinheiro junto de incorporação (ex.: PETZ3 -> AUAU3): **critério do COIR — encaminhar ao
  mantenedor**. [fonte: docs/regras-fiscais.md#R8 — SC Cosit 37/2020]

### 4.10 DARF
- Código 6015; vencimento no último dia útil (bancário) do mês seguinte ao do pregão; valor abaixo de
  R$ 10 acumula, inclusive para o ano seguinte. [fonte: docs/regras-fiscais.md#R12 — RIR/2018 art. 915; Lei 9.430/1996 art. 68]
- Vencimento pelo mês do pregão (e não da liquidação, que daria prazo maior): **critério do COIR —
  encaminhar ao mantenedor**. [fonte: docs/regras-fiscais.md#Revisão item 4 — IN 1.585 art. 56 §5º; P&R 730 e 745]
- DARF acumulada vence com o período em que o total chega ao mínimo; sem multa antes disso.
  [fonte: docs/regras-fiscais.md#DARF paga em atraso — Lei 9.430/1996 art. 68 §1º]

### 4.11 Multa e juros de mora
- Multa 0,33% por dia, teto 20%, sobre o principal; juros Selic do mês seguinte ao vencimento até o
  mês anterior ao pagamento + 1% no mês do pagamento; pago no mês do vencimento: juros zero; centavos
  truncados. [fonte: docs/regras-fiscais.md#R13 e DARF paga em atraso — Lei 9.430/1996 art. 61]
- Contagem da multa a partir do primeiro dia útil seguinte (como a Receita) e manutenção da multa
  apesar da LC 236/2026 (denúncia espontânea): **critério do COIR — encaminhar ao mantenedor**.
  [fonte: docs/regras-fiscais.md#DARF paga em atraso]

### 4.12 Proventos, FII, JCP
- Dividendo de ação ou unit: isento (código 09). [fonte: docs/regras-fiscais.md#Proventos — Lei 9.249/1995 art. 10]
- JCP: tributação exclusiva (código 10, pelo líquido); IRRF 15% até 31/12/2025 e 17,5% para JCP pago
  ou creditado desde 01/01/2026; declarado no ano do crédito; creditado e não pago em 31/12 vai para
  Bens e Direitos (99.07). [fonte: docs/regras-fiscais.md#R15 e Declaração anual "JCP" — LC 224/2025; IN SRF 41/1998 art. 3º]
  Data do crédito pela B3 (mais tarde entre aprovação e data com) ou informada: **critério do COIR —
  encaminhar ao mantenedor** se contestado. [fonte: docs/regras-fiscais.md#Declaração anual "JCP"]
- Rendimento de FII/Fiagro: isento se o fundo cumpre os requisitos (usuário confere no informe do
  fundo; Fiagro isento só desde 11/06/2021). [fonte: docs/regras-fiscais.md#R16 e Perguntas 6 a 20 item 14 — Lei 11.033/2004 art. 3º]
- Dividendos acima de R$ 50 mil/mês da mesma empresa (desde 2026): o COIR só avisa (acima de R$ 45 mil
  como possível retenção); IRPFM fora do escopo. [fonte: docs/regras-fiscais.md#R14 e Proventos — Lei 15.270/2025]
- Reembolso de BTC ao doador, "Rendimento" pago junto do provento (Selic) e tratamento desde 2026:
  **critério do COIR — encaminhar ao mantenedor**. [fonte: docs/regras-fiscais.md#Proventos]
- Restituição de capital: reduz o custo, não é rendimento. [fonte: docs/regras-fiscais.md#Proventos — IN 1.585 art. 58 §8º]

### 4.13 Declaração anual
- Bens e Direitos pelo custo de aquisição, um item por ativo, custo médio do titular somando
  corretoras. [fonte: docs/regras-fiscais.md#Declaração anual — IN 1.585 art. 58; P&R IRPF 2026 pergunta 720]
- Fichas e códigos mudam por ano (`data/irpf/<ano>.yaml`). [fonte: docs/regras-fiscais.md#R17]
- Posição vendida em 31/12 em Dívidas e ônus reais (código 16): **critério do COIR — encaminhar ao
  mantenedor**. [fonte: docs/regras-fiscais.md#Declaração anual]
- Fiagro x FII com ganho num e perda no outro: a declaração avisa; compensação cruzada sem norma.
  [fonte: docs/regras-fiscais.md#Perguntas 6 a 20 item 6 — IN 1.585 art. 37 §2º]

### 4.14 Por que os números mudaram em relação à v2
PM por titular (não por conta); custos da nota inteiros; IRRF de day trade deduzido; saldo de IRRF
transportado; isenção pela soma das vendas de ações (não pelo IRRF); prejuízo de mês isento
compensável; FII como categoria; DARF com mínimo de R$ 10 e vencimento em dia útil; eventos pelas
tabelas da B3; exercício na linha do ativo-objeto sem isenção; IRRF até R$ 1 não vira crédito.
[fonte: CHANGELOG.md#3.0.0 "Por que meus números mudaram"; site/index.html#duvidas]

## 5. Problemas comuns e soluções

### 5.1 O programa não abre
- **"O Windows protegeu o computador" (SmartScreen):** "Mais informações" > "Executar assim mesmo"; só na
  primeira vez. [fonte: docs/manual/se-nao-abrir.md#1]
- **Nada acontece (versão 3.0.0):** marca "baixado da internet" impedia a janela. Corrigido na 3.0.1;
  na 3.0.0: fechar no Gerenciador de Tarefas (Ctrl+Shift+Esc), apagar a pasta extraída, botão direito no
  `.zip` > Propriedades > **Desbloquear** > OK, extrair de novo. Melhor: baixar a versão atual.
  [fonte: docs/manual/se-nao-abrir.md#2; CHANGELOG.md#3.0.1]
- **"O Windows não pode acessar o dispositivo, caminho ou arquivo especificado":** antivírus pôs o
  `COIR.exe` em quarentena (falso positivo). Ver se o arquivo sumiu; Segurança do Windows > Proteção
  contra vírus e ameaças > Histórico de proteção > **Permitir no dispositivo** (ou **Restaurar**);
  outro antivírus: restaurar da quarentena ou exceção para a pasta; extrair de novo se apagado;
  conferir o SHA-256. [fonte: docs/manual/se-nao-abrir.md#3]
- **"Controle Inteligente de Aplicativos bloqueou" (Windows 11):** bloqueia programa sem assinatura,
  sem "executar assim mesmo". Configuração em Segurança do Windows > Controle de aplicativos e do
  navegador > Configurações do Controle Inteligente de Aplicativos. Desligar vale para o computador
  todo e não dá para religar sem reinstalar o Windows; com ele ligado o COIR não abre. Decisão do
  usuário. [fonte: docs/manual/se-nao-abrir.md#4]
- **Lista de arquivos faltando ou de outra versão ao abrir** (desde a 3.1.8), ou "No module named ..."
  em versão anterior: pasta do programa incompleta. Baixar o `.zip` de novo, conferir o SHA-256 e
  extrair numa pasta nova e vazia (a pasta de dados não muda). [fonte: CHANGELOG.md#3.1.8 Adicionado]
- **Ainda não abriu:** Prompt de Comando na pasta do COIR, `coir-cli.exe ui`; copiar a mensagem (sem
  CPF, contas ou valores) e enviar ao suporte. [fonte: docs/manual/se-nao-abrir.md#Ainda não abriu?]
- **Banco corrompido:** tela "o banco não abriu" com o caminho dos backups; restaurar um backup.
  [fonte: CHANGELOG.md#3.1.1 Corrigido] Na versão seguinte à 3.2.1, a própria tela restaura (botão
  **Restaurar**), deixa escolher outra pasta de dados e avisa quando a pasta ou o banco sumiram; o arquivo
  estragado fica com o final `.danificado`. [fonte: docs/manual/se-nao-abrir.md#5]
- **Banco de versão mais nova:** ver 1.6. [fonte: docs/manual/atualizacao.md]
- **"Conexão perdida" após trocar de tela rápido, WinError 64/10054 no registro, ou "Erro inesperado"
  em campos e envios:** corrigidos na 3.1.1; atualizar. [fonte: CHANGELOG.md#3.1.1 Corrigido]

### 5.2 Importação de notas
- **PDF com senha:** ver 2.2; mensagem "PDF protegido por senha" = nenhuma senha serviu.
  [fonte: CHANGELOG.md#3.1.0 Adicionado]
- **"PDF ilegível" / PDF vazio, corrompido ou que não é PDF:** a mensagem diz qual caso; reobter o
  PDF. [fonte: CHANGELOG.md#3.1.1 Corrigido]
- **PDF só imagem (escaneado/foto):** baixar o PDF da nota no site da corretora; sem OCR.
  [fonte: CHANGELOG.md#3.1.0 Corrigido]
- **Nota recusada por não fechar:** centavos de arredondamento viram "Ajuste de arredondamento"; o que
  passar disso consome a tolerância de R$ 0,05 por nota, com aviso; acima, recusada com o motivo.
  [fonte: CHANGELOG.md#3.1.1 Alterado; docs/manual/telas/importar.md]
- **"página sem perfil de corretora conhecido" / corretora não identificada:** a mensagem traz o
  código da B3 lido; mandar pela tela Suporte > Enviar notas para suporte. [fonte: CHANGELOG.md#3.1.0 Corrigido; docs/manual/telas/suporte.md]
- **Clear 2018-2020 "rótulo 'Data pregão' não encontrado":** corrigido na 3.1.1. [fonte: CHANGELOG.md#3.1.1 Corrigido]
- **Nota da Inter de compra recusada ("valor líquido não fecha com vendas e compras"), nota da BB de 2026
  com "ativo não encontrado", nota de Tesouro Direto recusada:** já corrigidos, mas ainda não publicados;
  sem prometer data. O Tesouro Direto continua fora do escopo. [fonte: CHANGELOG.md#Não publicado]
- **Opção flexível:** reconhecida e avisada, não calculada. [fonte: docs/roteiro-pos-3.0.md#Fora do escopo]
- **Day trade lançado como comum (notas com `PETR4 D@`) ou marcas `D@`/`D#@` travando:** corrigido na
  3.1.1; usar "Reprocessar notas já importadas". [fonte: CHANGELOG.md#3.1.1 Corrigido]
- **Nome do titular errado ("Cliente"/"Corretora") em notas XP/Rico:** corrigido na 3.1.0; renomear em
  Cadastros > Titulares. [fonte: CHANGELOG.md#3.1.0 Corrigido; coir/ui/telas/cadastros.py]
- **Conta BTG estranha (4 dígitos, fim de telefone) em Cadastros:** importar as notas de novo numa pasta
  de dados nova (notas gravadas não são relidas). [fonte: CHANGELOG.md#3.1.0 Corrigido]
- **Corretora corrigiu a nota / COIR leu errado:** "Reprocessar notas já importadas". [fonte: docs/manual/telas/importar.md]
- **Planilha .xlsx inválida:** "o arquivo não é uma planilha do Excel válida"; baixar de novo da Área do
  Investidor. [fonte: CHANGELOG.md#3.1.1 Corrigido]

### 5.3 Preço médio, eventos e apuração
- **PM diferente da corretora, da B3 ou de outro controle:** o PM fiscal é por titular, somando todas
  as corretoras (visões por corretora/conta só para conferência); centavos de rateio; termo só entra
  na liquidação; custódia fora do custo. Conferir a trilha do PM na Carteira e eventos faltando.
  [fonte: docs/manual/telas/carteira.md; docs/regras-fiscais.md#R7 e Decisões da F4]
- **Ativo fora do cálculo / DARF provisória:** falta um evento (desdobramento, bonificação, ajuste de
  série); só esse ativo sai do cálculo; lançar o evento em Eventos e ele volta. As vendas continuam no
  limite de R$ 20 mil. [fonte: CHANGELOG.md#3.1.0 Adicionado]
- **"Venda maior que a posição":** falta evento, nota de compra (outra corretora ou anterior às
  importadas) ou custódia inicial (Cadastros > Saldos iniciais). [fonte: CHANGELOG.md#3.1.1 Corrigido]
- **Bonificação sem custo:** PM das vendas sai errado; aviso em Eventos > A conferir, **Corrigir**.
  [fonte: docs/manual/telas/eventos.md#A conferir]
- **Evento não proposto:** importar a movimentação da B3 do período das notas; eventos depois da
  última nota só valem com as notas seguintes; atualizar tabelas em Configurações.
  [fonte: docs/manual/telas/eventos.md; CHANGELOG.md#3.1.1 Alterado]
- **Evento recusado:** ele não fecha com as operações; a tela diz por quê. [fonte: docs/manual/telas/eventos.md]
- **Mês antigo virou tributado / DARF em atraso após a 3.1.1:** day trade passou a entrar na soma do
  limite (critério do COIR — encaminhar ao mantenedor se contestado). [fonte: CHANGELOG.md#3.1.1 Alterado]
- **Vendas de PME até 2023 mudaram de tributadas para isentas:** tabela de PME ampliada na 3.1.1;
  reprocessar a apuração e conferir. [fonte: CHANGELOG.md#3.1.1 Corrigido]
- **FII sem tipo (HGBS11, BRCR11...) / direitos sem tipo:** corrigido na 3.1.1. [fonte: CHANGELOG.md#3.1.1 Corrigido]
- **Taxa de aluguel lançada em Outros custos:** revisar; ficam só corretagem e tarifas B3.
  [fonte: CHANGELOG.md#3.1.1 Corrigido]

### 5.4 Conciliação, proventos, relatórios
- **Diferença na Conciliação com a B3:** a tela explica (só na B3, só no COIR, quantidade diferente);
  causas típicas: nota ou evento faltando, transferência entre corretoras não lançada (Eventos >
  Transferências), IPO não lançado (Eventos > Ofertas). [fonte: docs/manual/telas/conciliacao.md; docs/manual/telas/eventos.md]
- **Sem proventos:** importar a movimentação da B3. **Exportar falha:** fechar a planilha aberta no
  Excel; conferir a pasta. **Números diferentes da v2:** ver 4.14.
  [fonte: docs/manual/telas/proventos.md; CHANGELOG.md#3.1.1 Corrigido e #3.0.0]
- **Pedir ajuda com segurança:** nunca pedir o PDF original, CPF, conta ou planilhas: orientar a tela
  Suporte (registro ou nota anonimizada). [fonte: docs/manual/telas/suporte.md; site/index.html#duvidas]

## 6. Pergunta típica → onde está a resposta

| Pergunta típica | Onde |
|---|---|
| É gratuito? Licença? | site/index.html#duvidas; README.md#Licença |
| Preciso instalar algo? Requisitos? | README.md#Baixar e abrir; site/index.html#duvidas |
| Onde baixo? Como instalo? | docs/manual/primeiro-uso.md#1; README.md#Baixar e abrir |
| Aviso azul do Windows / antivírus / não abre | docs/manual/se-nao-abrir.md#1-4 |
| Como confiro o arquivo (SHA-256)? | docs/manual/se-nao-abrir.md#3; README.md |
| Como atualizo sem perder dados? | docs/manual/atualizacao.md#Passo a passo |
| Onde ficam meus dados / banco / backups? | docs/manual/atualizacao.md#Onde fica cada coisa |
| Como restauro um backup? | docs/manual/atualizacao.md#Voltar um backup; telas/configuracoes.md |
| Meus dados saem do computador? | site/index.html#duvidas; README.md |
| Como importo notas? Nota com senha? | docs/manual/telas/importar.md |
| Nota recusada / não fecha / centavos | docs/manual/telas/importar.md; CHANGELOG.md#3.1.1 Alterado |
| Minha corretora não é lida | telas/importar.md (corretora sem perfil); telas/suporte.md#Enviar notas |
| Corretora corrigiu a nota | telas/importar.md (Reprocessar); telas/notas.md |
| Comecei a operar antes das notas que tenho | primeiro-uso.md#6; telas/cadastros.md (Saldos iniciais) |
| Uso a v2 / números mudaram | atualizacao.md#Vindo da v2; CHANGELOG.md#3.0.0 |
| Como funciona a isenção de R$ 20 mil? | telas/apuracao.md; regras-fiscais.md#R4 |
| Day trade entra no limite? | telas/apuracao.md; regras-fiscais.md#Revisão item 5 |
| Como compenso prejuízo? | regras-fiscais.md#R2, R3, R5 |
| IRRF / dedo-duro | regras-fiscais.md#R6 e Decisões da F4 "IRRF" |
| Código e vencimento da DARF; DARF abaixo de R$ 10 | telas/darf.md; regras-fiscais.md#R12 |
| Multa e juros de DARF atrasada | telas/darf.md; regras-fiscais.md#R13 e DARF paga em atraso |
| Registrar pagamento / comprovante | telas/darf.md |
| Dividendos, JCP, FII | telas/proventos.md; regras-fiscais.md#Proventos, R15, R16 |
| Aluguel de ações (BTC) | telas/outros-custos.md; roteiro-pos-3.0.md#Fora do escopo |
| Declaração anual / Bens e Direitos | telas/declaracao.md; regras-fiscais.md#Declaração anual |
| PM diferente da corretora | telas/carteira.md; regras-fiscais.md#Decisões da F4 "PM e carteira" |
| Desdobramento, bonificação, incorporação, IPO, subscrição | telas/eventos.md; regras-fiscais.md#R8, Oferta pública |
| Ativo fora do cálculo / DARF provisória | CHANGELOG.md#3.1.0 Adicionado |
| Opções: exercício e pó | telas/opcoes.md; regras-fiscais.md#R9, R10 |
| Futuros / mini índice / dólar | telas/futuros.md; regras-fiscais.md#R11 |
| Termo | telas/carteira.md; regras-fiscais.md#R18 |
| Custódia diferente da B3 | telas/conciliacao.md |
| Relatórios Excel/CSV/PDF | telas/relatorios.md |
| Quanto pagaria de imposto se vendesse? | telas/simulacao.md |
| Quanto ganhei ou perdi por ativo, mês ou ano | telas/resultados.md (desde a 3.3.0) |
| Perdi a nota / corretora sem PDF | telas/notas.md (Nova nota manual) |
| Dividendo de BDR, carnê-leão, DARF 0190 | telas/proventos.md; telas/darf.md |
| Importei a pasta ou o titular errado | telas/importar.md (Desfazer esta importação) |
| Esconder os valores da tela | docs/manual/README.md (olho do topo) |
| O COIR abriu com outra carteira / COIR_DADOS | telas/configuracoes.md (A variável COIR_DADOS) |
| Exterior, renda fixa, Tesouro, opção flexível, cripto? | roteiro-pos-3.0.md#Fora do escopo (cripto não consta: encaminhar) |
| Como mando um erro ao suporte? | telas/suporte.md#Enviar o registro |
| O COIR substitui contador? | site/index.html#duvidas; docs/manual/README.md |
| Contatos, Instagram, YouTube | telas/suporte.md; CHANGELOG.md#3.1.1 |
| O que mudou em cada versão | CHANGELOG.md; https://coir.com.br/novidades.html |
