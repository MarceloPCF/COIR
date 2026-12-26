# ADR 0007 — Senha de desbloqueio e banco criptografado

- Status: proposto (25/12/2026); a senha passou a ser opcional em 26/12/2026, por decisão do mantenedor

## Contexto
O banco (`coir.db`) tem CPF, nome, contas e todas as operações, e era um SQLite comum: quem copiasse
o arquivo, ou abrisse a pasta na nuvem, lia tudo. O requisito (seção 13 do plano) é uma senha pedida
ao abrir, com o arquivo e os backups criptografados, chave de recuperação, bloqueio manual e por
falta de uso, e a conversão do banco que já existe com cópia de segurança. O mantenedor acrescentou
uma condição: a criptografia não pode deixar o COIR mais lento.

O que se quer impedir: a leitura do banco por quem tem o arquivo (computador perdido ou emprestado,
pasta sincronizada, backup copiado) e por quem senta diante do COIR aberto e abandonado.

## Decisão
- **SQLCipher Community (4.20), pelo pacote `sqlcipher3`**, é o único driver do banco. Cada página
  vai cifrada (AES-256) e autenticada (HMAC-SHA512). Sem chave, ele abre os bancos comuns; por isso
  não há dois caminhos no código. SQLAlchemy e Alembic seguem iguais.
- **O banco não é cifrado com a senha, e sim com um segredo sorteado** de 128 bits, que passa por
  HKDF-SHA256 e vira a chave de 256 bits do SQLCipher. `coir.db.chave` (com cópia em `backups/`)
  guarda o segredo fechado pela senha: Argon2id (64 MiB, 3 passagens, 4 faixas, a segunda
  recomendação da RFC 9106) e AES-256-GCM, com os parâmetros autenticados. Trocar a senha regrava só
  esse arquivo, e os backups antigos abrem com a nova.
- **A chave de recuperação é o próprio segredo**, em 28 letras e números, com 12 bits de conferência
  de digitação. Abre o banco e os backups mesmo sem o `coir.db.chave`. O COIR só a mostra ao criar a
  senha e, depois, a quem informar a senha; ela não é gravada em lugar nenhum.
- **Com o banco aberto, o segredo fica só na memória do processo** (`coir/db/cofre.py`). Bloquear é
  esquecê-lo, com tudo o que já foi lido do banco: nenhuma conexão nova abre.
- **Porta de entrada única na interface** (`app.pagina_raiz`): bloqueado, com erro, sem senha ou
  aberto. Toda rota passa por ela antes de montar uma tela.
- **A conversão nunca deixa o banco pela metade** (`coir/db/protecao.py`): backup; cópia cifrada ao
  lado; releitura do disco e comparação de todas as linhas; conferência do arquivo da chave; e só
  então a troca atômica do arquivo. Depois, os backups, um a um. O que não é do COIR (cópia em
  conflito do Dropbox, por exemplo) é mostrado, e não apagado.
- **Um banco aberto no lugar de outro que já tinha senha** (versão antiga trazida da nuvem) recebe um
  segredo novo. A chave e os backups do anterior vão juntos para `backups/anteriores-AAAAMMDD-HHMMSS/`,
  sem apagar nada; se a proteção falhar, a chave volta ao lugar.
- **A senha é opcional, e recomendada.** Ao abrir um banco sem senha, a interface oferece criar uma
  ou usar sem ela, com o aviso do que isso expõe. A escolha de usar sem senha fica na configuração
  do computador, por pasta de dados, e o COIR não pergunta de novo; dá para criar a senha depois, em
  Configurações. Se a chave de um banco com senha estiver na pasta, ele pergunta mesmo assim: o
  banco aberto pode ser uma versão antiga trazida pela nuvem.
- **Tirar a senha** pede a atual e faz o caminho inverso da conversão, com as mesmas garantias:
  backup, cópia sem criptografia ao lado, releitura, comparação de todas as linhas e troca atômica.
  Depois, os backups, um a um. O arquivo da chave não é apagado: vai para `backups/anteriores-...`,
  porque uma cópia guardada fora da pasta ainda precisa dele.
- **Linha de comando:** pergunta no terminal, com três tentativas. Sem terminal, lê `COIR_SENHA`, que
  sai do ambiente assim que é lida. Banco novo criado por ela nasce aberto, com aviso, até
  `coir banco proteger`: não há a quem mostrar a chave de recuperação num script.
- **Desempenho:** a cifra custa uns 7% no tempo de cálculo, e o trabalho feito junto mais do que
  compensa: passadas do motor compartilhadas entre as telas (`engine/movimentos/passadas.py`),
  leitura por colunas, reaproveitamento da leitura quando a gravação não mexe em notas nem eventos,
  Alembic e rapidfuzz carregados só quando usados e backup por cópia de bytes. Medição na cópia de um
  banco real: 15,4 s antes e 7,9 s com o banco cifrado, na soma das operações medidas.

## Alternativas descartadas
- **Só a tela, sem cifrar:** não protege o arquivo.
- **Cifrar o arquivo inteiro** e trabalhar na memória ou num temporário aberto: o temporário fica
  legível no disco, ou cada gravação regrava tudo e uma queda perde dados.
- **SQLite3 Multiple Ciphers (`apsw-sqlite3mc`):** bom, mas não tem a interface que o SQLAlchemy usa;
  pediria um adaptador nosso no ponto mais sensível.
- **A senha direto no SQLCipher:** trocá-la obrigaria a recifrar o banco e todos os backups, e a chave
  de recuperação precisaria de outro mecanismo.
- **Guardar a senha no Windows (DPAPI):** quem entra na conta do Windows abriria o COIR. Pode voltar
  como opção, se o usuário quiser.

## Consequências
- Sem a senha e sem a chave de recuperação, os dados se perdem. É o preço de não haver porta dos
  fundos; por isso a conversão só começa depois de o usuário digitar o fim da chave.
- Versões anteriores do COIR não abrem mais o banco nem os backups.
- `sqlcipher3` e `cryptography` entram no pacote, com o OpenSSL dentro. Cada versão do COIR deve
  conferir se há atualização de segurança deles (`[conferido]` em `componentes.toml` obriga a revisão).

## Limites conhecidos
- Não protege os PDFs, as planilhas, os exportados, os comprovantes, as tabelas em `b3_local/`, o
  registro de atividades nem o histórico de versões da nuvem.
- Não protege de um programa malicioso rodando na conta do usuário com o COIR aberto: ele alcança a
  memória e a porta local (127.0.0.1), que não pede senha enquanto o COIR está desbloqueado.
- Quem guardou um `coir.db.chave` antigo e sabe a senha daquela época continua abrindo o banco: a
  troca de senha não troca o segredo. Trocar o segredo pede recifrar tudo e uma chave de recuperação
  nova; fica como ponto de extensão. Enquanto isso, tirar a senha e criar outra faz o mesmo no banco
  e nos backups da pasta.
- Sem senha, nada disso protege o banco: vale a segurança da conta do Windows e da nuvem. Quem tira a
  senha também deixa o conteúdo legível no histórico de versões da nuvem dali em diante.
