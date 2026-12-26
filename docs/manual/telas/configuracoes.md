# Configurações

![Configurações (banco de demonstração)](../imagens/configuracoes.png)

Pasta de dados, aparência (tema do Windows, claro ou escuro), **senha e proteção**, **backups** (fazer agora, restaurar) e o **registro de atividades** (importações, backups, migrações e erros, com filtro e botão para abrir a pasta). A versão do programa e as tabelas da CVM, do Banco Central e da B3 ficam na tela [Atualizações](atualizacoes.md).

No fim da tela, **Licença e código-fonte**: o COIR é software livre (AGPL-3.0-or-later), oferecido sem garantia; os links abrem o código-fonte da versão instalada e o texto da licença. O `LICENSE.txt` e os avisos das bibliotecas de terceiros (`AVISOS-DE-TERCEIROS.txt`) ficam na pasta do programa.

**Corretoras escolhidas** (só aparece se houver alguma): as corretoras que você disse quais são, na tela [Importar](importar.md), para notas que o COIR não identifica sozinho, com o código ou o CNPJ impresso na nota. **Esquecer** apaga a escolha, e a pergunta volta na próxima importação; as notas já gravadas ficam como entraram. A escolha de uma corretora conhecida que já gravou notas aparece com "já gravou notas" e não pode ser esquecida nem trocada: lidas de novo com outro nome, essas notas entrariam em dobro. Para mudar, desfaça antes a importação que as gravou (ou restaure o backup feito antes dela): apagar as notas na tela Notas não libera a escolha.

Para enviar uma nota que o COIR não lê, veja a tela [Suporte](suporte.md) ou, para mandar só o esqueleto das linhas com problema, o detalhe das notas não lidas na tela [Importar](importar.md).

## Senha e proteção

A senha é **opcional**, e recomendada. Com ela, o banco do COIR e os backups dele ficam guardados com criptografia, e quem copiar o arquivo sem a senha não lê nada. Sem ela, o COIR abre direto, e quem abrir o computador ou copiar o arquivo do banco lê os seus dados. A escolha é feita no [primeiro uso](../primeiro-uso.md) e pode mudar aqui:

- **Criar a senha** (só aparece sem senha): mostra a chave de recuperação e converte o banco e os backups, com conferência.
- **Tirar a senha**: pede a atual, faz um backup e devolve o banco e os backups a arquivos sem criptografia, com a mesma conferência. Se o banco não puder ser convertido, a senha continua. Se só um backup não puder, o COIR mostra qual: ele vai para a pasta "anteriores" junto com a chave, e continua com a senha. Uma cópia do banco que você guardou em outro lugar continua com a senha: para ela, guarde a chave de recuperação.
- **Trocar a senha**: pede a atual. A chave de recuperação e os backups antigos continuam valendo, já com a senha nova.
- **Ver a chave de recuperação**: pede a senha e mostra a chave de 28 letras e números. Ela abre o banco se você esquecer a senha. Guarde-a **fora do computador**, no papel, por exemplo: quem tem a chave não precisa da senha.
- **Bloquear agora**: o mesmo que o cadeado do topo. O COIR esquece os dados e volta à tela da senha. O que estiver digitado e não gravado se perde.
- **Bloquear sozinho depois de ficar sem uso por**: 15 minutos, se você não mudar. Uma importação em andamento não conta como falta de uso.

**Esqueceu a senha?** Na tela de desbloqueio, clique em **Esqueci a senha**, digite a chave de recuperação e crie outra. Sem a senha **e** sem a chave, ninguém abre o banco, nem o COIR: seria preciso começar um banco novo e importar tudo de novo.

**O que a senha não protege:** os PDFs das notas, as planilhas da B3, os comprovantes, os relatórios que você exporta e o registro de atividades continuam abrindo sem senha. O mesmo vale para as versões antigas do banco que o Dropbox, o OneDrive ou outro programa de backup já tenha guardado: se quiser, apague o histórico de versões no site do serviço. Se o COIR achar na pasta de dados outra cópia do banco sem senha, ela aparece nesta seção; ele não a apaga.

**Não apague o arquivo `coir.db.chave`**, que fica ao lado do banco com senha. É ele que liga a sua senha ao banco. Há uma cópia na pasta `backups`; se as duas sumirem, só a chave de recuperação abre. Ao copiar o banco para outro computador, leve os dois arquivos.

**Pasta "anteriores"**: ao tirar a senha, o arquivo da chave vai para `backups\anteriores-<data>`. O mesmo acontece, com os backups e a chave do banco anterior, se um banco com senha for trocado por uma versão antiga, sem senha. Para abrir um deles, copie para uma pasta vazia o backup, com o nome `coir.db`, e o arquivo `.chave.anterior`, com o nome `coir.db.chave`; escolha essa pasta em **Trocar a pasta** e use a senha daquela época.

### Linha de comando

Se o banco tiver senha, `coir-cli.exe` a pede no terminal. Também há `coir-cli banco proteger`, `coir-cli banco trocar-senha`, `coir-cli banco tirar-senha` e `coir-cli banco recuperar`. Numa tarefa agendada, sem ninguém para digitar, a senha vem da variável `COIR_SENHA`: defina-a só para aquela tarefa, porque quem lê a tarefa lê a senha.

## A variável COIR_DADOS

A maioria das pessoas não tem essa variável, e nesse caso nada aparece na tela. `COIR_DADOS` é uma variável de ambiente do Windows que diz ao COIR onde estão os dados. Quando ela existe, **vale mais que a pasta escolhida no programa**: a troca feita em **Trocar a pasta** só dura até fechar o COIR.

- **A variável aponta para a pasta em uso**: aparece uma linha dizendo que a pasta vem da variável.
- **A variável aponta para outra pasta, e você acabou de trocar a pasta no programa**: aparece um aviso com as duas pastas em **Pasta de dados**. Na próxima abertura, o COIR vai usar a pasta da variável, com o banco que estiver nela; o que você gravou na outra continua lá, mas não aparece.
- **O COIR abriu numa pasta que não é a última que você escolheu**: uma faixa no topo de todas as telas mostra a pasta em uso e a última escolhida, até você responder:
    - **Usar a pasta escolhida** troca na hora e vale até fechar o programa. Enquanto a variável apontar para a outra pasta, a faixa volta na próxima abertura.
    - **Continuar na pasta em uso** grava essa pasta como a escolhida, e a faixa não aparece mais. Nada é apagado na outra.

Se a pasta escolhida não for encontrada (pendrive ou unidade de rede desconectada, pasta apagada) ou não tiver mais o banco do COIR, a faixa avisa e não oferece a troca.

O COIR não altera nem apaga a variável. Para resolver:

1. No menu Iniciar do Windows, procure por **variáveis de ambiente** e abra a opção de editar as variáveis.
2. Na lista, selecione `COIR_DADOS`.
3. Mude o valor para o caminho da pasta que você quer usar. Se preferir, apague a variável: o COIR passa a usar a última pasta para a qual você trocou no programa (se você nunca trocou, ele usa a pasta `COIR-dados` dentro da sua pasta de usuário).
4. Feche e abra o COIR, e confira a pasta em **Configurações › Pasta de dados**.

[Voltar ao índice do manual](../README.md)
