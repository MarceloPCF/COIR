# Configurações

![Configurações (banco de demonstração)](../imagens/configuracoes.png)

Pasta de dados, aparência (tema do Windows, claro ou escuro), **backups** (fazer agora, restaurar), **tabelas de referência** (versão em uso e o botão Atualizar tabelas), **versão do programa** (Verificar nova versão, com os links para ver o que mudou e [como atualizar](../atualizacao.md); a opção de verificar ao abrir vale para tabelas e programa) e o **registro de atividades** (importações, backups, migrações e erros, com filtro e botão para abrir a pasta).

**Tabelas da B3**: os eventos, os proventos e os nomes de pregão que o COIR consulta nas páginas públicas da B3.

- **Autorização**: o COIR só consulta a B3 se você autorizar. Ele pergunta uma vez, e aqui dá para **Autorizar** ou **Retirar a autorização** quando quiser. Vão para a B3 os códigos das empresas e dos fundos das suas notas e planilhas (de todos os titulares, inclusive os já vendidos, com o código antigo ou novo de quem trocou), o nome de pregão das empresas e, quando uma nota traz um nome desconhecido, o ano dela; nesse caso o COIR também consulta todos os ETFs de renda fixa da B3, seus ou não. Como em qualquer site, a B3 vê o endereço de internet do computador. Não vão CPF, nome, corretora, conta, quantidades, preços nem valores.
- **Sem autorização**, o COIR usa os dados que já tem e mostra de quando são; eventos mais novos podem faltar.
- **Coletar agora** faz a consulta na hora, e **Voltar à anterior** desfaz a última. Se a B3 não responde a uma parte, o COIR avisa qual foi e nela valem os dados de antes.
- **Importar cadastro de ativos (.csv)**: o arquivo que diz de que ativo é cada evento. Você baixa no site da B3 e escolhe aqui; não depende da autorização.

No fim da tela, **Licença e código-fonte**: o COIR é software livre (AGPL-3.0-or-later), oferecido sem garantia; os links abrem o código-fonte da versão instalada e o texto da licença. O `LICENSE.txt` e os avisos das bibliotecas de terceiros (`AVISOS-DE-TERCEIROS.txt`) ficam na pasta do programa.

**Corretoras escolhidas** (só aparece se houver alguma): as corretoras que você disse quais são, na tela [Importar](importar.md), para notas que o COIR não identifica sozinho, com o código ou o CNPJ impresso na nota. **Esquecer** apaga a escolha, e a pergunta volta na próxima importação; as notas já gravadas ficam como entraram. A escolha de uma corretora conhecida que já gravou notas aparece com "já gravou notas" e não pode ser esquecida nem trocada: lidas de novo com outro nome, essas notas entrariam em dobro. Para mudar, desfaça antes a importação que as gravou (ou restaure o backup feito antes dela): apagar as notas na tela Notas não libera a escolha.

Para enviar uma nota que o COIR não lê, veja a tela [Suporte](suporte.md) ou, para mandar só o esqueleto das linhas com problema, o detalhe das notas não lidas na tela [Importar](importar.md).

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
