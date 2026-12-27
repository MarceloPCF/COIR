# Primeiro uso

![Assistente de primeiros passos](imagens/inicio.png)

1. **Baixe e extraia** o `COIR-windows.zip` (botão Baixar do site https://coir.com.br, ou a página
   de versões do GitHub) numa pasta sua,
   por exemplo `Documentos\COIR`. Dê dois cliques em `COIR.exe`. Se o Windows mostrar o aviso do
   SmartScreen, clique em "Mais informações" e "Executar assim mesmo" (o programa não tem
   assinatura digital; confira o SHA-256 se quiser). Se não abrir, veja
   [Se o COIR não abrir](se-nao-abrir.md).
2. **Pasta de dados**: o assistente pergunta onde ficam os seus dados (banco, backups, relatórios
   e, por padrão, as notas em PDF). Escolha uma pasta fora da pasta do programa, por exemplo
   `Documentos\COIR-dados`. Ela fica registrada em `%APPDATA%\COIR\config.json`. Se aparecer um
   aviso sobre a variável `COIR_DADOS` ou sobre a pasta em uso, veja [Configurações](telas/configuracoes.md).
3. **Senha (opcional, recomendada)**: crie uma senha para abrir o COIR (no mínimo 10 caracteres; uma
   frase serve), e o banco fica guardado com criptografia. Antes de protegê-lo, o COIR mostra a **chave
   de recuperação**: anote-a no papel e guarde fora do computador. Sem a senha e sem a chave, ninguém
   abre o banco. Se não quiser senha, clique em **Usar sem senha**: o COIR abre direto, e quem copiar o
   arquivo do banco consegue ler os seus dados. Dá para mudar de ideia depois, nos dois sentidos, em
   [Senha e proteção](telas/configuracoes.md#senha-e-protecao).
4. **Titular**: informe CPF e nome de quem é dono das notas. Se depois entrar
   uma nota com outro CPF, o COIR pergunta antes de criar esse titular.
5. **Notas**: importe os PDFs das notas de corretagem (de preferência todo o histórico, desde a
   primeira compra). Cada nota é conferida; centavos de arredondamento viram a linha "Ajuste de arredondamento", e as que não fecharem aparecem com o motivo.
6. **Planilhas da B3** (opcional, recomendado): em Importar › Planilhas da B3, a movimentação da
   Área do Investidor traz proventos e eventos; o consolidado mensal permite a conciliação.
7. **Histórico incompleto?** Se as notas começam depois de você já ter ações, opções ou
   futuros, informe a custódia e os prejuízos em 31/12 do ano anterior em Cadastros › Saldos iniciais.
8. **Cadastro de ativos da B3**: se a tela [Atualizações](telas/atualizacoes.md) mostrar ativos das
   suas notas fora do cadastro, baixe o arquivo no site da B3 e importe ali; o passo a passo está
   no manual dessa tela. Sem ele, um desdobramento ou grupamento pode não aparecer.
9. Escolha o **ano** no topo e confira o [Painel](telas/painel.md), a
   [Apuração mensal](telas/apuracao.md) e a [DARF](telas/darf.md).

[Voltar ao índice do manual](README.md)
