# Atualizar o COIR para uma versão nova

O programa e os seus dados ficam em pastas separadas. Trocar de versão é trocar só a pasta do
programa; os dados continuam onde estão.

## Onde fica cada coisa

| O quê | Onde |
|---|---|
| Programa (`COIR.exe`, `coir-cli.exe`, `_internal\`) | a pasta onde você extraiu o `.zip` |
| Banco de dados (`coir.db`) | a sua pasta de dados (`COIR_DADOS`), escolhida no primeiro uso |
| Arquivo que liga a senha ao banco (`coir.db.chave`; não apague) | a sua pasta de dados, com uma cópia em `backups\` |
| Backups automáticos | `COIR_DADOS\backups\` (os 10 mais recentes) |
| Tabelas públicas baixadas pelo "Atualizar tudo" | `COIR_DADOS\referencias\atual\` |
| Tabelas da B3 em uso neste computador, com a coleta anterior e o histórico | `COIR_DADOS\b3_local\` |
| Relatórios exportados | `COIR_DADOS\relatorios\<ano>\` |
| Notas em PDF e planilhas da B3 | as pastas que você escolheu (por padrão, dentro de `COIR_DADOS`) |
| Qual é a pasta de dados e o tema escolhido | `%APPDATA%\COIR\config.json` |

## Passo a passo

1. Feche o COIR.
2. Baixe o `.zip` da versão nova pelo botão **Baixar para Windows** do
   [site do COIR](https://coir.com.br/). O COIR avisa quando há uma versão nova: no Painel, se a
   consulta ao abrir estiver ligada, e na tela [Atualizações](telas/atualizacoes.md), no
   botão **Atualizar tudo**. O aviso traz dois links: **Ver o que mudou** abre as
   [novidades](https://coir.com.br/novidades.html) na versão nova, e **Como atualizar sem perder os
   dados** abre esta página.
3. Extraia numa pasta nova (ex.: `Documentos\COIR-3.1.0`) ou apague o conteúdo da pasta antiga e
   extraia por cima. **Não apague a pasta de dados.**
4. Abra o `COIR.exe` novo. Ele acha a pasta de dados pelo `config.json` ou, se você a definiu no
   Windows, pela [variável `COIR_DADOS`](telas/configuracoes.md), que vale mais.
5. Se o banco for de uma versão anterior, o COIR faz um **backup** em `COIR_DADOS\backups\` e
   **migra** o banco sozinho antes de abrir as telas.

Na primeira abertura com uma versão que tem **senha**, o COIR pergunta se você quer criar uma ou **usar sem
senha**, como antes. Se criar, ele protege o banco e os backups que já existem. Antes, faz um backup e confere
a cópia protegida linha por linha; se algo falhar, nada muda. Guarde a chave de recuperação que ele mostra
(veja [Senha e proteção](telas/configuracoes.md#senha-e-protecao)). **Com a senha, as versões do COIR de
antes dela não abrem mais o banco nem os backups dele**: elas dizem que o arquivo está danificado. Se precisar
voltar a uma delas, tire a senha antes.

Depois de conferir que tudo abriu bem, a pasta do programa antigo pode ser apagada. Antes, veja se a
tela [Atualizações](telas/atualizacoes.md) não mostra **Falta** em **Histórico antigo da B3**: a
pasta antiga é uma das fontes desse histórico.

## Voltar um backup

Para voltar atrás só na última importação, use o botão **Desfazer esta importação** da tela
[Importar](telas/importar.md), enquanto ele aparecer.

Em **Configurações › Backups**, escolha o backup e clique em restaurar. O COIR guarda uma cópia do
banco atual antes de restaurar. Use isso se algo der errado depois de uma importação ou de uma
atualização.

Se o arquivo do banco estiver danificado ou tiver sumido, o COIR abre uma tela que explica o que houve e
oferece os backups mais recentes: clique em **Restaurar** e siga usando. O que foi gravado depois do backup
precisa ser importado ou lançado de novo. O arquivo danificado não é apagado: fica na pasta de dados, com
o final `.danificado`.

## Banco de uma versão mais nova

Se você abrir uma versão **mais antiga** do programa com um banco já migrado por uma versão mais
nova, o COIR não abre as telas e explica o motivo (o banco não é alterado). Abra com a versão mais
nova ou restaure, com ela, um backup anterior à atualização.

## Vindo da v2 (planilha)

A v3 não lê a planilha da v2. Importe as notas em PDF desde o início do seu histórico; se o
histórico das notas começar depois de você já ter ações, informe a custódia e os prejuízos em
**Cadastros › Saldos iniciais** (posição em 31/12 do ano anterior ao das primeiras notas). Os
números podem mudar em relação à v2: o [CHANGELOG](../../CHANGELOG.md) explica cada correção.
