# O que ainda falta no COIR

O que o COIR ainda não faz: o que pode vir numa próxima versão, sem data marcada, e o que está fora do
escopo da versão 3. O que já foi feito está no [CHANGELOG](../CHANGELOG.md). A lista começou com o que
ficou de fora da 3.0.

## Pode vir numa próxima versão

| Item | Situação hoje |
|---|---|
| Envio de notas e sugestões de dentro do programa | exige um servidor. Hoje a tela [Suporte](manual/telas/suporte.md) prepara a cópia anonimizada da nota e abre o e-mail; você confere, anexa e envia |
| Assinatura digital do `COIR.exe` (o Windows deixa de mostrar o aviso do SmartScreen) | sem assinatura, por decisão: volta à pauta se muitos usuários tiverem problema para abrir. O manual ([Se o COIR não abrir](manual/se-nao-abrir.md)) explica o aviso e como conferir o SHA-256 |
| Enviar cada pacote novo à Microsoft como falso positivo, para o antivírus parar de pôr o programa em quarentena | não é feito; o manual ensina a restaurar o arquivo da quarentena |
| Importar a planilha de resultado da v2 (`.xlsb`) como ponto de partida | a v3 refaz tudo a partir dos PDFs das notas; quem não tem as notas antigas informa a custódia e o prejuízo em 31/12 em Cadastros › Saldos iniciais |
| Dividendo pago em ativo de outra empresa, lançado sozinho (GSHP 2019: cotas do FII Top Center) | o lançamento "dividendo em bens" é feito à mão, na tela Eventos (custo de R$ 9,2089623 por cota; ver [`fontes-dados.md`](fontes-dados.md)) |

As pendências do cálculo, com a norma de cada uma, estão em [`regras-fiscais.md`](regras-fiscais.md).

## Fora do escopo da versão 3

- Imposto de renda de ativos no exterior.
- Opção flexível (o leitor reconhece a nota e avisa; não calcula).
- Aluguel de ações (BTC) como operação; a corretagem e as tarifas da B3 do empréstimo entram como "outros custos" e o
  reembolso de proventos como rendimento isento.
- Renda fixa e Tesouro Direto.
- Carteira: alocação, balanceamento, rentabilidade e manejo de risco.
