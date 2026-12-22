# Política de segurança

O COIR roda só no computador de quem usa: lê notas de corretagem e planilhas da B3, guarda tudo
numa pasta local. A única coisa da carteira que sai do computador, e só com a autorização do
usuário, são os códigos das empresas e dos fundos, nas consultas às páginas públicas da B3; CPF,
conta, quantidades e valores nunca saem. Uma falha de segurança aqui é, quase
sempre, uma falha que expõe esses dados ou que deixa um arquivo malicioso fazer o programa agir
fora do esperado.

## Versões com correção

Só a versão mais recente da série 3.x, publicada na
[página de versões](https://github.com/MarceloPCF/COIR/releases/latest), recebe correções de
segurança. A correção sai numa versão nova; versões anteriores e a v2 (em `legacy/`) não são
corrigidas.

| Versão                  | Recebe correção |
| ----------------------- | --------------- |
| última 3.x publicada    | sim             |
| 3.x anteriores          | não: atualize   |
| 2.x e anteriores        | não             |

## Como avisar

**Não abra uma issue pública** para uma falha de segurança. Use um destes caminhos, que ficam
privados:

1. **Pelo GitHub (preferido):** na aba **Security** do repositório, botão
   **Report a vulnerability** ([abrir o formulário](https://github.com/MarceloPCF/COIR/security/advisories/new)).
   Só você e o mantenedor veem o relato.
2. **Por e-mail:** suporte.coir@gmail.com, com "Segurança" no assunto.

Conte o que for preciso para reproduzir: a versão do COIR, o Windows, os passos e o que acontece.
Se a falha depende de um arquivo (uma nota, uma planilha), monte um exemplo **fictício**: as notas
fictícias do projeto (`tools/notas_ficticias.py`) ou a cópia anonimizada que a tela **Suporte**
gera servem de ponto de partida.

> **Nunca anexe** notas de corretagem reais, planilhas da B3, o banco do COIR (`.db`), CPF, nome,
> número de conta ou endereço, nem no relato privado: o problema se demonstra com dados
> inventados.

## O que conta como falha de segurança

- Um PDF ou uma planilha preparados para isso que fazem o COIR executar código, gravar fora da
  pasta de dados ou travar de um jeito que perca dados.
- Dado pessoal que escapa: no registro enviado ao suporte, na cópia anonimizada de uma nota (um
  CPF, nome ou conta que sobra depois da troca), em arquivos temporários ou em relatórios que não
  deveriam levá-lo.
- O pacote publicado (`.zip`) diferente do que o CI gerou, ou um problema nos workflows do
  repositório que permita alterar o que é publicado.

Erro de cálculo de imposto, nota não lida ou tela quebrada não são falhas de segurança: use as
[issues](https://github.com/MarceloPCF/COIR/issues/new/choose) ou a tela Suporte.

## Prazos

O COIR é mantido por uma pessoa, no tempo livre. Mesmo assim:

- o recebimento é confirmado em até **7 dias**;
- a avaliação inicial (se é falha, a gravidade e o plano) sai em até **30 dias**;
- a correção é publicada numa versão nova assim que possível, e o relato privado é aberto depois
  que a versão corrigida estiver disponível. Quem avisou recebe o crédito, se quiser.
