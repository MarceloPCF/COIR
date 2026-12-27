---
name: verificar-coir
description: Verifica uma mudança no COIR rodando o programa com dados fictícios e tentando quebrá-lo. Use antes de entregar qualquer mudança no que o COIR faz (linha de comando, interface, importação, cálculo, relatórios ou empacotamento).
---

# Verificar uma mudança no COIR

Esta skill roda o programa (passos 1 a 6) e depois chama os agentes `validador-gabarito` e
`revisor-codigo` (passos 7 e 8). Ambiente: Windows (ferramenta Bash, Git Bash).

## 1. Isolar os dados (antes de qualquer comando do COIR)

`COIR_DADOS` vale mais que a pasta escolhida no programa. Escolha um nome para esta verificação, com data
e hora (ex.: `2026-12-27-1130`), e use uma pasta nova a cada vez: apagar a anterior com `rm -rf` é
bloqueado neste projeto. Cada chamada do shell perde as variáveis, então repita estas duas linhas, com
o mesmo nome, no início de todo comando:

```bash
export COIR_DADOS="$PWD/.cache/verificar-coir/2026-12-27-1130"
export COIR_CONFIG="$COIR_DADOS/config.json"
```

Rode `uv run coir config`. Se a pasta mostrada não estiver dentro de `.cache/verificar-coir`, **pare**.

- Nos passos 1 a 6, só dados fictícios. Nunca leia, copie nem aponte para a pasta de dados reais.
- Nesses passos, não rode os testes `golden` (eles são do passo 7).
- Não faça commit nem push como parte da verificação.

## 2. Preparar

Na raiz do repositório:

```bash
uv sync
uv run python -m tools.banco_demo "$COIR_DADOS"
```

## 3. Escolher o que testar

Veja o que mudou (`git status` e `git diff` contra a `main`) e teste só o que foi afetado.

| Mudou | Rode |
|---|---|
| `coir/parsing`, `coir/importers` | `uv run coir importar --sem-coletar`, duas vezes |
| `coir/engine`, `data/` | `uv run coir apurar AAAA-MM` e `uv run coir carteira AAAA-MM-DD` |
| `coir/reports` | `uv run coir exportar`, com destino fora do repositório (abaixo), e abra os arquivos gerados |
| `coir/cli` | o comando alterado, inclusive `--help` |
| `coir/ui` | a interface (abaixo) |
| `coir/db` | abrir um banco criado pela `main` e conferir a migração |
| `empacotamento/`, `tools/empacotar.py`, `pyproject.toml`, `uv.lock` | `uv run python tools/empacotar.py` e abra o executável gerado |

Se a mudança não couber na tabela, siga quem chama o código alterado até um comando ou uma tela.

**Relatórios:** o COIR recusa gravar relatório dentro do repositório, e a pasta de dados do passo 1
fica nele. Sem `--destino`, a exportação falha com "destino dentro do repositório": é a proteção, não
um defeito. Use uma pasta temporária:

```bash
SAIDA="$(mktemp -d)"
uv run coir exportar --ano AAAA --destino "$SAIDA"
cygpath -w "$SAIDA"
```

Na tela Relatórios, troque a pasta sugerida pelo caminho que o `cygpath` mostrou.

**Interface:** rode em segundo plano
`uv run coir ui --navegador --porta 8765 --no-abrir`, abra `http://127.0.0.1:8765` no navegador
disponível (ou com o Playwright das dependências de desenvolvimento) e use a tela alterada até o
fim. Ao terminar, encerre só o processo que você iniciou. Com o banco fictício ainda sem senha,
a primeira tela pergunta se você quer criar uma: escolha "Usar sem senha", ou crie uma inventada para o
teste e, nos comandos seguintes, sem terminal, informe-a em `COIR_SENHA`.

## 4. Conferir o resultado

Antes de rodar, escreva o que deve aparecer. Quando houver valor em dinheiro, quantidade ou PM,
calcule à mão a partir das operações fictícias e compare. "Abriu sem erro" não é aprovação.

## 5. Tentar quebrar

Marque cada item como **ok**, **falhou** ou **não se aplica** (com o motivo):

- [ ] Arquivo vazio, cortado ao meio ou que não é uma nota
- [ ] Valor absurdo ou muito grande; quantidade zero
- [ ] Mês sem operações; virada de ano; venda a descoberto
- [ ] A mesma ação duas vezes (importar, lançar, pagar DARF, clicar duas vezes)
- [ ] Cancelar, apertar Esc ou fechar o programa no meio
- [ ] Banco preso por outro programa (arquivo do relatório aberto no Excel também)
- [ ] Sem autorização para consultar a B3 e sem internet
- [ ] Entrada muito grande (muitas notas de uma vez)

Depois de uma falha provocada, confira que nada ficou pela metade, nada sumiu calado e o programa
ainda abre.

## 6. Registrar o que foi rodado

- Comandos e telas que você rodou, com o que apareceu (esperado x obtido).
- A lista do passo 5 preenchida.
- O que **não** foi testado e por quê.
- Se não montou, não abriu ou falhou, mostre o erro completo, sem dados pessoais.

## 7. Validar contra o gabarito

Se a mudança mexeu em leitura de notas, cálculo ou importação (`coir/parsing`, `coir/importers`,
`coir/engine`, `coir/db`, `data/`), chame o agente `validador-gabarito`. Ele usa a pasta de dados
reais quando existe no computador: não passe a ele as variáveis do passo 1. Caso contrário, marque
como "não se aplica".

Antes de chamá-lo, guarde a impressão do código, que identifica exatamente o que foi testado:

```bash
uv run python -m tools.impressao_codigo
```

## 8. Revisar o código

Depois de corrigir o que os passos anteriores acharam, chame o agente `revisor-codigo`. Se o passo 7
rodou, passe a ele o resultado da suíte (passaram, falharam, pulados) e a impressão guardada: com o código
igual, ele não repete os testes. Se o passo 7 não se aplicou, diga isso, e ele roda a suíte.

Se um passo 7 ou 8 levar a alterar o código, repita os testes afetados antes de entregar.

## 9. Relatar

Junte o registro do passo 6 com o resumo dos dois agentes, sem dados pessoais. Diga se está
aprovado ou o que ainda falta.
