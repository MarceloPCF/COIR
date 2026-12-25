# data/

Tabelas de referência **públicas** e versionadas (ativos, aliases, corretoras, contratos futuros, feriados,
parâmetros fiscais com vigência). Nunca colocar aqui dados pessoais: esses ficam na pasta `COIR_DADOS`.

Origem e licença de cada grupo de tabelas (CVM e Banco Central sob ODbL): [`LICENCA_DADOS.md`](LICENCA_DADOS.md).

As tabelas da B3 não estão aqui (ADR 0006): cada computador as coleta para uso próprio e as grava na
pasta de dados do usuário, em `b3_local/atual/`. Veja "Tabelas da B3 (coleta local)" no fim deste arquivo.

| Arquivo | Uso | Colunas |
|---|---|---|
| `tolerancias.toml` | tolerâncias da comparação com o gabarito | `operacao`, `pm`, `mes` |
| `ativos.csv` | nome de pregão → ticker (comparado sem espaços e sem acentos; sufixos de governança removidos) | `nome_pregao`, `ticker` |
| `sufixos_especificacao.csv` | sufixos removidos do fim do nome de pregão (NM, N1, EDJ, ...) | `sufixo` |
| `opcoes_raiz.csv` | raiz de 4 letras → ativo-objeto (último recurso no exercício, depois da classe da linha e da abertura da série) | `raiz`, `ticker` |
| `classes_acao.csv` | classe → dígito do ticker (ON → 3, PN → 4, ..., UNT → 11) | `classe`, `digito` |
| `mercados_bovespa.csv` | tipo de mercado impresso → mercado normalizado | `tipo_mercado`, `mercado` |
| `contratos_futuros.csv` | raiz do contrato → mercado, multiplicador, moeda da cotação (BRL/USD), liquidação (FINANCEIRA/FISICA) e linha da apuração (indice, dolar, commodity), com vigência | `raiz`, `mercado`, `multiplicador`, `moeda`, `liquidacao`, `grupo`, `inicio`, `fim` |
| `contratos_futuros_cripto.csv` | o mesmo para os futuros de criptoativos (BIT, BTC, ETR, SOL), lido junto com o anterior; arquivo à parte porque as versões até a 3.2.2 não convertem a posição aberta. `fator_posicao`: por quanto a bolsa multiplicou as posições abertas quando o tamanho do contrato mudou, no `inicio` da linha | as de `contratos_futuros.csv` e `fator_posicao` |
| `selic_mensal.csv` | Selic acumulada no mês (% a.m.), para os juros de mora da DARF; só meses completos (a API devolve o mês corrente parcial), contíguos, 2 casas | `mes` (AAAA-MM), `taxa` |
| `dolar_quinzena.csv` | **gerado** (`python -m tools.referencias dolar`): dólar de compra (PTAX, Banco Central) do último dia útil da 1ª quinzena de cada mês, pelo mês de recebimento seguinte, para converter o dividendo de BDR no carnê-leão (RIR/2018 art. 119); a cotação tem de ser do mês anterior, até o dia 15; 4 casas | `mes` (AAAA-MM do recebimento), `data`, `compra` |
| `irpf_tabela_mensal.csv` | tabela progressiva mensal do IRPF (carnê-leão), uma linha por faixa e vigência; a faixa isenta tem alíquota 0 e a última faixa fica sem `ate` | `inicio`, `fim`, `ate`, `aliquota`, `parcela`, `fonte` |
| `trocas_ticker.csv` | ticker impresso que valia como outro até uma data | `ticker_impresso`, `ticker`, `ate` |
| `procedencia.csv` | categoria (`projeto`, `curadoria`, `norma`, `cvm` ou `bcb`), licença e fonte de cada arquivo desta pasta; em `eventos_cvm.csv`, a coluna `origem` de cada linha tem de ser da CVM. Arquivo novo sem linha aqui faz o teste falhar, e tabela da B3 nesta pasta também (`uv run python -m tools.procedencia`) | `arquivo`, `categoria`, `licenca`, `fonte` |
| `pacote.json` | formato do esquema de `data/` (4: sem as tabelas da B3), data da última coleta pública e os arquivos de cada fonte com a licença (o app usa pacote baixado de formato que conhece, de 2 a 4, e mais novo; as versões até a 3.1.9 recusam o 4 e continuam com as tabelas que têm) | `formato`, `data`, `fontes` |
| `saidas.csv` | o que houve com ativo que parou de negociar (incorporação, OPA...), curada, com fonte: o aviso da tela Eventos usa; não muda custo nem quantidade | `ticker`, `ultimo_negocio`, `situacao`, `destino`, `relacao`, `dinheiro_por_acao`, `confianca`, `fonte`, `observacao` |
| `eventos_cvm.csv` | **gerado**: os eventos dos documentos da CVM (formulário de referência e avisos aos acionistas): desdobramentos, grupamentos (fator = razão), bonificações e subscrições (fator em %), cisões com o ISIN emitido, com o documento em `referencia`, o custo atribuído da bonificação e `conferido_cotahist` (`sim` quando a data com foi fixada pela cotação: a do formulário de referência sempre, a do aviso que não a informa); nunca apaga. O evento que a coleta da B3 também traz é juntado pelo app | `emissor`, `isin`, `tipo`, `fator`, `data_com`, `aprovado_em`, `isin_emitido`, `preco`, `periodo`, `data_subscricao`, `origem`, `referencia`, `custo_atribuido`, `conferido_cotahist` |
| `eventos_excluidos.csv` | curadoria: eventos que não entram em proposta (o par grupamento + desdobramento que se anula, por exemplo), com o motivo e a fonte; vale para a CVM e para a coleta da B3 | `emissor`, `isin`, `tipo`, `fator`, `data_com`, `isin_emitido`, `motivo`, `fonte` |
| `valores_mobiliarios_cvm.csv` | **gerado** (`python -m tools.referencias cvm`): códigos de ação e unit em bolsa do formulário cadastral da CVM (2018 em diante), com o CNPJ, a razão social do cadastro de companhias abertas, a espécie e o último ano declarado. Completa o CNPJ e o tipo UNIT onde a B3 não diz e corrige o CNPJ do ticker antigo cujo código a B3 deu a outra empresa (ou a uma filial); o código de evento sem ticker no cadastro vai pela estrutura do ISIN, confirmada aqui; nunca apaga | `ticker`, `cnpj`, `razao_social`, `especie`, `visto_ate` |
| `fundos_cvm.csv` | **gerado** (`python -m tools.referencias cvm`): cotas de FII (informe mensal, 2016 em diante) e de Fiagro (os doze meses que a CVM mantém) negociadas em bolsa, por ISIN, com CNPJ, nome e tipo. O ISIN que dois fundos declararam fica de fora. Completa o CNPJ e o tipo FII (código + 11) onde a B3 não diz; nunca apaga | `isin`, `cnpj`, `nome`, `tipo`, `visto_ate` |
| `setores_cvm.csv` | **gerado** (`python -m tools.referencias setores`): setor de atividade de cada companhia (campo `SETOR_ATIV` do cadastro de companhias abertas da CVM), por CNPJ, com o texto da CVM; vale o registro ativo e, na mesma situação, o mais recente; companhia sem setor fica de fora; nunca apaga. A rosca da Carteira por setor usa (pelo CNPJ do Bens e Direitos) | `cnpj`, `setor` |
| `setores_grupos.csv` | curadoria: setor da CVM → grupo curto do COIR (15 grupos; a holding entra no grupo do setor dela), para a rosca da Carteira. Não usa a classificação setorial da bolsa. Setor que a CVM criar e que não estiver aqui aparece com o texto da CVM; o comando `setores` lista os que faltam | `setor_cvm`, `grupo` |
| `emissores.csv` | CNPJ curado à mão (emissor que falta no pacote público ou CNPJ a corrigir); vale por cima do gerado; CNPJ com dígito errado falha alto | `emissor`, `cnpj`, `razao_social`, `observacao` |

`irpf/<exercício>.yaml`: onde cada valor do COIR vai no programa IRPF daquele exercício (linhas da
ficha de renda variável por grupo, grupo e código de Bens e Direitos por tipo de bem, códigos de
rendimentos isentos, exclusivos e de imposto pago), com a fonte de cada seção. Exercício cujo
programa ainda não saiu fica com `provisorio: true` (o relatório avisa). Acompanha a versão do
COIR, não o pacote público: exercício novo pede revisão das fichas no código.

Os arquivos **gerados** saem das ferramentas públicas de `tools/referencias`, sem login. A coleta semanal
(GitHub Actions, no primeiro dia com pregão; se falhar, abre uma issue e tenta no dia seguinte;
`.github/workflows/referencias.yml`) busca só os dados abertos da CVM (`valores_mobiliarios_cvm.csv`,
`fundos_cvm.csv`, `setores_cvm.csv`) e do Banco Central (`selic_mensal.csv`, `dolar_quinzena.csv`). Ela não
consulta a B3 e falha se uma tabela `*_b3.csv` aparecer. Se algo mudou, abre um PR com o resumo e a data nova em `pacote.json`; ao juntá-lo, sai o pacote
que os programas instalados baixam. Mudança à mão em `data/` também precisa de data nova para chegar a eles:
`uv run python -m tools.referencias datar`. A coleta avisa, por uma issue, das tabelas mantidas à mão que
estão perto de vencer (calendário de pregões e fichas do IRPF: `... validade`). Não edite os gerados à mão:
corrija na tabela curada correspondente, que vale por cima.

`ativos.csv` e `opcoes_raiz.csv` vieram de `legacy/dados/` (v2.1.1). Na migração, nomes repetidos com dois
tickers ficaram com o primeiro, como a v2 fazia: `B TECH EQI ON` (JBDU3; descartado BLUT3), `B TECH EQI PN`
(JBDU4; descartado BLUT4) e `WILSON SONS ON` (WSON33; descartado PORT3). Corrigido: `WEG ON ED` → WEGE3
(a v2 tinha WEGE4).

Ativo sem cadastro não é chutado: a extração falha dizendo para atualizar as tabelas e, se continuar, mandar a nota pelo Suporte.

`selic_mensal.csv`: série 4390 do Banco Central (SGS), a mesma da consulta Selic do Sicalc. Para
atualizar, baixar `https://api.bcb.gov.br/dados/serie/bcdata.sgs.4390/dados?formato=csv` e manter só os
meses já encerrados; o carregamento recusa mês repetido, buraco na sequência e taxa com mais de 2 casas.

`irpf_tabela_mensal.csv`: transcrita da Lei 11.482/2007 art. 1º (incisos de cada ano, com as
alterações das Leis 11.945/2009, 12.469/2011, 13.149/2015, 14.663/2023, 14.848/2024 e 15.191/2025); cada linha
traz o inciso na coluna `fonte`. O carregamento recusa faixas sobrepostas, limites fora de ordem e
período sem a faixa isenta ou com mais de uma faixa aberta.

## Tabelas da B3 (coleta local)

O app consulta as páginas e os arquivos públicos da B3, sem login, e grava as tabelas em
`<pasta de dados>/b3_local/atual/` (ADR 0006). A consulta acontece ao importar notas, ao abrir o
programa quando a última coleta tem mais de alguns dias (pode ser desligada) e pelo botão da
tela Atualizações. Vão à B3 as listas gerais (cadastro de instrumentos, companhias e fundos listados) e
o código de 4 letras dos emissores que aparecem nas notas e nos relatórios de todos os titulares,
inclusive posições já encerradas. Nenhum CPF, quantidade ou valor sai do computador. Nome de pregão
desconhecido baixa o arquivo anual de cotações (COTAHIST) só do ano da nota.

As respostas brutas ficam em `b3_local/bruto/` com o SHA-256 de cada uma. A tabela nova é montada
numa pasta à parte, conferida e trocada de uma vez: falha no meio não muda a tabela em uso, e
"voltar à anterior" restaura a coleta passada. Tabela de histórico que encolhe ou tabela derivada
que cai mais de 20% de uma vez é recusada. Sem internet, o app abre com a última coleta boa.

| Arquivo | Uso | Colunas |
|---|---|---|
| `instrumentos_b3.csv` | **gerado**: ações, units, BDR, ETF e fundos do Cadastro de Instrumentos da B3, com ISIN; histórico (nunca apaga) | `ticker`, `isin`, `categoria`, `especificacao`, `emissor`, `nome`, `visto_desde`, `visto_ate` |
| `ativos_b3.csv` | **gerado**: nome de pregão da companhia + classe → ticker (por baixo de `ativos.csv`) | `nome_pregao`, `ticker` |
| `tipos_ativo_b3.csv` | **gerado**: UNIT, BDR, ETF, ETF_RF, FII e ação de lote especial pela categoria da B3 (por baixo de `tipos_ativo.csv`; fundo pela lista oficial da B3 em `emissores_b3.csv`, pelo COTAHIST ou pelo nome); sem tipo no cadastro, pelo COTAHIST. direito, recibo e bônus de subscrição (DIR, REC, BNS) viram DIREITO, nunca o tipo do papel; FI-Infra e FIP-IE da lista da B3 viram FUNDO_INFRA; FIP comum e FIDC ficam de fora: o motor isola o ativo | `ticker`, `tipo`, `observacao` |
| `nomes_pregao_b3.csv` | **gerado**: nome de pregão como a nota imprime -> ticker e período, do COTAHIST do ano de cada nota com nome desconhecido (baixado só quando falta) e da lista de ETF de renda fixa da B3; sem os sufixos do fim; usado depois de `ativos.csv`, pela data do negócio; nunca apaga | `nome_pregao`, `ticker`, `desde`, `ate`, `tipo` |
| `opcoes_raiz_b3.csv` | **gerado**: raiz de opção → ativo-objeto, só raiz com um objeto (por baixo de `opcoes_raiz.csv`) | `raiz`, `ticker` |
| `eventos_b3.csv` | **gerado**: desdobramentos, grupamentos (fator = razão), bonificações e subscrições (fator em %), cisões com o ISIN emitido; data com; nunca apaga. O evento que as duas fontes trazem está nos dois arquivos, cada um com a sua `origem`; o app junta | `emissor`, `isin`, `tipo`, `fator`, `data_com`, `aprovado_em`, `isin_emitido`, `preco`, `periodo`, `data_subscricao`, `origem`, `referencia`, `custo_atribuido` |
| `emissores_b3.csv` | **gerado**: CNPJ e razão social de cada emissor (companhias e fundos FII, Fiagro, ETF, FI-Infra e FIP-IE da B3; o FIP comum fica de fora), para o Bens e Direitos do IRPF; histórico por emissor e CNPJ (o CNPJ de um fundo pode mudar; vale o visto por último); nunca apaga | `emissor`, `cnpj`, `razao_social`, `tipo`, `visto_desde`, `visto_ate` |
| `proventos_b3.csv` | **gerado**: proventos em dinheiro de cada companhia (dividendo, JCP, rendimento) com data de aprovação, data com, pagamento e valor bruto por ação; a data de aprovação é o crédito do JCP (ano da declaração). A B3 só lista os pagos nos últimos meses (desde mai/2025 na primeira coleta); nunca apaga | `emissor`, `isin`, `tipo`, `valor`, `aprovado_em`, `data_com`, `pagamento`, `referente` |
| `proventos_historico_b3.csv` | **gerado**: JCP da aba "Proventos em dinheiro" de cada companhia desde 2016, com classe (ON, PN, UNT...), data de aprovação, data com e valor bruto por ação; a B3 não publica ali o pagamento nem o ISIN: o JCP da movimentação casa por empresa, classe, valor e a data com mais recente antes do pagamento; cobre os anos que `proventos_b3.csv` não alcança; nunca apaga | `emissor`, `classe`, `tipo`, `valor`, `aprovado_em`, `data_com` |
