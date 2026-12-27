# Regras fiscais — renda variável pessoa física (base para coir/engine)

Situação em 05/10/2026. A MP 1.303/2025 caducou (Câmara, 08/10/2025): regras de renda variável seguem as
anteriores. Novidade vigente desde 01/01/2026: Lei 15.270/2025 (dividendos e IRPF mínimo).
Toda regra aqui vira parâmetro com vigência + teste. Confiança: A = alta, M = média (confirmar), ? = decisão do usuário.

| # | Regra | Implementação | Fonte | Conf. |
|---|-------|---------------|-------|-------|
| R1 | Operações comuns (ações, units, ETF, BDR, opções, futuros, termo): 15% sobre ganho líquido mensal | Categoria COMUM, base única com subtotais por mercado | IN RFB 1.585/2015 | A |
| R2 | Day trade: 20%; prejuízo só compensa com ganho DT | Categoria DAY_TRADE; excedente de quantidade vira COMUM | IN RFB 1.585/2015 | A |
| R3 | FII/Fiagro: 20%; sem isenção 20 mil; prejuízo só com ganho FII | Categoria FII (não existe no v2.02) | IN RFB 1.585/2015 | A |
| R4 | Isenção: vendas de AÇÕES no mercado à vista ≤ R$ 20.000 no mês (todas as corretoras/contas do CPF) | Soma do valor **bruto** de todas as vendas de ações do titular no mês, em qualquer modalidade (comum, fracionário, day trade, exercício, liquidação de termo, leilão de fração), excluídos units (R4a), ETF, BDR, FII, direitos e o lote isento de PME (IN 1.585 art. 67 §3º); a isenção alcança só o ganho das vendas comuns à vista (art. 59 §2º I e IV). Critério do COIR, leitura literal da lei ("valor das alienações"; a IN admite as duas leituras) (parecer de 12/11/2026, seguido pelo usuário); parâmetro `day_trade_na_soma_limite = true`; a leitura contrária (SC Cosit 145/2021 §13, por analogia) fica registrada | Lei 11.033/2004 art. 3º I; IN RFB 1.585/2015 art. 59 I e §2º, art. 67 §3º; CTN art. 111 II | A (leitura literal); M (mérito, sem norma expressa) |
| R4a | Units NÃO entram na isenção | Parâmetro `units_na_isencao = false` | decisão do usuário (05/10/2026) | A |
| R5 | Prejuízo de mês isento continua compensável | Parâmetro `prejuizo_mes_isento_compensavel = true` | Lei 8.981/1995 art. 72 §4º; Manual MIR 2026; decisão do usuário (14/10/2026) | A |
| R6 | IRRF 0,005% s/ vendas comuns (dispensado se ≤ R$ 1; não incide no exercício nem em PME) e 1% s/ ganho de DT | Ler da nota; os dois abatem o imposto total do mês (o de DT consumido primeiro); saldo aos meses seguintes do ano; em dezembro, o de 0,005% vai para a declaração anual e o de DT só restituição | Lei 9.959/2000 art. 8º §§4º, 5º e 8º; IN RFB 1.585/2015 arts. 63 §§8º e 9º e 65 §§8º, 9º e 12; P&R IRPF 2026 perguntas 714 e 715; a página "Retenções" da RFB (19/11/2025) restringe o DT ao imposto de DT: divergência de orientação registrada | M |
| R7 | Custo de aquisição inclui corretagem, emolumentos e taxas; na venda os custos reduzem a alienação | Rateio proporcional ao valor da operação na nota; a taxa de custódia fica fora (parâmetro `custodia_no_custo = false`, decisão de 10/11/2026). A Tarifa de Transferência de Ativos da B3 (desde 01/08/2025, 0,0026% de cada operação, de compra e de venda) é custo dedutível, mas não incide no day trade: a da nota vai só às partes comuns do dia (operações inteiras, excedentes do day trade e exercícios), pelo valor; nota só com day trade e a tarifa: fica fora, com aviso (parâmetro `tta_fora_do_day_trade`, parecer de 08/12/2026, decisão do usuário). Casos em `tests/fiscal_cases/test_tarifa_transferencia.py` | SC Cosit 227/2018 §§17-18; IN RFB 1.585/2015 art. 56 §§3º e 4º; P&R IRPF 2026 pergunta 708 (RIR/2018 art. 841 §2º); Ofício Circular B3 025/2025-VPC | A |
| R8 | Bonificação: soma quantidade com custo atribuído; desdobramento/grupamento: só quantidade; redução de capital com restituição reduz o custo. Dinheiro junto de incorporação, por resgate de ações (PETZ3 -> AUAU3): o custo é repartido pelo valor atribuído pela companhia, a parte da ação resgatada sai por `REDUCAO_CAPITAL` na data ex (o valor é esse custo, não o dinheiro) e o resgate é alienação fora de bolsa, no GCAP, fora da apuração mensal (SC Cosit 37/2020; critério de rateio é inferência, confiança média; decisão delegada ao especialista em 07/11/2026). Incorporação/fusão/cisão/conversão: o custo das ações entregues vai para as recebidas na proporção da assembleia, sem resultado (cisão: percentual divulgado pela companhia, sobre o custo de antes do evento; sem percentual, bloqueia); incorporação de ações (art. 252): custo mantido, com aviso da divergência da RFB (parâmetro `incorporacao_acoes_tratamento`); ajuste de série de opção pela B3: sem efeito fiscal (código e quantidade mudam, custo e vencimento ficam); fração vendida em leilão: alienação pelo PM no mês do crédito, entra no limite de isenção (parâmetro `leilao_fracao_isentavel`). Data do evento: data ex | evento_corporativo na linha do tempo do ativo (tela 7) | IN RFB 1.585/2015 art. 58 caput, §§6º, 7º e 8º (restituição de capital), art. 60 §2º; P&R IRPF 2022 pergunta 578 (substituição de ações; não consta das edições 2024 e 2026; incorporação de ações); SC Cosit 224/2014 (divergência); SC Cosit 37/2020 (resgate); Lei 6.404 arts. 227-229 e 252 | A |
| R8a | Evento que não fecha com a posição é recusado, com o que fazer, em vez de virar resultado ou custo perdido | Evento que zera a quantidade e deixa custo sobrando (mais de R$ 0,01); bonificação, desdobramento e redução de capital lançados como compra em posição vendida; custódia inicial comprada numa conta e vendida em outra (lançar só o líquido, critério do COIR de 27/12/2026); evento de direito de subscrição em ativo que não é direito. O ativo fica isolado até a correção | critério do COIR (parecer de 24/12/2026); casos em `tests/fiscal_cases/test_evento_zera_posicao.py` | A |
| R8b | Evento com venda a descoberto na data com. Desdobramento, grupamento e bonificação na mesma ação: muda a quantidade devida ao doador (V ou C sem valor), a receita da venda não muda e o resultado sai na recompra. A bonificação devida entra sem valor mesmo com custo atribuído, que é do acionista (IN RFB 1.585/2015 art. 58 §1º). A fração devida é truncada, para que toda a receita vire resultado na recompra; o usuário confere no contrato de empréstimo. Nunca entra sozinho, nem na conta comprada, quando outra conta do titular está vendida no ativo: pode ser nota ou transferência que falta. Cisão, subscrição, outra classe, restituição de capital e resgate: só aviso, por falta de norma | IN RFB 1.585/2015 arts. 58 e 76; Lei 13.043/2014 art. 9º (até 2025); Lei 15.265/2025 art. 29 §§1º a 3º. Nenhuma fala desses eventos na posição vendida: o lançamento sem valor e o truncamento são critério do COIR (parecer de 25/12/2026); casos em `tests/fiscal_cases/test_evento_em_venda_a_descoberto.py` | M |
| R8c | Titular comprado numa conta e vendido a descoberto em outra: os eventos das contas entram somados sobre a posição líquida do CPF, sem resultado e sem depender da ordem. A soma que daria ações a uma posição vendida é recusada (falta o evento da outra conta). A venda abate antes as ações próprias, com resultado no mês da venda; a Lei 15.265/2025 art. 29 §§2º e 3º trata a venda de ações emprestadas à parte, na recompra ou na liquidação: o total é o mesmo, muda o mês | custo médio por CPF, IN RFB 1.585/2015 art. 58 caput; critério do COIR (parecer de 25/12/2026); casos no mesmo arquivo e em `tests/property/test_evento_nas_contas.py` | M |
| R9 | Exercício de opções: prêmio integra custo (titular de call) / valor de venda (lançador de call); casos simétricos para put | Vincular opção, ativo-objeto e negócio de exercício; 4 casos com exemplo. A nota traz só o código da opção + "E" (ex.: KLBNO193E), às vezes + classe; ativo-objeto = 4 letras + classe (ON→3, PN→4, PNA→5, PNB→6, UNT→11); sem classe: classe da abertura da série, depois opcoes.csv | IN RFB 1.585/2015 | M |
| R10 | Opção que vira pó: prêmio pago = perda (titular); recebido = ganho (lançador) no vencimento | Evento automático de vencimento (data como parâmetro, não "hoje") | IN RFB 1.585/2015 | A |
| R11 | Futuros: resultado no encerramento ou liquidação da posição = soma dos ajustes desde a abertura − custos; encerramento parcial pelo preço médio; day trade no dia | Ajustes da posição aberta acumulados por contrato e realizados no encerramento ou vencimento | Lei 11.051/2004 art. 32 (caput e §2º II); IN RFB 1.585/2015 art. 61; P&R IRPF 2026 pergunta 728 | A |
| R12 | DARF código 6015; vencimento último dia útil (bancário) do mês seguinte; valor < R$ 10 acumula, inclusive para o ano seguinte | `data/feriados.csv` (o último dia útil do ano não é útil: Res. CMN 4.880/2020 art. 3º) + acúmulo | RIR/2018 art. 915; Lei 9.430/1996 art. 68 caput e §1º | A |
| R13 | Atraso: multa 0,33%/dia limitada a 20% + juros Selic (do mês seguinte ao vencimento até o mês anterior ao pagamento + 1% no mês do pagamento) | `data/selic_mensal.csv` (BCB SGS 4390) | Lei 9.430/1996 art. 61 | A |
| R14 | Dividendos > R$ 50 mil/mês da mesma PJ: IRRF 10% sobre o total; IRPFM para renda anual > R$ 600 mil | Registrar IRRF do provento; relatório informativo (IRPFM fora do escopo v3.0) | Lei 15.270/2025 | A |
| R15 | JCP: IRRF exclusivo 15% até 31/12/2025; 17,5% para JCP pago ou creditado desde 01/01/2026 | Provento com IRRF; alíquota com vigência | LC 224/2025 | A |
| R16 | Rendimentos de FII e Fiagro isentos se o fundo cumpre os requisitos; sem eles, IRRF de 20% na fonte, exclusivo | O usuário marca na tela Proventos o fundo sem isenção, com período (pela data do pagamento) e motivo (10% das cotas, pessoas ligadas, cotistas, fora de bolsa, outro); o rendimento do fundo marcado, o do Fiagro antes de 11/06/2021 (`fiagro_rendimento_isento`) e o da linha da B3 com retenção (quantidade x preço acima do líquido) vão para a exclusiva, código 06, pelo líquido e com o CNPJ do fundo (linha `rendimento_fii_nao_isento`); o IRRF (`aliquota_irrf_rendimento_fii`) não vai para outra ficha. Retenção diferente de 20%: aviso. Fundo marcado e pago sem retenção: só aviso do IR que devia ter sido retido, sem DARF. A declaração lembra os requisitos (`fii_isencao_minimo_cotistas`) e quando verificá-los. Casos em `tests/fiscal_cases/test_fii_nao_isento.py` | Lei 11.033/2004 art. 3º III e §§1º a 4º (alt. Lei 14.130/2021 e Lei 14.754/2023); Lei 8.668/1993 arts. 17, 19 II, 20-C e 20-F; IN RFB 1.585/2015 arts. 35 §1º e 40 §2º; PN Cosit 1/2002; Manual MIR; parecer de 01/12/2026, seguido pelo usuário | A (exclusiva, líquido, IRRF definitivo); M (código 06, CNPJ do fundo, sem DARF); B/M (exercício 2027, provisório) |
| R17 | Fichas/códigos da DIRPF mudam por ano | Mapeamento por ano em `data/irpf/<ano>.yaml` | programa IRPF do ano | revisar anualmente |
| R18 | Termo: custo/alienação pelo preço a termo; ganho apurado na liquidação/encerramento (operação comum). Venda a termo: a alienação se dá na liquidação (vencimento ou antecipada), com ganho = preço a termo - custos da venda - custo médio da posição na abertura do dia da liquidação (coberto e descoberto dão a mesma conta); nunca isento; o valor bruto entra na soma do limite do mês da liquidação | Contrato a termo vinculado à liquidação (pregão + prazo, no pregão seguinte se não útil); na liquidação, as compras a termo do dia entram antes das vendas a termo; linha "Mercado a termo"; sem ações para entregar o motor para; até a liquidação as ações vendidas a termo ficam na carteira, com linha própria; compra à vista e venda a termo no mesmo pregão e corretora: aviso de possível operação conjugada (renda fixa, art. 47 I b), apurada como termo. Liquidação antecipada (total ou parcial): lida da linha "Liquidação Termo" da movimentação da B3 (data da entrega, não do pedido; cada parte com o preço a termo e os custos da nota na proporção); sem ela, a data informada pelo usuário em Cadastros › Termo (27/12/2026) e, sem nenhuma, o vencimento, com aviso sempre na venda a termo e, na compra, só se houve venda à vista do ativo no prazo do contrato (parecer de 17/11/2026; o aviso só pelo vencimento em outro ano saiu em 16/12/2026). Posição que já estava vendida no fim do pregão da compra a termo, sem a linha da B3: aviso próprio quando a data pode mudar o mês ou a compra que fechou a posição (16/12/2026). Contrato = negócios da mesma corretora, ativo, lado, pregão e vencimento, somados: um aviso só, e o casamento com a linha da B3 é pela soma. A parte antecipada que a B3 não liga a um negócio vai na proporção da quantidade (critério do COIR, parecer de 16/12/2026). Venda à vista que deixou a posição vendida antes da liquidação de uma compra a termo sem a linha da B3: continua o vencimento (sem palpite da data), e o aviso fica forte, com o resultado em jogo e o mês provável da liquidação antecipada (1 a 3 dias úteis depois da venda); liquidação antecipada lida da B3 que cai no mês seguinte ao da venda: o resultado fica na data da liquidação (art. 62 I). Decisões do usuário de 18/11/2026, seguindo o especialista. Termo de cota de FII: a categoria é a do FII (20%, prejuízo só com FII), na compra e na venda, como em qualquer alienação de cota em bolsa (parecer de 24/12/2026; `test_termo_fii.py`). Casos em `tests/fiscal_cases/test_venda_a_termo.py` e `test_termo_liquidacao_antecipada.py` | IN RFB 1.585/2015 arts. 47 I b, 58, 59 I e §2º IV, 62 II e III e 63 III a; RIR/2018 art. 848; parecer de 13/11/2026 | A no momento e na isenção; M no PM da data da liquidação e na soma do limite |
| R19 | Direito, recibo e bônus de subscrição (de ação ou de cota de FII): 15% (20% em day trade), sem isenção e fora da soma do limite de R$ 20 mil; o direito recebido sem nota de compra entra com custo zero | Tipo `DIREITO` (tabela de tipos pela especificação DIR/REC/BNS do cadastro e do COTAHIST, antes do tipo do papel); categoria COMUM ou DAY_TRADE, nunca FII; parâmetro `direito_recebido_custo_zero` | SC Cosit 145/2021 e 166/2021 (ementas oficiais); IN RFB 1.585/2015 arts. 58 §7º (custo zero por analogia), 59 e 65; recibo: posição B do parecer de 09/11/2026, seguido pelo usuário | A (alíquota e limite); M (custo zero); B (recibo) |
| R20 | FI-Infra e FIP-IE/FIP-PD&I: ganho de pessoa física com alíquota zero, em bolsa ou fora; fora da apuração mensal, do limite de R$ 20 mil e do DARF; prejuízo não compensa outros ganhos | Tipo `FUNDO_INFRA` só pela lista de fundos da B3 (typeName FI-INFRA e FIP IE em `emissores_b3.csv`), nunca pelo nome; vai para a lista à parte da apuração (`exclusiva`, com o tipo); DIRPF: ganho em Tributação exclusiva, código 06; cotas em Bens 07.10 (FI-Infra) e 07.07 (FIP-IE), CNPJ do fundo; rendimento distribuído (linha "Rendimento" da B3) em Tributação exclusiva, código 06, pelo líquido, FI-Infra e FIP-IE em linhas próprias (`rendimento_fundo_infra` e `rendimento_fip_ie` no mapa do exercício), com aviso quando preço x quantidade mostra retenção; amortização reduz o custo (proposta de redução de capital); sem a retenção de 0,005% | Lei 12.431/2011 art. 3º §1º I b, §§2º e 2º-A; Lei 11.478/2007 art. 2º §§1º I, 2º e 3º; IN RFB 1.585/2015 art. 16 §2º; IN RFB 1.585/2015 arts. 33 (§8º: sem retenção), 34, 63 e 64; Manual MIR; P&R IRPF 2026 perguntas 736 e 738; pareceres de 09/11/2026 | A (alíquota, retenção do FIP-IE, rendimento do FI-Infra na 06, números 07.07 e 07.10 conferidos no programa); M (prejuízo, retenção do FI-Infra, ficha do rendimento do FIP-IE, amortização do FI-Infra) |
| R21 | Direito, recibo ou bônus de subscrição comprado que vence sem exercício nem venda: o custo pago, com corretagem e emolumentos, vira perda em operações comuns na data do fim do prazo de exercício; fora do limite de R$ 20 mil; o recebido sem custo não dá resultado | Evento `DIREITO_NAO_EXERCIDO` (sem valor): proposto pela baixa "não exercido" da movimentação da B3, com a data do fim do prazo de subscrição do pacote da B3 (a data de subscrição; sem ela, o fim do período de negociação; nunca depois da baixa) ou a da baixa; parâmetro `direito_vencido_data` (`fim_do_prazo` ou `baixa_b3`); baixa o menor entre a quantidade e a posição, com aviso se sobrar posição; sem quantidade (a linha da B3 vem sem ela), baixa todo o saldo | IN RFB 1.585/2015 art. 60 §3º (analogia com a opção que vira pó), arts. 56 §3º, 58 e 64; SC Cosit 166/2021; Lei 6.404 art. 171 §4º; P&R IRPF 2026 pergunta 727; parecer de 09/11/2026, seguido pelo usuário | M (sem norma específica) |
| R22 | Direito de subscrição exercido: o custo das ações (ou cotas) subscritas é o valor pago mais o custo médio dos direitos usados, comprados ou recebidos (estes a zero); o exercício não é alienação: sem resultado, fora do limite de R$ 20 mil e sem IRRF; o recibo de subscrição é ativo próprio até virar ação, e a conversão leva o custo inteiro, sem resultado; o direito recebido entra no custo médio dos direitos na data do crédito | Evento `DIREITO_RECEBIDO` (custo zero, na data do crédito da B3), evento `EXERCICIO_DIREITO` (os direitos saem pelo custo médio e o recibo ou a ação entra pelo valor pago mais esse custo; direitos fora da posição entram a zero, com aviso) e incorporação de natureza `RECIBO_SUBSCRICAO` (recibo -> ação, 1 para 1); propostos pelas linhas "Direito de Subscrição", "Recibo de Subscrição" e "Atualização" (com a quantidade do recibo) da movimentação da B3; sem o crédito lançado, a venda do direito recebido continua entrando a custo zero na própria venda, com aviso quando há direitos comprados; direito e recibo fora das tabelas têm o tipo pelo final do código (1, 2, 9 e 10); a ação que entra pela conversão do recibo vai para o lote tributado, mesmo de companhia que teve a isenção de PME (até 2023): quem subscreveu ação de PME dentro da janela usa a Subscrição simples, que marca o lote isento (critério conservador: nunca reduz imposto) | Lei 7.713/1988 art. 16 caput, §2º e §4º; IN RFB 1.585/2015 art. 58 caput, §§4º, 6º e 7º, e art. 60 II a e §1º (analogia com a opção de compra exercida); Lei 6.404/1976 art. 171; SC Cosit 145/2021 e 166/2021; parecer do especialista de 13/11/2026 | A (custo do direito nas ações, conversão do recibo, data do crédito); M (custo zero do recebido, datas da etapa do recibo) |
| R23 | Cota de FIP comum e de FIDC vendida em bolsa por pessoa física: não é ação, fica fora da soma do limite de R$ 20 mil e sem isenção. FIP comum: ganho líquido a 15% (20% em day trade), na categoria comum. Amortização de FIP: até 2023 reduz o custo e só o excedente é rendimento; desde 2024 só a parcela custo x amortização / valor patrimonial devolve custo, e o restante é rendimento com IRRF de 15%, definitivo. FIDC: sem norma expressa para a venda em bolsa | Tipos `FIP` e `FIDC`, só pela lista de fundos da B3 (FIP que não é de infraestrutura; lista de FIDC). FIP apurado como ETF ou BDR (parâmetro `fip_venda_bolsa`); antes da vigência do parâmetro o ativo fica isolado. Amortização: evento de redução de capital, proposto pela linha "Amortização" da B3; o usuário lança a parcela de custo do informe do administrador; com o valor inteiro o custo cai até zero (custo menor, imposto maior: nunca a menos), com aviso (`fip_amortizacao_custo`); acima do custo, o custo vai a zero e o excedente é rendimento tributado na fonte, só avisado. Venda de FIP desde 2024: aviso de que o come-cotas (Lei 14.754 art. 26) aumentaria o custo e o COIR não tem o dado. FIDC: isolado por desenho, com motivo próprio (`fidc_venda_bolsa = isolar`; `ganho_liquido` apura a 15%, a prática de mercado). Rendimento de FIP e FIDC na movimentação: só listado, com aviso (tributado na fonte pelo administrador). Bens e Direitos: FIP no 07.06 (FIP entidade de investimento), com aviso para usar o 07.01 se o fundo tiver come-cotas (ver Declaração anual); FIDC sem código no mapa (declarar à mão). Casos em `tests/fiscal_cases/test_fip_fidc.py` | IN RFB 1.585/2015 art. 32 §§1º a 3º, art. 16 I a e art. 18 §2º; Lei 11.312/2006 art. 2º; Lei 14.754/2023 arts. 17, 24, 26, 32 I e 46; Lei 11.033/2004 art. 3º I; Lei 8.981/1995 art. 72 §4º; SC Cosit 145 e 166/2021; parecer de 13/11/2026 | A no limite e na venda de FIP; M na amortização e na compensação; B no FIDC |

## Outros custos dedutíveis (aba BTC_Outros do v2)
Lançamento manual mensal que reduz o resultado do mês, como no v2.02. BTC como operação está fora do escopo.

Parecer do especialista e decisões do usuário (08/11/2026):
- **Remuneração paga ao doador:** não dedutível por pessoa física (SC Cosit 42/2020; o art. 19 §2º da Lei 15.265/2025
  segue tratando-a como despesa só no lucro real). O COIR só avisa, porque o valor é digitado à mão.
- **Corretagem e emolumentos do tomador:** até 2025, custo da operação (Lei 13.043/2014 art. 9º par. único; IN 1.585
  art. 76 par. único). Desde 2026 a Lei 15.265 revogou essa frase; decisão: manter pela regra geral (IN 1.585 art. 56 §3º).
- **Tarifas da B3:** tratadas como emolumento (inferência; nenhuma norma usa o termo).
- **Mês:** o da recompra, ou o da liquidação do empréstimo sem recompra (Lei 15.265 art. 29 §§2º a 4º); estender ao custo é
  inferência.
- **Mês de ganho isento:** o custo reduz primeiro o isento; só o que sobra reduz o resultado (decisão do usuário: sem isso, o
  ganho ficaria isento e o custo ainda viraria prejuízo compensável).
- **Doador:** não lança nada; a remuneração tem IRRF definitivo (Lei 15.265 art. 19 caput e §4º I).
- **A conferir:** a íntegra da SC 42/2020 e o P&R IRPF 2026 foram lidos em 10/11/2026 (docs/normas/); o PDF da SC confirma a ementa; as leis foram lidas em compiladores.

## Oferta pública (IPO e follow-on; parecer do especialista, 08/11/2026)
A compra em oferta não aparece em nota de corretagem e entra como `OFERTA_PUBLICA`: o custo é o valor
efetivamente pago, com preço médio ponderado, sem resultado e sem IRRF (IN RFB 1.585/2015 art. 58
caput). Pode abrir posição de ativo ainda sem nota. O lock-up não muda imposto nem custo. A data é a da
liquidação (sem norma expressa; recomendação do especialista). A negociação pode começar antes da
liquidação: a venda que deixaria a posição vendida, até 7 dias antes da data da oferta (critério do COIR, sem
norma; parâmetro `janela_liquidacao_oferta_dias`), faz a compra entrar no dia dela, e o ganho fica no mês do
pregão da venda (decisão do usuário de 08/11/2026). Posição vendida há mais tempo falha alto, como na
subscrição, em vez de zerar a posição e perder o ganho. A oferta de PME
elegível grava a isenção (IN 1.585 art. 67 I; `data/isencao_pme.csv`).

Subscrição e bonificação do pacote público que entregam outra classe creditam a classe emitida; a bonificação
noutra classe (`NaturezaEvento.OUTRA_CLASSE`) pode abrir posição. Bonificação entra em "Lançar as seguras" só
com o custo por ação lido do comunicado da companhia na CVM (`cvm_ipe`), mostrado antes de lançar (Lei 9.249
art. 10 §1º; IN 1.585 art. 58 §1º).

## Decisões da validação do gabarito (F1, 14/10/2026)
Respostas do usuário aos pontos do `resumo.md`. Onde o gabarito difere da regra por desenho, a comparação
da F4 trata como divergência conhecida, nunca ajusta o motor para bater.

- **PM global por titular (R7/R8):** para apuração e declaração vale o PM do titular somando todas as
  corretoras/contas. A tela também mostra o PM por corretora/conta. O gabarito calcula por papel + conta,
  então diverge por desenho quando o mesmo ticker está em mais de uma conta.
- **Opções lançadas (R9/R10):** resultado apurado no mês do encerramento/vencimento, não no do pregão, como
  no gabarito. Confirmado pelo usuário; revisar com o `especialista-fiscal-b3` na F4.
- **IRRF dispensado (R6):** IRRF ≤ R$ 1,00 não retido (o PDF não o desconta) não vira crédito a deduzir; só
  conta o que foi efetivamente retido (a BTG acumula no mês e retém quando o total passa de R$ 1,00). O
  gabarito registra esses valores: divergência conhecida.
- **Prejuízo em mês isento (R5):** em aberto para a F4. O gabarito o exclui do resultado (ex.: fracionário
  06/2008). R5 (P&R IRPF) diz que continua compensável; uma resposta de IA consultada pelo usuário diz o
  contrário, sem fonte primária. Decidir com o `especialista-fiscal-b3` e a pergunta da edição vigente do
  P&R IRPF antes de implementar; enquanto isso, parâmetro configurável.
- **Isentos zerados de 2021 em diante:** correto. **Custódia inicial vazia:** correto (histórico começa
  zerado em 2008).
- **Outros custos dedutíveis (BTC_Outros):** o usuário não os lançou. Verificar nas fases de telas se a
  outros sistemas de IR têm equivalente (`docs/referencias/`); sem equivalente, não implementar.

## Decisões da validação da extração (F2, 14/10/2026)
- **Termo (R18), regra do usuário:** durante o contrato, as ações compradas a termo ficam numa posição
  separada (como na B3); na liquidação (vencimento ou antecipada), quando o contrato é pago e as ações
  são recebidas, entram na carteira à vista e o PM se junta ao da posição existente. A nota deixa a
  compra fora do líquido ("Operações à termo"); o prazo (dias) fica na operação extraída. O gabarito v2
  soma na data do pregão: diferença de PM esperada entre pregão e liquidação. Decisão do usuário
  (14/10/2026): data da liquidação = data do pregão + prazo do contrato; os custos da nota de compra
  (corretagem, emolumentos, taxa de termo) entram no custo das ações liquidadas. Validar com o
  `especialista-fiscal-b3` na F4.
- **ETF de renda fixa (ex.: B5P211):** tributação exclusiva na fonte (Lei 13.043/2014 art. 2º §4º). Na
  venda em bolsa, retém a instituição que paga o ganho ao investidor; o administrador só retém no
  resgate e na distribuição (art. 4º I e II). Registrar a posição e o custo, mas fora da apuração
  mensal e do DARF; vai para a DIRPF como rendimento de tributação exclusiva. Tipo `ETF_RF` em `data/`.
  O COIR não calcula esse imposto: a alíquota é do fundo e muda com o prazo médio da carteira (25%, 20%
  ou 15%, art. 2º I a III).
- **Transferência de custódia entre corretoras do mesmo titular:**
  evento próprio que move quantidade e PM de uma conta para outra, sem resultado. A nota continua na
  corretora que a emitiu; a planilha v2 relabelava as notas.
- **Opção flexível (BTG):** fica para uma versão seguinte à v3.0 (parser do layout "Mercadoria: FCA"
  e operação de opção flexível); na v3.0 a extração reconhece e avisa.

## Decisões da F4 (motor fiscal, 14-15/10/2026)
Respostas do usuário e pareceres do `especialista-fiscal-b3`; todos os valores estão em
`data/parametros_fiscais.csv` com vigência e fonte, e os casos em `tests/fiscal_cases/`.
- **Regra geral (15/10/2026):** a norma oficial prevalece sobre preferência do usuário; havendo
  divergência ou ambiguidade, o usuário é consultado antes de aplicar.
- **Day trade:** casamento pela ordem dos negócios (IN 1.585 art. 65 §3º: 1ª compra com a 1ª venda),
  que é a ordem cronológica. A nota não traz horário; a corretora, que o tem e retém o IRRF de 1%,
  marca os negócios de day trade com "D". Vale a marcação D quando cobre o day trade do dia (quantidade
  D de compra e de venda maior ou igual à menor das duas no dia). A corretora pode marcar a linha
  inteira de um negócio que só em parte fechou no dia: 500 D x 200 D são 200 de day trade e 300 comuns
  (IN 1.585 art. 65 §§1º a 3º). Sem marcação ou com marcação insuficiente (aviso), vale
  a ordem impressa nas notas do dia (número da nota e linha). Parâmetro `day_trade_criterio`
  (decisão do usuário de 25/10/2026, parecer do especialista; antes, só a ordem impressa). O
  excedente vira comum pelo preço do próprio negócio. Substitui a "média do dia". Antes de
  28/07/2010 também só conta na mesma corretora: a operação iniciada numa instituição e encerrada
  em outra, com liquidação física, não era day trade (IN SRF 25/2001 art. 31 §6º; IN RFB 1.022/2010
  art. 54 §6º, redação original; parecer do especialista de 16/11/2026, que substitui a leitura
  anterior). Exercício de opção não é day trade
  (IN 1.585 art. 65 §13). Day trade de FII fica na categoria FII. Sem compensação entre comum e day
  trade (Lei 9.959/2000 art. 8º §§6º e 7º).
- **IRRF:** saldo único (0,005% e 1%) abate o imposto total do mês; o saldo passa aos meses
  seguintes do ano e não passa para janeiro. Em dezembro, o de 0,005% vai para a declaração anual
  (IN 1.585 art. 63 §8º III) e o de day trade só pode ser pedido em restituição (art. 65 §§9º e
  12 II; P&R 715), como em R6. Só conta o IRRF impresso na nota.
- **IRRF por ficha do IRPF (decisão de 16/10/2026: separar só na declaração):** a DARF continua no
  saldo único (a lei e a IN não separam o IRRF de FII; Lei 11.033/2004 art. 2º §7º). As fichas do
  programa (comuns/day trade e FII) recebem o IRRF que cada uma consumiu nesse saldo, mais o
  retido nela que sobrou; os saldos de dezembro das fichas somam o saldo único (sem uso duplo).
  - Ordem de consumo: comuns usa o day trade, o 0,005% dela e depois o de FII; FII usa o 0,005%
    dela, o de comuns e, só se faltar, o day trade (vira aviso: a ficha FII não tem essa linha).
  - O 0,005% de uma nota mista é repartido pelas vendas comuns de cada ficha (sem day trade nem
    venda por exercício), por titular, corretora, conta e mês; o centavo residual fica em comuns.
  - "Imposto pago (calculado)": o a pagar do mês quando a DARF que o cobriu (inclusive acumulada
    abaixo de R$ 10) já foi emitida.
- **Exercício de opção:** o ganho da venda de ações por exercício nunca é isento (IN 1.585 art. 59
  §2º IV). O valor dessa venda entra na soma do limite das demais vendas (decisão de 15/10/2026,
  abaixo).
- **Decisões de 15/10/2026 (especialista + usuário, norma oficial primeiro):**
  - IRRF de day trade abate o imposto total do mês (leitura da lei, da IN e do P&R 714); o de day
    trade é consumido primeiro, porque o saldo dele em dezembro só pode ser pedido em restituição.
  - Venda por exercício (e na liquidação de termo): ganho sempre tributável; o valor entra na
    soma do limite (leitura literal; desde 12/11/2026 o day trade também entra, R4).
  - Futuros no encerramento (Lei 11.051/2004 art. 32), encerramento parcial pelo preço médio.
  - Units fora da isenção: coincide com a RFB (SC Cosit 145/2021: só "ativos da espécie ações").
  - Venda a descoberto: resultado na recompra (IN RFB 1.585/2015 art. 76; Lei 13.043/2014 art. 9º
    até 2025; Lei 15.265/2025 art. 29 §§1º, 2º e 4º desde 2026); limite de isenção do mês da venda
    (critério do COIR, leitura A1; correção da fonte pelo parecer do especialista de 19/11/2026).
    Vendas a descoberto em meses diferentes antes da recompra: o resultado da recompra se reparte
    entre os meses das vendas na proporção da quantidade vendida a descoberto em cada mês (com a
    receita média), e cada parte é isenta ou tributada pelo limite do seu mês; a recompra parcial
    mantém a proporção do que resta (critério proporcional do especialista, escolhido pelo
    usuário em 01/12/2026; antes, a recompra inteira usava só o mês da primeira venda). Casos em
    `tests/fiscal_cases/test_venda_descoberto_meses.py`. A tela Simulação aceita a venda a
    descoberto (posição do titular), com avisos próprios; recusa a de direito de subscrição e o
    evento corporativo sobre a posição vendida. A marca da coluna Obs. (Operações finalizadas) e
    da memória de cálculo da Apuração segue o mesmo limite: "isento" só se todas as partes saíram
    isentas, "isento em parte" se só algumas, sem marca se nenhuma (parecer do especialista de
    02/12/2026). Casos em `tests/fiscal_cases/test_marca_isento_recompra.py`. A memória de
    cálculo da Apuração mostra cada parte (mês da venda, quantidade, resultado, vendas do mês e
    isenção), como o motor repartiu; casos em `tests/unit/test_partes_recompra.py`.
- **Ativo isolado (falta um evento; decisões do usuário de 03/11/2026, parecer do especialista):**
  quando o livro de um ativo não fecha (ex.: exercício maior que a série, evento sem posição), o
  ativo sai do cálculo a partir desse dia e o resto da apuração segue. Não é regra da IN, é
  tratamento de dado incompleto; o mês nunca aparece como definitivo.
  - O valor das vendas do ativo isolado continua na soma do limite de R$ 20 mil (só o custo é
    desconhecido; tirar a venda poderia isentar um mês tributável). O IRRF da nota continua
    crédito.
  - Ativo sem tipo nas tabelas (`SEM_TIPO`, isolado do mesmo jeito): a venda à vista conta como
    venda de ação no limite (Lei 11.033/2004 art. 3º I; parecer do especialista de 09/11/2026,
    seguido pelo usuário). Se for ação e não contar, vendas acima do limite sairiam isentas (imposto
    a menos, multa de ofício); se não for e contar, o contribuinte paga a mais e restitui. Quando
    só essa venda faz o mês passar do limite, a apuração avisa.
  - Meses incompletos: os do ativo desde a última vez que a posição zerou (o evento que falta pode
    ser anterior ao dia em que o livro parou). Meses dependentes: os seguintes, na categoria do
    ativo (comum e day trade; FII), com resultado, imposto ou prejuízo a compensar, porque o
    prejuízo e o saldo de IRRF passam aos meses seguintes. A DARF desses meses sai como provisória.
  - Venda que passa de comprado a vendido e a posição continua vendida no fim do mês: só aviso
    (possível evento faltando), sem mudar o cálculo. Venda a descoberto desde zero, sem aviso.
  - Isenção de PME (Lei 13.043/2014 art. 16; IN arts. 59 III e 66 a 69-A), `data/isencao_pme.csv`:
    PRIO3 (compras de 10/07/2014 a 29/01/2021, RI da companhia), AGRO3 (até 04/02/2021), SQIA3 (até
    05/09/2019), e CRDE3, FRTA3, GSHP3, NUTR3 e PRNR3 sem oferta subsequente conhecida, vendas até
    31/12/2023;
    ganho isento, fora do limite, perdas não compensam (art. 67 §2º); as vendas de PME do mês se
    somam e o líquido positivo é o lucro isento, o negativo fica só para consulta, sem abater
    ganho isento de outro mês (critério do usuário de 03/11/2026, parecer do especialista: a
    norma não decide entre somar por operação ou no mês); day trade dessas ações também isento
    (leitura literal: o art. 59 §2º I só afasta o inciso I).
  - Lotes de PME (parecer do especialista, decisões do usuário de 08/11/2026). Casos em
    `tests/fiscal_cases/test_pme_lotes.py`.
    - Dois lotes por titular e ativo, cada um com seu PM (A). IN art. 69-A §4º: "controlar, de forma
      separada" as ações de antes da oferta subsequente, "que ainda gozem da isenção", das adquiridas
      a partir dela, "que serão tributadas"; §2º e SC Cosit 63/2020: as de antes continuam isentas. A
      norma manda só separar: não há ticker, código ou informação da corretora por lote (não localizei).
    - Ordem na venda: **a norma não fixa**. Padrão desde 10/11/2026: `proporcional` às quantidades dos
      dois lotes, com a parte isenta arredondada para baixo (critério 11 da revisão normativa, no fim
      deste arquivo); a venda reparte valor e custos pela quantidade. Parâmetro
      `pme_lote_ordem_venda` (também `isento_primeiro`, o padrão de 08/11, e `tributado_primeiro`),
      com vigência. Confiança baixa: é escolha, não regra.
    - Comprada a termo na janela (parecer do especialista de 26/12/2026): a venda na data da liquidação
      fica na linha do termo, tributada (IN art. 62 I com o art. 66 caput; Lei 13.043 art. 16, isenção do
      mercado à vista; M, critério do COIR: a norma não fala de termo com PME). As ações vendidas saem
      do lote isento, com o preço a termo que levaram (A, art. 69-A §4º); termo elegível e não elegível
      no mesmo dia, na proporção, com a parte tirada do lote isento arredondada para cima. As que não
      são vendidas nesse dia continuam no lote isento (M). Decisões do usuário de
      26/12/2026, pelas recomendações do especialista:
      - o ganho na data da liquidação continua tributado (a outra leitura é isentar);
      - a perda, por simetria, compensa os outros ganhos, com aviso: pela outra leitura (Lei 13.043 art.
        17 §2º; IN art. 67 §2º) não compensaria;
      - só é elegível o termo com o pregão **e** a liquidação na janela de aquisição, cada parte pela sua
        data na liquidação antecipada: a lei fala em ações adquiridas e não diz qual data vale. O
        contrato que atravessa o fim da janela entra no lote tributado, pelo preço a termo.
    - Redução de capital maior que o custo de um dos lotes, sem zerar o da posição: falha alto (nenhuma
      norma diz se o que passa vai ao outro lote ou é ganho de capital).
    - Custódia inicial (a data de aquisição não é conhecida), pela data do evento (M): na janela,
      isenta, com aviso de que a compra antes de 10/07/2014 não é isenta (Lei 13.043 art. 17 caput);
      antes da janela, tributada; depois da janela, tributada, com aviso para o usuário separar a
      parte comprada antes da oferta. O usuário pode informar o contrário em qualquer caso.
    - Comprada até 10/07/2014: tributada, com custo pelo maior entre o pago e a média dos 30 pregões
      anteriores a essa data (art. 17 §5º; IN art. 67 §5º). O COIR não tem essa média; o usuário
      informa o custo já ajustado.
    - Limite de R$ 20 mil: só o lote isento fica fora (IN art. 67 §3º); o lote tributado soma e pode
      ter o ganho isento pelo limite (A).
    - IRRF 0,005%: não há retenção enquanto a companhia cumpre os requisitos (IN art. 67 §6º). Depois
      da oferta a retenção pode alcançar também a venda isenta, e o valor é crédito (IN art. 69-A §3º,
      que remete ao art. 64, embora a dedução esteja no art. 63 §8º) (M). O motor já credita todo o
      IRRF da nota.
    - Eventos, pela data do evento: bonificação e subscrição na janela vão para o lote isento (art.
      17 III e IV); a partir da oferta, para o tributado, ainda que a ação de origem seja isenta (IN
      art. 69-A §1º, A). Desdobramento e grupamento repartem a quantidade pelos lotes sem mudar o
      custo (IN art. 58 §7º II). Transferência entre contas não muda nada na visão fiscal (art. 17 §1º
      só exige ficar no depositário central). Incorporação, cisão e leilão de fração com lote isento
      no prazo seguem falhando alto (sem norma nem caso real). Empréstimo não tira a isenção do
      emprestador (art. 17 §4º); a venda a descoberto do tomador não é de ação adquirida: tributada.
    - Day trade não toca nos lotes: a data da compra decide (na janela, isento; depois, tributado).
      Exercício: a data de aquisição é a do exercício, e o prêmio entra no lote que recebe a ação.
    - Fim da isenção: a venda até 31/12/2023 segue as regras acima. Em 01/01/2024, o custo do lote
      isento vai ao maior entre o custo pago e a quantidade x média de fechamento ponderada pelo volume
      nos 30 pregões anteriores a 31/12/2023 (Lei 13.043 art. 17 §6º; IN art. 68; texto A), e os lotes
      se fundem no PM único do art. 58. Antes dessa regra o COIR só juntava os lotes pelo custo pago,
      o que apura ganho a maior. Decisões do parecer (M): o ajuste compara o PM do lote; alcança só o
      lote isento (o art. 69-A tira o outro do regime, embora o §6º não o exclua em palavras); a
      posição de 31/12/2023 fica pelo custo pago. A média entra em coluna nova de
      `data/isencao_pme.csv`, calculada do COTAHIST até o pregão de 28/12/2023; não localizei valor
      publicado pela RFB ou pela B3, e, se houver, ele prevalece.
- **PM e carteira (princípios do usuário, 15/10/2026; IN 1.585 art. 58):**
  - PM fiscal consolidado por titular e ativo, somando todas as corretoras e contas, na posição
    da categoria de operação aplicável: carteira comum à vista; opção por série e vencimento;
    termo em posição separada até a liquidação; lote de PME separado do tributado. É o PM da
    apuração mensal e da declaração (os dois precisam ser o mesmo, senão a soma dos custos não
    fecha com o que foi pago).
  - Corretora e conta de origem preservadas em cada movimento, em qualquer visão. Ficam vazias só
    quando o passo junta contas: day trade entre contas diferentes (antes de 28/07/2010, entre
    corretoras) ou o pó de uma série comprada em mais de uma conta.
  - Day trade apurado à parte (ordem dos negócios, mesma corretora), sem tocar no PM da carteira.
  - Carteira por corretora e por conta (`coir carteira --visao corretora|conta`): visão
    operacional, igual ao que a corretora e a B3 mostram. Não entra no imposto. As quantidades
    fecham com a visão fiscal; o custo pode diferir quando o mesmo ativo esteve em mais de uma
    conta.
- **Opções:** a posição é por série e vencimento (o mesmo código de série volta em outro ano).
  Vencimento: 3ª segunda-feira (sem pregão: o seguinte) até abr/2021; 3ª
  sexta-feira (sem pregão: o anterior) desde mai/2021; semanais Wn na n-ésima sexta do mês (B3,
  notícia de 20/04/2021). Exercício antecipado é aceito em qualquer data. A série segue a troca de
  ticker do ativo-objeto (RRRPT32 -> BRAVT32): na normalização e também no ativo da série, de
  modo que a série comprada com o código antigo e vendida com o novo é uma posição só (EMBRE790 ->
  EMBJE790, troca EMBR3 -> EMBJ3). Bonificação na ação ajusta a quantidade da série na data ex
  (evento sem custo, `origem=ajuste_serie` no eventos.csv).
- **Futuros:** resultado no encerramento ou no vencimento (ver "Decisões de 15/10/2026"); ajustes e
  custos rateados pelo volume.
- **Termo:** entra na carteira na liquidação (pregão + prazo em dias corridos; sem pregão, o
  seguinte), pelo preço a termo + custos da nota de compra. Ações vendidas antes da liquidação
  deixam a posição vendida; a liquidação a cobre e realiza o resultado nessa data. Esse ganho nunca
  é isento (IN RFB 1.585/2015 art. 59 §2º IV); a venda entra na soma do limite do mês dela.
- **ETF de renda fixa:** fora da apuração e do DARF; ganho listado para a DIRPF (Lei 13.043/2014).
- **Calendário:** dois calendários em `data/feriados.csv` (bancário para o DARF; pregão B3 para
  opções e termo): feriados de São Paulo fecharam a B3 até 2021; 24/12 sem pregão; exceções de 2014
  (Copa) e 2020 (feriados de SP antecipados). A Sexta-feira Santa não está na Res. CMN 4.880/2020
  art. 6º (é feriado religioso, Lei 9.093/1995 art. 2º), mas a B3, os bancos e a ANBIMA a tratam
  como feriado nacional; o CSV a marca como dia não útil bancário.
- **Comparação com o gabarito (DARFs pagos):** cada DARF confere (até R$ 1,00) ou tem a diferença
  explicada em `COIR_DADOS/gabarito/darf-explicados.csv` (fora do repositório). Causas encontradas,
  todas defeitos da planilha v2: saldo de prejuízo pelo PM por conta (o COIR usa o PM por titular);
  custos da nota lançados só em parte (o COIR usa o total, que concilia com o resumo); IRRF de day
  trade que a v2 não deduziu; vendas tratadas como isentas em meses acima de R$ 20 mil (explicadas
  pela isenção de PME); prejuízo de mês isento descartado; IRRF não transportado.
- **IRRF por operação no gabarito (revisão de 17/11/2026):** o motor usa o IRRF impresso na nota
  (0,005% e 1% de day trade), pelo total da nota (`coir/engine/fichas.py`, `irrf_retido`); só a
  ferramenta de comparação (`coir/gabarito/candidato.py`) reparte esse total entre as linhas da nota.
  As 16 diferenças de IRRF por operação que sobraram na 3.1.2 têm a soma da nota igual à da planilha e
  vêm só do critério de repartição: a planilha põe o 0,005% também na venda de PME isenta (pares de
  sinal oposto na mesma nota); casa o day trade pela quantidade antes de repartir, onde o candidato
  segue a marcação D da nota; e, nas opções de milho da BM&F de 2022, reparte pela quantidade de
  contratos, compras inclusive. Nenhum dos lados erra o imposto; ficam explicadas em
  `COIR_DADOS/gabarito/divergencias-conhecidas.csv`, sem mudar o cálculo.
- **Custos por operação no gabarito (revisão de 07/12/2026):** as 151 diferenças de custos por
  operação da conferência da 3.1.6 (70 notas: futuros da XP de 2022 a 2024, um day trade de índice e
  uma nota de opções da BTG) têm a soma da nota igual à da planilha. A planilha reparte os custos de
  futuros por contrato, separando mercadoria e categoria quando a nota as mistura, e as duas notas da
  BTG em partes iguais; o COIR segue o valor financeiro (IN RFB 1.585/2015 art. 56 §4º; decisão de
  16/11/2026). No CSV de divergências conhecidas a coluna opcional `campo` limita a explicação a um
  campo (`custos`); a linha com campo não marca a nota rejeitada como conhecida.

- **Comparação com uma planilha externa (`coir gabarito externo`, operações finalizadas exportadas
  de outro sistema de IR):** compara o resultado por dia, corretora e ativo e por mês e mercado.
  A planilha calcula o PM por corretora (`--visao corretora` confere mais). Divergências
  analisadas ficam em
  `COIR_DADOS/gabarito/divergencias-externo.csv` (fora do repositório). Diferenças de método, em que
  o COIR segue a norma: day trade pela ordem dos negócios; exercício e venda no mesmo dia pelo
  custo médio, não casados; prêmio da call lançada e exercida na alienação. Opção flexível fica
  para depois da v3.0. `--desde AAAA-MM` compara a partir de um marco (ex.: o mês seguinte a uma
  carteira zerada), quando o PM inicial lançado à mão no outro sistema não é confiável. Desde o marco,
  as diferenças encontradas foram:
  - centavos: o outro sistema rateia os custos da nota sem arredondar a parcela (com rateio exato, confere).
    A IN RFB 1.585/2015 art. 56 §§3º e 4º admite deduzir os custos necessários e permite ratear os do
    dia proporcionalmente ao valor financeiro de cada operação, mas não fixa o arredondamento da
    parcela; o COIR mantém centavos com maiores restos, que somam exatamente a nota (decisão de
    16/10/2026);
  - futuros: o outro sistema distribui os custos de cada nota BM&F entre as linhas por outro critério; a
    soma de todos os futuros é igual (diferença total R$ 0,00 fora a opção flexível). O rateio por
    contrato e por categoria foi avaliado e não será feito: fica o valor financeiro (decisão de
    16/11/2026, seção "Decisões do parecer de 16/11/2026");
  - notas de exercício: outro critério de rateio, até R$ 2 por ativo (às vezes o outro sistema deixa
    de fora a Tarifa de Transferência de Ativos da B3, que é custo dedutível: o COIR fica com ela,
    parecer de 08/12/2026);
  - dados do outro sistema: custos de uma nota de exercício e de uma venda de opção não lançados;
  - dados do COIR: séries de opção com custo na bonificação (só a quantidade muda) e custo
    atribuído de uma bonificação diferente do oficial, corrigidos no `eventos.csv`.

- **Comparação mês a mês com o relatório mensal de outro sistema (`coir gabarito externo-mensal`,
  03/11/2026):** um PDF por ano, na ordem da ficha de renda variável do programa IRPF, em
  `COIR_DADOS/_relatorios-b3`. O motor parte do prejuízo que o outro sistema recebeu em janeiro do
  primeiro ano (o da DIRPF do ano anterior; marco 01/01/2020), sem gravar nada no banco: o que vem
  antes do marco fica com o gabarito antigo. Compara cada linha (mercados, resultado, prejuízo,
  imposto, IR fonte e alienações); explicações em `COIR_DADOS/gabarito/externo-mensal-explicadas.csv`.
  Além das diferenças de rateio e do exercício acima, as de método foram:
  - total de alienações do limite de R$ 20 mil: o COIR tira as units (R4a) e soma a venda por
    exercício de call (R4); o outro sistema faz o contrário;
  - day trade no limite (desde 12/11/2026): o COIR soma a venda de ações em day trade (R4), e o
    outro sistema não. A linha de alienações continua batendo (o comparador usa a soma das vendas
    comuns), mas no mês em que só o day trade passa do limite o COIR tributa o ganho comum e o outro
    sistema o isenta: as linhas de isento e de imposto divergem;
  - opção sobre ETF (ex.: BOVA11) vai para "opções - outros" no COIR (objeto não é ação);
  - ativo em duas corretoras ao mesmo tempo: o COIR usa o PM único por titular (IN 1.585 art. 58)
    e o outro sistema calcula por corretora; o resultado cai em outro mês, com a mesma soma;
  - perda em ação de PME: o COIR mostrava a perda como lucro isento negativo e a somava no ano com
    os ganhos (o rendimento isento da DIRPF saía menor); corrigido em 03/11/2026 (lucro isento 0 e
    perda à parte, como no outro sistema).

## Relatórios (F5, 16/10/2026)
`coir exportar` monta os relatórios de um titular e um ano só com os valores do motor e das notas
(regra 12), sem cálculo novo. Saem em xlsx, csv (padrão brasileiro) e PDF (ADR 0003).
- Escolhas do usuário:
  - os relatórios mapeados e gratuitos das plataformas de referência, também para a interface (F6);
  - nome e CPF completo no cabeçalho, mas nunca no nome do arquivo;
  - csv com `;` e vírgula decimal.
- A apuração vai até o fim do ano ou até a data de geração: opção que vence depois de hoje não vira
  pó no relatório do ano em curso.
- "Renda variável mês a mês" segue a ordem dos blocos do programa da Receita. O IRRF aparece em
  duas partes, day trade e Lei 11.033, com mês, meses anteriores e a compensar; o de day trade é
  usado primeiro. As fichas por ano ficam na F8.
- Fichas do programa: o total de comuns e day trade não leva o imposto de FII, que tem ficha
  própria. O IRRF de cada ficha segue "IRRF por ficha do IRPF" (acima), com imposto pago.
- Futuros: cada mercado de `data/contratos_futuros*.csv` tem linha na apuração (índice, dólar,
  commodities e criptoativos em "outros"). Um mercado sem linha (ex.: juros) falha alto.
- Para a F8 (revisão fiscal da F5):
  - Bens e Direitos com situação em 31/12 do ano anterior, grupo e código do bem por ano, CNPJ,
    código de negociação e discriminação;
  - opções sobre ETF ou índice na linha "outros";
  - linha "Mercado a termo" para o ganho realizado na liquidação (o usuário manteve o à vista em
    16/10/2026; rever na F8);
  - conferir no programa IRPF do ano: a ficha FII sem linha de IR fonte de day trade; ordem de
    abatimento (day trade antes da Lei 11.033) na ficha de comuns.
- Ficam para outras fases:
  - patrimônio e rentabilidade, que precisam de cotação (F10);
  - proventos (F7);
  - os relatórios que as plataformas vendem à parte.

## Declaração anual (F8, 20/10/2026)

**Exercícios 2018 a 2024 (12/2026).** Códigos lidos nas tabelas, na Ajuda e no modelo da declaração
impressa do programa IRPF de cada exercício (pacote oficial da Receita, sem instalar):

| Ficha | 2018 a 2021 | 2022 | 2023 e 2024 |
|---|---|---|---|
| Ações e units | 31 | 03.01 | 03.01 |
| Opção comprada | 47 | 04.04 | 04.04 |
| BDR e direito de subscrição | sem código | 04.04 | 04.04 |
| ETF de ações / FIP | 74 / 74 | 07.09 / 07.06 | 07.09 / 07.06 |
| ETF de renda fixa / FIP-IE | sem código | 07.08 / 07.07 | 07.08 / 07.07 |
| FII / Fiagro | 73 / não existia | 07.03 / 07.02 | 07.03 / 07.02 |
| FI-Infra | sem código | sem código | sem código |
| JCP a receber | sem código | 99.07 | 99.07 |
| Isentos "Outros" | 26 | 26 | 99 |

- "Sem código": a tabela do programa não tem item próprio. O COIR não escolhe um: o relatório avisa,
  com os valores dos dois 31/12, para declarar à mão.
- O "Outros" de 2023 é o 99, como na tela, na Ajuda e na declaração impressa do programa; o P&R 2023
  (pergunta 453) e o leiaute ainda dizem 26 (parecer de 15/12/2026, confiança alta).
- Iguais em todos os anos: isentos 09, 18 e 20; exclusivos 06 e 10; imposto pago 02 e 03; dívidas 16;
  as 13 linhas da renda variável.
- Rendimento distribuído por ETF (Lei 14.754/2023) só tem linha desde o exercício 2025.

**Fundos desde o exercício 2025 (15/12/2026).** A tabela do programa mudou no grupo 07, pela Lei
14.754/2023, e é igual em 2025 e 2026 (2027 repete, provisório):

| Fundo | Até 2024 | Desde 2025 |
|---|---|---|
| ETF de ações | 07.09 | 07.06 |
| FIP entidade de investimento | 07.06 | 07.06 |
| FIP que não é entidade de investimento | 07.06 | 07.01 |
| FIP-IE e FIP-PD&I | 07.07 | 07.07 |
| ETF de renda fixa | 07.08 | 07.08 |

- O 07.07 é só de FIP-IE e FIP-PD&I (Lei 11.478/2007). Até 12/2026 o COIR punha ali também o FIP
  comum dos exercícios 2025 a 2027.
- O 07.06 é do FIP, FIDC e ETF "entidade de investimento" (Lei 14.754/2023 arts. 18, 23 e 24): confiança
  alta em 2025 e 2026.
- O FIP que não é entidade de investimento tem tributação periódica (art. 26): o nome do 07.01 é
  "sujeitos à tributação periódica (come-cotas) - Lei 14.754/2023". Nenhum texto da Receita diz isso do
  FIP com todas as letras: é leitura do nome do código, confiança média.
- A lista da B3 não diz se o fundo é entidade de investimento. O COIR usa o 07.06 e avisa para conferir
  o informe do administrador (campo `aviso` do item, em `data/irpf/<exercício>.yaml`).
- O 99 do grupo 07 deixou de ser "Outros fundos" e passou a ser só de fundos no exterior.

Parecer do `especialista-fiscal-b3` e decisões do usuário; casos em
`tests/fiscal_cases/test_irpf_linhas.py`. Critério de saída: reproduzir a DIRPF 2026 (ano-calendário
2025) entregue, lida do PDF do programa (`coir/importers/dirpf.py`, fora do repositório).
- Linhas da ficha "Renda variável - operações comuns/day trade": opção cujo ativo-objeto é ação ou
  unit em "opções - ações"; ETF, índice e outros em "opções - outros" (parâmetro
  `opcoes_linha_acoes_tipos_objeto`; P&R IRPF 2026 pergunta 707 separa cotas de fundo de índice de
  ações; unit como ação, como no Bens e Direitos 03.01 da DIRPF entregue). Objeto não identificado
  pela raiz fica em ações. Futuro de juros (DI1) tem linha própria (`grupo = juros` em
  `data/contratos_futuros.csv`; o contrato ainda não está cadastrado).
- Termo (IN RFB 1.585/2015 art. 62 I e §1º): a venda à vista na data da liquidação vai para
  "Mercado a termo - ações/ouro", com ganho pelo preço a termo + custos da compra, e nunca é isenta
  (art. 59 §2º IV). Se o lote não for vendido nessa data, o custo de aquisição é o preço a termo +
  custos (art. 62 §1º) e entra no custo médio (art. 58); a venda posterior é à vista comum e pode
  ser isenta (decisão do usuário de 20/10/2026, mantida em 21/10 apesar do "ou posteriormente" do
  P&R IRPF 2026 pergunta 723, que trata de lote isolado).
- Termo com ações antigas em carteira (decisões do usuário de 21/10/2026, parecer do especialista):
  no dia da liquidação, as vendas consomem primeiro o lote do termo, pela ordem dos negócios (por
  analogia com o art. 65 §3º; nenhuma norma decide); o excedente sai da posição anterior pelo PM e
  pode ser isento; a venda inteira entra na soma do limite de R$ 20 mil (leitura de 15/10). O que
  sobra do lote entra no custo médio pelo preço a termo. Exemplo: 500 a 9,00 + termo de 1.000 a
  10,00, venda de 600 a 11,00: ganho 600,00 no termo e 900 ações com custo 8.500,00 (pelo PM
  misturado seriam 800,00 e 8.700,00). A venda feita antes da liquidação e coberta por ela continua
  na linha à vista (nenhuma fonte decide).
  - Exercício de opção ou venda a termo no mesmo dia (parecer do especialista de 26/12/2026): saem
    antes, pelo custo médio (arts. 58, 60 II e 62 III), que já inclui o termo. A venda à vista seguinte
    continua consumindo primeiro o lote do termo, mas só até a quantidade e o custo que restam na
    posição, e leva todo o custo que resta se a zera: o mesmo custo não é baixado duas vezes nem some
    (A). Exemplo: 100 a 9,00 + termo de 100 a 10,00; o exercício de 100 baixa 950,00 e a venda à vista
    de 100 baixa os outros 950,00, não 1.000,00. Casos em `tests/fiscal_cases/test_venda_a_termo.py`; a
    conservação do custo é conferida em livros sorteados (`tests/property/test_livro_conserva.py`).
- Prejuízo herdado em janeiro: o recalculado pelo COIR, com aviso da diferença para o declarado
  (decisão do usuário). O prejuízo compensável é o comprovado pelas notas (ônus da prova do
  contribuinte; valor digitado na DIRPF sem lastro não cria direito). A diferença só muda o imposto
  do mês em que o prejuízo se esgota: dentro do prazo, retificar e recolher; depois, o crédito
  decaiu e não se retifica nem se paga. Prazo: 5 anos do mês quando houve DARF paga (CTN art. 150
  §4º); no mês sem pagamento, ainda que com IRRF retido, 5 anos de 1º de janeiro do ano seguinte
  (art. 173 I), o mesmo havendo dolo, fraude ou simulação (decisão do usuário de 10/11/2026,
  leitura conservadora; o IRRF não conta como pagamento) (seria pagamento indevido, CTN art. 156 V); restituição de pagamento a maior, 5 anos do
  pagamento (CTN art. 168 I). Decisão do usuário de 03/11/2026, com parecer do especialista, num
  caso de prejuízo de abertura digitado na DIRPF sem lastro nas notas.
- Bens e Direitos: um item por ativo, custo médio do titular somando corretoras (P&R IRPF 2026
  pergunta 720); a discriminação lista a quantidade em cada corretora. CNPJ do emissor pelo pacote
  público da B3 (`emissores_b3.csv`, coletado em cada computador).
- Bens e Direitos pelo custo de aquisição (IN RFB 1.585/2015 art. 58), também no ano da compra; a
  DIRPF 2026 entregue trouxe valor de mercado nos itens novos de 2025: divergência explicada, o COIR
  segue a norma (decisão do usuário de 20/10/2026).
- Posição vendida em 31/12 (opção lançada, venda a descoberto): não é bem; vai para Dívidas e ônus
  reais, código 16, pelo valor recebido (prêmio ou venda), até o encerramento. Sem norma
  específica; decisão do usuário de 20/10/2026 para fechar a variação patrimonial.
- JCP: declarado no ano do crédito, e o creditado e não pago até 31/12 vai para Bens e Direitos
  como crédito contra a companhia (IN SRF 41/1998 art. 3º e parágrafo único; Lei 9.249/1995 art.
  9º §2º), com a alíquota da data do crédito ou do pagamento, o que vier primeiro (LC 224/2025 art.
  8º). Creditado = registrado como dívida com o acionista individualizado (IN RFB 1.700/2017 art.
  75 §10), o que pede a deliberação e a data com (Lei 6.404/1976 art. 205, por analogia: o artigo trata de dividendo). A data do crédito vem
  da correção do usuário na tela de Proventos (informe da empresa, tabela `credito_jcp`) ou, pela
  B3, da mais tarde entre a aprovação e a data com (decisão do usuário de 21/10/2026: o programa
  mensal aprovado em dezembro para o ano seguinte não é crédito do ano da aprovação). Fontes da
  B3: `proventos_b3.csv` (mesma empresa, data de pagamento e valor por ação dentro de 1%) e, nos
  anos que ele não alcança, `proventos_historico_b3.csv`, desde 2016 e sem data de pagamento
  (mesma empresa e classe, valor dentro de 1% e a data com mais recente antes do pagamento).
  Sem nenhuma, o ano anterior só é percebido pela mudança de alíquota. Retenção implícita com a
  alíquota do ano anterior: só aviso. Data informada antes da data com da B3: vale, com aviso
  (o informe prevalece). Crédito depois do pagamento falha alto (decisões do usuário de 20 e
  21/10/2026).

## DARF paga em atraso: multa de mora (F6, 17/10/2026)
`coir/engine/darf.py`; casos conferidos à mão em `tests/fiscal_cases/test_multa_mora.py`.
- 0,33% por dia de atraso sobre o principal, com teto de 20% (Lei 9.430/1996 art. 61 caput e
  §2º). Os percentuais ficam em `data/parametros_fiscais.csv`, com vigência pela competência.
- Contagem: a lei (§1º) conta do dia seguinte ao vencimento; a Receita (Sicalc e "Como calcular
  multa de mora") conta do primeiro dia útil seguinte. Decisão do usuário: como a Receita
  (`multa_mora_inicio_contagem = rfb`); `lei` continua disponível. As duas só diferem quando o
  vencimento cai antes de fim de semana ou feriado.
- Pagamento informado em dia não útil vale no próximo dia útil (glossário do Sicalc; decisão do
  usuário). A tela avisa o ajuste.
- Centavos: a lei é omissa; o Sicalc trunca (`multa_mora_arredondamento = ROUND_DOWN`).
  Conferido pelo usuário em 17/10/2026: 6015, competência 08/2026, R$ 1.234,57, vencimento
  30/09/2026, consolidação em 07/10/2026 → multa 28,51 (7 dias, 2,31% = 28,518567) e juros
  12,34 (1% do mês do pagamento; caso para a F7).
- DARF acumulada abaixo do mínimo não tem multa; vence com o período em que o total chega ao
  mínimo (art. 68 §1º), e a multa conta desse vencimento.
- O pagamento é um fato lançado pelo usuário (tabela `darf_pagamento`, comprovante em
  `<dados>/comprovantes/<ano>/`, nome sem CPF) e não muda a apuração. Pago a menor ou a maior: a
  tela mostra a diferença (DARF complementar no Sicalc; restituição pelo PER/DCOMP), sem
  imputação automática.
- A denúncia espontânea (CTN art. 138; STJ REsp 1.149.022/SP; Súmula 360) fica como nota na tela:
  o COIR calcula como o Sicalc. A LC 236/2026 (vigor na publicação; 04/09/2026) deu ao art. 138 a
  redação "inclusive em relação à multa de mora"; o Sicalc continuou cobrando a multa (caso C8b,
  07/10/2026). Decisão do usuário de 10/11/2026 (leitura conservadora): o COIR mantém a multa até um
  ato da RFB; reavaliar a cada release (ficha `docs/normas/lc-236-2026.md`).
- Juros (art. 61 §3º c/c art. 5º §3º; F7a, 19/10/2026): soma simples da Selic mensal (BCB SGS 4390,
  a mesma do Sicalc, em `data/selic_mensal.csv`) dos meses entre o do vencimento e o do pagamento, sem
  contar nenhum dos dois, mais 1% no mês do pagamento; pago no mesmo mês do vencimento, zero. Base: o
  principal. Centavos truncados (Sicalc, 17/10/2026: 12,3457 → 12,34). Data não útil vale no próximo
  dia útil, o que pode mudar o mês. DARF acumulada: juros desde o vencimento do período que fechou o
  mínimo (art. 68 §1º). Mês posterior ao último da tabela: estimativa avisada; buraco na tabela: erro.
  A tabela confere com as tabelas de acréscimos da RFB (`tests/fiscal_cases/test_juros_mora.py`).

## Futuros de commodities e conferência das notas BM&F (F7a, 19/10/2026)
`coir/parsing/futuros.py`; casos em `tests/fiscal_cases/test_futuros_commodities.py`.
- O resultado vem dos ajustes em R$ impressos na nota (IN RFB 1.585/2015 art. 61). O multiplicador só
  entra no volume do rateio de custos e na conferência abaixo. Café (ICF) e soja CME (SJC) são cotados
  em US$; o ajuste da nota já vem em R$.
- Conferência do câmbio implícito (decisão do usuário: erro, a nota não entra): com o preço de ajuste
  do dia (linha AJUPOS) ou com os negócios que se fecham no dia, valor = (PA − preço) × quantidade ×
  multiplicador × câmbio; contrato em R$ tem câmbio 1 (confere o multiplicador nota a nota), em US$ o
  mesmo câmbio em todas as linhas. As 624 notas BM&F reais passam.
- Só na entrada da nota, do PDF ou digitada (critério do COIR, 25/12/2026; casos em
  `tests/fiscal_cases/test_futuros_conferencia.py`): em contrato em US$, o ajuste em reais tem de
  corresponder a um câmbio entre a metade e o dobro do dólar da época (última cotação de
  `data/dolar_quinzena.csv` até o pregão). Com um valor só na nota, o câmbio saía dele mesmo, e sinal
  trocado ou casa decimal errada passavam. Só dá para conferir com o preço de ajuste na nota (linha
  AJUPOS) ou com os negócios que se fecham no dia: a abertura sem essa linha entra sem a conferência.
  A cotação só confere: não entra em nenhum cálculo.
- Negócio com quantidade zero também é recusado na entrada (a taxa de permanência, que não é negócio,
  não). Nota já gravada não passa por essas duas conferências, para não impedir as outras de entrar; no
  motor, negócio comum zerado sem valor nem custo não tem efeito, e com valor ou custo falha alto.
- Rateio de custos numa nota que mistura contratos em R$ e em US$: o volume em US$ é convertido pelo
  câmbio implícito da própria nota; sem ele, a nota não entra. Nota de uma moeda só: sem conversão.
- Fora do escopo, com falha alta: tipo de negócio além de NORMAL, DAY TRADE, AJUPOS e taxa de
  permanência (entrega física, exercício); opção sobre futuro; contrato sem cadastro. Café com posição
  aberta no vencimento (liquidação física): o resultado é o dos ajustes e o COIR avisa.
- A linha da apuração de cada contrato (índice, dólar, "outros") está em `data/contratos_futuros.csv`
  e `data/contratos_futuros_cripto.csv`.

### Futuros de S&P 500 e de criptoativos (25/12/2026)
Casos em `tests/fiscal_cases/test_futuros_bitcoin_sp500.py`.
- Contratos: micro de S&P 500 (WSP, US$ 2,50 por ponto) e S&P 500 (ISP, US$ 50,00); bitcoin em R$
  (BIT), bitcoin em US$ (BTC, 0,01 desde 21/09/2026, OC B3 059/2026-VPC), ether (ETR, 0,25, OC
  063/2025-PRE) e solana (SOL, 5, OC 064/2025-PRE), os dois desde 16/06/2025. Todos com liquidação
  financeira e ajuste diário em reais. Nos cotados em US$, a taxa de câmbio de cada dia já está no
  ajuste: o resultado é a soma dos ajustes, sem ganho de câmbio à parte.
- Regime: o de qualquer futuro em bolsa (Lei 11.051/2004 art. 32; IN RFB 1.585/2015 arts. 57, 61, 63
  e 65): 15% nas operações comuns, 20% no day trade, IRRF pelo valor da nota. O futuro de criptoativo
  é derivativo, valor mobiliário (Parecer de Orientação CVM 40/2022), não criptoativo: não entram a
  isenção de R$ 35 mil nem a de R$ 20 mil (art. 59, só ações e ouro). Não há ato da RFB que cite o
  futuro de bitcoin pelo nome: a conclusão vem da regra geral.
- Linha da ficha: S&P 500 em "índices"; criptoativos em "outros" (critério do COIR: não são índice,
  dólar nem juros, e não há ato que indique a linha). Não muda o imposto: as linhas somam na mesma
  base.
- Mudança de tamanho do BIT: 0,1 bitcoin desde 17/04/2024 (OC 044/2024-PRE) e 0,01 desde 16/06/2025
  (OC 013/2025-VPC), com a quantidade das posições abertas multiplicada por 10 "para que o volume
  financeiro dessas posições seja preservado". Não é encerramento, cessão nem liquidação: nada é
  realizado, e o acumulado de ajustes e custos segue igual. O motor converte a quantidade antes dos
  lançamentos do dia (coluna `fator_posicao`), na posição comprada e na vendida.
- A operação estruturada de rolagem (ex.: BT1) vira dois negócios nos contratos normais; a ponta que
  vence encerra a posição.
- A confirmar com nota real: o arredondamento do ajuste (do BIT e dos cotados em US$; se passar de
  R$ 0,01 por linha, a nota é recusada) e como a nota traz a liquidação no vencimento.

## Proventos (F7a, 19/10/2026)
`coir/engine/proventos.py`, a partir da movimentação da B3; casos em `tests/fiscal_cases/test_proventos.py`.
- Dividendo de ação ou unit: isento (Lei 9.249/1995 art. 10), código 09.
- Dividendo de BDR: não é isento (a Lei 9.249/1995 art. 10 só alcança lucros de pessoa jurídica tributada no País). É rendimento de fonte no exterior (AD SRF 25/2000 item 2 I), sujeito ao carnê-leão no mês do recebimento e ao ajuste anual (Lei 7.713/1988 arts. 3º e 8º; IN RFB 1.500/2014 art. 53 II, "lucros e dividendos"; IN SRF 208/2002 art. 16). Até a 3.1.6 o COIR só listava, com aviso (parecer de 16/11/2026).
  Parecer de 06/12/2026, implementado em `coir/engine/carne_leao.py` (casos BDR-CL em
  `tests/fiscal_cases/bdr_carne_leao_casos.yaml` e `tests/fiscal_cases/test_bdr_carne_leao.py`):
  - Regime: carnê-leão + DAA em todos os anos (confiança alta até 2023). Desde 2024 continua o
    carnê-leão (confiança média): a Lei 14.754/2023 só alcança operações "fora do País" (art. 3º §1º I)
    e trata o BDR como ativo no País (art. 21 I d, ao lado de ADR/GDR "no exterior" no inciso II); a
    leitura de 15% na DAA não tem norma citada. Parâmetro `bdr_dividendo_regime` (`carne_leao`;
    alternativa `lei_14754` desde 2024-01-01).
  - Base: o dividendo bruto, antes do imposto retido no exterior, do IOF e da tarifa do depositário
    (Lei 7.713 art. 3º caput: "sem qualquer dedução"). A B3 só traz o líquido em R$: o COIR pede o bruto
    e o imposto do informe do banco depositário e não estima (líquido / 0,7 é palpite).
  - Conversão: valores em US$ pelo dólar de compra (PTAX) do último dia útil da 1ª quinzena do mês
    anterior ao recebimento (RIR/2018 art. 119; IN 1.500 art. 53 §1º; P&R IRPF 2026, pergunta 171).
  - Carnê-leão: tabela mensal do mês do recebimento (Lei 11.482/2007 art. 1º), sobre a soma do mês;
    desde 05/2023 com o desconto simplificado mensal (IN 1.500 art. 56 §3º), sem as demais deduções
    (o COIR não as conhece); desde 2026 com a redução da Lei 15.270 (Lei 9.250 art. 3º-A; IN 1.500
    art. 55). Imposto pago no exterior compensado no mês até o carnê-leão do mês, se houver acordo ou
    reciprocidade (EUA: AD SRF 28/2000); a sobra passa aos meses seguintes até dezembro e à DAA (IN 208
    art. 16 §§6º e 8º). DARF 0190 até o último dia útil do mês seguinte (RIR art. 123), mínimo de R$ 10
    acumulado e multa/juros como no 6015 (Lei 9.430 arts. 61 e 68). Carnê-leão devido e não pago
    sujeita à multa isolada de 50% (Lei 9.430 art. 44 II a): aviso.
  - DAA: ficha Rendimentos Tributáveis Recebidos de PF/Exterior (coluna Exterior, mês do recebimento;
    coluna Carnê-Leão/DARF 0190 com o principal pago); imposto pago no exterior na ficha Imposto
    Pago/Retido (o programa aplica o limite anual); o BDR continua em Bens e Direitos 04.04 pelo custo.
    O COIR não calcula o imposto anual (depende dos outros rendimentos).
  - Implementação: tipo `DIVIDENDO_BDR` (fora dos isentos e da exclusiva); o usuário digita o bruto e o
    imposto em US$ de cada crédito (tabela `informe_bdr`, migração 0014) e o país (com ou sem acordo ou
    reciprocidade). Sem o informe de algum crédito, o mês fica sem cálculo (pendência na tela, nunca
    estimado) e os meses seguintes, também nos anos seguintes, saem como valor provisório. Dólar em `data/dolar_quinzena.csv`
    (PTAX de compra da API Olinda do Banco Central, `python -m tools.referencias dolar`); tabela mensal
    em `data/irpf_tabela_mensal.csv`, com vigência (Lei 11.482/2007 art. 1º); parâmetros
    `bdr_dividendo_regime`, `carne_leao_darf_codigo`, `carne_leao_desconto_simplificado` e
    `reducao_mensal_*` em `data/parametros_fiscais.csv`. Arredondamento: soma em US$ do mês convertida
    uma vez, ROUND_HALF_UP no centavo; imposto da tabela truncado no centavo (ROUND_DOWN);
    redução ROUND_HALF_UP, limitada ao imposto. Outros rendimentos do carnê-leão do mês
    (tabela `carne_leao_outros`) entram na mesma base; o imposto pago no exterior compensa só até
    (imposto com o exterior - imposto sem ele) (IN 208 art. 16 §6º). DARF 0190 ao lado da 6015 na tela
    DARF; pagamentos separados pela chave fixa `darf_pagamento.codigo` (6015 ou 0190; o código impresso vem do parâmetro vigente). Ficha PF/Exterior pelo mapeamento
    `pf_exterior` de `data/irpf/AAAA.yaml`; imposto pago no exterior na linha `imposto_exterior` da
    ficha Imposto Pago/Retido (linha 02, "Imposto pago no exterior pelo titular e pelos dependentes",
    entre a 01 "Imposto complementar" e a 03 "Imposto sobre a renda na fonte (Lei 11.033/2004)", pela
    impressão da DIRPF 2026 lida pelo importador `coir/importers/dirpf.py`; confiança alta para o
    exercício 2026, média para 2025, provisória para 2027; o total compensável do ano, Lei 9.250/1995
    art. 12 VI).
- Rendimento ou dividendo distribuído por ETF de ações desde 01/01/2024: IRRF de 15% na distribuição, definitivo para a pessoa física (Lei 14.754/2023 arts. 18 II, 24 e 32 I); ficha exclusiva 06 pelo líquido (linha `rendimento_etf`, parâmetro `rendimento_etf_exclusivo`). Antes de 2024 a IN 1.585 (arts. 24 a 27) não trata da distribuição: só aviso. De ETF de renda fixa: exclusiva na fonte na distribuição (Lei 13.043/2014 art. 2º §4º; IN 1.585 arts. 29 III e 30 II), ficha 06 pelo líquido (linha `rendimento_etf_rf`). Nenhum dos dois entra na apuração mensal; vale o informe do administrador. Casos em `tests/fiscal_cases/test_proventos_etf_bdr_bens.py`.
- Dividendo pago em bens (ações ou cotas de outra empresa): evento `DIVIDENDO_EM_BENS`, lançado na tela Eventos. O valor atribuído no aviso aos acionistas é rendimento isento da companhia que pagou (Lei 9.249/1995 art. 10; linha 09), fora da apuração mensal. O bem entra na posição na data da entrega; o custo é o valor atribuído ou, quando menor, o valor corrente na entrega (IN 1.585 art. 58 §3º IV; Lei 7.713/1988 art. 16 V), com aviso: critério do COIR, conservador (parâmetro `custo_dividendo_em_bens`; `valor_atribuido` usa sempre o do aviso). A posição na companhia que pagou não muda.
- JCP: exclusivo (código 10, pelo líquido). O preço unitário da B3 é o bruto por ação, o que mostra a
  alíquota retida (15% até 2025; 17,5% desde 2026, LC 224/2025 art. 8º, pela data do pagamento ou do
  crédito). Pago em 2026 com 15% = creditado em 2025: declarado no ano do crédito, com o crédito a
  receber em 31/12 (Bens e Direitos 99.07) — decisão do usuário. Bruto e IRRF estimados (vale o
  informe).
- Rendimento de FII/Fiagro: isento (Lei 11.033 art. 3º III) se o fundo cumpre os requisitos; o do
  fundo marcado pelo usuário, o do Fiagro antes de 11/06/2021 e o da linha com retenção vão para a
  exclusiva 06 pelo líquido (R16).
- "Rendimento" em ação pago junto com dividendo ou JCP (BB, BB Seguridade, Caixa Seguridade): é a
  atualização do provento pela Selic; tributação exclusiva como renda fixa (Lei 8.981/1995 art. 65
  §4º c; Lei 11.033 art. 1º), como as fontes retêm (22,5% nos dados reais); código 06 ou 12 conforme
  o informe. Alternativa (acessório segue o principal, SC Cosit 67/2024) não adotada.
- Reembolso de BTC ao doador: isento até 2025 (Lei 13.043/2014 art. 7º, reproduzido na IN 1.585
  art. 74); desde 2026 a Lei 15.265/2025 é omissa para dividendos: isento por equivalência, com
  aviso (parâmetro; decisão do usuário). O reembolso de JCP vem descontado do IR que a companhia
  reteria (art. 7º §1º II; Lei 15.265 art. 20), mas o desconto não é IRRF do doador; é isento até
  2025 e, desde 2026, sem incidência expressa (Lei 15.265 art. 21 I). Declarado no ano do
  recebimento, em isentos "Outros" (99), com o CNPJ da companhia, sem JCP a receber (99.07): o
  crédito da companhia foi para o tomador (parecer do especialista e decisões do usuário de
  21/10/2026). A origem (dividendo ou JCP) sai do valor: quantidade emprestada inteira vezes o
  valor por ação de um provento do mesmo dia e empresa (movimentação do titular e pacote da B3),
  com o fator 1 - alíquota no JCP; sem origem única, aviso. Desde 2026 o aviso da Lei 15.270
  soma os reembolsos de dividendos. A origem informada pelo usuário na tela de Proventos (informe
  da empresa ou extrato da corretora) prevalece sobre a do valor, com aviso quando a contradiz ou
  quando não há provento dessa origem no dia; a quantidade só fica quando as duas coincidem
  (parecer do especialista, F9, 21/10/2026).
- Restituição de capital: reduz o custo (IN 1.585 art. 58 §8º), proposta como evento só com o valor (a quantidade da linha da B3 é a posição, não ações canceladas); não é
  rendimento. Acima do custo (parecer do especialista e decisões do usuário de 24/11/2026; casos em
  `tests/fiscal_cases/test_restituicao_acima_do_custo.py`): custo e preço médio a zero, nunca custo
  negativo, e o excedente só é avisado, fora da apuração mensal.
  - Ação e unit (`restituicao_capital_acima_do_custo = ganho_capital`): ganho de capital fora de bolsa,
    no programa GCAP, no mês do crédito do dinheiro (DARF 4600; isento até R$ 35 mil recebidos no mês,
    Lei 9.250/1995 art. 22 II); não soma no limite de R$ 20 mil nem compensa prejuízo da bolsa (Lei
    7.713/1988 art. 3º; SC Cosit 37/2020 por analogia; SC Cosit 130/2023). Sem norma expressa:
    confiança média. Com `isolar`, o ativo sai do cálculo, como até a 3.1.4.
  - FII e Fiagro: a linha "Amortização" da B3 passa a ser proposta e reduz o custo (`fii_amortizacao =
    reduz_custo`; sem norma expressa, analogia com a IN 1.585 arts. 16 §2º e 37 §3º); acima do custo,
    aviso de que o excedente é tributado a 20% na fonte pelo administrador.
  - ETF de ações desde 2024 (`etf_amortizacao_custo = proporcional_vp`): como o FIP, só a parcela de
    custo do informe reduz o custo (Lei 14.754/2023 arts. 18 II, 24 e 17 §5º II b), sempre com aviso.
    ETF de renda fixa: custo a zero e aviso (tributação só na fonte).
  - BDR, ETF antes de 2024 e os demais: sem norma, o ativo fica isolado, com o motivo.
  - O custo fiscal é o do titular (IN 1.585 art. 58 caput): só a visão por titular decide e avisa; nas
    visões por conta e por corretora o custo vai a zero sem aviso.
- "- Transferido": pares que se anulam (provento acompanhando a transferência de custódia).
- Lei 15.270/2025 (desde 2026): só aviso, somando os dividendos líquidos da mesma empresa (raiz do
  código) no mês: acima de R$ 50 mil, ou acima de R$ 45 mil como "possível retenção".

## Pendências do motor (revisão final da F4, 16/10/2026)
Decididos na revisão: o IRRF de day trade impresso como "projeção" nas notas da XP é o 1% retido
sobre o ganho do dia e é deduzido no mês (confirmado pelo usuário); day trade "na mesma instituição
intermediadora" (Lei 9.959/2000 art. 8º §1º) compara a corretora da nota: XP, Clear e Rico são
corretoras diferentes, com código e contas próprios (decisão do usuário). Ficam para depois:
- Rateio dos custos de futuros por contrato e por categoria: decidido em 16/11/2026 que fica pelo
  valor financeiro (ver "Decisões do parecer de 16/11/2026").
- Day trade entre corretoras antes de 28/07/2010: resolvido em 16/11/2026 (só na mesma corretora,
  pela norma da época). Fica de fora a marcação manual do par entre corretoras liquidado pelo saldo,
  que pede o extrato da liquidante; sem caso real.
- Incorporação, cisão ou leilão de lote isento de PME dentro do prazo da isenção: falha alto (sem norma nem caso real).
- Termo liquidado antes do vencimento: resolvido em 17/11/2026 (R18, `coir/servicos/termo.py`).
  Decididas pelo usuário em 18/11/2026, seguindo o especialista: (1) venda à vista sem ações em
  custódia, coberta por compra a termo, sem a movimentação da B3: fica o vencimento, opção (a) do
  parecer, com aviso forte (resultado em jogo e mês provável); o parâmetro
  `termo_venda_descoberta_sem_b3` não foi criado, por não haver outra leitura em uso; (2)
  liquidação por diferença na virada do mês (venda no fim do mês, liquidação no seguinte): o
  resultado fica na data da liquidação (art. 62 I, "data da liquidação"). O aviso forte não
  estima o imposto do mês provável (pediria uma segunda apuração). Sem confirmação documental: rótulo da venda a termo na movimentação (débito em
  "Liquidação Termo", presumido), tarifa da liquidação antecipada e ajuste do contrato por
  proventos (linha da B3 com quantidade maior que o contrato fica sem uso, sem aviso). Na
  liquidação parcial, os custos da nota vão para as partes pelo rateio comum do motor (pelo valor,
  centavos pelo maior resto), e não pelo resto na última parte: a soma fecha com a nota. Dois
  contratos iguais do mesmo ativo e corretora sem linha de quantidade exata: o de vencimento
  anterior consome primeiro (heurística).
- Aviso da compra a termo com vencimento em outro ano, sem venda no prazo do contrato: retirado em
  16/12/2026, a pedido do usuário. Liquidar no vencimento é o normal do contrato: as ações entram na
  carteira pelo preço a termo, como num exercício de opção. O especialista confirmou que nenhuma
  norma exige o alerta: sem venda, a data não muda resultado, DARF, limite nem o PM final
  (IN RFB 1.585/2015 arts. 56 §§3º e 5º, 58 e 62 §1º). Sobra a posição em 31/12, se o contrato foi
  antecipado antes da virada (Lei 9.250/1995 art. 25), o que o próprio comprador pediu e sabe.
  Continuam avisando: a venda a termo (a data muda o mês do ganho, e quem antecipa é o comprador) e
  o contrato que a movimentação da B3 cobre inteiro sem mostrar a liquidação (as duas fontes se
  contradizem).
- Contrato a termo em vários negócios da mesma nota: decidido em 16/12/2026, seguindo o parecer do
  especialista (`_casar` em `coir/servicos/termo.py`; casos TA-5). A linha "Liquidação Termo" é
  comparada com a soma do contrato, e não com cada negócio (antes, um contrato de 1.000 em 600 + 400
  podia ficar com a linha de outro contrato). Na B3, quem antecipa escolhe o contrato e a
  quantidade, mas a movimentação não traz o número dele. Para saber de qual negócio é a linha, nesta
  ordem: a linha do contrato inteiro; a quantidade e o preço de um negócio; só o preço, se a
  quantidade couber; a linha igual a tudo o que falta; a quantidade de um negócio só. O que sobra
  vai na proporção da quantidade que falta em cada negócio, em ações inteiras pelo maior resto.
  Negócios ao mesmo preço liquidam na ordem da nota, porque nada muda. Nenhuma norma diz qual
  negócio liquida primeiro: a proporção é critério, por analogia com a IN RFB 1.585/2015 arts. 56
  §4º e 58 (confiança média na compra, média/baixa na venda a termo, em que quem escolhe é o
  comprador). O custo fica entre os extremos possíveis, sem escolher o preço que favorece. A
  repartição presumida entre preços diferentes avisa só quando muda algo: na compra, venda à vista
  entre as partes ou 31/12 entre elas; na venda a termo, partes em meses diferentes.
- Coluna "Preço unitário" da linha "Liquidação Termo": a B3 não a documenta. No único caso real
  conferido (contrato em dois negócios, no vencimento), veio uma linha por negócio, com a quantidade
  e o preço a termo de cada um. Falta um caso real de antecipação parcial. O preço só é usado dentro
  do contrato; entre dois contratos, vale a ordem do vencimento quando a quantidade não identifica.
- Compra a termo que cobre posição já vendida antes do pregão dela, sem a movimentação da B3: aviso
  próprio desde 16/12/2026, por decisão do usuário, seguindo o especialista (`_ja_vendida` em
  `coir/engine/movimentos/termo.py`; casos TA-6). O cálculo continua no vencimento. Vale a posição
  no fim do pregão da compra a termo, porque a liquidação é, no mínimo, do dia útil seguinte. Avisa
  quando a liquidação fechou a posição vendida e podia ter caído num mês anterior, ou quando outra
  compra (à vista, por exercício ou a termo) fechou a posição antes dela: aí a data decide qual das
  duas a fechou. O texto é neutro (a posição pode estar coberta por aluguel) e não cita mês
  provável. Fica um aviso por contrato: se já há outro do serviço, a consequência entra nele; o
  aviso forte da venda no prazo do contrato prevalece. Sai depois do vencimento, quando a DARF de um
  mês anterior já pode ter vencido: avisar antes fica como melhoria. O dia útil seguinte ao pregão não
  considera feriado: na virada do mês, pode sair um aviso a mais.
  - Mês do resultado: nenhuma norma trata da venda feita antes e fechada por um termo. O art. 62 I da
    IN RFB 1.585/2015 fala da venda à vista na data da liquidação. Levar o resultado para a
    liquidação é leitura conjunta dos arts. 56 §§3º e 5º e 62 §1º (confiança média).
  - Sem isenção: o art. 59 §2º IV nega a isenção na alienação a termo, no vencimento ou na liquidação
    antecipada. Aplicá-lo à venda à vista anterior, fechada pelo termo, é critério conservador do
    COIR, não a letra da norma (confiança média).
  - Posição coberta por aluguel: para o tomador, o ganho é apurado na recompra (IN RFB 1.585/2015
    art. 76) e, desde 2026, na recompra ou, sem ela, na liquidação do empréstimo (Lei 15.265/2025
    art. 29 §§2º a 4º). Não há norma que trate de termo e aluguel juntos; o cálculo não muda.
- Marcação de FII/Fiagro sem isenção (R16, 01/12/2026): fica pelo código de negociação, o que a
  movimentação da B3 traz. O parecer preferia o CNPJ do fundo; com a troca de código, a marcação
  antiga deixa de alcançar o código novo sem aviso (marque de novo). A lista de fundos da tela sai
  dos que já pagaram rendimento.
- `data/feriados.csv` cobre de 2008 a 2031 (3.1.7). 2027 confere com o calendário da B3 (OC
  057/2026-VNC); 2028 a 2031 são projeção pelas mesmas regras (feriados nacionais conferidos com a
  lista da ANBIMA), marcada na descrição. Quando a B3 publicar o ano seguinte, conferir e trocar
  `ULTIMO_OFICIAL` em `tools/gerar_feriados.py`. Depois de 2031 o programa para com erro
  (a tela Simulação vai até novembro de 2031).

## Decisões da revisão contra a base normativa (10/11/2026)

Revisão completa em `docs/normas/revisao-2026-11-10.md`. O usuário pediu leitura conservadora nas
cinco perguntas principais:

1. Multa de mora depois da LC 236/2026: mantida como o Sicalc (ver a seção da DARF).
2. Taxa de custódia: sai do custo e não reduz a alienação (SC Cosit 227/2018 §§17-18; parâmetro
   `custodia_no_custo = false`; a conferência da nota continua somando todos os custos impressos).
3. Fração de desdobramento, grupamento, bonificação e cisão propostos pelo pacote da B3: a proposta
   leva a quantidade com a fração, que fica na posição até o leilão; o leilão a vende pelo custo
   médio (IN 1.585 art. 58 caput; Lei 6.404 art. 169 §3º). A subscrição continua só com ações
   inteiras. A proposta tirada só da movimentação da B3 (sem o pacote) traz a quantidade creditada,
   sem a fração: aí o usuário lança a fração.
4. Vencimento da DARF: pelo mês do pregão, como antes (IN 1.585 art. 56 §5º; IN 2.164/2023 art. 3º;
   P&R pergunta 730). A pergunta 745 (mês da liquidação) dá um prazo maior; o COIR paga antes.
5. Venda de ação em day trade: o day trade não tem isenção, mas o valor da venda **entra** na soma
   do limite de R$ 20 mil, como o exercício e o termo (parecer do especialista de 12/11/2026,
   seguido pelo usuário, que substitui a decisão de 10/11/2026). Base: Lei 11.033 art. 3º I e IN
   1.585 art. 59 I ("total das alienações desse ativo"); o §2º I e IV só afasta a isenção; quando a
   RFB quis tirar uma venda da soma, escreveu (art. 67 §3º, PME); CTN art. 111 II. O campo "Total em
   alienações de ações (op. comuns)" citado em 10/11 é do relatório de um sistema externo, não do
   programa IRPF. Parâmetro `day_trade_na_soma_limite = true`; o motor avisa quando o day trade
   fez o mês passar do limite; a tela mostra a soma e as duas parcelas. Efeito: mais imposto no mês
   em que só o day trade leva a soma acima do limite e há ganho comum; nunca menos imposto com
   `prejuizo_mes_isento_compensavel = true`. Casos em `tests/fiscal_cases/test_soma_limite_isencao.py`.

### Perguntas 6 a 20 da revisão: leitura conservadora (10/11/2026)

O usuário pediu leitura conservadora também nas demais perguntas de
`docs/normas/revisao-2026-11-10.md`: não reduzir imposto e não criar regra sem norma; onde o COIR
não tem o dado, avisar em vez de calcular.

6. Fiagro e FII: o motor continua a apurá-los juntos, como a ficha única do programa IRPF. A
   declaração avisa quando o ano tem ganho de um e perda do outro, porque só a compensação de FII
   com FII tem norma (IN 1.585 art. 37 §2º). Na dúvida, recolher sem a compensação cruzada
   (`coir/engine/fiagro.py`).
7. Decadência: no mês sem DARF paga, ainda que com IRRF retido, vale o CTN art. 173 I (5 anos de
   1º de janeiro do ano seguinte); com pagamento, o art. 150 §4º. O IRRF não conta como pagamento.
8. Código 20 (ganho isento de ações): soma só os meses com ganho isento positivo.
9. Amortização de FI-Infra ou FIP-IE acima do custo: o custo vai a zero e o excedente é avisado
   como rendimento do fundo, de alíquota zero, na mesma linha dos rendimentos (exclusiva 06,
   decisão de 09/11/2026). Antes o motor falhava. O rendimento de FIP-IE continua na 06.
10. OPA ou venda à companhia fora do pregão: sem evento novo. O COIR só recebe o que vem em nota
    de corretagem, que é negócio em bolsa; a alienação fora de bolsa é ganho de capital (GCAP), não
    compensa prejuízo de bolsa (SC Cosit 130/2023) e fica com o usuário.
11. Lotes de PME: padrão `proporcional` (SC Cosit 148/2025 §§32-33, por analogia), com a parte
    isenta arredondada para baixo; `isento_primeiro` e `tributado_primeiro` continuam como opções.
12. Aviso da Lei 15.270: a bonificação em ações com valor atribuído, desde 2026, gera aviso
    (pode ser emprego de lucros, P&R Altas Rendas perguntas 12 a 14); o reembolso de dividendos de
    BTC continua somado; a exceção dos lucros até 2025 não é aplicada pelo COIR, só lembrada.
13. Reembolso de dividendos de BTC desde 2026: continua isento por equivalência (decisão de
    19/10/2026); a opção `reduz_custo` (SC Cosit 153/2016, confiança baixa) não foi criada.
14. FII e Fiagro: parâmetros `fiagro_rendimento_isento` (isento só desde 11/06/2021) e
    `fii_isencao_minimo_cotistas` (50 até 2023, 100 desde 2024). Resolvida em 01/12/2026 (R16):
    o usuário marca o fundo sem isenção por período e motivo, e o rendimento não isento vai para
    a exclusiva 06 pelo líquido. Decisões do usuário, seguindo o parecer: (P1) a retenção vista na
    linha da B3 leva o rendimento à exclusiva mesmo sem marcação, com aviso; (P2) fundo marcado e
    pago sem retenção: só aviso, sem DARF (a fonte responde pelo imposto, PN Cosit 1/2002); (P3)
    marcação por fundo, período e motivo, pela data do pagamento (a IN 1.585 art. 40 §2º verifica
    os requisitos no fim do semestre ou na declaração da distribuição: a tela orienta o usuário);
    (P4) o IR mínimo continua sem esses rendimentos. O ganho na venda das cotas, os Bens e
    Direitos e o aviso da Lei 15.270 não mudam.
15. DIRPF: exercício sem `data/irpf/<ano>.yaml` continua só com aviso (hoje só o 2017; os de 2018
    a 2024 ganharam mapa em 12/2026, ver "Declaração anual"); novo aviso de obrigatoriedade pelos dados de bolsa (parâmetros `obrigatoriedade_bolsa_*`, pelo
    ano-calendário): o valor bruto de todas as vendas do ano (à vista, day trade, exercício, termo na
    liquidação e leilão de fração; parecer de 24/12/2026; `test_obrigatoriedade_dirpf.py`); os bens dispensados não são omitidos; sem relatório próprio para o ReVar.
16. Notas de 2015 com BTC como tomador (IN 1.022 art. 60 §2º II, remuneração no custo até
    01/09/2015): ignorado. A remuneração não entra no custo, o que não reduz o ganho.
17. Leilão de frações: continua na data do crédito, a única que a movimentação da B3 traz. Quem
    souber a data do pregão do leilão corrige o evento.
18. Saldo inicial (opções, futuros e posição vendida: parecer de 27/12/2026, abaixo): aceita o imposto acumulado abaixo do mínimo da DARF em 31/12, que continua
    acumulando no ano seguinte (Lei 9.430/1996 art. 68 §1º; migração 0010).
19. Dados de teste irreais: só anotados nas docstrings.
20. IR mínimo: total informativo dos ganhos líquidos em bolsa do ano (tributados e isentos), desde
    2026 (parâmetro `irpf_minimo_renda_anual`); o COIR não calcula o IR mínimo.

## Decisões do parecer de 16/11/2026 (B8 a B14)

- IRRF de day trade não abate o imposto de FII na DARF (parâmetro `irrf_day_trade_abate_fii = false`): a ficha de FII do programa IRPF não tem a linha; a lei permite (IN 1.585 art. 65 §8º I), e o parâmetro ligado devolve o comportamento anterior, com aviso. Substitui, nesse ponto, a decisão de 16/10/2026.
- Day trade só na mesma corretora também antes de 28/07/2010 (IN SRF 25/2001 art. 31 §6º; IN RFB 1.022/2010 art. 54 §6º, redação original).
- Rateio dos custos de futuros: fica pelo valor financeiro, o único critério escrito (IN 1.585 art. 56 §4º). A planilha externa rateia de outro jeito, com a mesma soma: diferença de método, não erro.
- Perda na venda de ação de PME: não compensa e não aparece como isento negativo (Lei 13.043/2014 art. 17 §2º). O COIR já fazia assim.
- Venda que cruza o zero no mesmo pregão: vale a ordem dos negócios (a primeira venda zera a posição, a seguinte abre a descoberto pelo próprio preço). Não há norma de preço médio de venda; a média do dia que a corretora mostra é só exibição, e o imposto total é o mesmo.
- Base do IRRF de 0,005% em opções: a soma dos prêmios recebidos e pagos no dia, se positiva (IN 1.585 art. 63 II e §1º II), e não a venda bruta. Só muda, em centavos, a repartição do IRRF entre a ficha de comuns e a de FII. Nota com um valor só de IRRF para day trade e operação comum: sem caso real, fica como está (as notas lidas trazem os dois valores).
- Custo do ativo recebido como dividendo: o valor corrente na entrega quando for menor que o atribuído no aviso (conservador), com aviso; o lançamento é o evento "Dividendo pago em bens" da tela Eventos, e o valor atribuído vai para os isentos 09. Rendimento de ETF: exclusiva 06 pelo líquido (ETF de ações só desde 2024). Dividendo de BDR: carnê-leão (DARF 0190) e ficha PF/Exterior, com o informe do depositário. Detalhes na seção Proventos. VAMO3 -> AMOB3 (dez/2024): segue só a cisão do pacote; a parte paga como dividendo em ações da Automob não é proposta (decisão do usuário).

## Saldos iniciais de derivativos e termo informado (parecer do especialista de 27/12/2026)

Nenhuma norma trata de "saldo inicial": é a posição que as notas dariam, digitada em 31/12. Cada uma segue a regra da
operação que a abriu. Casos em `tests/fiscal_cases/test_custodia_derivativos.py` e `tests/unit/test_termo_informado.py`.

- **Opção comprada:** entra pelo prêmio pago mais os custos, sem resultado em 31/12 (IN RFB 1.585/2015 arts. 56 §3º e 60).
  Venda, exercício e vencimento como na opção com nota. Na declaração, vai em Bens e Direitos.
- **Opção lançada:** entra pelo prêmio recebido menos os custos. O ganho sai na recompra, no exercício ou no vencimento (art. 60).
- **Vendida a descoberto (ação, unit, ETF, BDR, FII):** entra pela receita líquida. O resultado é da recompra (art. 76; Lei
  13.043/2014 art. 9º até 2025; Lei 15.265/2025 art. 29). Outros tipos (direito, FIDC, ETF de renda fixa etc.) são
  recusados, por falta de norma.
- **Limite de R$ 20 mil na vendida:** é o do mês da venda (a mesma leitura da recompra com nota), que o COIR não tem. Tributada por padrão, com
  aviso; isenta só se o usuário declarar que as vendas daqueles meses ficaram no limite, e só em ação. A perda compensa nos dois casos
  (critério conservador, confiança média). Duas contas com respostas diferentes: vale a conservadora.
- **Futuro:** entra com a soma dos ajustes desde a abertura, menos os custos, e o resultado sai no encerramento (Lei 11.051/2004 art. 32;
  IN 1.585 art. 61). Quem já tributou os ajustes mês a mês informa 0. Não vai a Bens e Direitos nem a Dívidas.
- **Comprado e vendido em contas diferentes:** o custo médio é único por CPF (art. 58), então lança-se o líquido. A Lei 15.265/2025
  art. 29 §§2º e 3º admite outra leitura; decisão do usuário pendente.
- **Em dobro:** custódia de ativo que as notas já dão aberto na data é recusada ao gravar, pela tela ou
  pelo CSV, assim como a mesma quantidade lançada de novo no ano seguinte. No motor (custódia já gravada), só avisa.
- **Termo com a data informada:** a alienação e a entrada das ações são da data da liquidação (arts. 59 §2º IV e 62). A linha da B3
  prevalece. Parte informada com a mesma data, ou com a mesma quantidade até 3 pregões da linha da B3, é a mesma liquidação (o usuário
  pode ter digitado o dia do pedido). Entregue em mais de um dia, vale a soma.
  Com dois contratos do mesmo ativo, a data informada diz de qual é a linha da B3; a data vale só para a conta em que foi digitada.
  Contrato em vários negócios: a mesma repartição de 16/12/2026. PME: conta a data informada para
  saber se a liquidação caiu no prazo da isenção.
- **Termo em aberto em 31/12:** não entra na custódia; a nota do contrato é importada ou digitada. As ações vendidas a termo e ainda não
  entregues entram.

## Pontos do v2.02 a corrigir (ver docs/PLANO.md, Diagnóstico)
- Isenção inferida por "IRRF < R$ 1" (falha com 2+ corretoras; pode isentar ETF).
- Sem categoria FII.
- Saldo de IRRF não transportado (L = J − K no próprio mês) — conferir.
- DARF sem mínimo de R$ 10 e vencimento no último dia corrido.
- Taxas de futuros e trocas de ticker fixas no código.

## Aviso
Este documento orienta a implementação; não substitui contador/advogado tributarista. Divergências de
entendimento devem virar parâmetro configurável e decisão explícita do usuário.
