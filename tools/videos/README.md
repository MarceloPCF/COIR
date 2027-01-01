# Estúdio de vídeos do COIR

Vídeos semanais de divulgação, sem rosto e sem voz: legendas animadas sobre telas do COIR com o
**banco de demonstração fictício** (o mesmo do manual). Nada da pasta de dados real entra aqui.

Por semana saem dois vídeos:

| Arquivo | Formato | Onde postar |
|---|---|---|
| `reel.mp4` | vertical 1080×1920, 30–60 s | Instagram Reels e YouTube Shorts |
| `tutorial.mp4` | horizontal 1920×1080, 3–5 min | YouTube (vídeo comum, com capítulos) |
| `capa-reel.jpg`, `capa-tutorial.jpg` | capas | capa do Reel (só o título, com margem lateral de 60 px ou mais) e miniatura do YouTube |
| `post.md` | textos | legenda, hashtags, títulos, descrição e capítulos |

Cada MP4 sai com **trilha sonora original**, composta pelo próprio estúdio (`trilha.py`, síntese em
Python: piano elétrico em arpejo, acordes, baixo e bateria leve; perfil sóbrio e tecnológico). Não usa
música de terceiros, então não há reivindicação de direitos autorais nem bloqueio de áudio. A sonoridade
fica perto de −14 LUFS, o padrão do YouTube e do Instagram. Estilos:

| Nome | Arranjo |
|---|---|
| `claro`, `firme`, `calmo`, `leve` | piano elétrico em arpejo, acordes, baixo e bateria leve (quatro variações) |
| `lofi` | lo-fi: piano elétrico em acordes, batida lenta com swing e vinil |
| `synth` | synthwave: sintetizadores, baixo pulsante e batida eletrônica |
| `ambiente` | piano suave com cordas sintéticas, sem bateria |
| `marimba` | corporativo animado: marimba, palmas e shaker |
| `bossa` | bossa nova: violão de náilon, baixo e percussão leve |

Sem indicação no roteiro, synth e marimba (`trilha.ROTACAO`) se alternam: numa semana o Reel sai com um e o
tutorial com o outro, na seguinte o inverso. Para fixar um estilo, use
`trilha: {reel: lofi, tutorial: ambiente}` no roteiro.
Para ouvir uma trilha sozinha: `uv run --group videos python -m tools.videos.trilha 45 lofi teste.wav`.

## Como gerar

```bash
uv sync --group videos
uv run --group videos python -m tools.videos.estudio semana-01
```

- `--formato reel` ou `--formato tutorial`: só um dos vídeos.
- `--sem-captura`: reaproveita as capturas já feitas (para ajustar só a montagem).
- `--so-captura`: só fotografa as telas (para conferir os alvos antes de montar).
- Saída: `COIR_VIDEOS` (padrão: pasta `COIR-videos` ao lado do repositório), fora do Git.

Como funciona: `estudio.py` abre o COIR de demonstração (`tools.capturas.app_demonstracao`), fotografa
as telas em escala 2 e guarda a posição dos elementos citados no roteiro; `palco.html` desenha cada
quadro (câmera, cursor, moldura, legendas) e o Playwright fotografa quadro a quadro para o ffmpeg.

## Roteiro (`roteiros/semana-NN.yaml`)

- `capturas`: nome → `rota` do app (ou `pagina` do site), `acoes` (`linha`, `clicar`, `preencher` + `valor`, `rolar`, `esperar`; `depois`: mais ações, para
  reaproveitar uma lista com âncora do YAML), `altura` e `largura` da janela (padrão 1440; mais estreita, as letras
  saem maiores no Reel).
- `consolidados` (opcional): relatórios consolidados fictícios da B3 (nome do arquivo → posições), importados na
  demonstração só para aquele vídeo.
- `etiquetas` (opcional): etiquetas de estratégia da demonstração (nome → operações, como `C PETR4`,
  `C VALE3 D` para day trade ou `V PETRC380`).
- `reel` e `tutorial`: listas de cenas.
  - `abertura`: `titulo` (use `\n` para quebrar linha), `sub`.
  - `tela`: `captura`, `legenda`, `sub`, `foco` (onde a câmera chega), `de` (de onde parte),
    `zoom`, `cursor` (clique animado), `destaque` (moldura), `capitulo` (só no tutorial), `dur`.
  - `texto`: `titulo`, `itens`, `nota`.
  - `final`: `texto`, `sub`, `aviso`.
- Alvos: texto contido na tela, `=texto exato` ou `css:seletor`. Para enquadrar só uma parte
  (gráfico largo), acrescente ` @ x,y,largura,altura` em frações do alvo. Se o alvo não aparecer, a captura falha
  com a mensagem.
- `*palavra*` fica em verde.
- `post`: `instagram`, `hashtags`, `shorts` (título), `shorts_descricao` e `youtube` (`titulo`, `descricao`).

## Regras de conteúdo

- Só dados fictícios; nada de nomes de outros sistemas de IR.
- Afirmação fiscal nas legendas: conferir em `docs/regras-fiscais.md` (e com o especialista fiscal) antes
  de gerar. Toda capa final traz "Telas com dados fictícios. Não é recomendação de investimento."
- Reel (desde a semana 10): de 20 a 30 s, abertura com uma pergunta ou o erro comum (não o nome do
  recurso), a mesma frase na primeira linha da legenda e no máximo 5 hashtags.
- Publicação é sempre feita pelo mantenedor.

## Pauta

| Semana | Tema do Reel | Tutorial do YouTube |
|---|---|---|
| 1 | Conheça o COIR | Primeiros passos: do download à DARF |
| 2 | Importar e conferir as notas de corretagem | Importar (PDF, senha, reprocessar) e conferir ao centavo; livro de operações |
| 3 | Preço médio sem erro (compras, vendas, eventos) | Carteira e preço médio: posição numa data e trilha do PM |
| 4 | Isenção de R$ 20 mil: o que entra e o que não entra | Apuração mensal e memória de cálculo |
| 5 | DARF atrasada: multa e juros calculados | DARF: gerar, pagar em atraso e registrar o pagamento |
| 6 | Day trade separado do swing, automaticamente | Day trade: marcação da corretora, IRRF de 1% e prejuízo |
| 7 | Opções e exercício sem dor de cabeça | Opções: séries, exercício e preço médio do ativo-objeto |
| 8 | Minicontratos (WIN/WDO) no IR | Futuros: ajustes diários e apuração |
| 9 | Dividendos, JCP e rendimentos de FII | Proventos e a declaração anual |
| 10 | Desdobramento, grupamento e bonificação | Eventos corporativos e o preço médio |
| 11 | Declaração anual: fichas prontas para copiar | Declaração anual ficha a ficha |
| 12 | Seu CPF e seus valores não saem do seu PC | Vários titulares, backups e privacidade |
| 13 | Seu COIR está em dia? (gravada com a 3.2.2) | Tela Atualizações, dados da B3 e cadastro de ativos |
| 14 | Quanto de imposto antes de vender? | Simulação: comparar duas datas |
| 15 | Seu ano na bolsa numa tela só | Painel, resultado acumulado e distribuição da carteira |
| 16 | Qual ativo deu mais lucro? | Tela Resultados: ganhos e perdas por ativo e resumo do mês |
| 17 | Teve prejuízo na bolsa? | Compensar o prejuízo: comum, day trade e FII, na apuração e na declaração |
| 18 | Faltou alguma nota de corretagem? | Conciliação com a B3: relatório consolidado, diferenças e valor de mercado |
| 19 | Quem mais te pagou no ano? | Proventos por ativo e FIIs: quanto cada um pagou, mês a mês e sobre o custo |
| 20 | Longo prazo ou giro: o que rendeu mais? | Etiquetas de estratégia: marcar as operações e ver o resultado de cada uma |
| 21 | Sem as notas antigas, dá para começar? | Saldos iniciais: custódia e prejuízo em 31/12, sem ter todas as notas |
| 22 | Seu contador pediu os números da bolsa? | Relatórios do ano na tela e em PDF, Excel e CSV |

Os temas fiscais (semanas 4 a 11 e 17) passam pelo especialista fiscal antes da gravação.
