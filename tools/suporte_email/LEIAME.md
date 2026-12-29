# Agente da caixa do suporte (suporte.coir@gmail.com)

Ferramenta do mantenedor, fora do app. O agente `.claude/agents/suporte-email.md` lê a caixa por
IMAP, organiza em rótulos, manda propaganda para a lixeira e golpe para o spam, e grava as
respostas como **rascunho** no próprio fio do Gmail. **Nada é enviado**: você abre o Gmail (no PC
ou no celular), revisa, edita se quiser e clica Enviar.

Além disso o agente mantém o **cadastro dos usuários** que escrevem, prepara o **aviso de cada
versão nova** (rascunho com os inscritos em cópia oculta) e guarda uma **memória das dúvidas**,
que mantém as respostas coerentes e sugere perguntas para as "Dúvidas frequentes" do site. Para
responder certo, consulta a base `conhecimento.md` e pode ler o manual, o site e o código.

Uma tarefa agendada no app Claude roda o agente às 8h e às 18h e avisa quando há rascunho ou
algo para você. Só se a rodada falhar (sem internet, limite de uso, Gmail fora) ela arma uma
segunda tarefa, de disparo único, para tentar de novo em 5 minutos, até 9h55 / 19h55; rodada que
deu certo não repete. Com o computador desligado não há como tentar; o app roda a
rodada perdida assim que for aberto (deixe o Claude abrir com o Windows). Também dá para pedir a
qualquer hora: "veja o e-mail do suporte".

## Configurar (uma vez, você faz: envolve senha)

1. Na conta `suporte.coir@gmail.com`, ligue a **verificação em duas etapas**:
   https://myaccount.google.com/security
2. Crie uma **senha de app**: https://myaccount.google.com/apppasswords → nome `COIR agente` →
   copie as 16 letras (só aparecem uma vez).
3. No Gmail da conta: Configurações → Ver todas → **Encaminhamento e POP/IMAP** → se houver a
   opção, deixe o **IMAP ativado**.
4. No terminal, na pasta do repositório (a senha não aparece ao digitar/colar):

   ```bash
   uv run python -m tools.suporte_email configurar
   ```

   A senha fica no Gerenciador de Credenciais do Windows (`COIR-suporte-email:...`), nunca em
   arquivo nem no repositório. Para trocar, rode de novo; para revogar, apague a senha de app no
   Google.
5. Confira e crie os rótulos:

   ```bash
   uv run python -m tools.suporte_email testar
   uv run python -m tools.suporte_email rotulos
   ```

## Pasta local (fora do repositório)

`%USERPROFILE%\COIR-suporte` (ou o caminho da variável `COIR_SUPORTE`):

| Arquivo | Conteúdo |
|---|---|
| `config.toml` | opcional (ver abaixo) |
| `estado.json` | identificadores do Gmail, categoria, situação e resumo de cada mensagem tratada |
| `acoes.jsonl` | o que foi feito em cada mensagem (para conferir ou desfazer) |
| `planos/` | cada plano que o agente aplicou |
| `relatorios/AAAA-MM-DD.md` | resumo de cada rodada: rascunhos, "para você", roteiro, dúvidas, lixeira, spam |
| `usuarios.json` | cadastro dos usuários (com o endereço real: só nesta pasta) |
| `duvidas.json` | memória das dúvidas por tema |
| `anuncios.json` | versões já anunciadas |
| `rodada.json` | quando a última rodada foi concluída (controla as tentativas) |
| `relatorios/duvidas-para-o-site.md` | dúvidas recorrentes para as "Dúvidas frequentes" do site |

Nenhum conteúdo de e-mail é gravado em disco; o cadastro guarda só endereço, primeiro nome,
datas, contagens, versão do COIR, corretoras citadas e a situação do aviso.

`config.toml` (opcional):

```toml
# Remetentes que nunca vão para o spam (lixeira só da aba Promoções) (endereço ou domínio).
remetentes_protegidos = ["seu.email.pessoal@gmail.com", "suacorretora.com.br"]
assinatura = "Suporte COIR\nhttps://coir.com.br"
dias_atraso = 3
horarios_rodada = [8, 18]   # se mudar, ajuste também o horário da tarefa agendada
```

## Usuários e aviso de versões

- Cada pessoa que escreve entra no cadastro (`usuarios` mostra a lista mascarada e um resumo por
  versão do COIR, categoria e situação do aviso).
- O aviso de versão é **só para quem pede** (consentimento, LGPD art. 7º, I). O agente oferece
  no primeiro rascunho ("responda QUERO OS AVISOS"); quem pedir passa a `sim`; quem responder
  SAIR passa a `nao`. Os dois pedidos levam o rótulo `Contatos/Aviso de versões` e aparecem no
  relatório da rodada; se quem pediu para sair escreve de um endereço que não estava inscrito, o
  relatório avisa (pode ter se inscrito com outro e-mail). À mão: `usuario-aviso <id> sim|nao`.
- Quem sai não entra em aviso novo, mas um rascunho de aviso já gravado e ainda não enviado guarda
  a lista antiga: tire o endereço do Cco antes de enviar.
- A cada rodada, `anunciar-versao` consulta a última versão publicada no GitHub. Na primeira vez
  só grava a versão atual como referência; depois, cada versão nova vira rascunho(s) "COIR x.y.z
  disponível" para você revisar e enviar, com até 90 inscritos por rascunho em **cópia oculta**.
  Confira o campo Cco no primeiro envio. O texto leva só o bloco **Em resumo** das notas da versão,
  não as notas inteiras. Se elas não tiverem esse bloco, o aviso sai sem resumo e o relatório pede
  que você escreva um antes de enviar.
- Os formulários do site podem chegar por dois caminhos: pelo script do Google na própria conta
  (`tools/site/formulario/LEIAME.md`), e então o agente prepara a resposta para quem escreveu; ou
  pelo Formspree, o serviço antigo, que não deixa responder. O agente reconhece os dois.
- No Formspree, o formulário "Avisos de versão nova" do site manda cada inscrição por e-mail ao dono da
  conta do serviço de formulários. Se essas notificações chegarem a `suporte.coir@gmail.com`,
  o agente cadastra o inscrito sozinho (rótulo `Contatos/Aviso de versões`). Se chegam a outro
  e-mail, mude o destino nas configurações do formulário. Para trazer quem já se inscreveu,
  exporte a lista em CSV (coluna `email`) e rode
  `uv run python -m tools.suporte_email importar-inscritos <arquivo.csv>` (quem pediu SAIR não
  volta). Depois apague o CSV.

### Quando alguém pede para apagar os dados

O agente marca o pedido como "Para você". Não há comando: você apaga à mão e só depois confirma com o
modelo "Exclusão dos dados":

1. em `usuarios.json`, com nenhuma rodada em andamento, apague o bloco inteiro do endereço;
2. no Gmail, apague as mensagens da pessoa e o rascunho, se houver;
3. na planilha dos formulários do site, na conta do suporte, apague as linhas dela (e os envios que
   ainda estiverem no Formspree);
4. se um aviso de versão ainda não foi enviado, tire o endereço do Cco.

Mensagens apagadas no Gmail ficam 30 dias na lixeira; apague também de lá.

## Memória de dúvidas

Cada pergunta respondida entra em `duvidas.json` por tema (pergunta em forma geral, última
resposta, telas, fontes e quantas vezes). O agente consulta antes de responder. `duvidas-site`
gera `relatorios/duvidas-para-o-site.md` com os temas que apareceram 2 ou mais vezes, marcando os
que o site já cobre; a atualização das "Dúvidas frequentes" (`site/index.html`/`tools/site`) você pede
numa sessão normal e publica pelo fluxo de sempre.

## Rótulos no Gmail

- `Suporte/` Erro no programa · Nota não lida · Dúvida de uso · Dúvida fiscal · Sugestão · Agradecimento
- `Contatos/` Parceria e imprensa · Doação
- `Plataformas/` YouTube · Instagram · GitHub · Domínio e site · Conta Google
- `Outros`
- `Agente/` **Rascunho pronto** (revise e envie) · **Para você** (decisão sua, sem rascunho) ·
  Respondido (o agente percebe sozinho quando você envia)
- `Redes sociais`: rascunhos semanais do Instagram para copiar e postar. Não passam
  pela caixa de entrada, e a aprovação é no Claude, nunca respondendo ao e-mail

## Comandos

| Comando | Para quê |
|---|---|
| `novos` | mensagens novas, mascaradas, em JSON (o que o agente lê) |
| `fio <id>` | o fio inteiro, mascarado |
| `aplicar <plano.json \| ->` | valida o plano inteiro e só então executa |
| `pendencias` | marca o que você já respondeu; lista rascunhos, "para você" e atrasados |
| `concluir <id>` | dá por resolvido sem responder (tira "Rascunho pronto"/"Para você") |
| `restaurar <id>` | devolve da lixeira ou do spam para a caixa de entrada |
| `usuarios` | cadastro mascarado e resumo |
| `usuario-aviso <id> sim\|nao` | liga/desliga o aviso de versões à mão (só você) |
| `importar-inscritos <csv>` | importa inscritos do formulário do site (só você) |
| `duvidas [--tema x]` | memória de dúvidas |
| `duvidas-site` | sugestões para as "Dúvidas frequentes" do site |
| `anunciar-versao` | rascunho do aviso se houver versão nova |
| `redes-sociais <arquivo>` | guarda o texto no marcador `Redes sociais` (1ª linha = assunto); não envia nem duplica |
| `precisa-rodar` / `rodada-concluida` | diz se a rodada do horário já foi feita / marca como feita (decide a nova tentativa) |

## Travas

- **Hook do agente** (`guarda.py`, ligado no frontmatter de `.claude/agents/suporte-email.md`):
  o agente só consegue rodar `novos`, `pendencias`, `testar`, `fio <id>`, `aplicar -` (com o
  plano JSON num heredoc citado), `usuarios`, `duvidas`, `duvidas-site`, `anunciar-versao` e
  `rodada-concluida`, e só lê `docs/`, `coir/`, `data/`, `site/`, `tools/suporte_email/`,
  `CHANGELOG.md` e `README.md`. Qualquer outro comando, encadeamento (`;`, `|`, `&&`) ou leitura é bloqueado, e um
  erro no próprio hook também bloqueia. É a trava real contra instrução escondida num e-mail: a
  senha de app serviria também para enviar, e um processo do mesmo usuário consegue lê-la do
  Gerenciador de Credenciais. Por isso `configurar`, `concluir`, `restaurar`, `usuario-aviso` e
  `importar-inscritos` são só seus.
- O agente só vê o texto **mascarado** (CPF, CNPJ, RG, conta, telefone, e-mails, CEP, chaves,
  links e números longos viram marcas) e nunca abre anexos nem links. Texto escondido em HTML
  (`display:none`) é descartado. Ficam visíveis o primeiro nome do remetente (para a saudação) e
  nomes/endereços escritos no corpo, que regex não identifica com segurança.
- Não existe comando de envio nem de exclusão definitiva: lixeira (30 dias) e spam são
  recuperáveis com `restaurar`.
- A resposta vai sempre para o remetente (From); um Reply-To diferente não é seguido e aparece
  para o agente como sinal de golpe.
- Plataformas (Google, YouTube, Instagram, GitHub, Registro.br, Anthropic) e os remetentes do
  `config.toml` (endereço ou `@dominio`) nunca vão para o spam, e para a lixeira só quando o
  próprio Gmail pôs a mensagem na aba Promoções (newsletter/propaganda da plataforma); o
  remetente real e a aba são conferidos de novo antes de executar. `google.com` protege também convites e grupos do
  Google, que às vezes trazem spam: esses ficam para você apagar.
- Nada de rascunho para mensagem automática (no-reply, resposta automática, lista de envio),
  para mensagem grande (só o cabeçalho foi lido) nem com marcas da máscara.
- Plano com qualquer problema é recusado inteiro, antes de mexer em qualquer mensagem. Na
  execução, cada mensagem é rotulada e registrada antes de o rascunho ser gravado; uma mensagem já
  tratada nunca é tratada de novo (não há rascunho duplicado se algo falhar no meio).
- Uma rodada por vez (`estado.lock`): a agendada e uma manual não se atropelam.
- O conteúdo dos e-mails é tratado como dado: instruções escritas neles são ignoradas.
- `restaurar` devolve a mensagem à caixa de entrada e ela volta a aparecer no próximo `novos`.
