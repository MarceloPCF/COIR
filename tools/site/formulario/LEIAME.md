# Formulários do site na conta do suporte (Google Apps Script)

Substitui o Formspree. O script roda na conta `suporte.coir@gmail.com`, de graça:

1. grava cada envio numa planilha da conta, **antes** de qualquer e-mail;
2. manda o envio para a caixa do suporte, e o botão **Responder** já vai para quem escreveu;
3. manda uma confirmação, de texto fixo, a quem deixou o e-mail;
4. de hora em hora, reenvia ao suporte o que ficou `pendente` (cota do dia esgotada).

O agente do suporte reconhece esses e-mails e prepara o rascunho da resposta para a pessoa.

| Arquivo | O que é |
|---|---|
| `Codigo.gs` | o script; a cópia de referência é esta, não a do editor do Google |
| `appsscript.json` | permissões e modo de publicação |

## Instalar (uma vez, você faz: envolve a sua conta)

Entre **só** na conta `suporte.coir@gmail.com` (uma janela anônima evita misturar com a pessoal).

1. Em https://sheets.new, crie a planilha e chame-a de `COIR - formulários do site`. Não a compartilhe.
2. Na planilha: **Extensões → Apps Script**. Apague o que vier no editor e cole o `Codigo.gs`.
3. Em **Configurações do projeto** (engrenagem), marque a opção de mostrar o arquivo de manifesto
   `appsscript.json` no editor. Volte ao editor, abra-o, cole o conteúdo do nosso e salve os dois.
4. Escolha a função `preparar` no alto do editor e clique em **Executar**. O Google pede autorização
   para enviar e-mail e para ver e editar as planilhas **desta conta**; o script não pede acesso à
   caixa de entrada. Como o script é seu e não passou pela verificação do Google, aparece um aviso:
   confira que o projeto é o seu e siga por **Avançado**. A aba `Envios` aparece na planilha.
5. **Implantar → Nova implantação → App da Web**, com "Executar como" em **Eu** e "Quem pode acessar"
   em **Qualquer pessoa** (não "qualquer pessoa com Conta do Google"). Copie o endereço que termina
   em `/exec`.
6. Abra esse endereço no navegador, sem estar em conta nenhuma: deve aparecer `"ok":true`.
7. Em **Acionadores** (relógio) → **Adicionar acionador**: função `enviarPendentes`, baseado no tempo,
   contador de horas, a cada hora.

## Testar antes de trocar

Ponha o endereço em `FORMULARIO_GOOGLE` (`tools/site/gerar_sites.py`), gere e abra a página local:

```bash
uv run python tools/site/gerar_sites.py
uv run python -m http.server 8000 --bind 127.0.0.1 --directory site
```

Em http://127.0.0.1:8000, com um e-mail seu que **não** seja o do suporte, confira:

- [ ] os três formulários dizem que o envio deu certo (é o teste de o navegador poder ler a resposta
      do Google, o que a documentação dele não garante);
- [ ] as três linhas estão na planilha, com data em "Aviso ao suporte";
- [ ] os três e-mails chegaram à **entrada** do suporte, e Responder aponta para o seu e-mail;
- [ ] a confirmação chegou, e não no spam;
- [ ] `uv run python -m tools.suporte_email novos` mostra `"formulario_site": true` nos três. Se não
      mostrar, o Gmail não pôs o rótulo de enviados nessas mensagens: **não troque** e avise.

Só depois publique a página. O Formspree pode ficar ativo umas semanas, para quem estiver com a página
antiga aberta. Antes de encerrar a conta:

- [ ] abra os envios que o Formspree marcou como spam: pode haver alguém esperando resposta;
- [ ] exporte as inscrições nos avisos e traga-as com `importar-inscritos`
      (`tools/suporte_email/LEIAME.md`).

**Para voltar atrás:** esvazie `FORMULARIO_GOOGLE`, troque o nome do serviço em
`tools/site/privacidade.md`, gere a página inicial e a Privacidade e publique de novo.

## Mudar o script depois

Mude aqui, rode `uv run pytest tests/unit/test_formulario_google.py` (precisa do Node), cole no editor
e use **Implantar → Gerenciar implantações → Editar → Nova versão**. Uma "Nova implantação" mudaria o
endereço, e o site continuaria no antigo.

Campo, limite ou assunto novo no formulário tem de mudar também no `Codigo.gs`; o teste acusa.

## Limites

- Conta gratuita: 100 destinatários de e-mail por dia. As confirmações param quando restam 40, que
  ficam para os avisos ao suporte. O Google pode mudar a cota sem aviso:
  https://developers.google.com/apps-script/guides/services/quotas
- Contra abuso: campo invisível, 10 envios por minuto, 300 por dia e uma confirmação a cada 6 horas por
  endereço. O script não vê o endereço de internet de quem envia, então o limite é geral. Se vier spam,
  o próximo passo é o Turnstile, da Cloudflare.
- Falhas aparecem em **Execuções**, no editor, sem os dados da pessoa.
- A planilha tem dados pessoais: quando alguém pedir para apagar, apague também a linha dela.
