"""Ferramenta do mantenedor para a caixa suporte.coir@gmail.com (não faz parte do app).

O agente ``.claude/agents/suporte-email.md`` usa estes comandos para ler a caixa por IMAP,
rotular, mandar propaganda para a lixeira, spam para a pasta Spam e gravar respostas como
**rascunho** no Gmail. Nada é enviado: o mantenedor revisa e clica Enviar no Gmail.

Privacidade: o Claude só vê o que ``novos``/``fio`` imprimem, já mascarado (CPF, CNPJ, conta,
telefone, e-mails, CEP, números longos); anexos nunca são abertos. Nenhum conteúdo de e-mail é
gravado em disco; o estado local (pasta ``COIR_SUPORTE``, fora do repositório) guarda só
identificadores do Gmail, categorias e resumos mascarados.

Uso: ``uv run python -m tools.suporte_email --help``.
"""
