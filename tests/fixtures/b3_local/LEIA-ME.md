# Tabelas da bolsa para os testes

As tabelas da B3 não ficam no repositório (ADR 0006): cada computador as coleta para uso próprio,
em `<pasta de dados>/b3_local/atual/`. Os testes precisam de umas poucas linhas para resolver os
nomes de pregão das notas fictícias e dos casos de teste. Ficam aqui, no mesmo formato da coleta.

- São só as linhas que algum teste usa (poucas dezenas por arquivo), não um recorte das tabelas.
  Trazem nome de pregão, ticker, ISIN e CNPJ de companhias e fundos: identificadores públicos que
  também saem impressos nas notas de corretagem. Não trazem cotação, evento nem provento.
- `eventos_b3.csv`, `proventos_b3.csv` e `proventos_historico_b3.csv` só têm o cabeçalho: o teste
  que precisa de evento ou provento escreve o seu na pasta temporária dele e aponta a fonte da
  bolsa para lá (`referencias.definir_fonte_b3("local", pasta)`).
- `tests/conftest.py` liga a fonte da bolsa nesta pasta em todo teste, menos nos `golden`, que
  leem a coleta real em `COIR_DADOS`.
- Teste novo que precisa de um nome: acrescente só a linha dele, escrita à mão, no arquivo certo.
  Nunca copie uma tabela coletada para cá: `tests/unit/test_procedencia.py` aceita tabela da
  bolsa no repositório só nesta pasta.
