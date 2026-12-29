/**
 * Formulários do site do COIR (https://coir.com.br), na conta do suporte.
 *
 * Cada envio vira uma linha da planilha e, depois, um e-mail para a caixa do suporte com
 * "Responder a" apontando para quem escreveu. Quem deixou o e-mail recebe uma confirmação.
 * Como instalar, testar e atualizar: tools/site/formulario/LEIAME.md, no repositório.
 *
 * A cópia de referência é a do repositório: mude lá, rode os testes e só então cole aqui.
 */

var CONTA = 'suporte.coir@gmail.com';
var ABA = 'Envios';
var COLUNAS = ['Protocolo', 'Recebido em', 'Formulário', 'E-mail', 'Nome', 'Assunto', 'Corretora',
               'Segmento', 'Mensagem', 'Autoriza publicar', 'Aviso ao suporte'];
var COLUNA_AVISO = COLUNAS.length;
var PENDENTE = 'pendente';

var ESPERA_MS = 15000;          // fila de envios simultâneos (a página espera 30 s)
var ENVIOS_POR_MINUTO = 10;
var ENVIOS_POR_DIA = 300;
var RESERVA_DE_EMAILS = 40;     // da cota diária do Google, só para os avisos ao suporte
var CONFIRMACAO_A_CADA_S = 21600;  // 6 h (o máximo do cache): uma por endereço e formulário
var LINHAS_REVISTAS = 500;      // quantas das últimas linhas enviarPendentes confere

/** O campo oculto _subject diz qual é o formulário. Limites iguais aos da página. */
var FORMULARIOS = {
  'COIR: mensagem do site': {
    obrigatorios: ['assunto', 'mensagem'],
    limites: { assunto: 60, mensagem: 3000, nome: 40, email: 254, autoriza_publicar: 3 },
    confirmacao: 'Recebemos a sua mensagem. Ela será lida por uma pessoa e, se for o caso, a ' +
                 'resposta virá deste endereço.'
  },
  'COIR: aviso de versão nova': {
    obrigatorios: ['email'],
    limites: { email: 254 },
    confirmacao: 'O seu e-mail foi incluído nos avisos de versão nova do COIR. Eles virão deste ' +
                 'endereço.\n\nPara sair, responda SAIR a qualquer momento, inclusive a este e-mail.'
  },
  'COIR: pedido de corretora': {
    obrigatorios: ['corretora'],
    limites: { corretora: 80, segmento: 120, mensagem: 2000, email: 254 },
    confirmacao: 'Recebemos o seu pedido de corretora. Se faltar alguma informação, o contato virá ' +
                 'deste endereço.'
  }
};

/** [campo do formulário, nome no e-mail e na planilha]; a mensagem vai no fim do e-mail. */
var CAMPOS = [['assunto', 'Assunto'], ['corretora', 'Corretora'], ['segmento', 'Segmento'],
              ['nome', 'Nome'], ['email', 'E-mail'], ['autoriza_publicar', 'Autoriza publicar']];

/** Rode uma vez pelo editor: guarda qual é a planilha e cria o cabeçalho. */
function preparar() {
  var planilha = SpreadsheetApp.getActiveSpreadsheet();
  // Publicado na web, o script não enxerga a planilha "ativa": só abre pelo identificador.
  PropertiesService.getScriptProperties().setProperty('PLANILHA', planilha.getId());
  var aba = planilha.getSheetByName(ABA) || planilha.insertSheet(ABA);
  if (aba.getLastRow() === 0) {
    aba.appendRow(COLUNAS);
    aba.setFrozenRows(1);
  }
  console.log('Pronto. E-mails que ainda cabem na cota de hoje: ' + MailApp.getRemainingDailyQuota());
}

/** Para conferir no navegador se a publicação está no ar. */
function doGet() {
  return responder_({ ok: true, servico: 'formulários do COIR' });
}

function doPost(e) {
  var trava = LockService.getScriptLock();
  try {
    var p = (e && e.parameter) || {};
    // Campo invisível preenchido: é robô. Responde como se tivesse dado certo e descarta.
    if (p._gotcha) return responder_({ ok: true });
    var envio = conferir_(p);
    if (envio.erro) return falha_(envio.erro);
    if (!trava.tryLock(ESPERA_MS)) return falha_('OCUPADO');
    if (passouDoLimite_()) return falha_('LIMITE');
    // A planilha vem primeiro: se o e-mail falhar ou a cota acabar, a mensagem não se perde.
    var aba = aba_();
    aba.appendRow(linha_(envio));
    SpreadsheetApp.flush();
    if (avisarSuporte_(envio)) {
      aba.getRange(aba.getLastRow(), COLUNA_AVISO).setValue(new Date());
      confirmar_(envio);
    }
    return responder_({ ok: true });
  } catch (erro) {
    console.error('Falha no envio: ' + erro.name);  // sem o texto, que pode ter dados da pessoa
    return falha_('FALHA');
  } finally {
    if (trava.hasLock()) {
      SpreadsheetApp.flush();  // grava antes de liberar a fila
      trava.releaseLock();
    }
  }
}

/** Acionador de hora em hora: manda ao suporte o que ficou pendente (cota do dia esgotada). */
function enviarPendentes() {
  var trava = LockService.getScriptLock();
  if (!trava.tryLock(ESPERA_MS)) return;
  try {
    var aba = aba_();
    var ultima = aba.getLastRow();
    var primeira = Math.max(2, ultima - LINHAS_REVISTAS + 1);
    if (ultima < primeira) return;
    var linhas = aba.getRange(primeira, 1, ultima - primeira + 1, COLUNAS.length).getValues();
    for (var i = 0; i < linhas.length; i++) {
      if (linhas[i][COLUNA_AVISO - 1] !== PENDENTE) continue;
      if (!avisarSuporte_(envioDaLinha_(linhas[i]))) return;
      aba.getRange(primeira + i, COLUNA_AVISO).setValue(new Date());
    }
  } finally {
    if (trava.hasLock()) {
      SpreadsheetApp.flush();  // grava antes de liberar a fila
      trava.releaseLock();
    }
  }
}

/** Só passam os campos que o formulário tem, aparados e dentro do limite. */
function conferir_(p) {
  var nome = String(p._subject || '');
  if (!Object.prototype.hasOwnProperty.call(FORMULARIOS, nome)) return { erro: 'FORMULARIO' };
  var regra = FORMULARIOS[nome];
  var campos = {};
  for (var campo in regra.limites) {
    var valor = String(p[campo] || '').replace(/\r\n?/g, '\n').trim();
    if (campo !== 'mensagem') valor = valor.replace(/\s+/g, ' ');
    if (valor.length > regra.limites[campo]) return { erro: 'TAMANHO' };
    campos[campo] = valor;
  }
  for (var i = 0; i < regra.obrigatorios.length; i++) {
    if (!campos[regra.obrigatorios[i]]) return { erro: 'REQUIRED_FIELD_MISSING' };
  }
  // Um endereço só: vírgula ou espaço levaria o e-mail a mais de uma pessoa.
  if (campos.email && !/^[^@\s,;<>"]+@[^@\s,;<>"]+\.[^@\s,;<>".]+$/.test(campos.email)) {
    return { erro: 'TYPE_EMAIL' };
  }
  return { formulario: nome, protocolo: protocolo_(), campos: campos };
}

/** Oito letras. Único por envio, senão o Gmail juntaria pessoas diferentes na mesma conversa. */
function protocolo_() {
  return Utilities.getUuid().slice(0, 8).toUpperCase().split('').map(function (c) {
    return 'ABCDEFGHJKLMNPQR'.charAt(parseInt(c, 16));
  }).join('');
}

function passouDoLimite_() {
  var cache = CacheService.getScriptCache();
  var minuto = 'minuto-' + Math.floor(Date.now() / 60000);
  var noMinuto = Number(cache.get(minuto) || 0) + 1;
  if (noMinuto > ENVIOS_POR_MINUTO) return true;
  cache.put(minuto, String(noMinuto), 120);

  var guardados = PropertiesService.getScriptProperties();
  var hoje = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyyy-MM-dd');
  var partes = String(guardados.getProperty('ENVIOS') || '').split(' ');
  var noDia = (partes[0] === hoje ? Number(partes[1]) : 0) + 1;
  if (noDia > ENVIOS_POR_DIA) return true;
  guardados.setProperty('ENVIOS', hoje + ' ' + noDia);
  return false;
}

function aba_() {
  var id = PropertiesService.getScriptProperties().getProperty('PLANILHA');
  if (!id) throw new Error('Rode a função preparar antes de publicar.');
  return SpreadsheetApp.openById(id).getSheetByName(ABA);
}

/** Sem o apóstrofo, a planilha leria "=..." como fórmula e "01/2024" como data. */
function texto_(valor) {
  return valor ? "'" + valor : '';
}

function linha_(envio) {
  var c = envio.campos;
  return [envio.protocolo, new Date(), envio.formulario, c.email, c.nome, c.assunto, c.corretora,
          c.segmento, c.mensagem, c.autoriza_publicar].map(function (valor) {
    return valor instanceof Date ? valor : texto_(valor);
  }).concat([PENDENTE]);
}

function envioDaLinha_(l) {
  return {
    protocolo: String(l[0]), formulario: String(l[2]),
    campos: { email: String(l[3]), nome: String(l[4]), assunto: String(l[5]), corretora: String(l[6]),
              segmento: String(l[7]), mensagem: String(l[8]), autoriza_publicar: String(l[9]) }
  };
}

/** false: não saiu (cota do dia ou falha do Google); a linha continua pendente. */
function avisarSuporte_(envio) {
  if (MailApp.getRemainingDailyQuota() < 1) return false;
  var c = envio.campos;
  var linhas = CAMPOS.filter(function (par) { return c[par[0]]; })
    .map(function (par) { return par[1] + ': ' + c[par[0]]; });
  if (c.mensagem) linhas.push('', 'Mensagem:', c.mensagem);
  var email = {
    to: CONTA, name: 'Site do COIR',
    subject: envio.formulario + ' [' + envio.protocolo + ']',
    body: linhas.join('\n') + '\n'
  };
  if (c.email) email.replyTo = c.email;
  try {
    MailApp.sendEmail(email);
    return true;
  } catch (erro) {
    console.error('Aviso ao suporte não enviado: ' + erro.name);
    return false;
  }
}

/**
 * Confirmação a quem escreveu. O endereço pode ser de outra pessoa: por isso o texto é fixo, sem
 * nada do que foi digitado (o formulário não serve para mandar recado a terceiros), e o mesmo
 * endereço não recebe outra em seguida. Falhar aqui não atrapalha: o suporte já recebeu.
 */
function confirmar_(envio) {
  var email = envio.campos.email;
  if (!email || MailApp.getRemainingDailyQuota() <= RESERVA_DE_EMAILS) return;
  var cache = CacheService.getScriptCache();
  var chave = 'confirmado-' + Utilities.base64Encode(Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256, envio.formulario + '\n' + email.toLowerCase()));
  if (cache.get(chave)) return;
  cache.put(chave, '1', CONFIRMACAO_A_CADA_S);
  try {
    MailApp.sendEmail({
      to: email, name: 'Suporte COIR', replyTo: CONTA,
      subject: 'COIR: recebemos o seu envio [' + envio.protocolo + ']',
      body: 'Olá!\n\n' + FORMULARIOS[envio.formulario].confirmacao +
            '\n\nSe não foi você que escreveu, responda avisando, e apagamos o seu endereço.' +
            '\n\n-- \nSuporte COIR\nhttps://coir.com.br\n'
    });
  } catch (erro) {
    console.error('Confirmação não enviada: ' + erro.name);
  }
}

function falha_(codigo) {
  return responder_({ ok: false, errors: [{ code: codigo }] });
}

/** O Google responde sempre com 200: quem diz se deu certo é o campo "ok". */
function responder_(dados) {
  return ContentService.createTextOutput(JSON.stringify(dados))
    .setMimeType(ContentService.MimeType.JSON);
}
