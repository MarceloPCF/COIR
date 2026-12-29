// Roda tools/site/formulario/Codigo.gs com os serviços do Google simulados (sem rede).
// Usado por test_formulario_google.py. Entrada (stdin, JSON): { passos: [{post: {...}} | {funcao: "nome"} | {cota: n} | {falhaEmail: bool}
//                                   | {falhaPlanilha: bool} | {avancaMin: n} | {preso: bool}] }
// Saída: { respostas, linhas, emails, travado }
const fs = require('node:fs');
const vm = require('node:vm');
const crypto = require('node:crypto');

const { passos } = JSON.parse(fs.readFileSync(0, 'utf8'));
const est = { cota: 100, falhaEmail: false, falhaPlanilha: false, preso: false, travado: false,
              agora: Date.parse('2026-12-28T15:00:00Z'), linhas: [], emails: [], webapp: true };
const props = {};
const cache = {};

class Data extends Date {
  constructor(...a) { super(...(a.length ? a : [est.agora])); }
  static now() { return est.agora; }
}
// Como a planilha: apóstrofo no início marca texto e some; "=" sem ele seria fórmula.
const guardar = (v) => {
  if (typeof v !== 'string') return v;
  if (v.startsWith("'")) return v.slice(1);
  if (/^[=+]/.test(v)) throw new Error('virou fórmula: ' + v);
  return v;
};
const aba = {
  appendRow(l) { if (est.falhaPlanilha) throw new Error('planilha fora'); est.linhas.push(l.map(guardar)); },
  getLastRow: () => est.linhas.length,
  setFrozenRows() {},
  getRange: (l, c, nl = 1, nc = 1) => ({
    setValue(v) { est.linhas[l - 1][c - 1] = guardar(v); },
    getValues: () => est.linhas.slice(l - 1, l - 1 + nl).map((x) => x.slice(c - 1, c - 1 + nc)),
  }),
};
const planilha = { getId: () => 'ID', getSheetByName: (n) => (est.temAba ? aba : null),
                   insertSheet: () => { est.temAba = true; return aba; } };
const contexto = {
  console: { log() {}, error() {} }, Date: Data,
  SpreadsheetApp: {
    getActiveSpreadsheet: () => (est.webapp ? null : planilha),  // null quando publicado na web
    openById: (id) => { if (id !== 'ID') throw new Error('id'); return planilha; },
    flush() {},
  },
  PropertiesService: { getScriptProperties: () => ({
    getProperty: (k) => (k in props ? props[k] : null), setProperty: (k, v) => { props[k] = String(v); } }) },
  CacheService: { getScriptCache: () => ({
    get: (k) => (cache[k] && cache[k].ate > est.agora ? cache[k].v : null),
    put(k, v, s) { if (k.length > 250) throw new Error('chave longa'); cache[k] = { v, ate: est.agora + s * 1000 }; } }) },
  LockService: { getScriptLock: () => ({
    tryLock: () => { if (est.preso) return false; est.travado = true; return true; },
    hasLock: () => est.travado, releaseLock: () => { est.travado = false; } }) },
  MailApp: {
    getRemainingDailyQuota: () => est.cota,
    sendEmail(m) {
      if (est.falhaEmail) throw new Error('fora do ar');
      if (est.cota < 1) throw new Error('cota');
      est.cota -= 1; est.emails.push(m);
    } },
  Utilities: {
    getUuid: () => crypto.randomUUID(),
    formatDate: (d) => new Date(d.getTime() - 3 * 3600e3).toISOString().slice(0, 10),
    DigestAlgorithm: { SHA_256: 'sha256' },
    computeDigest: (a, t) => [...crypto.createHash(a).update(t).digest()],
    base64Encode: (b) => Buffer.from(b).toString('base64') },
  ContentService: { MimeType: { JSON: 'json' }, createTextOutput: (t) => ({ t, setMimeType() { return this; } }) },
};
vm.createContext(contexto);
// "instanceof Date" no script tem de valer para o Date simulado, que é o do contexto.
vm.runInContext(fs.readFileSync(process.argv[2], 'utf8'), contexto);

const respostas = [];
for (const passo of passos) {
  if (passo.post) respostas.push(JSON.parse(contexto.doPost({ parameter: passo.post }).t));
  else if (passo.funcao) { est.webapp = false; contexto[passo.funcao](); est.webapp = true; }
  else if ('avancaMin' in passo) est.agora += passo.avancaMin * 60000;
  else Object.assign(est, passo);
}
process.stdout.write(JSON.stringify({ respostas, linhas: est.linhas, emails: est.emails, travado: est.travado }));
