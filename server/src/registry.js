// Registros locais que dão memória às análises:
// - marcas: status do usuário por e-mail ou por boleto (pago, ignorar, contestado, respondido…), com data e nota;
//   find_bills tira os marcados das contas em aberto e avisa quando chega lembrete de algo já marcado como pago.
// - fornecedores: o que cada remetente costuma cobrar (banco e conta do beneficiário, valores, CNPJs), aprendido dos boletos;
//   boleto com conta de beneficiário diferente da habitual vira alerta (golpe do boleto adulterado).
import { existsSync, mkdirSync, readFileSync, writeFileSync, renameSync } from 'node:fs';
import { join } from 'node:path';
import { accountDir } from './accounts.js';

const RDIR = () => join(accountDir(), 'registry');   // marcas, fornecedores e remetentes de confiança: por conta
const read = (name, dflt) => { try { return JSON.parse(readFileSync(join(RDIR(), name), 'utf8')); } catch { return dflt; } };
const write = (name, data) => {
  mkdirSync(RDIR(), { recursive: true });
  const f = join(RDIR(), name);
  writeFileSync(`${f}.tmp`, JSON.stringify(data, null, 1));
  renameSync(`${f}.tmp`, f);
};

// ---------------------------------------------------------------- marcas
// chave: "boleto:<dígitos>" para linha digitável/código de barras; "msg:<id>" para e-mail
export function markKey(v) {
  const s = String(v || '').trim();
  const d = s.replace(/\D/g, '');
  if ((d.length === 47 || d.length === 48 || d.length === 44) && /^[\d.\s-]+$/.test(s)) return `boleto:${d}`;
  return `msg:${s}`;
}
export function readMarks() { return read('marks.json', {}); }
export function setMarks(keys, { status, note, remove } = {}) {
  const m = readMarks();
  const at = new Date().toISOString();
  const done = [];
  for (const k of keys) {
    if (remove) { if (m[k]) { delete m[k]; done.push(k); } continue; }
    m[k] = { status, note: note || undefined, at };
    done.push(k);
  }
  write('marks.json', m);
  return done;
}
export function markOf(marks, { linha, codigo_barras, ids = [] }) {
  const keys = [linha && `boleto:${String(linha).replace(/\D/g, '')}`, codigo_barras && `boleto:${String(codigo_barras).replace(/\D/g, '')}`, ...ids.map((i) => `msg:${i}`)].filter(Boolean);
  for (const k of keys) if (marks[k]) return { key: k, ...marks[k] };
  return null;
}

// ---------------------------------------------------------------- conta do beneficiário no código de barras
// Parte fixa do "campo livre" que identifica a conta de quem recebe (layouts FEBRABAN dos bancos mais comuns).
// Muda só quando o fornecedor troca de banco/conta — ou quando o boleto foi adulterado.
export function beneficiaryKey(codigo_barras) {
  const cb = String(codigo_barras || '').replace(/\D/g, '');
  if (cb.length !== 44) return null;
  if (cb[0] === '8') return `arrec:${cb[1]}:${cb.slice(15, 19)}`;   // arrecadação: segmento + empresa/órgão
  const bank = cb.slice(0, 3), free = cb.slice(19);
  switch (bank) {
    case '033': return `033:${free.slice(1, 8)}`;                       // Santander: 9 + código do beneficiário (7)
    case '237': return `237:${free.slice(0, 4)}-${free.slice(17, 24)}`; // Bradesco: agência (4) … conta (7)
    case '341': return `341:${free.slice(12, 21)}`;                     // Itaú: agência (4) + conta (5)
    case '104': return `104:${free.slice(0, 6)}`;                       // Caixa: código do beneficiário (6)
    case '001': return `001:${free.startsWith('000000') ? free.slice(6, 13) : free.slice(0, 6)}`;   // BB: convênio
    case '748': case '756': return `${bank}:${free.slice(0, 12)}`;    // Sicredi/Sicoob: cooperativa + conta
    default: return `${bank}:?`;                                        // banco sem layout conhecido: só o banco
  }
}

// ---------------------------------------------------------------- fornecedores
export function readSuppliers() { return read('suppliers.json', {}); }

// Antes de aprender: confere os boletos novos com o histórico do fornecedor. Devolve alertas.
export function checkSuppliers(boletos, sup = readSuppliers()) {
  const alerts = [];
  for (const b of boletos) {
    const k = b._fornecedor, s = sup[k];
    if (!k || !s || s.linhas?.includes(digits(b.linha_digitavel))) continue;
    const bk = beneficiaryKey(b.codigo_barras);
    const known = Object.keys(s.contas || {});
    const seen = known.reduce((n, c) => n + s.contas[c], 0);
    if (bk && !bk.endsWith(':?') && seen >= 2 && !known.includes(bk)) {
      const sameBank = known.some((c) => c.split(':')[0] === bk.split(':')[0]);
      alerts.push({ tipo: 'conta_beneficiario_mudou', gravidade: 'alta', email_id: b.email_id,
        texto: `Boleto de R$ ${fmt(b.valor)} (${k}, venc. ${dbr(b.vencimento)}): ${sameBank ? 'a conta do beneficiário' : 'o banco'} é diferente ${sameBank ? 'da' : 'do'} que esse fornecedor usou em ${seen} boleto(s) anteriores (${known.join(', ')} → ${bk}). Pode ser troca legítima de conta ou boleto adulterado: confirme com o fornecedor por telefone conhecido antes de pagar.` });
    }
    const vals = s.valores || [];
    if (vals.length >= 3 && b.valor > Math.max(...vals) * 3) {
      alerts.push({ tipo: 'valor_fora_do_padrao', gravidade: 'média', email_id: b.email_id,
        texto: `Boleto de R$ ${fmt(b.valor)} (${k}) é mais de 3× o maior valor já cobrado por esse fornecedor (R$ ${fmt(Math.max(...vals))}). Confira antes de pagar.` });
    }
  }
  return alerts;
}

// Aprende com os boletos (sem duplicar: guarda as linhas já vistas). Só boletos de e-mails sem risco.
export function learnSuppliers(boletos) {
  const sup = readSuppliers();
  let n = 0;
  for (const b of boletos) {
    const k = b._fornecedor;
    if (!k || b.risco) continue;
    const s = sup[k] ||= { contas: {}, valores: [], linhas: [], remetentes: [], primeiro: b.vencimento };
    const d = digits(b.linha_digitavel);
    if (s.linhas.includes(d)) continue;
    const bk = beneficiaryKey(b.codigo_barras);
    if (bk) s.contas[bk] = (s.contas[bk] || 0) + 1;
    s.valores = [...s.valores, b.valor].filter((v) => v != null).slice(-24);
    s.linhas = [...s.linhas, d].slice(-200);
    const from = String(b.remetente || '').match(/<([^>]+)>/)?.[1] || b.remetente;
    if (from && !s.remetentes.includes(from)) s.remetentes = [...s.remetentes, from].slice(-10);
    if (b.banco && !(s.bancos ||= []).includes(b.banco)) s.bancos.push(b.banco);
    s.ultimo = b.vencimento;
    n++;
  }
  if (n) write('suppliers.json', sup);
  return n;
}
export function forgetSupplier(name) {
  const sup = readSuppliers();
  const k = Object.keys(sup).find((x) => x.toLowerCase() === String(name).toLowerCase());
  if (!k) return false;
  delete sup[k]; write('suppliers.json', sup);
  return true;
}

const digits = (s) => String(s || '').replace(/\D/g, '');
const fmt = (v) => Number(v || 0).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const dbr = (d) => (d ? d.split('-').reverse().join('/') : '?');
export { existsSync as _exists };

// ---------------------------------------------------------------- remetentes confiáveis
// Domínios ou endereços que o usuário declarou confiáveis (ex. bancos e corretoras que mandam planilhas com macro ou zip com
// senha todo dia). Só valem quando o e-mail está autenticado (DMARC ok) e sem sinal de falsificação: aí os sinais "de formato"
// (macro, zip com senha, HTML anexo, links com texto diferente, tom de urgência…) quase não pontuam. Executáveis, extensão
// disfarçada, veredito da Microsoft e falsificação continuam valendo sempre.
export function readTrusted() { return read('trusted.json', {}); }
const trustKey = (v) => String(v || '').trim().toLowerCase().replace(/^@/, '');
export function setTrusted(values, { note, remove } = {}) {
  const t = readTrusted();
  const at = new Date().toISOString();
  const done = [];
  for (const v of values) {
    const k = trustKey(v);
    if (!k || !/^[\w.+-]+@[\w.-]+\.\w+$|^[\w-]+(\.[\w-]+)+$/.test(k)) throw new Error(`não é domínio nem e-mail: ${v}`);
    if (remove) { if (t[k]) { delete t[k]; done.push(k); } } else { t[k] = { note: note || undefined, at }; done.push(k); }
  }
  write('trusted.json', t);
  return done;
}
// endereço → entrada da lista (o próprio endereço, o domínio ou um domínio pai)
export function trustedEntry(address, t = readTrusted()) {
  const a = trustKey(address);
  if (!a) return null;
  if (t[a]) return a;
  const parts = (a.split('@')[1] || '').split('.');
  for (let i = 0; i < parts.length - 1; i++) { const d = parts.slice(i).join('.'); if (t[d]) return d; }
  return null;
}
