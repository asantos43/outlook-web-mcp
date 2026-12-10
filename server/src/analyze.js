// Análise de um e-mail só, com o "porquê" de cada conclusão (outlook_explain) e casos reais guardados como
// testes de regressão locais (outlook_fixture). As fixtures ficam em ~/.outlook-web-mcp/fixtures: têm conteúdo de
// e-mails reais, então NÃO vão para o git.
import PostalMime from 'postal-mime';
import { existsSync, mkdirSync, readFileSync, readdirSync, writeFileSync, rmSync } from 'node:fs';
import { join } from 'node:path';
import { DIR } from './config.js';
import { findBoletos } from './boleto.js';
import { stripQuotes } from './quotes.js';
import { safeName, saveAttachment } from './files.js';
import { analyzeMime, ownDomainsOf, UNSOLICITED, unsolicitedHint } from './scan.js';
import { scoreOf } from './risk.js';
import { classify, cnpjMentions, cnpjDivergences, findAmounts, findDueDates, ownProfile, summarizeBody } from './billsinfo.js';
import { beneficiaryKey } from './registry.js';
import { BULK } from './threads.js';
import { htmlToText } from './compose.js';

const HOME = () => process.env.OUTLOOK_WEB_MCP_HOME || DIR;
const FIX = () => join(HOME(), 'fixtures');

// Análise de conteúdo, pura (sem rede): a mesma que find_bills usa, com os motivos.
export function analyzeContent({ subject = '', from = '', body = '', docs = [], ownDomains = [], prof = null }) {
  const own = stripQuotes(body).text, docsText = docs.join('\n'), all = `${own}\n${docsText}`;
  const valores = findAmounts(all, 40), venc = findDueDates(all);
  const why = [];
  const tipo = classify({ subject, from, body: own, docsText, amounts: valores, dues: venc, ownDomains }, why);
  const boletos = [body, ...docs].flatMap((t, i) => findBoletos(t).map((b) => ({ fonte: i ? `anexo ${i}` : 'corpo', linha: b.linha_formatada,
    valor: b.valor, vencimento: b.vencimento, banco: b.banco_nome || b.banco || b.tipo, conta_beneficiario: beneficiaryKey(b.codigo_barras) || undefined })));
  const uniq = [...new Map(boletos.map((b) => [b.linha, b])).values()];
  return {
    tipo, por_que: why,
    valores: valores.slice(0, 8).map((v) => `${v.moeda} ${v.valor}${v.contexto ? ` («${v.contexto}»)` : ''}`),
    vencimentos: venc, boletos: uniq,
    cnpjs: cnpjMentions(all).slice(0, 8).map((c) => `${c.cnpj}${c.nome ? ` antes: «${c.nome}»` : ''}${c.depois ? ` depois: «${c.depois}»` : ''}`),
    divergencias_cnpj: prof ? cnpjDivergences(all, prof) : undefined,
    resumo: summarizeBody(body, 240, docsText),
  };
}

// Lê o e-mail (do corpus quando houver; senão do Outlook, gravando no corpus), extrai os anexos e explica tudo.
export async function explainMessage(bridge, { mailbox, id }) {
  const [b] = await bridge.request('get_bodies', { mailbox, ids: [id], max_chars: 50000 });
  if (b?.error) throw new Error(b.error);
  const body = b?.body || '';
  const ownDomains = await ownDomainsOf(bridge);
  // sem o .eml (offline, só corpo no corpus): explica o conteúdo e avisa que o risco precisa do original
  let buf = null, mimeNote;
  try { buf = Buffer.from((await bridge.request('get_mime', { mailbox, id }, 180000)).b64, 'base64'); }
  catch (e) { mimeNote = e.message; }
  if (!buf) {
    const m = await bridge.request('get_message', { mailbox, id, max_chars: 200 }).catch(() => ({}));
    const c = analyzeContent({ subject: m.subject, from: m.from, body, docs: [], ownDomains });
    return { email: { assunto: m.subject, de: m.from, data: m.received, corpo_chars: body.length },
      risco: { indisponivel: `${mimeNote} — sem o e-mail original não dá para avaliar autenticação, links e anexos` },
      conteudo: c, _fixture: { subject: m.subject, from: m.from, received: m.received, body, docs: [], ownDomains } };
  }
  const r = await analyzeMime(buf, { ownDomains });
  const sc = scoreOf(r.signals);
  const parsed = await PostalMime.parse(buf, { attachmentEncoding: 'base64' });
  const tmp = join(HOME(), 'explain', String(id).slice(-16).replace(/[^A-Za-z0-9]/g, '') || 'x');
  const docs = [], anexos = [];
  for (const x of parsed.attachments.filter((a) => a.disposition !== 'inline')) {
    try {
      const s = await saveAttachment(tmp, { name: x.filename || 'anexo', content_type: x.mimeType, b64: x.content }, { maxChars: 0, previews: false, keepText: true });
      if (s.full_text) docs.push(s.full_text);
      anexos.push({ nome: x.filename || 'anexo', tipo: x.mimeType, kb: Math.round((x.content.length * 0.75) / 1024), texto_chars: s.full_text?.length || 0, aviso: s.text_error || s.text_note });
    } catch (e) { anexos.push({ nome: x.filename, erro: e.message }); }
  }
  rmSync(tmp, { recursive: true, force: true });
  const from = parsed.from ? `${parsed.from.name || ''} <${parsed.from.address}>` : '';
  const prof = ownProfile(ownDomains, [{ domain: (parsed.from?.address || '').split('@')[1] || '', text: [body, ...docs].join('\n') }]);
  const c = analyzeContent({ subject: parsed.subject, from, body, docs, ownDomains, prof: prof.cnpjs.size ? prof : null });
  return {
    email: { assunto: parsed.subject, de: from, data: parsed.date, corpo_chars: body.length, anexos },
    risco: { score: sc.score, nivel: sc.level, sinais: r.signals.sort((x, y) => y.pts - x.pts).map((s) => `${s.pts} ${s.code}: ${s.msg}`),
      autenticacao: { spf: r.header.spf, dkim: r.header.dkim, dmarc: r.header.dmarc, scl: r.header.scl, dominio: r.header.from_domain } },
    conteudo: c,
    verificar_cobranca: unsolicitedHint(r.signals.some((s) => UNSOLICITED.has(s.code)) ? [id] : [], mailbox),
    _fixture: { subject: parsed.subject, from, received: parsed.date, body, docs, ownDomains },
  };
}

// Boletos de um e-mail (corpo e anexos PDF/HTML/texto), para os avisos: só valor e vencimento.
export async function boletosOfMessage(bridge, { mailbox, id }) {
  const buf = Buffer.from((await bridge.request('get_mime', { mailbox, id }, 180000)).b64, 'base64');
  const parsed = await PostalMime.parse(buf, { attachmentEncoding: 'base64' });
  const texts = [parsed.text || '', parsed.html || ''];
  const tmp = join(HOME(), 'watch-tmp', `${process.pid}-${String(id).slice(-16).replace(/[^A-Za-z0-9]/g, '')}`);
  const docs = parsed.attachments.filter((x) => x.disposition !== 'inline' && /pdf|html|text/i.test(`${x.mimeType} ${x.filename}`)).slice(0, 5);
  try {
    for (const x of docs) {
      const s = await saveAttachment(tmp, { name: x.filename || 'anexo', content_type: x.mimeType, b64: x.content }, { maxChars: 0, previews: false, keepText: true }).catch(() => null);
      if (s?.full_text) texts.push(s.full_text);
    }
  } finally { rmSync(tmp, { recursive: true, force: true }); }
  const found = new Map(texts.flatMap((t) => findBoletos(t)).map((b) => [b.linha_formatada, b]));
  return [...found.values()].map((b) => ({ valor: b.valor, vencimento: b.vencimento, linha: b.linha_formatada, codigo_barras: b.codigo_barras }));
}

// Texto dos anexos (PDF, Office, planilha, imagem por OCR, compactado): fato "anexo.texto" dos plugins de aviso.
export async function attachmentsText(bridge, { mailbox, id }) {
  const parsed = await PostalMime.parse(Buffer.from((await bridge.request('get_mime', { mailbox, id }, 180000)).b64, 'base64'), { attachmentEncoding: 'base64' });
  const tmp = join(HOME(), 'watch-tmp', `${process.pid}-t${Date.now().toString(36)}`);
  const out = [];
  try {
    for (const x of parsed.attachments.filter((a) => a.disposition !== 'inline').slice(0, 5)) {
      const s = await saveAttachment(tmp, { name: x.filename || 'anexo', content_type: x.mimeType, b64: x.content }, { maxChars: 0, previews: false, keepText: true });
      if (s?.full_text) out.push(`--- ${x.filename || 'anexo'}\n${s.full_text}`);
    }
  } finally { rmSync(tmp, { recursive: true, force: true }); }
  return out.join('\n').slice(0, 200000) || undefined;
}

// E-mail de divulgação (rodapé de descadastro) sem nenhum valor nem vencimento: usado pelos avisos quando a palavra de
// cobrança só aparece no meio do texto ("os preços das faturas mudaram").
export async function isNewsletter(bridge, { mailbox, id }) {
  const parsed = await PostalMime.parse(Buffer.from((await bridge.request('get_mime', { mailbox, id }, 180000)).b64, 'base64'));
  const body = parsed.text || htmlToText(parsed.html || '');
  return BULK.test(body) && !findAmounts(body).length && !findDueDates(body).length;
}

// ---------------------------------------------------------------- fixtures (casos reais como testes locais)
const REDACT = [
  [/[\w.+-]+@([\w-]+\.)+[\w-]+/g, (m) => `x@${m.split('@')[1]}`],
  [/\b\d{3}\.\d{3}\.\d{3}-\d{2}\b/g, '000.000.000-00'],
  [/(\+?55\s?)?\(?\d{2}\)?\s?9?\d{4}-?\d{4}\b/g, '(00) 0000-0000'],
];
const redact = (s) => REDACT.reduce((t, [re, to]) => t.replace(re, to), String(s || ''));

export function saveFixture(name, input, { redactPersonal = false } = {}) {
  mkdirSync(FIX(), { recursive: true });
  const inp = redactPersonal ? { ...input, from: redact(input.from), body: redact(input.body), docs: input.docs.map(redact) } : input;
  const expected = strip(analyzeContent(inp));
  const f = join(FIX(), `${safeName(name, 60)}.json`);
  writeFileSync(f, JSON.stringify({ name, saved: new Date().toISOString(), input: inp, expected }, null, 1));
  return { fixture: f, expected };
}
const strip = (c) => { const { resumo, por_que, ...rest } = c; return JSON.parse(JSON.stringify(rest)); };   // resumo e motivos mudam à toa

export function checkFixtures({ accept = false, only } = {}) {
  if (!existsSync(FIX())) return { fixtures: 0, note: 'nenhuma fixture: use outlook_fixture action "capture" num e-mail real' };
  const out = { fixtures: 0, ok: 0, diferentes: [] };
  for (const f of readdirSync(FIX()).filter((x) => x.endsWith('.json'))) {
    const fx = JSON.parse(readFileSync(join(FIX(), f), 'utf8'));
    if (only && !new RegExp(only, 'i').test(fx.name)) continue;
    out.fixtures++;
    const got = strip(analyzeContent(fx.input));
    const diffs = Object.keys({ ...got, ...fx.expected }).filter((k) => JSON.stringify(got[k]) !== JSON.stringify(fx.expected[k]))
      .map((k) => `${k}: ${JSON.stringify(fx.expected[k])?.slice(0, 160)} → ${JSON.stringify(got[k])?.slice(0, 160)}`);
    if (!diffs.length) { out.ok++; continue; }
    if (accept) { fx.expected = got; fx.accepted = new Date().toISOString(); writeFileSync(join(FIX(), f), JSON.stringify(fx, null, 1)); }
    out.diferentes.push({ fixture: fx.name, mudou: diffs, aceito: accept || undefined });
  }
  if (!out.diferentes.length) delete out.diferentes;
  return out;
}
export function listFixtures() {
  if (!existsSync(FIX())) return [];
  return readdirSync(FIX()).filter((x) => x.endsWith('.json')).map((f) => {
    try { const fx = JSON.parse(readFileSync(join(FIX(), f), 'utf8')); return { nome: fx.name, salvo: fx.saved?.slice(0, 10), tipo: fx.expected?.tipo, assunto: String(fx.input?.subject || '').slice(0, 70) }; }
    catch { return { nome: f, erro: 'ilegível' }; }
  });
}
export const fixturesDir = FIX;
