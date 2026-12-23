// Pacote de e-mails: .eml de cada e-mail + anexos + índice (xlsx e csv) + boletos encontrados + manifesto com sha256, em zip.
// Uso típico: mandar as cobranças do mês ao contador, guardar documentação de uma operação, auditoria.
import { createHash } from 'node:crypto';
import { mkdirSync, statSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import PostalMime from 'postal-mime';
import { findBoletos } from './boleto.js';
import { DIR } from './config.js';
import { accountDir } from './accounts.js';
import { analyzeFile, docText, htmlText, kindOf } from './docs.js';
import { safeName, stamp, uniquePath } from './files.js';
import { rel, writeCsvBr, writeXlsx, zipDir } from './report.js';

const sha = (b) => createHash('sha256').update(b).digest('hex');
const who = (x) => (x ? (x.name ? `${x.name} <${x.address}>` : x.address || '') : '');
const isoDate = (d) => { const t = new Date(d); return isNaN(t) ? '' : t.toISOString(); };

export async function buildPackage(bridge, a, report = () => {}) {
  const max = Math.min(a.max_messages || 200, 1000);
  const hasFilter = a.since || a.until || a.sender || a.subject || a.has_attachments != null || a.body;
  if (!a.ids?.length && !hasFilter) throw new Error('informe ids ou ao menos um filtro (since/until/sender/subject/…): não empacoto a caixa inteira');

  // 1) seleção
  let ids = a.ids ? [...new Set(a.ids)] : [];
  if (!ids.length) {
    for (let off = 0; ids.length < max; off += 500) {
      const r = await bridge.request('search', { mailbox: a.mailbox, folder: a.folder, since: a.since, until: a.until, sender: a.sender,
        subject: a.subject, body: a.body, has_attachments: a.has_attachments, limit: Math.min(500, max - ids.length), offset: off }, 180000);
      ids.push(...r.items.map((x) => x.id));
      if (!r.more || !r.items.length) break;
    }
  }
  if (!ids.length) return { emails: 0, note: 'nenhum e-mail encontrado com esses filtros' };
  const capped = ids.length > max; ids = ids.slice(0, max);

  const name = safeName(a.name || `pacote_${(a.mailbox || 'minha-caixa').split('@')[0]}`, 60);
  const root = join(a.dir || join(accountDir(), 'packages'), `${name}_${stamp()}`);
  const emlDir = join(root, 'emails'), attDir = join(root, 'anexos');
  mkdirSync(emlDir, { recursive: true });

  const emails = [], files = [], boletos = [], errors = [];
  const seenBoleto = new Set();
  const addBoletos = (list, fonte, e) => {
    for (const b of list) {
      if (seenBoleto.has(b.linha)) continue;
      seenBoleto.add(b.linha);
      boletos.push({ vencimento: b.vencimento || '', valor: b.valor ?? '', banco: b.banco_nome || b.banco || b.tipo, linha: b.linha_formatada || b.linha,
        fonte, assunto: e.subject, de: e.from, data: e.date });
    }
  };

  // 2) e-mails e anexos
  for (let i = 0; i < ids.length; i++) {
    report(i, ids.length);
    const id = ids[i];
    try {
      const { b64 } = await bridge.request('get_mime', { mailbox: a.mailbox, id }, 180000);
      const buf = Buffer.from(b64, 'base64');
      const p = await PostalMime.parse(buf, { attachmentEncoding: 'base64' });
      const date = isoDate(p.date);
      const prefix = `${date.slice(0, 10) || 'sem-data'}_${safeName(p.subject || 'sem assunto', 50)}_${String(id).slice(-8).replace(/[^A-Za-z0-9]/g, '')}`;
      const emlPath = uniquePath(emlDir, `${prefix}.eml`);
      writeFileSync(emlPath, buf);
      const e = { date, from: who(p.from), to: (p.to || []).map(who).join('; '), subject: p.subject || '', eml: rel(root, emlPath),
        eml_sha256: sha(buf), id, attachments: [] };
      if (a.find_boletos !== false) addBoletos(findBoletos(p.text || htmlText(p.html || '')), 'corpo do e-mail', e);
      if (a.include_attachments !== false) {
        for (const x of p.attachments || []) {
          if (!a.include_inline && x.disposition === 'inline' && x.contentId) continue;
          const bytes = Buffer.from(x.content, 'base64');
          const dir = join(attDir, prefix); mkdirSync(dir, { recursive: true });
          const fp = uniquePath(dir, safeName(x.filename || `anexo${x.mimeType?.includes('rfc822') ? '.eml' : ''}`, 120));
          writeFileSync(fp, bytes);
          const f = { email: e.subject, date, file: rel(root, fp), bytes: bytes.length, sha256: sha(bytes), type: x.mimeType || '' };
          files.push(f); e.attachments.push(f.file);
          // boletos só em formatos de leitura rápida (sem MarkItDown para não pesar o pacote)
          if (a.find_boletos !== false && ['pdf', 'html', 'text'].includes(kindOf(fp, x.mimeType))) {
            const m = await analyzeFile(fp, { name: x.filename, contentType: x.mimeType, previews: false });
            if (m.text_chars) addBoletos(findBoletos(docText(m)), f.file, e);
          }
        }
      }
      emails.push(e);
    } catch (err) { errors.push({ id, error: err.message }); }
  }
  report(ids.length, ids.length);
  emails.sort((x, y) => x.date.localeCompare(y.date));
  boletos.sort((x, y) => String(x.vencimento || '9999').localeCompare(String(y.vencimento || '9999')));

  // 3) índices
  writeCsvBr(join(root, 'indice_emails.csv'), ['Data', 'De', 'Para', 'Assunto', 'Anexos', 'Arquivo .eml'],
    emails.map((e) => [e.date.slice(0, 16).replace('T', ' '), e.from, e.to, e.subject, e.attachments.length, e.eml]));
  if (files.length) writeCsvBr(join(root, 'indice_anexos.csv'), ['Data', 'Assunto do e-mail', 'Arquivo', 'Tipo', 'Bytes', 'SHA-256'],
    files.map((f) => [f.date.slice(0, 10), f.email, f.file, f.type, f.bytes, f.sha256]));
  if (boletos.length) writeCsvBr(join(root, 'boletos.csv'), ['Vencimento', 'Valor', 'Banco', 'Linha digitável', 'Origem', 'Assunto', 'De'],
    boletos.map((b) => [b.vencimento, b.valor, b.banco, b.linha, b.fonte, b.assunto, b.de]));
  const sheets = [{ name: 'E-mails', columns: [{ title: 'Data', type: 'date' }, { title: 'De' }, { title: 'Para', width: 40 }, { title: 'Assunto', width: 60 },
    { title: 'Anexos', type: 'int' }, { title: 'Arquivo .eml', width: 50 }],
  rows: emails.map((e) => [e.date.slice(0, 10), e.from, e.to, e.subject, e.attachments.length, e.eml]) }];
  if (files.length) sheets.push({ name: 'Anexos', columns: [{ title: 'Data', type: 'date' }, { title: 'Assunto do e-mail', width: 50 }, { title: 'Arquivo', width: 60 },
    { title: 'Tipo' }, { title: 'Bytes', type: 'int' }, { title: 'SHA-256', width: 20 }], rows: files.map((f) => [f.date.slice(0, 10), f.email, f.file, f.type, f.bytes, f.sha256]) });
  if (boletos.length) sheets.push({ name: 'Boletos', columns: [{ title: 'Vencimento', type: 'date' }, { title: 'Valor', type: 'money' }, { title: 'Banco' },
    { title: 'Linha digitável', width: 56 }, { title: 'Origem', width: 50 }, { title: 'Assunto', width: 50 }, { title: 'De' }],
  rows: boletos.map((b) => [b.vencimento, b.valor, b.banco, b.linha, b.fonte, b.assunto, b.de]), totals: { Valor: 'sum' } });
  const x = await writeXlsx({ sheets }, join(root, 'indice.xlsx'));

  const manifest = { created_at: new Date().toISOString(), mailbox: a.mailbox || 'caixa do usuário',
    selection: a.ids?.length ? { ids: a.ids.length } : { folder: a.folder || 'inbox', since: a.since, until: a.until, sender: a.sender, subject: a.subject, body: a.body, has_attachments: a.has_attachments },
    emails: emails.map(({ attachments, ...e }) => ({ ...e, attachments })), files: files.map(({ file, sha256, bytes }) => ({ file, sha256, bytes })),
    boletos: boletos.length, errors };
  writeFileSync(join(root, 'manifest.json'), JSON.stringify(manifest, null, 1));
  writeFileSync(join(root, 'LEIA-ME.txt'), [
    `Pacote gerado em ${new Date().toLocaleString('pt-BR')} pelo Outlook Web MCP.`,
    `Caixa: ${manifest.mailbox}. E-mails: ${emails.length}. Anexos: ${files.length}. Boletos lidos: ${boletos.length}.`, '',
    'emails/          cada e-mail original em .eml (abre no Outlook)',
    'anexos/          anexos, uma pasta por e-mail',
    'indice.xlsx      planilha com e-mails, anexos e boletos (com total)',
    '*.csv            os mesmos índices em CSV (Excel pt-BR)',
    'manifest.json    lista completa com SHA-256 de cada arquivo (conferência de integridade)', '',
    'Boletos: confira sempre o beneficiário no documento antes de pagar.',
  ].join('\r\n'));

  // 4) zip
  let zip;
  if (a.zip !== false) {
    const z = await zipDir(root, `${root}.zip`);
    zip = z.path ? { path: z.path, bytes: statSync(z.path).size } : { error: z.error };
  }
  const sum = (l) => Math.round(l.reduce((s, b) => s + (Number(b.valor) || 0), 0) * 100) / 100;
  return {
    folder: root, zip, emails: emails.length, attachments: files.length, capped: capped || undefined,
    attachments_bytes: files.reduce((s, f) => s + f.bytes, 0),
    boletos: boletos.length ? { n: boletos.length, total: sum(boletos), primeiros: boletos.slice(0, 5).map((b) => `${b.vencimento || '?'} R$ ${b.valor} ${b.banco}`) } : undefined,
    xlsx: x.path ? 'indice.xlsx' : x.error, errors: errors.length ? errors.slice(0, 10) : undefined, error_count: errors.length || undefined,
  };
}
