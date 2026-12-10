// Fase 4: montagem do e-mail (MIME) para rascunhos: novo, responder, responder a todos, encaminhar.
// Estrutura: multipart/mixed [ multipart/related [ multipart/alternative [text, html], imagens inline ], anexos ]
import { randomBytes } from 'node:crypto';
import { readFileSync, statSync } from 'node:fs';
import { basename, extname } from 'node:path';
import PostalMime from 'postal-mime';

const CRLF = '\r\n';
const b64lines = (buf) => buf.toString('base64').replace(/.{1,76}/g, (l) => l + CRLF).trimEnd();
const needsEnc = (s) => /[^\x20-\x7e]/.test(s);
const encWord = (s) => (needsEnc(s) ? `=?UTF-8?B?${Buffer.from(s, 'utf8').toString('base64')}?=` : s);
const boundary = () => `----=_owm_${randomBytes(12).toString('hex')}`;
const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

export const textToHtml = (t) => `<div style="font-family:Calibri,Arial,sans-serif;font-size:11pt">${esc(t).replace(/\r?\n/g, '<br>')}</div>`;
export const htmlToText = (h) => String(h || '').replace(/<(style|script|head)[\s\S]*?<\/\1>/gi, ' ')
  .replace(/<br\s*\/?>|<\/(p|div|tr|li|h\d)>/gi, '\n').replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ')
  .replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/[ \t]+/g, ' ').replace(/\n\s*\n\s*\n+/g, '\n\n').trim();

const EMAIL = /^[^\s@<>]+@[^\s@<>]+\.[^\s@<>]+$/;
// "Nome <a@b>" | "a@b" → { name, address }
export function parseAddr(s) {
  const m = /^\s*"?([^"<]*?)"?\s*<([^>]+)>\s*$/.exec(s || '');
  const r = m ? { name: m[1].trim(), address: m[2].trim() } : { name: '', address: String(s || '').trim() };
  if (!EMAIL.test(r.address)) throw new Error(`endereço inválido: "${s}"`);
  return r;
}
const fmtAddr = ({ name, address }) => (name ? `${needsEnc(name) ? encWord(name) : `"${name.replace(/"/g, '')}"`} <${address}>` : address);

function header(name, value) {
  return `${name}: ${value}`;
}

// E-mail anexado (.eml): RFC 2046 §5.2.1 proíbe base64 em message/rfc822. Em base64 o Exchange lê as linhas como
// cabeçalhos: o anexo vira um item vazio (~1,7 KB) e, com muitos, CreateItem falha ("Number of Header objects exceeded").
// Vai cru, com quebras CRLF, em 7bit/8bit. O MIME todo é montado em latin1 (o resto é ASCII), então os bytes passam intactos.
function rfc822Leaf(p, buf) {
  const raw = buf.toString('latin1').replace(/\r?\n/g, CRLF).replace(/(\r\n)+$/, '');
  const fn = encWord(p.filename || 'mensagem.eml');
  return [header('Content-Type', `message/rfc822; name="${fn}"`), header('Content-Disposition', `attachment; filename="${fn}"`),
    header('Content-Transfer-Encoding', /[\x80-\xff]/.test(raw) ? '8bit' : '7bit')].join(CRLF) + CRLF + CRLF + raw;
}

// partes: { type, body(Buffer|string), filename?, cid?, inline? }
function leaf(p) {
  const h = [];
  const buf = Buffer.isBuffer(p.body) ? p.body : Buffer.from(String(p.body), 'utf8');
  if (/^message\/rfc822$/i.test(p.type || '') && !p.inline) return rfc822Leaf(p, buf);
  if (p.filename) {
    const fn = encWord(p.filename);
    h.push(header('Content-Type', `${p.type}; name="${fn}"`));
    h.push(header('Content-Disposition', `${p.inline ? 'inline' : 'attachment'}; filename="${fn}"`));
  } else h.push(header('Content-Type', `${p.type}; charset=utf-8`));
  if (p.cid) h.push(header('Content-ID', `<${p.cid}>`));
  h.push(header('Content-Transfer-Encoding', 'base64'));
  return h.join(CRLF) + CRLF + CRLF + b64lines(buf);
}
function multi(subtype, parts) {
  const b = boundary();
  return header('Content-Type', `multipart/${subtype}; boundary="${b}"`) + CRLF + CRLF +
    parts.map((p) => `--${b}${CRLF}${p}`).join(CRLF) + `${CRLF}--${b}--`;
}

export function buildMime({ from, to = [], cc = [], bcc = [], subject = '', html, text, inReplyTo, references, inline = [], attachments = [] }) {
  const alt = multi('alternative', [leaf({ type: 'text/plain', body: text ?? htmlToText(html) }), leaf({ type: 'text/html', body: html ?? textToHtml(text || '') })]);
  const related = inline.length ? multi('related', [alt, ...inline.map((a) => leaf({ type: a.type, body: a.body, filename: a.filename, cid: a.cid, inline: true }))]) : alt;
  const body = attachments.length ? multi('mixed', [related, ...attachments.map((a) => leaf({ type: a.type, body: a.body, filename: a.filename }))]) : related;
  const h = ['MIME-Version: 1.0', header('Date', new Date().toUTCString().replace('GMT', '+0000'))];
  if (from) h.push(header('From', fmtAddr(from)));
  if (to.length) h.push(header('To', to.map(fmtAddr).join(', ')));
  if (cc.length) h.push(header('Cc', cc.map(fmtAddr).join(', ')));
  if (bcc.length) h.push(header('Bcc', bcc.map(fmtAddr).join(', ')));
  h.push(header('Subject', encWord(subject)));
  if (inReplyTo) h.push(header('In-Reply-To', inReplyTo));
  if (references) h.push(header('References', references));
  // latin1: tudo fora dos .eml anexados é ASCII (texto em base64, nomes em encoded-word); os .eml vêm em latin1 byte a byte.
  return Buffer.from(h.join(CRLF) + CRLF + body + CRLF, 'latin1');
}

const MIME_TYPES = { '.pdf': 'application/pdf', '.txt': 'text/plain', '.csv': 'text/csv', '.html': 'text/html', '.htm': 'text/html',
  '.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg', '.gif': 'image/gif', '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  '.xls': 'application/vnd.ms-excel', '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', '.zip': 'application/zip',
  '.json': 'application/json', '.xml': 'application/xml', '.eml': 'message/rfc822', '.pptx': 'application/vnd.openxmlformats-officedocument.presentationml.presentation' };

export function fileAttachments(paths = []) {
  let total = 0;
  return paths.map((p) => {
    const st = statSync(p);
    if (!st.isFile()) throw new Error(`não é arquivo: ${p}`);
    total += st.size;
    if (total > 25 * 1024 * 1024) throw new Error('anexos acima de 25 MB (limite do Exchange Online para envio via OWA)');
    return { filename: basename(p), type: MIME_TYPES[extname(p).toLowerCase()] || 'application/octet-stream', body: readFileSync(p) };
  });
}

// RE: não repete se já for resposta; FW: sempre acrescenta.
const prefixed = (subject, pfx) => {
  const s = String(subject || '').trim();
  if (pfx === 'RE' && /^(re|res)\s*:/i.test(s)) return s;
  return `${pfx}: ${s}`;
};

// Monta resposta/encaminhamento a partir do original (get_message com html + get_mime para anexos/inline).
export async function quoteOriginal({ orig, mimeB64, mode, me }) {
  const parsed = mimeB64 ? await PostalMime.parse(Buffer.from(mimeB64, 'base64'), { attachmentEncoding: 'base64' }) : { attachments: [] };
  const inlineParts = parsed.attachments.filter((a) => a.contentId && a.disposition === 'inline')
    .map((a) => ({ type: a.mimeType, body: Buffer.from(a.content, 'base64'), filename: a.filename || 'imagem', cid: a.contentId.replace(/^<|>$/g, '') }));
  const fileParts = mode === 'forward'
    ? parsed.attachments.filter((a) => !(a.contentId && a.disposition === 'inline'))
      .map((a) => ({ type: a.mimeType || 'application/octet-stream', body: Buffer.from(a.content, 'base64'), filename: a.filename || 'anexo' }))
    : [];
  const origHtml = orig.body_type === 'HTML' ? orig.body : textToHtml(orig.body || '');
  const hdr = [
    `<b>De:</b> ${esc(orig.from || '')}`, `<b>Enviado:</b> ${esc(new Date(orig.sent || orig.received).toLocaleString('pt-BR'))}`,
    `<b>Para:</b> ${esc((orig.to || []).join('; '))}`, ...(orig.cc?.length ? [`<b>Cc:</b> ${esc(orig.cc.join('; '))}`] : []),
    `<b>Assunto:</b> ${esc(orig.subject || '')}`,
  ].join('<br>');
  const quoteHtml = `<hr style="border:none;border-top:solid #E1E1E1 1pt"><div style="font-family:Calibri,Arial,sans-serif;font-size:11pt">${hdr}</div><br>${origHtml}`;

  let to = [], cc = [];
  const self = (me || '').toLowerCase();
  const notMe = (a) => a.address.toLowerCase() !== self;
  const safe = (list) => (list || []).map((x) => { try { return parseAddr(x); } catch { return null; } }).filter(Boolean);
  if (mode === 'reply' || mode === 'reply_all') {
    const replyTo = safe(orig.reply_to?.length ? orig.reply_to : [orig.from]);
    to = replyTo;
    if (mode === 'reply_all') {
      const seen = new Set(to.map((a) => a.address.toLowerCase()));
      const add = (a, list) => { const k = a.address.toLowerCase(); if (!seen.has(k) && notMe(a)) { seen.add(k); list.push(a); } };
      safe(orig.to).forEach((a) => add(a, to));
      safe(orig.cc).forEach((a) => add(a, cc));
    }
  }
  const mid = orig.message_id;
  return {
    to, cc, quoteHtml, inline: inlineParts, attachments: fileParts,
    subject: mode === 'forward' ? prefixed(orig.subject, 'FW') : prefixed(orig.subject, 'RE'),
    inReplyTo: mode === 'forward' ? undefined : mid, references: mode === 'forward' ? undefined : mid,
  };
}
