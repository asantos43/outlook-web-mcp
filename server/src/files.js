// Gravação local: anexos (com análise via docs.js) e exportação de índices em JSONL.
import { createHash } from 'node:crypto';
import { createWriteStream, existsSync, mkdirSync, readFileSync, statSync, writeFileSync } from 'node:fs';
import { dirname, extname, join, resolve } from 'node:path';
import { findBoletos } from './boleto.js';
import { DIR } from './config.js';
import { accountDir } from './accounts.js';
import { analyzeFile, docText, summarize } from './docs.js';

export { findPdftotext, pdftotext, htmlText } from './docs.js';

export const safeName = (s, n = 80) => String(s || 'sem-nome').replace(/[\\/:*?"<>|\x00-\x1f]+/g, '_').replace(/\s+/g, ' ').trim()
  .slice(0, n).replace(/[. ]+$/, '') || 'sem-nome';
export const stamp = () => new Date().toISOString().replace(/[-:]/g, '').replace(/\..*/, '').replace('T', '-');

export function uniquePath(dir, name) {
  const ext = extname(name), base = name.slice(0, name.length - ext.length);
  let p = join(dir, name);
  for (let i = 2; existsSync(p); i++) p = join(dir, `${base} (${i})${ext}`);
  return p;
}

function sameOrUniquePath(dir, name, bytes) {
  const ext = extname(name), base = name.slice(0, name.length - ext.length);
  let p = join(dir, name);
  for (let i = 2; existsSync(p); i++) {
    try { if (statSync(p).size === bytes.length && readFileSync(p).equals(bytes)) return p; } catch {}
    p = join(dir, `${base} (${i})${ext}`);
  }
  return p;
}

// Grava um anexo e, se pedido, analisa (conversão com cache + resumo enxuto). Boletos são procurados no texto completo.
export async function saveAttachment(dir, att, { extract = true, maxChars = 1200, previews = true, keepText = false } = {}) {
  mkdirSync(dir, { recursive: true });
  const bytes = Buffer.from(att.b64, 'base64');
  const sha256 = createHash('sha256').update(bytes).digest('hex');
  // mesmo anexo baixado de novo (ex. find_bills rodado duas vezes): reaproveita o arquivo em vez de criar "nome (2)"
  const path = sameOrUniquePath(dir, safeName(att.name, 120), bytes);
  if (!existsSync(path)) writeFileSync(path, bytes);
  const out = { name: att.name, path, bytes: bytes.length, content_type: att.content_type, sha256 };
  if (!extract) return out;
  const meta = await analyzeFile(path, { name: att.name, contentType: att.content_type, previews });
  const { excerpt, excerpt_truncated, sha256: _sha, ...rest } = summarize(meta, { excerptChars: maxChars });
  Object.assign(out, rest);
  if (excerpt != null) { out.text = excerpt.trim(); if (excerpt_truncated) out.text_truncated = true; }
  if (meta.text_chars) {
    const full = docText(meta);
    const boletos = findBoletos(full);
    if (boletos.length) out.boletos = boletos;
    if (keepText) Object.defineProperty(out, 'full_text', { value: full.slice(0, 40000), enumerable: false });   // uso interno (find_bills)
  }
  return out;
}

export const defaultDownloadDir = () => join(accountDir(), 'downloads');
export const defaultExportPath = (label) => join(accountDir(), 'exports', `${safeName(label, 60)}_${stamp()}.jsonl`);

export function openJsonl(path) {
  const p = resolve(path);
  mkdirSync(dirname(p), { recursive: true });
  const ws = createWriteStream(p, { encoding: 'utf8' });
  return {
    path: p,
    write: (obj) => new Promise((res) => (ws.write(JSON.stringify(obj) + '\n') ? res() : ws.once('drain', res))),
    close: () => new Promise((res) => ws.end(res)),
  };
}
