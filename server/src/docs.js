// Análise de documentos com economia de tokens.
// Converte o anexo UMA vez (cache por sha256 em ~/.outlook-web-mcp/cache/<sha>/), devolve um RESUMO (estrutura + trecho)
// e permite ler depois só a seção pedida ou só os trechos que batem com uma busca.
//   PDF            → pdftotext (página a página)
//   Word/Excel/PPT → MarkItDown (Microsoft) via uvx, isolado (Python 3.12); Excel também vira CSV por aba (para scripts)
//   Imagens        → cópia reduzida (lado maior ≤ 1568 px, JPEG) via PowerShell/.NET, para o agente olhar gastando menos
//   HTML/texto/CSV/EML → nativo
import { createHash } from 'node:crypto';
import { execFile } from 'node:child_process';
import { existsSync, mkdirSync, readFileSync, statSync, writeFileSync } from 'node:fs';
import { basename, delimiter, dirname, extname, join, relative, resolve, isAbsolute } from 'node:path';
import { homedir } from 'node:os';
import { fileURLToPath } from 'node:url';
import PostalMime from 'postal-mime';
import { extractArchive, listArchive, plan as archivePlan, relName } from './archive.js';
import { DIR } from './config.js';
import { contentRisk, nameRisk, scoreOf } from './risk.js';

const CACHE_V = 5;
export const CACHE_DIR = () => join(DIR, 'cache');
const TOOLS = resolve(dirname(fileURLToPath(import.meta.url)), '..', '..', 'tools');
const WIN = process.platform === 'win32';

const run = (bin, args, { timeout = 120000, env } = {}) => new Promise((res) => {
  execFile(bin, args, { maxBuffer: 64 * 1024 * 1024, windowsHide: true, timeout, env: env || process.env, encoding: 'utf8' }, (e, out, err) => {
    if (e) res({ error: (e.code === 'ENOENT' ? `${basename(bin)} não encontrado` : e.killed ? 'tempo esgotado' : (err || e.message)).toString().trim().slice(-400) });
    else res({ out });
  });
});

function findOnPath(names, extra = []) {
  const dirs = (process.env.PATH || '').split(delimiter).filter(Boolean);
  for (const n of names) for (const d of dirs) { const p = join(d, n); if (existsSync(p)) return p; }
  return extra.find((p) => p && existsSync(p)) || null;
}

// ---------- conversores ----------

let PDFTOTEXT;
export function findPdftotext() {
  if (PDFTOTEXT !== undefined) return PDFTOTEXT;
  const exe = WIN ? 'pdftotext.exe' : 'pdftotext';
  const extra = [process.env.OUTLOOK_WEB_MCP_PDFTOTEXT];
  if (WIN) {
    for (const d of (process.env.PATH || '').split(delimiter)) if (/[\\/]git[\\/](cmd|bin)[\\/]?$/i.test(d)) extra.push(join(d, '..', 'mingw64', 'bin', exe));
    extra.push(join(homedir(), 'Applications', 'portablegit', 'mingw64', 'bin', exe), join('C:', 'Program Files', 'Git', 'mingw64', 'bin', exe),
      join(homedir(), 'AppData', 'Local', 'Programs', 'Git', 'mingw64', 'bin', exe));
  }
  PDFTOTEXT = (process.env.OUTLOOK_WEB_MCP_PDFTOTEXT && existsSync(process.env.OUTLOOK_WEB_MCP_PDFTOTEXT) ? process.env.OUTLOOK_WEB_MCP_PDFTOTEXT : null)
    || findOnPath([exe], extra);
  return PDFTOTEXT;
}

export async function pdftotext(file) {
  const bin = findPdftotext();
  if (!bin) return { error: 'pdftotext não encontrado (instale o Poppler ou o Git for Windows, ou defina OUTLOOK_WEB_MCP_PDFTOTEXT)' };
  const r = await run(bin, ['-layout', '-enc', 'UTF-8', file, '-']);
  return r.error ? { error: r.error } : { text: r.out };
}

export const htmlText = (h) => String(h || '').replace(/<(style|script|head)[\s\S]*?<\/\1>/gi, ' ').replace(/<br\s*\/?>|<\/(p|div|tr|li|h\d)>/gi, '\n')
  .replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>')
  .replace(/[ \t]+/g, ' ').replace(/\n\s*\n\s*\n+/g, '\n\n').trim();

// MarkItDown: OUTLOOK_WEB_MCP_MARKITDOWN (executável markitdown já instalado) ou uvx (baixa uma vez e roda isolado).
export function markitdownCommand() {
  const own = process.env.OUTLOOK_WEB_MCP_MARKITDOWN;   // caminho do executável, ou JSON ["programa", "arg", ...]
  if (own) {
    if (own.trim().startsWith('[')) { const [bin, ...args] = JSON.parse(own); return { bin, args }; }
    return { bin: own, args: [] };
  }
  const uvx = findOnPath([WIN ? 'uvx.exe' : 'uvx'], [join(homedir(), '.local', 'bin', WIN ? 'uvx.exe' : 'uvx')]);
  if (!uvx) return null;
  return { bin: uvx, args: ['--python', '3.12', '--from', 'markitdown[docx,xlsx,xls,pptx,outlook]', 'markitdown'] };
}

async function markitdown(file) {
  const cmd = markitdownCommand();
  if (!cmd) return { error: 'MarkItDown indisponível: instale o uv (https://docs.astral.sh/uv/) ou defina OUTLOOK_WEB_MCP_MARKITDOWN' };
  const r = await run(cmd.bin, [...cmd.args, file], { timeout: 300000, env: { ...process.env, PYTHONUTF8: '1', PYTHONIOENCODING: 'utf-8' } });
  return r.error ? { error: `MarkItDown: ${r.error}` } : { text: r.out };
}

async function imagePreview(file, out, maxEdge = 1568) {
  if (!WIN) return { error: 'redução de imagem implementada só no Windows (PowerShell/.NET)' };
  const r = await run('powershell.exe', ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', join(TOOLS, 'resize_image.ps1'),
    '-In', file, '-Out', out, '-MaxEdge', String(maxEdge)], { timeout: 60000 });
  if (r.error) return { error: `imagem: ${r.error}` };
  try { return JSON.parse(r.out.trim().split(/\r?\n/).pop()); } catch { return { error: 'imagem: resposta inesperada do PowerShell' }; }
}

// OCR nativo do Windows (Windows.Media.Ocr; PDF renderizado por Windows.Data.Pdf): nada para instalar.
// Desligar: OUTLOOK_WEB_MCP_OCR=0. Páginas por PDF: OUTLOOK_WEB_MCP_OCR_PAGES (padrão 20). Idioma: OUTLOOK_WEB_MCP_OCR_LANG.
export const ocrEnabled = () => WIN && process.env.OUTLOOK_WEB_MCP_OCR !== '0';
export async function ocrFile(file, outJson) {
  if (!ocrEnabled()) return { error: WIN ? 'OCR desligado (OUTLOOK_WEB_MCP_OCR=0)' : 'OCR implementado só no Windows' };
  const own = process.env.OUTLOOK_WEB_MCP_OCR_CMD;   // testes: JSON ["programa", ...args]; recebe -In/-Out como o script
  const [bin, ...pre] = own ? JSON.parse(own) : ['powershell.exe', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', join(TOOLS, 'ocr.ps1')];
  const r = await run(bin, [...pre, '-In', file, '-Out', outJson, '-Lang', process.env.OUTLOOK_WEB_MCP_OCR_LANG || 'pt-BR',
    '-MaxPages', String(process.env.OUTLOOK_WEB_MCP_OCR_PAGES || 20)], { timeout: 600000 });
  if (r.error && !existsSync(outJson)) return { error: `OCR: ${r.error}` };
  try { const j = JSON.parse(readFileSync(outJson, 'utf8').replace(/^﻿/, '')); return j.error ? { error: `OCR: ${j.error}` } : j; }
  catch { return { error: 'OCR: resposta inesperada' }; }
}
const letters = (s) => String(s || '').replace(/[^\p{L}\p{N}]/gu, '').length;

// ---------- tipos ----------

const EXT = {
  archive: ['.zip', '.7z', '.rar', '.tar', '.tgz', '.gz', '.bz2', '.tbz2', '.xz', '.txz', '.cab', '.iso'],
  pdf: ['.pdf'], office: ['.docx', '.xlsx', '.xlsm', '.xls', '.pptx', '.docm', '.pptm', '.msg', '.epub'],
  image: ['.png', '.jpg', '.jpeg', '.gif', '.bmp', '.tif', '.tiff'], html: ['.html', '.htm'],
  text: ['.txt', '.csv', '.tsv', '.json', '.xml', '.md', '.log', '.ics', '.vcf'], eml: ['.eml'],
};
export function kindOf(name, contentType = '') {
  const ext = extname(name || '').toLowerCase(), ct = String(contentType).toLowerCase();
  for (const [k, list] of Object.entries(EXT)) if (list.includes(ext)) return k;
  if (ct.includes('pdf')) return 'pdf';
  if (/zip|x-7z|x-rar|x-tar|gzip/.test(ct)) return 'archive';
  if (ct.startsWith('image/')) return 'image';
  if (ct.includes('html')) return 'html';
  if (ct.includes('rfc822')) return 'eml';
  if (ct.startsWith('text/')) return 'text';
  if (['.doc', '.ppt', '.rtf', '.odt', '.ods'].includes(ext)) return 'legacy';
  return 'other';
}

// ---------- seções ----------

const CHUNK = 6000;
function chunked(text, label = 'Parte') {
  const out = [];
  for (let i = 0, n = 1; i < text.length; i += CHUNK, n++) out.push({ title: `${label} ${n}`, start: i, end: Math.min(text.length, i + CHUNK) });
  return out;
}

function sectionsFor(kind, ext, text) {
  if (!text) return [];
  if (kind === 'pdf') {
    const out = []; let pos = 0;
    text.split('\f').forEach((p, i) => { if (p.trim()) out.push({ title: `Página ${i + 1}`, start: pos, end: pos + p.length }); pos += p.length + 1; });
    return out;
  }
  if (ext === '.pptx') {
    const re = /<!--\s*Slide number:\s*(\d+)\s*-->/g; const marks = [];
    for (let m; (m = re.exec(text));) marks.push({ n: m[1], at: m.index });
    if (marks.length) return marks.map((m, i) => {
      const end = i + 1 < marks.length ? marks[i + 1].at : text.length;
      const body = text.slice(m.at, end);
      // título: o "# " do slide; senão a primeira linha de texto (sem imagem, comentário ou só números)
      const t = /^#\s+(.+)$/m.exec(body)?.[1] || body.split('\n').map((l) => l.trim())
        .find((l) => l && !l.startsWith('<!--') && !l.startsWith('![') && !l.startsWith('[imagem') && !l.startsWith('|') && /\p{L}{2,}/u.test(l));
      return { title: `Slide ${m.n}${t ? `: ${t.trim().slice(0, 80)}` : ''}`, start: m.at, end };
    });
  }
  const re = /^(#{1,2})\s+(.+)$/gm; const marks = [];
  for (let m; (m = re.exec(text));) marks.push({ title: m[2].trim().slice(0, 100), at: m.index });
  if (!marks.length) return text.length > CHUNK ? chunked(text) : [{ title: 'Documento', start: 0, end: text.length }];
  const out = [];
  if (text.slice(0, marks[0].at).trim()) out.push({ title: 'Início', start: 0, end: marks[0].at });
  marks.forEach((m, i) => out.push({ title: m.title, start: m.at, end: i + 1 < marks.length ? marks[i + 1].at : text.length }));
  // seção gigante (ex. aba com milhares de linhas) continua inteira: leitura por offset
  return out;
}

// Word/PowerPoint via MarkItDown: tira o que só gasta tokens. Imagem embutida em base64 e "![Picture 3](Picture3.jpg)"
// saem; uma imagem com descrição útil vira "[imagem: descrição]". Linhas de tabela sem conteúdo e separadores órfãos
// (tabelas usadas só para layout) também saem.
function tidyOffice(text) {
  const isRow = (l) => /^\s*\|.*\|\s*$/.test(l);
  const isSep = (l) => /^\s*\|(\s*:?-+:?\s*\|)+\s*$/.test(l);
  const lines = text.split('\n').map((l) => l.replace(/!\[([^\]]*)\]\(([^)]*)\)/g, (_, alt, src) => {
    const a = alt.trim();
    if (!a || /^(picture|image|imagem|figura|graphic|chart)\s*\d*$/i.test(a) || /^data:/i.test(src)) return '';
    return `[imagem: ${a.slice(0, 120)}]`;
  }));
  const out = [];
  for (const l of lines) {
    if (isRow(l) && !isSep(l) && !l.replace(/[|\s]/g, '')) continue;           // linha de tabela vazia
    if (isSep(l) && !(out.length && isRow(out[out.length - 1]))) continue;      // separador sem cabeçalho
    out.push(l);
  }
  return out.join('\n');
}

// Tabelas markdown (saída do MarkItDown para Excel) → linhas, sem separadores, linhas vazias e negrito.
function mdTable(block) {
  const rows = [];
  for (const line of block.split(/\r?\n/)) {
    if (!/^\s*\|/.test(line)) continue;
    // pandas (usado pelo MarkItDown) escreve NaN em célula vazia e "Unnamed: N" em cabeçalho vazio
    const cells = line.trim().replace(/^\|/, '').replace(/\|$/, '').split(/(?<!\\)\|/)
      .map((c) => c.trim().replace(/\\\|/g, '|').replace(/^\*\*(.*)\*\*$/, '$1'))
      .map((c) => (/^(nan|none|nat|unnamed: \d+)$/i.test(c) ? '' : c));
    const filled = cells.filter((c) => c !== '');
    if (!filled.length) continue;                                   // linha vazia
    if (filled.every((c) => /^:?-{1,}:?$/.test(c))) continue;       // separador markdown (inclusive de tabelas aninhadas)
    rows.push(cells);
  }
  return rows;
}

// Relatórios exportados como "Excel" costumam ter título em cima, cabeçalho no meio e aviso legal embaixo.
// Cabeçalho = primeira linha com >= 80% das colunas preenchidas; aviso = linha com uma única célula longa.
function tableShape(rawRows) {
  const width = Math.max(0, ...rawRows.map((r) => r.filter((c) => c !== '').length));
  const need = Math.max(2, Math.ceil(width * 0.8));   // títulos raramente ocupam 80% das colunas; cabeçalhos sim
  let h = rawRows.findIndex((r) => r.filter((c) => c !== '').length >= need);
  if (h < 0) h = 0;
  const isNote = (r) => { const f = r.filter((c) => c !== ''); return f.length === 1 && f[0].length > 150; };
  const header = (rawRows[h] || []).slice();
  while (header.length && header[header.length - 1] === '') header.pop();      // colunas vazias no fim
  const n = header.length;
  const body = rawRows.slice(h + 1);
  const notes = body.filter(isNote).map((r) => r.find((c) => c !== '').slice(0, 200) + '…');
  const data = body.filter((r) => !isNote(r)).map((r) => r.slice(0, n));
  return {
    title: rawRows.slice(0, h).map((r) => r.filter((c) => c !== '').join(' · ')).filter(Boolean).join(' | ') || undefined,
    rows: [header, ...data], notes,
  };
}
const csvCell = (v) => (/[",;\n\r]/.test(v) ? `"${String(v).replace(/"/g, '""')}"` : String(v));
const toCsv = (rows) => '﻿' + rows.map((r) => r.map(csvCell).join(',')).join('\r\n') + '\r\n';
function csvRows(text) {
  const sep = (text.split('\n')[0].match(/;/g) || []).length > (text.split('\n')[0].match(/,/g) || []).length ? ';' : ',';
  return text.split(/\r?\n/).filter((l) => l.trim()).map((l) => l.split(sep));
}

const tableOutline = (rows) => ({ rows: Math.max(0, rows.length - 1), cols: rows[0]?.length || 0, header: rows[0], sample: rows.slice(1, 6),
  empty: rows.length <= 1 ? 'sem linhas de dados (só cabeçalho)' : undefined });

// ---------- análise com cache ----------

const sha256File = (p) => createHash('sha256').update(readFileSync(p)).digest('hex');

export async function analyzeFile(path, { name, contentType, previews = true, depth = 0 } = {}) {
  const sha = sha256File(path);
  const dir = join(CACHE_DIR(), sha);
  const metaPath = join(dir, 'meta.json');
  const fname = name || basename(path), ext = extname(fname).toLowerCase(), kind = kindOf(fname, contentType);
  if (existsSync(metaPath)) {
    try {
      const m = JSON.parse(readFileSync(metaPath, 'utf8'));
      // mesmo conteúdo com outro tipo (extensão) não reaproveita
      if (m.v === CACHE_V && m.kind === kind && extname(m.name || '').toLowerCase() === ext
        && (!previews || m.kind !== 'image' || m.image)) return { ...m, cached: true };
    } catch { /* refaz */ }
  }
  mkdirSync(dir, { recursive: true });
  const meta = { v: CACHE_V, sha256: sha, name: fname, kind, source: path, analyzed_at: new Date().toISOString() };
  // risco pelo nome e pelo conteúdo real (bytes): nada é executado
  try {
    const sig = [...nameRisk(fname), ...contentRisk(statSync(path).size <= 100 * 1024 * 1024 ? readFileSync(path) : Buffer.alloc(0), fname)];
    if (sig.length) meta.risk = { ...scoreOf(sig), signals: sig.map((s) => s.msg) };
  } catch (e) { meta.risk_error = e.message; }
  let text = null, sections = null;
  if (kind === 'pdf') {
    const r = await pdftotext(path); meta.converter = 'pdftotext';
    if (r.error) meta.error = r.error; else text = r.text;
    // páginas sem texto (digitalizadas): OCR nativo do Windows, página a página, mantendo o texto das que já tinham
    let pages = text != null ? text.split('\f') : [];
    if (pages.length > 1 && !pages[pages.length - 1].trim()) pages = pages.slice(0, -1);   // o pdftotext termina com \f
    const blank = pages.filter((p) => letters(p) < 30).length;
    if (text != null && pages.length && (blank / pages.length >= 0.5 || !letters(text))) {
      const o = await ocrFile(path, join(dir, 'ocr.json'));
      if (o.error) meta.note = `PDF sem texto (digitalizado) e o OCR falhou: ${o.error}`;
      else {
        // página com texto de verdade fica como está; as sem texto recebem o OCR (as além do limite de OCR ficam como vieram)
        const merged = pages.map((p, i) => (letters(p) >= 30 || !o.pages[i] ? p : o.pages[i].text));
        text = merged.join('\f');
        meta.converter = 'pdftotext+ocr';
        meta.ocr = { engine: 'Windows.Media.Ocr', lang: o.lang, pages: o.pages.length, page_count: o.page_count,
          ms: o.pages.reduce((s, p) => s + (p.ms || 0), 0) };
        if (o.page_count > o.pages.length) meta.note = `OCR feito só nas primeiras ${o.pages.length} de ${o.page_count} páginas (OUTLOOK_WEB_MCP_OCR_PAGES)`;
        if (!letters(text)) meta.note = 'PDF digitalizado: o OCR não encontrou texto legível';
      }
    }
  } else if (kind === 'archive') {
    meta.converter = 'arquivo compactado';
    const r = await analyzeArchive(path, dir, depth);
    const own = meta.risk;
    Object.assign(meta, r.meta);
    if (own && r.meta.risk) meta.risk = { score: Math.max(own.score, r.meta.risk.score), level: [own, r.meta.risk].some((x) => x.level === 'alto') ? 'alto' : 'médio',
      signals: [...own.signals, ...r.meta.risk.signals] };
    else if (own) meta.risk = own;
    text = r.text; sections = r.sections;
  } else if (kind === 'office') {
    const r = await markitdown(path); meta.converter = 'markitdown';
    if (r.error) meta.error = r.error; else text = r.text;
  } else if (kind === 'html') { text = htmlText(readFileSync(path, 'utf8')); meta.converter = 'html'; }
  else if (kind === 'text') { text = readFileSync(path, 'utf8').replace(/^﻿/, ''); meta.converter = 'texto'; }
  else if (kind === 'eml') {
    const p = await PostalMime.parse(readFileSync(path));
    const who = (x) => (x ? (x.name ? `${x.name} <${x.address}>` : x.address) : '');
    text = [`# ${p.subject || '(sem assunto)'}`, `De: ${who(p.from)}`, `Para: ${(p.to || []).map(who).join('; ')}`, `Data: ${p.date || ''}`,
      (p.attachments || []).length ? `Anexos: ${p.attachments.map((x) => x.filename || x.mimeType).join('; ')}` : '', '',
      p.text || htmlText(p.html || '')].join('\n');
    meta.converter = 'eml';
  } else if (kind === 'image') {
    meta.converter = 'imagem';
    const bytes = statSync(path).size;
    if (bytes < 15 * 1024) {
      // logos e imagens de assinatura que não vêm marcados como "inline": não vale a pena olhar
      meta.image = { bytes, likely_logo: true };
      meta.note = 'imagem pequena (provável logo/assinatura): sem prévia';
    } else if (previews) {
      const out = join(dir, 'preview.jpg');
      const r = await imagePreview(path, out);
      if (r.error) meta.error = r.error;
      else {
        // já pequena e a "prévia" não economiza: aponta para o original
        const keep = r.out_width === r.width && r.bytes >= bytes;
        meta.image = { width: r.width, height: r.height, preview_path: keep ? path : out, preview_width: r.out_width, preview_height: r.out_height,
          preview_bytes: keep ? bytes : r.bytes, original_bytes: bytes };
        if (Math.min(r.width, r.height) < 120) { meta.image.likely_logo = true; meta.note = 'imagem estreita (provável logo/banner)'; }
      }
    }
    // texto da imagem (foto de boleto, print, documento escaneado); logos ficam de fora
    if (!meta.image?.likely_logo && ocrEnabled()) {
      const o = await ocrFile(path, join(dir, 'ocr.json'));
      if (!o.error && letters(o.pages?.[0]?.text) >= 20) {
        text = o.pages[0].text;
        meta.ocr = { engine: 'Windows.Media.Ocr', lang: o.lang, ms: o.pages[0].ms };
      }
    }
  } else if (kind === 'legacy') meta.note = `formato antigo (${ext}) não convertido: peça a versão .docx/.xlsx/.pptx ou PDF`;
  else meta.note = 'formato sem extração de texto';

  if (text != null) {
    if (!sections) {   // arquivo compactado já vem montado (seções = arquivos de dentro, com posições exatas)
      text = text.replace(/\r/g, '').replace(/[ \t]+\n/g, '\n');
      if (kind === 'office' && !['.xlsx', '.xlsm', '.xls'].includes(ext)) text = tidyOffice(text);
      text = text.replace(/\n{4,}/g, '\n\n\n').replace(/^\s+|\s+$/g, '');
    }
    writeFileSync(join(dir, 'doc.md'), text);
    meta.text_chars = text.length;
    meta.sections = (sections || sectionsFor(kind, ext, text)).map((s, i) => ({ id: i + 1, title: s.title, start: s.start, end: s.end, chars: s.end - s.start }));
    if (['.xlsx', '.xlsm', '.xls'].includes(ext)) {
      mkdirSync(join(dir, 'abas'), { recursive: true });
      meta.sheets = meta.sections.map((s) => {
        const t = tableShape(mdTable(text.slice(s.start, s.end)));
        const csv = join(dir, 'abas', `${String(s.id).padStart(2, '0')}_${s.title.replace(/[\\/:*?"<>|]+/g, '_').slice(0, 60)}.csv`);
        writeFileSync(csv, toCsv(t.rows));
        return { section: s.id, name: s.title, title: t.title, csv, ...tableOutline(t.rows),
          notes: t.notes.length ? `${t.notes.length} aviso(s)/disclaimer removido(s) da tabela` : undefined };
      });
    } else if (['.csv', '.tsv'].includes(ext)) meta.sheets = [{ section: 1, name: fname, csv: path, ...tableOutline(csvRows(text)) }];
  }
  writeFileSync(metaPath, JSON.stringify(meta, null, 1));
  return meta;
}

// Arquivo compactado: lista, confere limites, extrai para <cache>/<sha>/conteudo e analisa cada arquivo de dentro
// (até 2 níveis de compactado dentro de compactado). O texto final tem uma seção por arquivo, para ler por partes.
const MAX_DEPTH = 2;
async function analyzeArchive(path, dir, depth) {
  const meta = {};
  const list = await listArchive(path);
  if (list.error) return { meta: { error: list.error }, text: null };
  const files = (list.entries || []).filter((e) => !e.dir);
  meta.archive = { format: list.format, files: files.length, declared_bytes: files.reduce((s, e) => s + (e.size || 0), 0) || undefined };
  const riskSig = [];
  if (list.encrypted) {
    meta.archive.encrypted = true;
    riskSig.push('compactado com senha: o conteúdo não pode ser verificado (truque comum para driblar o antivírus)');
    meta.note = 'protegido por senha: não extraído';
  }
  const p = archivePlan(list);
  if (p.refuse) {
    meta.archive.refused = p.refuse;
    riskSig.push(`não extraído: ${p.refuse}`);
    meta.archive.listing = files.slice(0, 50).map((e) => ({ name: e.name, bytes: e.size }));
    return { meta: withRisk(meta, riskSig, 40), text: null };
  }
  const skipped = p.skip || [];
  for (const s of skipped.filter((x) => /executável|zip-slip|link/.test(x.motivo))) riskSig.push(`${s.name}: ${s.motivo}`);
  if (list.encrypted && !files.some((e) => !e.encrypted)) {
    meta.archive.listing = files.slice(0, 50).map((e) => ({ name: e.name, bytes: e.size }));
    return { meta: withRisk(meta, riskSig, 45), text: null };
  }
  if (depth >= MAX_DEPTH) {
    meta.note = `compactado dentro de compactado além de ${MAX_DEPTH} níveis: não aberto`;
    meta.archive.listing = files.slice(0, 50).map((e) => ({ name: e.name, bytes: e.size }));
    return { meta: withRisk(meta, riskSig, 0), text: null };
  }
  const dest = join(dir, 'conteudo');
  const x = await extractArchive(path, dest, list, skipped);
  if (x.error) return { meta: withRisk({ ...meta, error: x.error }, riskSig, 0), text: null };
  if (x.encrypted && !x.files.length) { meta.archive.encrypted = true; return { meta: withRisk(meta, riskSig, 45), text: null }; }
  if (x.warning) meta.archive.warning = x.warning;

  const members = [];
  let text = '', sections = [];
  for (const f of x.files.slice(0, 500)) {
    const rel = relName(dest, f);
    const m = await analyzeFile(f, { name: basename(f), previews: false, depth: depth + 1 });
    const t = m.text_chars ? docText(m) : '';
    const start = text.length;
    text += `${start ? '\n\n' : ''}=== ${rel} ===\n${t || `(${m.kind}${m.note ? `: ${m.note}` : ''}${m.error ? `: ${m.error}` : ''})`}`;
    sections.push({ title: rel, start: start ? start + 2 : 0, end: text.length });
    members.push({ path: rel, file: f, kind: m.kind, bytes: statSync(f).size, text_chars: m.text_chars || undefined,
      sections: m.sections?.length > 1 ? m.sections.length : undefined, sheets: m.sheets?.length || undefined,
      note: m.note, error: m.error, risk: m.risk?.level !== 'baixo' ? m.risk : undefined, archive: m.archive ? { files: m.archive.files, encrypted: m.archive.encrypted } : undefined });
    if (m.risk && m.risk.level !== 'baixo') riskSig.push(...m.risk.signals.map((s) => `${rel}: ${s}`));
  }
  meta.archive.extracted = members.length;
  meta.archive.members = members;
  if (skipped.length) meta.archive.skipped = skipped.slice(0, 50);
  if (x.files.length > 500) meta.note = `${x.files.length} arquivos: analisados só os primeiros 500`;
  return { meta: withRisk(meta, riskSig, 0), text, sections };
}
function withRisk(meta, signals, floor) {
  if (!signals.length) return meta;
  const score = Math.min(100, Math.max(floor, signals.length * 25 + floor));
  meta.risk = { score, level: score >= 60 ? 'alto' : score >= 30 ? 'médio' : 'baixo', signals: signals.slice(0, 20) };
  return meta;
}

export const docText = (meta) => {
  const p = join(CACHE_DIR(), meta.sha256, 'doc.md');
  return existsSync(p) ? readFileSync(p, 'utf8') : '';
};

// Resumo enxuto para devolver ao agente.
export function summarize(meta, { excerptChars = 1200, maxSections = 25 } = {}) {
  const text = meta.text_chars ? docText(meta) : '';
  const s = {
    kind: meta.kind, converter: meta.converter, sha256: meta.sha256, text_chars: meta.text_chars,
    sections: meta.sections?.length || undefined,
    outline: meta.sections?.length > 1 ? meta.sections.slice(0, maxSections).map((x) => `${x.id}. ${x.title} (${x.chars} car.)`) : undefined,
    outline_more: meta.sections?.length > maxSections ? meta.sections.length - maxSections : undefined,
    sheets: meta.sheets?.map((x) => ({ name: x.name, title: x.title, rows: x.rows, cols: x.cols, header: x.header,
      sample: x.empty ? undefined : x.sample?.slice(0, 3), empty: x.empty, notes: x.notes, csv: x.csv })),
    image: meta.image, error: meta.error, note: meta.note,
    ocr: meta.ocr ? `texto lido por OCR (${meta.ocr.lang}${meta.ocr.pages ? `, ${meta.ocr.pages} pág.` : ''})` : undefined,
    risk: meta.risk,
    archive: meta.archive ? {
      format: meta.archive.format, files: meta.archive.files, extracted: meta.archive.extracted, encrypted: meta.archive.encrypted,
      refused: meta.archive.refused, warning: meta.archive.warning,
      members: meta.archive.members?.slice(0, 40).map((m) => ({ path: m.path, kind: m.kind, bytes: m.bytes, text_chars: m.text_chars,
        sections: m.sections, sheets: m.sheets, note: m.note, error: m.error, risk: m.risk ? `${m.risk.level}: ${m.risk.signals[0]}` : undefined,
        file: m.file })),
      members_more: meta.archive.members?.length > 40 ? meta.archive.members.length - 40 : undefined,
      skipped: meta.archive.skipped?.slice(0, 15), listing: meta.archive.listing?.slice(0, 30),
    } : undefined,
  };
  if (meta.archive?.members?.length) s.how_to_read_archive = 'Cada arquivo de dentro é uma seção (section = caminho). Para a estrutura completa de um deles (abas, slides), use outlook_read_attachment com o "file" dele.';
  if (text && excerptChars > 0 && !meta.sheets) {
    s.excerpt = text.slice(0, excerptChars);
    if (text.length > excerptChars) s.excerpt_truncated = true;
  }
  if (meta.image?.preview_path && !meta.image.likely_logo) s.how_to_view = 'Para ver a imagem, leia preview_path (já reduzida).';
  if (meta.sheets?.length && meta.sheets.every((x) => x.empty)) s.how_to_read = undefined;
  else if (meta.text_chars > excerptChars || meta.sheets) s.how_to_read = 'Leia mais com outlook_read_attachment (section, query, offset). Planilhas: analise o CSV com um script.';
  return s;
}

// ---------- leitura dirigida ----------

const fold = (s) => String(s).normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase();

export function insideDataDir(p) {
  const rel = relative(resolve(DIR), resolve(p));
  return rel && !rel.startsWith('..') && !isAbsolute(rel);
}

export async function readDoc({ path, section, query, offset = 0, max_chars = 8000, context = 1, max_hits = 40 }) {
  if (!path) throw new Error('path é obrigatório');
  if (!insideDataDir(path)) throw new Error(`só leio arquivos dentro de ${DIR} (anexos salvos, pacotes, cache)`);
  if (!existsSync(path)) throw new Error(`arquivo não encontrado: ${path}`);
  const meta = await analyzeFile(path);
  const text = docText(meta);
  if (!text) return { ...summarize(meta, { excerptChars: 0 }), note: meta.note || meta.error || 'sem texto extraído' };
  const secOf = (pos) => meta.sections?.find((s) => pos >= s.start && pos < s.end);

  if (query) {
    const q = fold(query).trim();
    if (q.length < 2) throw new Error('query muito curta: use ao menos 2 caracteres (de preferência uma palavra)');
    const lines = text.split('\n'); const hits = []; let total = 0, pos = 0, coveredTo = -1;
    const starts = lines.map((l) => { const p = pos; pos += l.length + 1; return p; });
    lines.forEach((l, i) => {
      if (!fold(l).includes(q)) return;
      total++;
      if (hits.length >= max_hits) return;
      const from = Math.max(0, i - context), to = Math.min(lines.length, i + context + 1);
      // ocorrência já mostrada no contexto da anterior: só estende o trecho, sem repetir linhas
      if (i <= coveredTo && hits.length) {
        const last = hits[hits.length - 1];
        if (to - 1 > coveredTo) last.text = `${last.text}\n${lines.slice(coveredTo + 1, to).join('\n')}`.slice(0, 1200);
        coveredTo = Math.max(coveredTo, to - 1);
        return;
      }
      const sec = secOf(starts[i]);
      hits.push({ section: sec ? `${sec.id}. ${sec.title}` : undefined, line: i + 1, text: lines.slice(from, to).join('\n').slice(0, 400) });
      coveredTo = to - 1;
    });
    return { query, total_hits: total, hits, truncated: total > hits.length || undefined };
  }

  let start = 0, end = text.length, label = 'documento inteiro';
  if (section != null) {
    const want = String(section).trim();
    const s = meta.sections?.find((x) => String(x.id) === want) || meta.sections?.find((x) => fold(x.title) === fold(want))
      || meta.sections?.find((x) => fold(x.title).includes(fold(want)));
    if (!s) throw new Error(`seção não encontrada: ${section}. Seções: ${meta.sections?.slice(0, 30).map((x) => `${x.id}. ${x.title}`).join(' | ')}`);
    start = s.start; end = s.end; label = `${s.id}. ${s.title}`;
  }
  const body = text.slice(start, end);
  const chunk = body.slice(offset, offset + max_chars);
  return { section: label, chars: body.length, offset, text: chunk,
    next_offset: offset + max_chars < body.length ? offset + max_chars : undefined };
}
