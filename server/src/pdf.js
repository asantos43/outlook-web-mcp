// E-mail (.eml) e conversa inteira → PDF. O HTML é montado aqui e impresso pelo Edge/Chrome em modo headless,
// com um perfil temporário e uma CSP que bloqueia scripts e qualquer acesso à rede (imagens remotas = pixels de rastreio).
// Imagens embutidas (cid:) viram data: URIs. Nada do e-mail é executado.
import PostalMime from 'postal-mime';
import { spawn } from 'node:child_process';
import { randomBytes } from 'node:crypto';
import { existsSync, mkdirSync, mkdtempSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { tmpdir, homedir } from 'node:os';
import { dirname, join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { stripQuotes } from './quotes.js';
import { safeName } from './files.js';

const TZ = 'America/Sao_Paulo';
const esc = (s) => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const fmtDate = (d) => { const t = d ? new Date(d) : null; return t && !isNaN(t) ? t.toLocaleString('pt-BR', { timeZone: TZ, dateStyle: 'short', timeStyle: 'short' }) : ''; };
const who = (a) => (a ? (a.name && a.address && a.name !== a.address ? `${a.name} <${a.address}>` : a.address || a.name || '') : '');
const list = (arr) => (arr || []).flatMap((a) => (a.group ? a.group : [a])).map(who).filter(Boolean).join('; ');
const kb = (n) => (n >= 1048576 ? `${(n / 1048576).toFixed(1)} MB` : `${Math.max(1, Math.round(n / 1024))} KB`);

export function normSubject(s) {
  let t = String(s || '').trim(), prev;
  do { prev = t; t = t.replace(/^\s*(re|res|fw|fwd|enc|tr|aw|wg|rv|sv|vs)\s*(\[\d+\])?\s*:\s*/i, '').replace(/^\[(external|externo)\]\s*/i, ''); } while (t !== prev);
  return t.trim();
}

// ---------------------------------------------------------------- HTML seguro do corpo
const QUOTE_MARKERS = [/<div[^>]+id="?divRplyFwdMsg/i, /<div[^>]+id="?appendonsend/i, /<div[^>]+id="?mail-editor-reference-message-container/i,
  /<div[^>]+class="?gmail_quote/i, /<blockquote[^>]+type="?cite/i, /<div[^>]+class="?moz-cite-prefix/i, /<div[^>]+class="?yahoo_quoted/i,
  /<hr[^>]*>\s*(<[^>]+>\s*)*(<b>|<strong>)?\s*(De|From)\s*:/i];

export function sanitizeHtml(html, cidMap = new Map(), { remoteImages = false } = {}) {
  let blocked = 0;
  let h = String(html || '');
  const body = /<body[^>]*>([\s\S]*?)(<\/body>|$)/i.exec(h);
  const styles = (h.match(/<style[\s\S]*?<\/style>/gi) || []).join('\n');
  h = body ? body[1] : h.replace(/<head[\s\S]*?<\/head>/i, '');
  h = h.replace(/<(script|iframe|object|embed|applet|form|frameset|frame|noscript|template|svg)\b[\s\S]*?<\/\1\s*>/gi, '')
    .replace(/<(script|iframe|object|embed|applet|form|input|button|link|meta|base|frame)\b[^>]*>/gi, '')
    .replace(/\s(on[a-z]+)\s*=\s*("[^"]*"|'[^']*'|[^\s>]+)/gi, '')
    .replace(/(href|src|action|formaction|xlink:href)\s*=\s*(["']?)\s*(javascript|vbscript|data:text\/html)[^"'\s>]*\2/gi, '$1=""');
  h = h.replace(/(<img\b[^>]*?\ssrc\s*=\s*)(["'])(.*?)\2/gi, (m, pre, q, src) => {
    if (/^cid:/i.test(src)) { const d = cidMap.get(src.slice(4).replace(/^<|>$/g, '').toLowerCase()); return d ? `${pre}"${d}"` : `${pre}""`; }
    if (/^data:image\//i.test(src)) return m;
    if (remoteImages && /^https?:/i.test(src)) return m;
    blocked++; return `${pre}"" data-bloqueada="1"`;
  });
  // background="http..." e url(http...) em estilos
  h = h.replace(/\sbackground\s*=\s*(["'])https?:[^"']*\1/gi, () => { blocked++; return ''; });
  const css = (s) => (remoteImages ? s : s.replace(/url\(\s*(['"]?)(?!data:)[^)]*\1\s*\)/gi, () => { blocked++; return 'none'; }).replace(/@import[^;]+;/gi, ''));
  return { html: css(h), styles: css(styles.replace(/<\/?style[^>]*>/gi, '')), blocked };
}

export function cutQuotedHtml(html) {
  let cut = -1;
  for (const re of QUOTE_MARKERS) { const m = re.exec(html); if (m && m.index > 0 && (cut < 0 || m.index < cut)) cut = m.index; }
  return cut > 0 ? { html: html.slice(0, cut), cut: true } : { html, cut: false };
}

const textToHtml = (t) => `<div class="txt">${esc(t)}</div>`;

// Uma mensagem (buffer .eml) → seção HTML + metadados.
export async function messageSection(buf, { stripQuoted = false, remoteImages = false, index, total } = {}) {
  const p = await PostalMime.parse(buf, { attachmentEncoding: 'base64' });
  const cid = new Map();
  for (const a of p.attachments) if (a.contentId && /^image\//i.test(a.mimeType)) cid.set(a.contentId.replace(/^<|>$/g, '').toLowerCase(), `data:${a.mimeType};base64,${a.content}`);
  const files = p.attachments.filter((a) => !(a.contentId && a.disposition === 'inline' && /^image\//i.test(a.mimeType)));
  let bodyHtml, blocked = 0, styles = '', quoted = false;
  if (p.html) {
    let src = p.html;
    if (stripQuoted) { const c = cutQuotedHtml(src); src = c.html; quoted = c.cut; }
    if (stripQuoted && !quoted && p.text) {
      const s = stripQuotes(p.text);
      if (s.removed_chars > 200) { bodyHtml = textToHtml(s.text); quoted = true; }
    }
    if (!bodyHtml) { const s = sanitizeHtml(src, cid, { remoteImages }); bodyHtml = s.html; styles = s.styles; blocked = s.blocked; }
  } else {
    const s = stripQuoted ? stripQuotes(p.text || '') : { text: p.text || '', removed_chars: 0 };
    bodyHtml = textToHtml(s.text); quoted = s.removed_chars > 0;
  }
  const anexos = files.map((a) => ({ nome: a.filename || 'anexo', tipo: a.mimeType, tamanho: kb(Math.round((a.content?.length || 0) * 0.75)) }));
  const meta = { assunto: p.subject || '(sem assunto)', de: who(p.from), para: list(p.to), cc: list(p.cc), data: p.date, anexos, message_id: p.messageId,
    imagens_remotas_bloqueadas: blocked || undefined, historico_removido: quoted || undefined };
  meta.corpo_chars = bodyHtml.replace(/<[^>]*>/g, '').replace(/&[#\w]+;/g, ' ').replace(/\s+/g, ' ').trim().length;
  const row = (k, v) => (v ? `<tr><th>${k}</th><td>${esc(v)}</td></tr>` : '');
  const html = `<section class="msg">
  ${total > 1 ? `<div class="n">Mensagem ${index} de ${total}</div>` : ''}
  <h2>${esc(meta.assunto)}</h2>
  <table class="hdr">${row('De', meta.de)}${row('Para', meta.para)}${row('Cc', meta.cc)}${row('Data', fmtDate(meta.data))}
  ${anexos.length ? `<tr><th>Anexos</th><td>${anexos.map((a) => `${esc(a.nome)} (${a.tamanho})`).join('<br>')}</td></tr>` : ''}</table>
  ${blocked ? `<div class="note">${blocked} imagem(ns) externa(s) não carregada(s) (bloqueio de rastreio).</div>` : ''}
  ${quoted ? '<div class="note">Histórico citado removido (está nas mensagens anteriores).</div>' : ''}
  <div class="body">${bodyHtml}</div>
</section>`;
  return { html, styles, meta };
}

const PAGE_CSS = `
@page { size: A4; margin: 14mm 12mm; }
* { box-sizing: border-box; }
body { font-family: "Segoe UI", Arial, sans-serif; font-size: 10.5pt; color: #111; margin: 0; }
.cover h1 { font-size: 16pt; margin: 0 0 6px; }
.cover table, table.hdr { border-collapse: collapse; width: 100%; margin: 4px 0 8px; }
.cover th, table.hdr th { text-align: left; vertical-align: top; width: 80px; color: #555; font-weight: 600; padding: 2px 8px 2px 0; }
.cover td, table.hdr td { padding: 2px 0; word-break: break-word; }
section.msg { border-top: 2px solid #1F3864; padding-top: 6px; margin-top: 14px; }
section.msg h2 { font-size: 12.5pt; margin: 2px 0 4px; color: #1F3864; break-after: avoid; }
table.hdr { break-inside: avoid; background: #F2F5FA; }
.n { font-size: 8.5pt; color: #666; }
.note { font-size: 8.5pt; color: #8a6d00; margin: 2px 0 6px; }
.body { overflow-wrap: anywhere; }
.body img { max-width: 100%; height: auto; }
.body table { max-width: 100%; }
.txt { white-space: pre-wrap; font-family: Consolas, "Courier New", monospace; font-size: 9.5pt; }
.page-break { break-after: page; }
.cover table.hdr th:first-child, .cover table.hdr td:first-child { width: 28px; }
`;

// Prefixo das âncoras do índice. Aleatório: o corpo de um e-mail não consegue criar um id igual e desviar o link.
const anchorPrefix = () => `owm-${randomBytes(6).toString('hex')}`;
const goTo = (id, label) => `<a href="#${id}">${label}</a>`;

export function wrapDocument({ title, cover = '', sections, extraCss = '' }) {
  const csp = "default-src 'none'; img-src data:; style-src 'unsafe-inline'; font-src data:";
  return `<!DOCTYPE html><html lang="pt-BR"><head><meta charset="utf-8">
<meta http-equiv="Content-Security-Policy" content="${csp}">
<title>${esc(title)}</title><style>${extraCss}</style><style>${PAGE_CSS}</style></head>
<body>${cover}${sections.join('\n')}</body></html>`;
}

// ---------------------------------------------------------------- impressão (Edge/Chrome headless)
export function findBrowser() {
  const env = process.env.OUTLOOK_WEB_MCP_BROWSER;
  const c = env ? [env] : process.platform === 'win32' ? [
    join(process.env['ProgramFiles(x86)'] || 'C:/Program Files (x86)', 'Microsoft/Edge/Application/msedge.exe'),
    join(process.env.ProgramFiles || 'C:/Program Files', 'Microsoft/Edge/Application/msedge.exe'),
    join(process.env.ProgramFiles || 'C:/Program Files', 'Google/Chrome/Application/chrome.exe'),
    join(process.env['ProgramFiles(x86)'] || 'C:/Program Files (x86)', 'Google/Chrome/Application/chrome.exe'),
    join(process.env.LOCALAPPDATA || '', 'Google/Chrome/Application/chrome.exe'),
  ] : process.platform === 'darwin' ? ['/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge', '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome']
    : ['/usr/bin/microsoft-edge', '/usr/bin/google-chrome', '/usr/bin/chromium', '/usr/bin/chromium-browser'];
  const hit = c.find((p) => p && existsSync(p));
  if (!hit) throw new Error('Edge/Chrome não encontrado para gerar o PDF (defina OUTLOOK_WEB_MCP_BROWSER com o caminho do executável)');
  return hit;
}

const BASE_ARGS = ['--headless=new', '--disable-gpu', '--no-first-run', '--no-default-browser-check', '--disable-extensions', '--disable-sync',
  '--disable-background-networking', '--disable-component-update', '--mute-audio'];
const FOOTER = '<div style="font-size:7.5px;width:100%;text-align:right;padding:0 12mm;color:#555;font-family:Segoe UI,Arial"><span class="pageNumber"></span> / <span class="totalPages"></span></div>';

// DevTools pelo pipe (fd 3/4, sem porta aberta): scripts desligados, rodapé "n / total", paisagem.
async function printViaPipe(src, outPath, { landscape, pageNumbers, timeoutMs, work }) {
  const ch = spawn(findBrowser(), [...BASE_ARGS, '--remote-debugging-pipe', `--user-data-dir=${join(work, 'profile')}`, 'about:blank'],
    { stdio: ['ignore', 'ignore', 'ignore', 'pipe', 'pipe'], windowsHide: true });
  const out = ch.stdio[3], inp = ch.stdio[4];
  let seq = 0, buf = '';
  const pending = new Map(), waiters = [];
  inp.on('data', (d) => {
    buf += d.toString('utf8');
    let i;
    while ((i = buf.indexOf('\0')) >= 0) {
      const msg = JSON.parse(buf.slice(0, i)); buf = buf.slice(i + 1);
      if (msg.id && pending.has(msg.id)) { const p = pending.get(msg.id); pending.delete(msg.id); msg.error ? p.reject(new Error(msg.error.message)) : p.resolve(msg.result); }
      else if (msg.method) for (const w of [...waiters]) if (w.method === msg.method) { waiters.splice(waiters.indexOf(w), 1); w.resolve(msg.params); }
    }
  });
  const send = (method, params = {}, sessionId) => new Promise((resolve, reject) => {
    const id = ++seq; pending.set(id, { resolve, reject });
    out.write(JSON.stringify({ id, method, params, sessionId }) + '\0');
  });
  const once = (method) => new Promise((resolve) => waiters.push({ method, resolve }));
  let timer;
  const work$ = (async () => {
    const { targetId } = await send('Target.createTarget', { url: 'about:blank' });
    const { sessionId } = await send('Target.attachToTarget', { targetId, flatten: true });
    await send('Emulation.setScriptExecutionDisabled', { value: true }, sessionId);
    await send('Page.enable', {}, sessionId);
    const loaded = once('Page.loadEventFired');
    await send('Page.navigate', { url: pathToFileURL(src).href }, sessionId);
    await loaded;
    const r = await send('Page.printToPDF', { landscape: !!landscape, printBackground: true, preferCSSPageSize: true,
      displayHeaderFooter: !!pageNumbers, headerTemplate: '<span></span>', footerTemplate: pageNumbers ? FOOTER : '<span></span>' }, sessionId);
    writeFileSync(outPath, Buffer.from(r.data, 'base64'));
    await send('Browser.close').catch(() => {});
  })();
  try {
    await Promise.race([work$, new Promise((_, rej) => { timer = setTimeout(() => rej(new Error('o navegador não terminou o PDF a tempo')), timeoutMs); }),
      new Promise((_, rej) => ch.on('error', rej))]);
  } finally {
    clearTimeout(timer);
    if (ch.exitCode == null) { await new Promise((r) => { const t = setTimeout(() => { ch.kill(); r(); }, 3000); ch.on('exit', () => { clearTimeout(t); r(); }); }); }
  }
}

// Plano B: --print-to-pdf (sem rodapé; scripts barrados só pela CSP, porque scriptEnabled=false impede a impressão).
async function printViaCli(src, outPath, { timeoutMs, work }) {
  await new Promise((resolve, reject) => {
    const ch = spawn(findBrowser(), [...BASE_ARGS, `--user-data-dir=${join(work, 'profile2')}`, '--no-pdf-header-footer', `--print-to-pdf=${outPath}`, pathToFileURL(src).href],
      { stdio: 'ignore', windowsHide: true });
    const t = setTimeout(() => { ch.kill(); reject(new Error('o navegador não terminou o PDF a tempo')); }, timeoutMs);
    ch.on('error', (e) => { clearTimeout(t); reject(e); });
    ch.on('exit', () => { clearTimeout(t); resolve(); });
  });
}

export async function htmlToPdf(html, outPath, { timeoutMs = 120000, landscape = false, pageNumbers = true } = {}) {
  const work = mkdtempSync(join(tmpdir(), 'owmcp-pdf-'));
  try {
    const src = join(work, 'doc.html');
    writeFileSync(src, html, 'utf8');
    mkdirSync(dirname(outPath), { recursive: true });
    if (existsSync(outPath)) rmSync(outPath);
    let engine = 'devtools';
    try { await printViaPipe(src, outPath, { landscape, pageNumbers, timeoutMs, work }); }
    catch (e) { engine = `cli (devtools falhou: ${e.message.slice(0, 80)})`; if (existsSync(outPath)) rmSync(outPath); await printViaCli(src, outPath, { timeoutMs, work }); }
    if (!existsSync(outPath) || statSync(outPath).size < 500) throw new Error('o navegador não gerou o PDF');
    return { pdf: outPath, kb: Math.round(statSync(outPath).size / 1024), engine: engine === 'devtools' ? undefined : engine };
  } finally { try { rmSync(work, { recursive: true, force: true }); } catch { /* perfil ainda em uso */ } }
}

const dayOf = (d) => { const t = d ? new Date(d) : null; return t && !isNaN(t) ? t.toLocaleDateString('sv-SE', { timeZone: TZ }) : 'sem-data'; };
export const defaultPdfPath = (subject, date, suffix = '') => join(homedir(), 'Downloads', `${dayOf(date)}_${safeName(normSubject(subject) || 'email', 80)}${suffix}.pdf`);

// ---------------------------------------------------------------- alto nível
export async function emlToPdf(buf, { output, remoteImages = false, stripQuoted = false } = {}) {
  const s = await messageSection(buf, { remoteImages, stripQuoted });
  const out = output || defaultPdfPath(s.meta.assunto, s.meta.data);
  const r = await htmlToPdf(wrapDocument({ title: s.meta.assunto, sections: [s.html], extraCss: s.styles }), out);
  return { ...r, email: { assunto: s.meta.assunto, de: s.meta.de, data: fmtDate(s.meta.data), anexos: s.meta.anexos.length,
    imagens_remotas_bloqueadas: s.meta.imagens_remotas_bloqueadas } };
}

// bufs: buffers .eml da conversa (qualquer ordem). Ordena por data, tira duplicados (Message-ID), monta capa + mensagens.
export async function threadToPdf(bufs, { output, remoteImages = false, stripQuoted = true, newestFirst = false } = {}) {
  const parsed = [];
  for (const b of bufs) { const p = await PostalMime.parse(b); parsed.push({ b, date: p.date ? new Date(p.date).getTime() : 0, mid: p.messageId }); }
  const seen = new Set();
  const uniq = parsed.filter((x) => !x.mid || (seen.has(x.mid) ? false : seen.add(x.mid)));
  uniq.sort((a, b) => (newestFirst ? b.date - a.date : a.date - b.date));
  const secs = [];
  for (let i = 0; i < uniq.length; i++) secs.push(await messageSection(uniq[i].b, { stripQuoted, remoteImages, index: i + 1, total: uniq.length }));
  if (!secs.length) throw new Error('nenhuma mensagem na conversa');
  const first = secs.find((s) => s.meta.data) || secs[0];
  const subject = normSubject(first.meta.assunto) || first.meta.assunto;
  const people = [...new Set(secs.flatMap((s) => [s.meta.de, ...s.meta.para.split('; '), ...s.meta.cc.split('; ')]).filter(Boolean))];
  const dates = secs.map((s) => s.meta.data).filter(Boolean).map((d) => new Date(d)).sort((a, b) => a - b);
  const nAtt = secs.reduce((n, s) => n + s.meta.anexos.length, 0);
  const anchor = anchorPrefix();
  const idx = secs.map((s, i) => `<tr><td>${goTo(`${anchor}-${i + 1}`, i + 1)}</td><td>${goTo(`${anchor}-${i + 1}`, esc(fmtDate(s.meta.data)))}</td><td>${esc(s.meta.de)}</td><td>${s.meta.anexos.length || ''}</td></tr>`).join('');
  const cover = `<div class="cover page-break"><h1>${esc(subject)}</h1>
<table><tr><th>Mensagens</th><td>${secs.length}</td></tr>
<tr><th>Período</th><td>${esc(fmtDate(dates[0]))} a ${esc(fmtDate(dates[dates.length - 1]))}</td></tr>
<tr><th>Participantes</th><td>${people.map(esc).join('<br>')}</td></tr>
<tr><th>Anexos</th><td>${nAtt}</td></tr></table>
<table class="hdr"><tr><th>#</th><th>Data</th><th>De</th><th>Anexos</th></tr>${idx}</table>
${stripQuoted ? '<div class="note">Cada mensagem aparece sem o histórico citado (ele já está nas mensagens anteriores).</div>' : ''}</div>`;
  const out = output || defaultPdfPath(subject, dates[0], '_conversa');
  const r = await htmlToPdf(wrapDocument({ title: subject, cover, sections: secs.map((s, i) => `<div id="${anchor}-${i + 1}">${s.html}</div>`), extraCss: secs.map((s) => s.styles).join('\n') }), out);
  return { ...r, conversa: { assunto: subject, mensagens: secs.length, duplicadas_removidas: parsed.length - uniq.length || undefined,
    periodo: `${fmtDate(dates[0])} a ${fmtDate(dates[dates.length - 1])}`, participantes: people.length, anexos: nAtt,
    imagens_remotas_bloqueadas: secs.reduce((n, s) => n + (s.meta.imagens_remotas_bloqueadas || 0), 0) || undefined } };
}

// Várias conversas num PDF só (anexo do resumo enviado ao usuário). Os únicos links são os do índice (para dentro do
// próprio PDF): os dos e-mails saem. Sem o CSS dos e-mails (o de um
// não pode esconder o outro). A primeira mensagem de cada conversa vem inteira; nas seguintes sai o histórico citado,
// menos quando quase nada sobraria (encaminhamentos).
const noLinks = (h) => h.replace(/(<(?:a|area)\b[^>]*?)\s(?:xlink:)?href\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]+)/gi, '$1')
  .replace(/(<(?:a|area)\b[^>]*?)\s(?:xlink:)?href\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]+)/gi, '$1');

export async function conversationsToPdf(convs, { output, title = 'Conversas' } = {}) {
  const rows = [], blocks = [];
  const anchor = anchorPrefix();
  let messages = 0;
  for (const bufs of convs) {
    const parsed = [];
    for (const b of bufs) { const p = await PostalMime.parse(b); parsed.push({ b, date: p.date ? new Date(p.date).getTime() : 0 }); }
    parsed.sort((a, b) => a.date - b.date);
    const secs = [];
    for (const [i, x] of parsed.entries()) {
      const at = { index: i + 1, total: parsed.length };
      let s = await messageSection(x.b, { ...at, stripQuoted: i > 0 });
      if (s.meta.historico_removido && s.meta.corpo_chars < 80) s = await messageSection(x.b, at);
      secs.push(s);
    }
    if (!secs.length) continue;
    const n = rows.length + 1;
    const subject = normSubject(secs[0].meta.assunto) || secs[0].meta.assunto;
    const id = `${anchor}-${n}`;
    rows.push(`<tr><td>${goTo(id, n)}</td><td>${goTo(id, esc(subject))}</td><td>${secs.length}</td><td>${esc(fmtDate(secs.at(-1).meta.data))}</td></tr>`);
    blocks.push(`<div class="conv" id="${id}"><div class="n">${goTo(`${anchor}-indice`, '↑ voltar ao índice')}</div><h1>${n}. ${esc(subject)}</h1>${secs.map((s) => noLinks(s.html)).join('\n')}</div>`);
    messages += secs.length;
  }
  if (!rows.length) throw new Error('nenhuma mensagem nas conversas');
  const cover = `<div class="cover" id="${anchor}-indice"><h1>${esc(title)}</h1>
<table class="hdr idx"><tr><th>#</th><th>Assunto</th><th>Mensagens</th><th>Última</th></tr>${rows.join('')}</table></div>`;
  const css = '.cover table.hdr.idx th, .cover table.hdr.idx td { white-space: nowrap; padding-right: 14px; } .cover table.hdr.idx th:nth-child(2), .cover table.hdr.idx td:nth-child(2) { width: 100%; white-space: normal; } .conv { break-before: page; } .conv h1 { font-size: 13.5pt; margin: 0 0 4px; } .body p { margin: 0 0 5px; }';
  const r = await htmlToPdf(wrapDocument({ title, cover, sections: blocks, extraCss: css }), output);
  return { ...r, conversas: rows.length, mensagens: messages };
}
