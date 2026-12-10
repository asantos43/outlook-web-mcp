// Onde está o quê no HTML de um e-mail: o texto escrito, o bloco de assinatura e o histórico citado.
// Reconhece as marcas do Outlook novo/web, do Outlook clássico e as que este MCP escreve.

const QUOTE = [
  /<div[^>]*\bid=["']?(?:x_)?(?:divRplyFwdMsg|mail-editor-reference-message-container)\b/i,
  /<hr[^>]*border-top:\s*solid #E1E1E1/i,
  /<div[^>]*style=["'][^"']*border-top:\s*solid #(?:E1E1E1|B5C4DF)/i,
];
const SIGNATURE = /<div[^>]*\bid=["']?(?:signature|ms-outlook-mobile-signature)\b[^>]*>/i;
const CLASSIC = /<p\b[^>]*>(?:(?!<\/p>)[\s\S])*?<a\s+name=["']?_MailAutoSig/i;   // Outlook clássico (Word)
const END_OF_TEXT = [SIGNATURE, CLASSIC, /<div[^>]*\bid=["']?appendonsend\b/i, ...QUOTE];

const first = (html, res) => Math.min(html.length, ...res.map((re) => re.exec(html)?.index ?? html.length));

// { head: até a abertura do <body>; own: o texto escrito; tail: assinatura, histórico citado e fechamento }
export function splitDraft(html) {
  const h = String(html || '');
  const open = /<body\b[^>]*>/i.exec(h);
  const start = open ? open.index + open[0].length : 0;
  const rest = h.slice(start);
  const close = rest.search(/<\/body\s*>/i);
  const end = Math.min(first(rest, END_OF_TEXT), close < 0 ? rest.length : close);
  return { head: h.slice(0, start), own: rest.slice(0, end), tail: rest.slice(end) };
}

// <div> inteiro a partir de "from", contando os divs de dentro
function wholeDiv(h, from) {
  const re = /<(\/?)div\b[^>]*>/gi;
  re.lastIndex = from;
  for (let depth = 0, m; (m = re.exec(h));) {
    depth += m[1] ? -1 : 1;
    if (!depth) return h.slice(from, re.lastIndex);
  }
  return null;
}

// Bloco de assinatura do texto escrito (nunca o de uma mensagem citada), ou null.
export function extractSignature(html) {
  const h = String(html || '');
  const mine = h.slice(0, first(h, QUOTE));
  const div = SIGNATURE.exec(mine);
  if (div) {
    const block = wholeDiv(mine, div.index);
    return block && (/<img\b/i.test(block) || block.replace(/<[^>]+>|&nbsp;|\s/g, '')) ? block : null;
  }
  const classic = CLASSIC.exec(mine);
  if (!classic) return null;
  const anchorEnd = mine.indexOf('</a>', classic.index + classic[0].length);
  const pEnd = anchorEnd < 0 ? -1 : mine.indexOf('</p>', anchorEnd);
  return pEnd < 0 ? null : mine.slice(classic.index, pEnd + 4);
}

// A assinatura como entra num rascunho: um bloco só, que dá para achar e trocar depois.
export function signatureBlock(html) {
  const h = String(html || '').trim();
  return SIGNATURE.exec(h)?.index === 0 && wholeDiv(h, 0)?.length === h.length ? h : `<div id="Signature">${h}</div>`;
}

// Troca (block) ou retira (null) a assinatura do texto escrito; sem assinatura, inclui antes do histórico citado.
// Devolve { html, old }; null quando não dá para delimitar a assinatura que está lá (Outlook clássico).
export function swapSignature(html, block) {
  const h = String(html || '');
  const mine = h.slice(0, first(h, QUOTE));
  const div = SIGNATURE.exec(mine);
  if (div) {
    const old = wholeDiv(mine, div.index);
    return old ? { html: h.slice(0, div.index) + (block || '') + h.slice(div.index + old.length), old } : null;
  }
  if (CLASSIC.test(mine)) return null;
  if (!block) return { html: h, old: '' };
  const { head, own, tail } = splitDraft(h);
  return { html: `${head}${own}<br>${block}${tail}`, old: '' };
}

const NAMED = { nbsp: ' ', amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", ordm: 'º', ordf: 'ª', ndash: '–', mdash: '—',
  aacute: 'á', agrave: 'à', acirc: 'â', atilde: 'ã', eacute: 'é', ecirc: 'ê', iacute: 'í', oacute: 'ó', ocirc: 'ô', otilde: 'õ', uacute: 'ú', ccedil: 'ç',
  Aacute: 'Á', Acirc: 'Â', Atilde: 'Ã', Eacute: 'É', Iacute: 'Í', Oacute: 'Ó', Otilde: 'Õ', Uacute: 'Ú', Ccedil: 'Ç' };
const entity = (e) => (e[0] === '#' ? String.fromCodePoint(Number(e[1] === 'x' || e[1] === 'X' ? `0${e.slice(1)}` : e.slice(1)) || 32) : NAMED[e]);
const BREAK = /^<\/?(?:br|p|div|tr|td|table|li|ul|ol|h[1-6])\b/i;
const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

// O texto como se lê, cada caractere apontando para o seu lugar no HTML. Fim de linha = "\n" (com a tag que quebrou).
function visible(h) {
  const chars = [], tags = [];
  const re = /<!--[\s\S]*?-->|<(style|script)\b[\s\S]*?<\/\1\s*>|<[^>]*>|[^<]+|</gi;
  for (let m, n = 0; (m = re.exec(h)); n++) {
    const s = m.index, t = m[0];
    if (t.length > 1 && t[0] === '<') {
      tags.push({ s, e: s + t.length, t });
      if (BREAK.test(t)) chars.push({ ch: '\n', s, e: s + t.length, tag: t });
      continue;
    }
    const part = /&(#x?[0-9a-f]+|[a-z]+);|[ \t\r\n\f]+|[\s\S]/gi;
    for (let c; (c = part.exec(t));) {
      let ch = c[1] ? entity(c[1]) ?? c[0] : /^[ \t\r\n\f]/.test(c[0]) ? ' ' : c[0];
      if (ch === '\u00a0') ch = ' ';
      for (const one of ch) chars.push({ ch: one, s: s + c.index, e: s + c.index + c[0].length, node: n });
    }
  }
  return { chars, tags, text: chars.map((c) => c.ch).join('') };
}

// As linhas do texto como se lê, para comparar duas assinaturas sem se importar com a marcação.
export const textLines = (html) => visible(String(html || '')).text.split('\n').map((l) => l.replace(/\s+/g, ' ').trim()).filter(Boolean);

// Troca um trecho do texto sem mexer na formatação (o novo fica com o estilo do começo do antigo).
// new "" apaga; a linha que ficar vazia sai junto. stale: links que ainda apontam para o trecho antigo.
export function replaceInHtml(html, from, to) {
  const old = String(from || '').replace(/\u00a0/g, ' ');
  if (!old.trim() || /[\r\n]/.test(old) || /[\r\n]/.test(to)) throw new Error('troque um trecho de uma linha por vez');
  let h = String(html || '');
  const v = visible(h);
  const re = new RegExp(old.replace(/[.*+?^${}()|[\]\\]/g, '\\$&').replace(/[ \t]+/g, '[ \\t]+'), 'g');
  const found = [...v.text.matchAll(re)].map((m) => [m.index, m.index + m[0].length]);
  const edits = [];
  const taken = new Set(found.flatMap(([a, b]) => Array.from({ length: b - a }, (_, i) => a + i)));
  const dropped = new Set();   // início das linhas apagadas inteiras
  for (const [a, b] of found) {
    if (to === '') {
      let i = a, j = b;
      while (i > 0 && v.chars[i - 1].ch !== '\n') i--;
      while (j < v.chars.length && v.chars[j].ch !== '\n') j++;
      const line = v.chars.slice(i, j);
      const prev = v.chars[i - 1], next = v.chars[j];
      const empty = line.every((c, k) => taken.has(i + k) || c.ch === ' ')
        && !/<img\b/i.test(h.slice(prev ? prev.e : 0, next ? next.s : h.length));
      if (empty) {
        if (dropped.has(i)) continue;
        const open = /^<(p|div|li|tr)\b/i.exec(prev?.tag || '')?.[1];
        const pair = open && next && new RegExp(`^</${open}\\b`, 'i').test(next.tag);
        const br = [next, prev].find((c) => /^<br\b/i.test(c?.tag || ''));
        if (pair) { dropped.add(i); edits.push({ s: prev.s, e: next.e, with: '' }); continue; }
        if (br) { dropped.add(i); edits.push({ s: br.s, e: br.e, with: '' }, ...line.map((c) => ({ s: c.s, e: c.e, with: '' }))); continue; }
      }
    }
    for (let i = a; i < b;) {   // um corte por nó de texto
      let j = i;
      while (j + 1 < b && v.chars[j + 1].node === v.chars[i].node) j++;
      edits.push({ s: v.chars[i].s, e: v.chars[j].e, with: i === a ? esc(to) : '' });
      i = j + 1;
    }
  }
  const stale = [];
  for (const tag of v.tags) {
    const m = /\bhref\s*=\s*(["'])([\s\S]*?)\1/i.exec(tag.t);
    if (!m) continue;
    const s = tag.s + m.index + m[0].indexOf(m[1]) + 1, href = m[2];
    if (to !== '' && !/\s/.test(old) && href.includes(esc(old))) { edits.push({ s, e: s + href.length, with: href.split(esc(old)).join(esc(to)) }); continue; }
    const digits = old.replace(/\D/g, '');
    if (href.includes(esc(old)) || (digits.length >= 8 && href.replace(/\D/g, '').includes(digits))) stale.push(href);
  }
  const done = new Set();
  for (const x of edits.sort((p, q) => q.s - p.s || q.e - p.e)) {
    if (done.has(x.s)) continue;
    done.add(x.s);
    h = h.slice(0, x.s) + x.with + h.slice(x.e);
  }
  return { html: h, count: found.length, stale };
}
