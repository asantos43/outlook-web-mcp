// Corpus local: cópia em disco dos e-mails já lidos (metadados, corpo em texto e o MIME .eml compactado), por caixa.
// - CachingBridge: toda leitura feita pelas ferramentas (find_page, get_bodies, get_mime) passa a ser gravada aqui;
//   com offline=true as mesmas ferramentas rodam só com o que está em disco (sem navegador, sem baixar de novo).
// - syncCorpus: baixa um período/pasta inteiro em lote (paralelo, retomável) para análises de milhares de e-mails.
// - corpusQuery: filtros, busca em texto, agrupamentos e contagens locais, devolvendo só o resumo.
// Fica em ~/.outlook-web-mcp/corpus (dados do usuário: não sai da máquina, não vai para o git).
import { createHash } from 'node:crypto';
import { appendFileSync, existsSync, mkdirSync, readFileSync, readdirSync, rmSync, statSync, writeFileSync, renameSync } from 'node:fs';
import { gunzipSync, gzipSync } from 'node:zlib';
import { join } from 'node:path';
import { accountDir } from './accounts.js';
import { safeName } from './files.js';

const ROOT = () => join(accountDir(), 'corpus');   // uma pasta por conta (accounts.js); sem contas, a de sempre
const mbKey = (mb) => safeName(String(mb || 'me').toLowerCase(), 80);
const hash = (id) => createHash('sha1').update(String(id)).digest('hex').slice(0, 24);
const BODY_MAX = 50000;

// ---------------------------------------------------------------- armazenamento
const boxes = new Map();   // pasta da caixa (inclui a conta) -> { dir, rows: Map(id -> row), lines }

function box(mb) {
  const k = mbKey(mb);
  const dir = join(ROOT(), k);
  let b = boxes.get(dir);
  if (b) return b;
  b = { dir, mailbox: mb || null, rows: new Map(), lines: 0 };
  const f = join(dir, 'index.jsonl');
  if (existsSync(f)) {
    for (const line of readFileSync(f, 'utf8').split('\n')) {
      if (!line) continue;
      try { const r = JSON.parse(line); b.rows.set(r.id, { ...b.rows.get(r.id), ...r }); b.lines++; } catch { /* linha parcial */ }
    }
    if (b.lines > b.rows.size * 1.5 + 100) compactIndex(b);
  }
  boxes.set(dir, b);
  return b;
}
function compactIndex(b) {
  mkdirSync(b.dir, { recursive: true });
  const f = join(b.dir, 'index.jsonl');
  writeFileSync(`${f}.tmp`, [...b.rows.values()].map((r) => JSON.stringify(r)).join('\n') + '\n');
  renameSync(`${f}.tmp`, f);
  b.lines = b.rows.size;
}
const META_FIELDS = ['id', 'folder', 'received', 'from', 'to', 'cc', 'subject', 'preview', 'has_attachments', 'is_read', 'importance',
  'categories', 'flag', 'conversation_id', 'message_id', 'size'];
export function upsertRows(mb, items) {
  const b = box(mb);
  mkdirSync(b.dir, { recursive: true });
  const out = [];
  const now = new Date().toISOString();
  for (const it of items) {
    if (!it?.id) continue;
    const row = Object.fromEntries(META_FIELDS.filter((k) => it[k] !== undefined).map((k) => [k, it[k]]));
    const prev = b.rows.get(it.id);
    if (prev && META_FIELDS.every((k) => JSON.stringify(prev[k]) === JSON.stringify(row[k]) || row[k] === undefined)) continue;
    const merged = { ...prev, ...row, synced: now };
    b.rows.set(it.id, merged);
    out.push(JSON.stringify(merged));
  }
  if (out.length) { appendFileSync(join(b.dir, 'index.jsonl'), out.join('\n') + '\n'); b.lines += out.length; }
  return out.length;
}
const itemPath = (mb, id, ext) => { const h = hash(id); return join(box(mb).dir, 'items', h.slice(0, 2), `${h}.${ext}`); };
const ensureDir = (f) => mkdirSync(join(f, '..'), { recursive: true });

// ids do Exchange são únicos: se o e-mail não está na caixa indicada (ex. apelido sem a caixa do grupo), procura nas outras
const findItem = (mb, id, ext) => {
  const f = itemPath(mb, id, ext);
  if (existsSync(f)) return f;
  for (const k of mailboxesInCorpus()) { const g = itemPath(boxByKey(k), id, ext); if (existsSync(g)) return g; }
  return null;
};
export function getBody(mb, id) { const f = findItem(mb, id, 'txt'); return f ? readFileSync(f, 'utf8') : null; }
export function putBody(mb, id, text) { const f = itemPath(mb, id, 'txt'); ensureDir(f); writeFileSync(f, String(text ?? '')); }
export function getEml(mb, id) { const f = findItem(mb, id, 'eml.gz'); return f ? gunzipSync(readFileSync(f)) : null; }
export function putEml(mb, id, buf) { const f = itemPath(mb, id, 'eml.gz'); ensureDir(f); writeFileSync(f, gzipSync(buf)); }
export const hasBody = (mb, id) => existsSync(itemPath(mb, id, 'txt'));
export const hasEml = (mb, id) => existsSync(itemPath(mb, id, 'eml.gz'));
export const rowsOf = (mb) => [...box(mb).rows.values()];
export const rowOf = (mb, id) => box(mb).rows.get(id) || mailboxesInCorpus().map((k) => box(boxByKey(k)).rows.get(id)).find(Boolean);

const metaFile = () => join(ROOT(), 'meta.json');
export function readMeta() { try { return JSON.parse(readFileSync(metaFile(), 'utf8')); } catch { return {}; } }
function writeMeta(patch) { mkdirSync(ROOT(), { recursive: true }); writeFileSync(metaFile(), JSON.stringify({ ...readMeta(), ...patch }, null, 1)); }

export function mailboxesInCorpus() {
  if (!existsSync(ROOT())) return [];
  return readdirSync(ROOT()).filter((d) => existsSync(join(ROOT(), d, 'index.jsonl')));
}
const boxByKey = (k) => (k === 'me' ? null : k);   // pastas guardam o endereço do grupo como nome

// ---------------------------------------------------------------- filtros locais (mesma semântica do outlook_search)
const day0 = (s) => (/^\d{4}-\d{2}-\d{2}$/.test(s) ? new Date(`${s}T00:00:00`) : new Date(s));
const dayEnd = (s) => (/^\d{4}-\d{2}-\d{2}$/.test(s) ? new Date(new Date(`${s}T00:00:00`).getTime() + 864e5) : new Date(s));
export function matchFilters(mb, r, f = {}) {
  const t = Date.parse(r.received || '');
  if (f.since && !(t >= day0(f.since).getTime())) return false;
  if (f.until && !(t < dayEnd(f.until).getTime())) return false;
  if (f.has_attachments != null && !!r.has_attachments !== !!f.has_attachments) return false;
  if (f.is_read != null && !!r.is_read !== !!f.is_read) return false;
  const low = (s) => String(s || '').toLowerCase();
  if (f.sender && !low(r.from).includes(low(f.sender))) return false;
  if (f.subject && !low(r.subject).includes(low(f.subject))) return false;
  if (f.body && !low(`${r.preview}\n${getBody(mb, r.id) || ''}`).includes(low(f.body))) return false;
  return true;
}

// ---------------------------------------------------------------- ponte com cache / offline
export class CachingBridge {
  constructor(inner, { offline = false } = {}) { this.inner = inner; this.offline = offline; this.stats = { hits: 0, fetched: 0 }; }

  async request(method, p = {}, timeout) {
    const mb = p.mailbox || null;
    switch (method) {
      case 'status': {
        if (this.offline) return { account: readMeta().account || null, offline: true };
        const s = await this.inner.request(method, p, timeout);
        if (s?.account && s.account !== readMeta().account) writeMeta({ account: s.account });
        return s;
      }
      case 'resolve_folders': {
        if (!this.offline) {
          const r = await this.inner.request(method, p, timeout);
          const k = `folders:${mbKey(mb)}`, known = new Set(readMeta()[k] || []);
          if (r.some((f) => !known.has(f.label))) writeMeta({ [k]: [...new Set([...known, ...r.map((f) => f.label)])] });
          return r;
        }
        const labels = [...new Set(rowsOf(mb).map((r) => r.folder).filter(Boolean))];
        const want = String(p.folder || 'inbox').toLowerCase();
        const hit = want === 'all' ? labels.filter((l) => !/^(deleteditems|junkemail|drafts|outbox)$/i.test(l))
          : labels.filter((l) => l.toLowerCase() === want || l.toLowerCase().split('/').pop() === want);
        if (!hit.length) throw new Error(`offline: a pasta "${p.folder || 'inbox'}" não está no corpus desta caixa (pastas guardadas: ${labels.join(', ') || 'nenhuma'})`);
        return hit.map((label) => ({ ref: { offline: label }, label }));
      }
      case 'find_page': {
        if (!this.offline) {
          const r = await this.inner.request(method, p, timeout);
          upsertRows(mb, r.items.map((it) => ({ ...it, folder: it.folder || p.label })));
          return r;
        }
        const label = p.ref?.offline || p.label;
        const rows = rowsOf(mb).filter((r) => (!label || r.folder === label) && matchFilters(mb, r, p.filters))
          .sort((x, y) => String(y.received).localeCompare(String(x.received)));
        const off = p.offset || 0, max = p.max || 500;
        const items = rows.slice(off, off + max);
        this.stats.hits += items.length;
        return { items, total: rows.length, last: off + items.length >= rows.length };
      }
      case 'get_bodies': {
        const want = Math.min(p.max_chars || 2000, BODY_MAX);
        const out = new Map(), missing = [];
        for (const id of p.ids) {
          const b = getBody(mb, id);
          if (b != null) { out.set(id, { id, body: b.slice(0, want) }); this.stats.hits++; } else missing.push(id);
        }
        if (missing.length) {
          if (this.offline) for (const id of missing) out.set(id, { id, error: 'offline: corpo não está no corpus' });
          else {
            const r = await this.inner.request('get_bodies', { mailbox: p.mailbox, ids: missing, max_chars: BODY_MAX }, timeout);
            for (const x of r) { if (x.body != null) putBody(mb, x.id, x.body); out.set(x.id, x.body != null ? { id: x.id, body: x.body.slice(0, want) } : x); }
            this.stats.fetched += missing.length;
          }
        }
        return p.ids.map((id) => out.get(id));
      }
      case 'get_mime': {
        const e = getEml(mb, p.id);
        if (e) { this.stats.hits++; return { b64: e.toString('base64'), cached: true }; }
        if (this.offline) throw new Error('offline: este e-mail não tem o MIME no corpus (rode outlook_sync com content "mime" ou uma vez online)');
        const r = await this.inner.request(method, p, timeout);
        if (r?.b64) putEml(mb, p.id, Buffer.from(r.b64, 'base64'));
        this.stats.fetched++;
        return r;
      }
      case 'search': {
        if (!this.offline) {
          const r = await this.inner.request(method, p, timeout);
          if (Array.isArray(r?.items) && r.items.some((x) => x.received)) upsertRows(mb, r.items);
          return r;
        }
        const rows = rowsOf(mb).filter((r) => matchFilters(mb, r, p)).sort((x, y) => String(y.received).localeCompare(String(x.received)));
        const off = p.offset || 0, lim = p.limit || 50;
        return { total: rows.length, offset: off, items: rows.slice(off, off + lim), more: off + lim < rows.length, offline: true };
      }
      case 'get_message': {
        if (!this.offline) return this.inner.request(method, p, timeout);
        const r = rowOf(mb, p.id);
        if (!r) throw new Error('offline: e-mail não está no corpus');
        const body = getBody(mb, p.id) ?? r.preview ?? '';
        return { ...r, body: body.slice(0, p.max_chars || 20000), body_chars: body.length, attachments: [], offline: true };
      }
      default:
        if (this.offline) throw new Error(`offline: "${method}" precisa do Outlook Web aberto`);
        return this.inner.request(method, p, timeout);
    }
  }
}

// ---------------------------------------------------------------- sincronização em lote
async function pool(items, n, fn) {
  let i = 0;
  const workers = Array.from({ length: Math.min(n, items.length) }, async () => { while (i < items.length) { const k = i++; await fn(items[k], k); } });
  await Promise.all(workers);
}

export async function syncCorpus(bridge, a, report = () => {}) {
  const t0 = Date.now();
  const cb = bridge instanceof CachingBridge ? bridge : new CachingBridge(bridge);
  const content = a.content || 'body';
  const conc = Math.min(Math.max(a.concurrency || 4, 1), 8);
  const max = a.max_items || 20000;
  const filters = { since: a.since, until: a.until, sender: a.sender, subject: a.subject, has_attachments: a.has_attachments, is_read: a.is_read };
  const out = { caixas: [] };
  for (const mb of a.mailboxes?.length ? a.mailboxes : [a.mailbox || null]) {
    const folders = await cb.request('resolve_folders', { mailbox: mb, folder: a.folder || 'inbox' });
    const ids = [];
    let novos = 0;
    for (const f of folders) {
      for (let off = 0; ids.length < max;) {
        const before = box(mb).rows.size;
        const page = await cb.request('find_page', { mailbox: mb, ref: f.ref, label: f.label, filters, offset: off, max: 500 }, 180000);
        novos += box(mb).rows.size - before;
        for (const it of page.items) if (ids.length < max) ids.push(it.id);
        off += page.items.length;
        report(ids.length, undefined, `${mb || 'minha caixa'} · ${f.label}: ${ids.length} e-mails listados`);
        if (!page.items.length || page.last) break;
      }
    }
    const res = { caixa: mb || 'minha caixa', pastas: folders.length, emails: ids.length, novos_no_indice: novos, corpos_baixados: 0, mime_baixados: 0, erros: [] };
    if (content === 'body' || content === 'mime') {
      const need = ids.filter((id) => !hasBody(mb, id));
      const batches = [];
      for (let i = 0; i < need.length; i += 50) batches.push(need.slice(i, i + 50));
      let done = 0;
      await pool(batches, conc, async (ch) => {
        try { const r = await cb.request('get_bodies', { mailbox: mb, ids: ch, max_chars: BODY_MAX }, 180000); res.corpos_baixados += r.filter((x) => x?.body != null).length; }
        catch (e) { if (res.erros.length < 5) res.erros.push(e.message); }
        done += ch.length; report(done, need.length, `${mb || 'minha caixa'}: corpos ${done}/${need.length}`);
      });
    }
    if (content === 'mime') {
      const need = ids.filter((id) => !hasEml(mb, id));
      let done = 0;
      await pool(need, conc, async (id) => {
        try { await cb.request('get_mime', { mailbox: mb, id }, 180000); res.mime_baixados++; }
        catch (e) { if (res.erros.length < 5) res.erros.push(e.message); }
        if (++done % 10 === 0 || done === need.length) report(done, need.length, `${mb || 'minha caixa'}: MIME ${done}/${need.length}`);
      });
    }
    if (!res.erros.length) delete res.erros;
    res.no_corpus = coverage(mb);
    out.caixas.push(res);
  }
  out.segundos = Math.round((Date.now() - t0) / 100) / 10;
  out.next = 'Analise localmente com outlook_corpus (agrupamentos, busca em texto) e rode análises com offline=true (sem navegador).';
  return out;
}

function coverage(mb) {
  const rows = rowsOf(mb);
  let body = 0, eml = 0;
  for (const r of rows) { if (hasBody(mb, r.id)) body++; if (hasEml(mb, r.id)) eml++; }
  const dates = rows.map((r) => r.received).filter(Boolean).sort();
  return { emails: rows.length, com_corpo: body, com_mime: eml, de: dates[0]?.slice(0, 10), ate: dates.at(-1)?.slice(0, 10) };
}

// ---------------------------------------------------------------- consultas locais
const addrOf = (from) => (String(from || '').match(/<([^>]+)>/)?.[1] || String(from || '')).trim().toLowerCase();
const normSubj = (s) => String(s || '').replace(/^((re|res|enc|fw|fwd|tr|aw|wg)\s*:\s*)+/i, '').replace(/\s+/g, ' ').trim().toLowerCase();
const isoWeek = (d) => { const t = new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate())); const day = t.getUTCDay() || 7; t.setUTCDate(t.getUTCDate() + 4 - day); const y = t.getUTCFullYear(); return `${y}-S${String(Math.ceil(((t - Date.UTC(y, 0, 1)) / 864e5 + 1) / 7)).padStart(2, '0')}`; };
const GROUPS = {
  from: (r) => addrOf(r.from) || '?',
  domain: (r) => addrOf(r.from).split('@')[1] || '?',
  year: (r) => String(r.received || '').slice(0, 4),
  month: (r) => String(r.received || '').slice(0, 7),
  week: (r) => (r.received ? isoWeek(new Date(r.received)) : '?'),
  day: (r) => String(r.received || '').slice(0, 10),
  weekday: (r) => (r.received ? ['dom', 'seg', 'ter', 'qua', 'qui', 'sex', 'sáb'][new Date(r.received).getDay()] : '?'),
  hour: (r) => (r.received ? String(new Date(r.received).getHours()).padStart(2, '0') : '?'),
  folder: (r) => r.folder || '?',
  mailbox: (r) => r._mb || 'minha caixa',
  category: (r) => (r.categories?.length ? r.categories : ['(sem categoria)']),
  subject: (r) => normSubj(r.subject).slice(0, 80) || '(sem assunto)',
  conversation: (r) => r.conversation_id || r.id,
  has_attachments: (r) => (r.has_attachments ? 'com anexo' : 'sem anexo'),
  is_read: (r) => (r.is_read ? 'lido' : 'não lido'),
  to: (r) => String(r.to || '').split(/;\s*/).filter(Boolean).slice(0, 20),
};

export function corpusQuery(a = {}, { toHandle = (x) => x } = {}) {
  const keys = a.mailbox === 'all' ? mailboxesInCorpus() : [mbKey(a.mailbox)];
  let rows = [];
  for (const k of keys) { const mb = boxByKey(k); for (const r of rowsOf(mb)) rows.push({ ...r, _mb: mb }); }
  if (!rows.length) return { emails: 0, note: 'corpus vazio para esta caixa: rode outlook_sync (ou qualquer análise online) antes.', caixas_no_corpus: mailboxesInCorpus() };
  const f = { since: a.since, until: a.until, has_attachments: a.has_attachments, is_read: a.is_read, sender: a.sender, subject: a.subject };
  const re = (s) => (s ? new RegExp(s, 'i') : null);
  const reFrom = re(a.from_regex), reSubj = re(a.subject_regex), reText = re(a.text);
  const folderLow = a.folder && a.folder !== 'all' ? a.folder.toLowerCase() : null;
  rows = rows.filter((r) => {
    if (folderLow && !(String(r.folder).toLowerCase() === folderLow || String(r.folder).toLowerCase().split('/').pop() === folderLow)) return false;
    if (a.domain && !(addrOf(r.from).split('@')[1] || '').endsWith(a.domain.toLowerCase())) return false;
    if (a.category && !(r.categories || []).some((c) => c.toLowerCase() === a.category.toLowerCase())) return false;
    if (reFrom && !reFrom.test(r.from || '')) return false;
    if (reSubj && !reSubj.test(r.subject || '')) return false;
    return matchFilters(r._mb, r, f);
  });
  // busca em texto (assunto + corpo guardado, ou prévia quando não há corpo)
  if (reText) {
    rows = rows.filter((r) => {
      const t = `${r.subject}\n${getBody(r._mb, r.id) ?? r.preview ?? ''}`;
      const m = reText.exec(t);
      if (!m) return false;
      const i = m.index;
      r._snip = t.slice(Math.max(0, i - 60), i + m[0].length + 60).replace(/\s+/g, ' ').trim();
      return true;
    });
  }
  if (a._raw) return rows;   // uso interno (verify.js): as linhas filtradas, com _mb e _snip
  const total = rows.length;
  const dates = rows.map((r) => r.received).filter(Boolean).sort();
  const head = { emails: total, de: dates[0]?.slice(0, 10), ate: dates.at(-1)?.slice(0, 10) };

  if (a.group_by) {
    const dims = [].concat(a.group_by);
    for (const d of dims) if (!GROUPS[d]) throw new Error(`group_by inválido: ${d} (use ${Object.keys(GROUPS).join(', ')})`);
    const g = new Map();
    for (const r of rows) {
      const parts = dims.map((d) => [].concat(GROUPS[d](r)));
      const combos = parts.reduce((acc, p) => acc.flatMap((x) => p.map((y) => [...x, y])), [[]]);
      for (const c of combos) {
        const k = c.join(' · ');
        const e = g.get(k) || { chave: k, n: 0, nao_lidos: 0, com_anexo: 0, kb: 0, primeiro: r.received, ultimo: r.received };
        e.n++; if (!r.is_read) e.nao_lidos++; if (r.has_attachments) e.com_anexo++; e.kb += (r.size || 0) / 1024;
        if (r.received < e.primeiro) e.primeiro = r.received;
        if (r.received > e.ultimo) e.ultimo = r.received;
        g.set(k, e);
      }
    }
    const timeDim = dims.length === 1 && ['year', 'month', 'week', 'day', 'hour', 'weekday'].includes(dims[0]);
    let list = [...g.values()].map((e) => ({ ...e, kb: Math.round(e.kb), primeiro: String(e.primeiro || '').slice(0, 10), ultimo: String(e.ultimo || '').slice(0, 10) }));
    list.sort(timeDim && !a.sort ? (x, y) => x.chave.localeCompare(y.chave) : (x, y) => y.n - x.n);
    if (a.sort) { const desc = a.sort.startsWith('-'), k = a.sort.replace(/^[-+]/, ''); list.sort((x, y) => ((x[k] > y[k] ? 1 : x[k] < y[k] ? -1 : 0) * (desc ? -1 : 1))); }
    const lim = a.limit || 30, off = a.offset || 0;
    const page = list.slice(off, off + lim);
    return { ...head, grupos: list.length, agrupado_por: dims.join(' + '), offset: off, next_offset: off + lim < list.length ? off + lim : undefined,
      tabela: ['chave | n | não lidos | com anexo | KB | primeiro | último', ...page.map((e) => `${e.chave} | ${e.n} | ${e.nao_lidos} | ${e.com_anexo} | ${e.kb} | ${e.primeiro} | ${e.ultimo}`)].join('\n') };
  }

  rows.sort((x, y) => String(y.received).localeCompare(String(x.received)));
  if (a.sort) { const desc = a.sort.startsWith('-'), k = a.sort.replace(/^[-+]/, ''); rows.sort((x, y) => ((x[k] > y[k] ? 1 : x[k] < y[k] ? -1 : 0) * (desc ? -1 : 1))); }
  const lim = a.limit || 30, off = a.offset || 0;
  const page = rows.slice(off, off + lim);
  if (a.ids_only) return { ...head, offset: off, next_offset: off + lim < total ? off + lim : undefined, ids: page.map((r) => toHandle(r.id, r._mb)) };
  const line = (r) => [toHandle(r.id, r._mb), String(r.received || '').slice(0, 10), addrOf(r.from), String(r.subject || '').slice(0, 90),
    r.has_attachments ? '📎' : '', r._snip ? `«${r._snip}»` : ''].filter((x) => x !== '').join(' | ');
  return { ...head, offset: off, next_offset: off + lim < total ? off + lim : undefined,
    tabela: ['id | data | remetente | assunto | anexo | trecho', ...page.map(line)].join('\n') };
}

export function corpusStats() {
  const out = [];
  for (const k of mailboxesInCorpus()) {
    const mb = boxByKey(k);
    let bytes = 0;
    const walk = (d) => { for (const e of readdirSync(d, { withFileTypes: true })) { const p = join(d, e.name); if (e.isDirectory()) walk(p); else bytes += statSync(p).size; } };
    try { walk(box(mb).dir); } catch { /* */ }
    out.push({ caixa: mb || 'minha caixa', ...coverage(mb), mb: Math.round(bytes / 1048576 * 10) / 10 });
  }
  return { pasta: ROOT(), caixas: out };
}

export function corpusClear(mb) {
  const b = box(mb);
  rmSync(b.dir, { recursive: true, force: true });
  boxes.delete(b.dir);
  return { apagado: b.dir };
}

export function _resetCorpusForTests() { boxes.clear(); }
