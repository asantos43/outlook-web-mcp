// O que ocupa espaço numa caixa: percorre as pastas de e-mail, grava o índice JSONL e devolve os totais já agrupados
// (ano, tamanho, remetente, remetente + assunto), para decidir o que sai sem passar os e-mails pelo contexto. Só lê.
import { defaultExportPath, openJsonl } from './files.js';

const MB = 1024 * 1024;
const mb = (n) => Math.round((n / MB) * 10) / 10;
export const splitAddr = (s) => {
  const m = /^(.*?)\s*<([^>]+)>$/.exec(s || '');
  return m ? { from_name: m[1], from_address: m[2].toLowerCase() } : { from_name: s || null, from_address: s && s.includes('@') ? s.toLowerCase() : null };
};

const REPLY = /^\s*((re|res|enc|fw|fwd)\s*:\s*)+/i;
// assunto sem "RE:/ENC:" e com os números trocados por "#": junta os envios repetidos (datas, protocolos)
export const subjectPattern = (s) => (s || '').replace(REPLY, '').replace(/\d+/g, '#').replace(/\s+/g, ' ').trim().slice(0, 60);

const SIZES = [['10 MB ou mais', 10 * MB], ['5 a 10 MB', 5 * MB], ['1 a 5 MB', MB], ['menos de 1 MB', 0]];

export function usageStats({ top = 25 } = {}) {
  const t = { count: 0, bytes: 0, with_attachments: 0, replies: { count: 0, bytes: 0 }, duplicates: { count: 0, bytes: 0 } };
  const years = new Map(), sizes = new Map(), senders = new Map(), patterns = new Map(), seen = new Set();
  const bump = (map, key, row, extra) => {
    let x = map.get(key);
    if (!x) map.set(key, x = { ...extra, count: 0, bytes: 0, first: row.received, last: row.received });
    x.count++; x.bytes += row.size || 0;
    if (row.received < x.first) x.first = row.received;
    if (row.received > x.last) x.last = row.received;
  };
  const add = (row) => {
    const size = row.size || 0, sender = row.from_address || row.from_name || '?', subject = subjectPattern(row.subject);
    t.count++; t.bytes += size;
    if (row.has_attachments) t.with_attachments++;
    if (REPLY.test(row.subject || '')) { t.replies.count++; t.replies.bytes += size; }
    if (row.message_id) {
      if (seen.has(row.message_id)) { t.duplicates.count++; t.duplicates.bytes += size; } else seen.add(row.message_id);
    }
    bump(years, (row.received || '').slice(0, 4) || '?', row);
    bump(sizes, SIZES.find(([, min]) => size >= min)[0], row);
    bump(senders, sender, row, { sender });
    bump(patterns, `${sender}\n${subject}`, row, { sender, subject });
  };
  const rank = (map, n, label) => [...map].sort((a, b) => b[1].bytes - a[1].bytes).slice(0, n)
    .map(([key, { bytes, first, last, ...x }]) => ({ ...(label ? { [label]: key } : {}), ...x, mb: mb(bytes), first: first?.slice(0, 10), last: last?.slice(0, 10) }));
  const result = () => ({
    count: t.count, mb: mb(t.bytes), with_attachments: t.with_attachments,
    replies: { count: t.replies.count, mb: mb(t.replies.bytes) }, duplicates: { count: t.duplicates.count, mb: mb(t.duplicates.bytes) },
    by_year: rank(years, 15, 'year').sort((a, b) => a.year.localeCompare(b.year)),
    by_size: rank(sizes, 4, 'size'),
    top_senders: rank(senders, top),
    top_patterns: rank(patterns, top),
  });
  return { add, result };
}

// percorre as pastas pedidas página a página; onRow recebe cada e-mail. Devolve { path, count, by_folder, capped }
export async function walkIndex(bridge, a, { report = () => {}, onRow = () => {} } = {}) {
  const filters = { since: a.since, until: a.until, sender: a.sender, subject: a.subject, body: a.body, has_attachments: a.has_attachments, is_read: a.is_read };
  const folders = await bridge.request('resolve_folders', { mailbox: a.mailbox, folder: a.folder });
  const label = (a.mailbox || 'minha-caixa').split('@')[0] + (a.since ? `_${a.since}` : '') + (a.until ? `_${a.until}` : '');
  const out = openJsonl(a.path || defaultExportPath(label));
  const max = a.max_items || 100000;
  const byFolder = {};
  let count = 0, capped = false;
  try {
    for (const f of folders) {
      byFolder[f.label] = 0;
      for (let off = 0; ;) {
        const page = await bridge.request('find_page', { mailbox: a.mailbox, ref: f.ref, label: f.label, filters, offset: off, max: 500 }, 180000);
        let rows = page.items;
        if (a.body_chars) {
          const bodies = new Map();
          for (let i = 0; i < rows.length; i += 50) {
            const r = await bridge.request('get_bodies', { mailbox: a.mailbox, ids: rows.slice(i, i + 50).map((x) => x.id), max_chars: a.body_chars }, 180000);
            r.forEach((b) => bodies.set(b.id, b.body ?? null));
          }
          rows = rows.map((x) => ({ ...x, body: bodies.get(x.id) ?? null }));
        }
        for (const it of rows) {
          if (count >= max) { capped = true; break; }
          const { from, ...rest } = it;
          const row = { mailbox: a.mailbox || null, ...splitAddr(from), ...rest };
          await out.write(row);
          count++; byFolder[f.label]++;
          onRow(row);
        }
        off += page.items.length;
        report(count, undefined, `${f.label}: ${byFolder[f.label]}`);
        if (capped || !page.items.length || page.last) break;
      }
      if (capped) break;
    }
  } catch (e) {
    await out.close().catch(() => {});
    throw new Error(`${e.message} (parcial em ${out.path})`);
  }
  await out.close();
  return { path: out.path, count, capped: capped || undefined, by_folder: Object.fromEntries(Object.entries(byFolder).filter(([, n]) => n)) };
}

export async function mailboxUsage(bridge, a, report) {
  const stats = usageStats({ top: a.top });
  const w = await walkIndex(bridge, { ...a, folder: a.folder || 'all', max_items: a.max_items || 500000, body_chars: 0 }, { report, onRow: stats.add });
  // lixeira e lixo eletrônico ficam fora de "all": só o total de itens, que também ocupa a caixa
  const { folders = [] } = await bridge.request('list_folders', { mailbox: a.mailbox }).catch(() => ({}));
  const system = folders.filter((f) => ['deleteditems', 'junkemail'].includes(f.well_known)).map((f) => ({ folder: f.path, count: f.total }));
  return { mailbox: a.mailbox || 'minha caixa', ...stats.result(), by_folder: w.by_folder, not_measured: system, capped: w.capped, index_path: w.path };
}
