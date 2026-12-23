// Arquivamento e restauração de e-mails em .eml (pasta + .zip), no mesmo formato do Outlook Email Archiver
// (manifest.jsonl, uma linha {type:'archived', file, folder, received, sent, message_id, is_read, categories, flag, sha256}),
// então um restaura o que o outro arquivou.
// Segurança:
// * arquivar só LÊ o e-mail. Tirar da caixa depois é um segundo passo, com token, e só dos que foram conferidos
//   dentro do .zip (tamanho + SHA-256). Vai para Itens Excluídos e fica no diário (outlook_undo devolve);
// * restaurar é sempre em duas etapas (prévia com token → execução). Duplicados (mesmo Message-ID já na pasta) são pulados.
//   O que foi criado fica no diário: outlook_undo leva os restaurados para Itens Excluídos.
import { createHash, randomBytes } from 'node:crypto';
import { appendFileSync, existsSync, mkdirSync, readdirSync, readFileSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { basename, dirname, extname, join, relative, sep } from 'node:path';
import PostalMime from 'postal-mime';
import { extractArchive, listArchive, plan } from './archive.js';
import { DIR } from './config.js';
import { accountDir } from './accounts.js';
import { safeName, stamp } from './files.js';
import { applyAction, journalAppend } from './ops.js';
import { zipDir } from './report.js';

const sha = (b) => createHash('sha256').update(b).digest('hex');
const isoOf = (d) => { const x = new Date(d); return d == null || isNaN(x) ? null : x.toISOString().replace(/\.\d{3}Z$/, 'Z'); };
const pending = new Map();   // token -> {...}
const newToken = (data, min = 30) => {
  for (const [t, v] of pending) if (v.expires < Date.now()) pending.delete(t);
  const t = `t_${randomBytes(6).toString('hex')}`;
  pending.set(t, { ...data, expires: Date.now() + min * 60000 });
  return t;
};
const audit = (file, obj) => { mkdirSync(dirname(file), { recursive: true }); appendFileSync(file, JSON.stringify(obj) + '\n'); };
const takeToken = (t, kind) => {
  const p = pending.get(t);
  if (!p || p.expires < Date.now() || p.kind !== kind) throw new Error('confirm_token inválido ou expirado: rode a etapa anterior de novo');
  pending.delete(t);
  return p;
};

// ---------- arquivar ----------

async function select(bridge, a, max) {
  if (a.ids?.length) {
    // por id: pasta, lido, categorias e sinalizador vêm do estado atual de cada e-mail
    const ids = [...new Set(a.ids)].slice(0, max);
    const [states, fl] = await Promise.all([bridge.request('get_state', { mailbox: a.mailbox, ids }, 300000),
      bridge.request('list_folders', { mailbox: a.mailbox }).catch(() => ({ folders: [] }))]);
    const path = new Map(fl.folders.map((f) => [f.id, f.well_known || f.path]));
    return states.map((s) => ({ id: s.id, subject: s.error ? undefined : s.subject, folder: path.get(s.folder_id), is_read: s.is_read,
      categories: s.categories, flag: s.flag?.status !== 'NotFlagged' ? s.flag?.status : undefined,
      importance: s.importance !== 'Normal' ? s.importance : undefined }));
  }
  const rows = [];
  for (let off = 0; rows.length <= max; off += 500) {
    const r = await bridge.request('search', { mailbox: a.mailbox, folder: a.folder, since: a.since, until: a.until, sender: a.sender,
      subject: a.subject, body: a.body, has_attachments: a.has_attachments, is_read: a.is_read, limit: 500, offset: off }, 180000);
    rows.push(...r.items);
    if (!r.more || !r.items.length) break;
  }
  return rows;
}

export async function archiveMail(bridge, a, report = () => {}) {
  if (a.confirm_token) return removeArchived(bridge, a, report);
  if (a.from_archive) return prepareFromArchive(bridge, a);
  if (a.permanent && !a.remove_after) throw new Error('permanent só vale com remove_after (ou from_archive)');
  if (a.copy === false && !a.remove_after) throw new Error('copy=false só vale com remove_after: sem copiar, só resta preparar a remoção');
  const max = Math.min(a.max_messages || 5000, 50000);
  const hasFilter = a.since || a.until || a.sender || a.subject || a.body || a.has_attachments != null || a.is_read != null;
  if (!a.ids?.length && !a.groups?.length && !hasFilter) throw new Error('informe ids ou ao menos um filtro (ex. until: "2025-12-31" para arquivar o que é mais antigo que isso)');
  let by_group;
  let rows;
  if (a.groups?.length) {
    if (a.ids?.length) throw new Error('use groups ou ids, não os dois');
    const union = new Map();
    by_group = [];
    for (const g of a.groups) {
      const f = Object.fromEntries(['sender', 'subject', 'since', 'until'].filter((k) => g[k]).map((k) => [k, g[k]]));
      if (!Object.keys(f).length) throw new Error('grupo sem filtro pegaria a caixa inteira: informe sender, subject, since ou until');
      const found = await select(bridge, { ...a, ...f }, max);
      let added = 0;
      for (const r of found) if (!union.has(r.id)) { union.set(r.id, r); added++; }
      by_group.push({ ...f, count: added });
      if (union.size > max) break;
    }
    rows = [...union.values()];
  } else rows = await select(bridge, a, max);
  if (!rows.length) return { archived: 0, note: 'nenhum e-mail com esses filtros' };
  if (rows.length > max) throw new Error(`o filtro pega mais de ${max} e-mails: divida por período ou aumente max_messages`);

  if (a.copy === false) return withoutCopy(a, rows, by_group);

  const label = safeName(a.name || `arquivo_${(a.mailbox || 'minha-caixa').split('@')[0]}${a.until ? `_ate_${a.until}` : ''}`, 60);
  const root = join(a.dir || join(accountDir(), 'archives'), `${label}_${stamp()}`);
  mkdirSync(root, { recursive: true });
  const lines = [], errors = [], dirCase = new Map();
  let bytes = 0;
  for (let i = 0; i < rows.length; i++) {
    report(i, rows.length, `${i}/${rows.length}`);
    const row = rows[i];
    try {
      const { b64 } = await bridge.request('get_mime', { mailbox: a.mailbox, id: row.id }, 180000);
      const buf = Buffer.from(b64, 'base64');
      let recv = row.received, subject = row.subject, mid = row.message_id, from = row.from;
      if (!recv || subject == null) {
        const p = await PostalMime.parse(buf, { attachmentEncoding: 'base64' });
        recv = recv || isoOf(p.date); subject = subject ?? p.subject; mid = mid || p.messageId; from = from || p.from?.address;
      }
      recv = recv || new Date().toISOString();
      const folder = row.folder || a.folder || 'inbox';
      // mesma grafia para a mesma pasta (o Windows não diferencia "inbox" de "Inbox" e juntaria as duas no disco)
      const folderPart = a.mailbox ? '' : folder.split('/').map((s) => safeName(s, 60)).reduce((acc, seg) => {
        const k = [...acc, seg].join('/').toLowerCase();
        if (!dirCase.has(k)) dirCase.set(k, seg);
        return [...acc, dirCase.get(k)];
      }, []).join('/') + '/';
      const tag = sha(`${mid || row.id}|${recv}`).slice(0, 8);
      const file = `${folderPart}${recv.slice(0, 7)}/${recv.slice(0, 10)}_${recv.slice(11, 19).replace(/:/g, '')}_${safeName(subject || 'sem assunto', 60)}_${tag}.eml`;
      mkdirSync(dirname(join(root, file)), { recursive: true });
      writeFileSync(join(root, file), buf);
      bytes += buf.length;
      lines.push({ type: 'archived', key: `${folder}|${mid || row.id}|${recv}`, mailbox: a.mailbox || 'minha caixa', folder, message_id: mid || null,
        received: recv, subject: subject || '', from: from || null, has_attachments: row.has_attachments, file, bytes: buf.length, sha256: sha(buf),
        archived_at: new Date().toISOString(), is_read: row.is_read, categories: row.categories || [],
        flag: row.flag ? { status: row.flag } : undefined, importance: row.importance, _id: row.id });
    } catch (e) { errors.push({ id: row.id, subject: row.subject, error: e.message }); }
  }
  writeFileSync(join(root, 'manifest.jsonl'), lines.map(({ _id, ...l }) => JSON.stringify(l)).join('\n') + '\n');
  writeFileSync(join(root, 'LEIA-ME.txt'), [
    `Arquivo de e-mails gerado pelo Outlook Web MCP em ${new Date().toLocaleString('pt-BR')}.`,
    `Caixa: ${a.mailbox || 'caixa do usuário'}. E-mails: ${lines.length}.`, '',
    'Cada e-mail está em .eml (abre no Outlook/Thunderbird). manifest.jsonl tem pasta original, datas, lido, categorias e SHA-256.',
    'Para devolver ao Outlook: outlook_restore_mail com o caminho deste .zip (ou o Outlook Email Archiver).', '',
  ].join('\r\n'));

  // zip + conferência: cada .eml dentro do zip com o tamanho certo
  let zip = null, verified = [];
  if (a.zip !== false) {
    const z = await zipDir(root, `${root}.zip`);
    if (z.error) zip = { error: z.error };
    else {
      const l = await listArchive(z.path);
      const inZip = new Map((l.entries || []).map((e) => [e.name.replace(/\\/g, '/').split('/').slice(1).join('/'), e.size]));
      verified = lines.filter((x) => inZip.get(x.file) === x.bytes && readFileSync(join(root, x.file)).length === x.bytes
        && sha(readFileSync(join(root, x.file))) === x.sha256);
      zip = { path: z.path, bytes: statSync(z.path).size, verified: verified.length };
    }
  } else verified = lines.filter((x) => existsSync(join(root, x.file)) && sha(readFileSync(join(root, x.file))) === x.sha256);
  if (zip?.path && a.keep_folder === false) rmSync(root, { recursive: true, force: true });

  const out = {
    archived: lines.length, bytes, folder: a.keep_folder === false ? undefined : root, zip,
    first: lines.map((x) => x.received).sort()[0], last: lines.map((x) => x.received).sort().slice(-1)[0],
    by_folder: lines.reduce((m, x) => ((m[x.folder] = (m[x.folder] || 0) + 1), m), {}),
    errors: errors.length ? errors.slice(0, 20) : undefined, error_count: errors.length || undefined,
    by_group,
  };
  // ids dos conferidos, ao lado do arquivo: permite remover depois (from_archive) sem baixar tudo de novo
  writeFileSync(`${root}.remover.json`, JSON.stringify({ mailbox: a.mailbox || null, items: verified.map((x) => ({ file: x.file, id: x._id })) }));
  if (a.remove_after && verified.length) {
    out.remove = {
      ...removal({ mailbox: a.mailbox || null, ids: verified.map((x) => x._id), zip: zip?.path || root, permanent: !!a.permanent },
        verified.map((x) => x.subject)),
      not_verified: lines.length - verified.length || undefined,
    };
  }
  return out;
}

// o que a próxima chamada (com o token) vai fazer; o modo (lixeira ou definitivo) fica preso ao token
function removal(data, subjects) {
  const n = data.ids.length;
  const confirm_token = newToken({ kind: 'archive_remove', ...data });
  const head = { confirm_token, sample: subjects?.slice(0, 10) };
  if (data.permanent) {
    return { ...head, would_delete_permanently: n,
      warning: data.zip ? 'Exclusão DEFINITIVA: não passa pelos Itens Excluídos e outlook_undo não devolve; só o arquivo (outlook_restore_mail) ou um administrador, por tempo limitado.'
        : 'Exclusão DEFINITIVA e SEM CÓPIA: outlook_undo não devolve e não há arquivo para restaurar; só um administrador, por tempo limitado.',
      next: `Mostre ao usuário a quantidade, os grupos e ${data.zip ? 'onde está o arquivo' : 'que NÃO há cópia'}. SÓ com o OK EXPLÍCITO dele para excluir em definitivo, chame outlook_archive_mail de novo com confirm_token.` };
  }
  return { ...head, would_move_to_deleted_items: n,
    next: `Mostre ao usuário${data.zip ? '' : ' (avise que NÃO há cópia)'}. SÓ com o OK dele, chame outlook_archive_mail de novo com confirm_token para tirar da caixa ${data.zip ? 'os e-mails conferidos no arquivo' : 'os e-mails selecionados'} (vão para Itens Excluídos; outlook_undo devolve).` };
}

// o usuário não quer .eml: nada é baixado, o token vale para exatamente os e-mails desta seleção
function withoutCopy(a, rows, by_group) {
  const when = rows.map((r) => r.received).filter(Boolean).sort();
  return { copied: false, selected: rows.length, bytes: rows.reduce((s, r) => s + (r.size || 0), 0) || undefined,
    first: when[0], last: when[when.length - 1], by_group,
    remove: removal({ mailbox: a.mailbox || null, ids: rows.map((r) => r.id), zip: null, permanent: !!a.permanent }, rows.map((r) => r.subject)) };
}

const chunks = (list, n) => Array.from({ length: Math.ceil(list.length / n) }, (_, i) => list.slice(i * n, (i + 1) * n));

// arquivo já feito: confere cada .eml contra o manifesto e o zip, vê o que ainda está na caixa e dá um token novo
async function prepareFromArchive(bridge, a) {
  const root = a.from_archive.replace(/[\\/]+$/, '').replace(/\.zip$/i, '');
  const side = `${root}.remover.json`;
  if (!existsSync(side) || !existsSync(join(root, 'manifest.jsonl'))) {
    throw new Error('não achei a pasta do arquivo com manifest.jsonl e o .remover.json ao lado: arquive de novo (com keep_folder)');
  }
  const { mailbox, items } = JSON.parse(readFileSync(side, 'utf8'));
  if (a.mailbox && a.mailbox !== mailbox) throw new Error(`o arquivo é da caixa ${mailbox || 'do usuário'}`);
  const lines = new Map(readFileSync(join(root, 'manifest.jsonl'), 'utf8').split('\n').filter((l) => l.trim()).map((l) => JSON.parse(l)).map((x) => [x.file, x]));
  const zip = existsSync(`${root}.zip`) ? `${root}.zip` : null;
  const inZip = zip && new Map(((await listArchive(zip)).entries || []).map((e) => [e.name.replace(/\\/g, '/').split('/').slice(1).join('/'), e.size]));
  const ok = items.filter(({ file }) => {
    const x = lines.get(file), f = join(root, file);
    return x && existsSync(f) && (!inZip || inZip.get(file) === x.bytes) && sha(readFileSync(f)) === x.sha256;
  });
  const present = [];
  for (const part of chunks(ok.map((x) => x.id), 500)) {
    const st = await bridge.request('get_state', { mailbox, ids: part }, 300000);
    present.push(...st.filter((s) => !s.error));
  }
  const out = { archive: zip || root, archived: items.length, verified: ok.length, still_in_mailbox: present.length };
  if (present.length) out.remove = removal({ mailbox, ids: present.map((s) => s.id), zip: zip || root, permanent: !!a.permanent }, present.map((s) => s.subject));
  return out;
}

async function removeArchived(bridge, a, report) {
  const p = takeToken(a.confirm_token, 'archive_remove');
  if (p.zip && !existsSync(p.zip)) throw new Error(`o arquivo ${p.zip} não existe mais: nada foi removido`);
  if (p.permanent) return deleteArchived(bridge, p, report);
  const r = await applyAction(bridge, p.mailbox, p.ids, { move_to: 'deleteditems' }, { tool: 'archive_mail', archive: p.zip || undefined });
  return { removed: r.moved, action_id: r.action_id, archive: p.zip || undefined, errors: r.errors,
    note: 'Os e-mails foram para Itens Excluídos. Para desfazer: outlook_undo com o action_id.' };
}

// exclusão definitiva em lotes; para no primeiro lote com erro e diz quanto já saiu
async function deleteArchived(bridge, p, report) {
  let done = 0;
  const errors = [];
  for (const part of chunks(p.ids, 500)) {
    report(done, p.ids.length, `${done}/${p.ids.length}`);
    let r;
    try { r = await bridge.request('soft_delete', { mailbox: p.mailbox, ids: part }, 600000); }
    catch (e) { errors.push({ error: e.message }); break; }
    const bad = r.filter((x) => x.error);
    done += r.length - bad.length;
    errors.push(...bad);
    if (bad.length) break;
  }
  audit(join(accountDir(), 'deleted.jsonl'), { at: new Date().toISOString(), mailbox: p.mailbox, permanent: true, count: done, archive: p.zip });
  return { deleted_permanently: done, of: p.ids.length, archive: p.zip || undefined, errors: errors.length ? errors.slice(0, 20) : undefined,
    note: errors.length ? `Parou no primeiro erro, sem tentar de novo. Para ver o que sobrou e continuar (com novo OK): ${p.zip ? 'from_archive + permanent' : 'a mesma seleção com copy=false + permanent'}.`
      : 'Excluídos em definitivo. O tamanho da caixa pode levar um tempo para atualizar no Outlook.' };
}

// ---------- restaurar ----------

function walkEml(dir, out = []) {
  for (const n of readdirSync(dir)) {
    const p = join(dir, n), st = statSync(p);
    if (st.isDirectory()) walkEml(p, out);
    else if (/\.eml$/i.test(n)) out.push(p);
    else if (n === 'manifest.jsonl') out.manifests = [...(out.manifests || []), p];
  }
  return out;
}

async function gather(source) {
  if (!existsSync(source)) throw new Error(`não encontrado: ${source}`);
  const st = statSync(source);
  if (st.isFile() && /\.eml$/i.test(source)) return { root: dirname(source), files: [source], manifests: [] };
  if (st.isDirectory()) {
    const f = walkEml(source);
    // restaurando só uma subpasta, o manifesto fica acima dela
    const above = [];
    for (let d = dirname(source), i = 0; i < 6 && d !== dirname(d); d = dirname(d), i++) if (existsSync(join(d, 'manifest.jsonl'))) above.push(join(d, 'manifest.jsonl'));
    return { root: source, files: f, manifests: [...above, ...(f.manifests || [])] };
  }
  // compactado: extrai numa pasta própria (mesmas proteções dos anexos)
  const list = await listArchive(source);
  if (list.error) throw new Error(list.error);
  if (list.encrypted) throw new Error('arquivo protegido por senha: extraia manualmente e passe a pasta');
  const pl = plan(list);
  if (pl.refuse) throw new Error(`não extraído: ${pl.refuse}`);
  const dest = join(accountDir(), 'restore', `${safeName(basename(source, extname(source)), 50)}_${sha(source + st.mtimeMs).slice(0, 8)}`);
  if (!existsSync(dest)) { const x = await extractArchive(source, dest, list, pl.skip); if (x.error) throw new Error(x.error); }
  const f = walkEml(dest);
  return { root: dest, files: f, manifests: f.manifests || [] };
}

function indexManifests(paths) {
  const byFile = new Map(), byMid = new Map();
  for (const p of paths) {
    const base = dirname(p);
    for (const line of readFileSync(p, 'utf8').split('\n')) {
      let e; try { e = JSON.parse(line); } catch { continue; }
      if (e?.type && e.type !== 'archived') continue;
      if (e.file) byFile.set(join(base, e.file).toLowerCase(), e);
      if (e.message_id) byMid.set(String(e.message_id).toLowerCase(), e);
    }
  }
  return { byFile, byMid };
}

const normMid = (m) => String(m || '').trim().toLowerCase().replace(/^<|>$/g, '');

export async function restoreMail(bridge, a, report = () => {}) {
  if (a.confirm_token) return executeRestore(bridge, a, report);
  const src = await gather(a.source);
  if (!src.files.length) return { found: 0, note: 'nenhum .eml encontrado' };
  const max = Math.min(a.max_messages || 5000, 20000);
  if (src.files.length > max) throw new Error(`${src.files.length} e-mails: acima do limite (${max}); aumente max_messages ou restaure por partes`);
  const { byFile, byMid } = indexManifests(src.manifests);

  const items = [];
  for (const f of src.files) {
    const buf = readFileSync(f);
    if (buf.length > 35 * 1024 * 1024) { items.push({ file: f, skip: 'maior que 35 MB' }); continue; }
    // só o cabeçalho para a prévia (rápido); o e-mail inteiro vai na execução
    const head = buf.subarray(0, Math.min(buf.length, 64 * 1024));
    const end = head.indexOf('\r\n\r\n') > 0 ? head.indexOf('\r\n\r\n') : head.indexOf('\n\n');
    const p = await PostalMime.parse(end > 0 ? head.subarray(0, end + 2) : buf, { attachmentEncoding: 'base64' });
    const m = byFile.get(f.toLowerCase()) || byMid.get(normMid(p.messageId)) || byMid.get(`<${normMid(p.messageId)}>`) || {};
    const received = isoOf(m.received) || isoOf(p.date);
    const folder = a.folder || (a.mailbox ? 'inbox' : (m.folder || 'inbox'));
    items.push({ file: f, subject: p.subject || m.subject || '', from: p.from?.address || m.from, received, sent: isoOf(m.sent) || isoOf(p.date),
      message_id: normMid(p.messageId || m.message_id), folder, is_read: m.is_read ?? a.mark_read ?? true,
      categories: a.keep_categories === false ? [] : (m.categories || []) });
  }

  // duplicados: Message-ID já presente na pasta de destino (janela de datas dos e-mails ± 3 dias)
  const byFolder = new Map();
  for (const it of items.filter((x) => !x.skip)) { if (!byFolder.has(it.folder)) byFolder.set(it.folder, []); byFolder.get(it.folder).push(it); }
  const folderInfo = [];
  for (const [folder, list] of byFolder) {
    let exists = true, have = new Set();
    try {
      const fs = await bridge.request('resolve_folders', { mailbox: a.mailbox, folder });
      const dates = list.map((x) => x.received).filter(Boolean).sort();
      const DAY = 86400000;
      const filters = dates.length ? { since: new Date(Date.parse(dates[0]) - 3 * DAY).toISOString(), until: new Date(Date.parse(dates[dates.length - 1]) + 3 * DAY).toISOString() } : {};
      for (let off = 0; off < 100000;) {
        const page = await bridge.request('find_page', { mailbox: a.mailbox, ref: fs[0].ref, label: fs[0].label, filters, offset: off, max: 1000 }, 180000);
        for (const x of page.items) if (x.message_id) have.add(normMid(x.message_id));
        off += page.items.length;
        if (!page.items.length || page.last) break;
      }
    } catch (e) {
      if (e.code !== 'NOTFOUND' && !/não encontrada/.test(e.message)) throw e;
      exists = false;
    }
    let dup = 0;
    for (const it of list) if (it.message_id && have.has(it.message_id)) { it.skip = 'já existe na pasta'; dup++; }
    folderInfo.push({ folder, emails: list.length, duplicates: dup || undefined, exists, will_create: !exists ? !!a.create_folder : undefined });
  }
  const missing = folderInfo.filter((f) => !f.exists && !a.create_folder);
  const todo = items.filter((x) => !x.skip && !missing.some((m) => m.folder === x.folder));
  const token = todo.length ? newToken({ kind: 'restore', mailbox: a.mailbox || null, create: !!a.create_folder, items: todo }) : undefined;
  return {
    dry_run: true, source: a.source, found: items.length, to_restore: todo.length, mailbox: a.mailbox || 'caixa do usuário',
    folders: folderInfo, skipped: items.filter((x) => x.skip).length || undefined,
    skipped_reasons: Object.entries(items.filter((x) => x.skip).reduce((m, x) => ((m[x.skip] = (m[x.skip] || 0) + 1), m), {})).map(([motivo, n]) => ({ motivo, n })),
    missing_folders: missing.length ? `${missing.map((m) => m.folder).join(', ')}: não existem (use create_folder=true, ou folder para escolher outra)` : undefined,
    sample: todo.slice(0, 10).map((x) => ({ received: x.received, from: x.from, subject: x.subject, folder: x.folder })),
    confirm_token: token, token_expires_in_min: token ? 30 : undefined,
    next: token ? 'Mostre ao usuário. SÓ com o OK dele, chame de novo com o mesmo source e confirm_token.' : undefined,
  };
}

async function executeRestore(bridge, a, report) {
  const p = takeToken(a.confirm_token, 'restore');
  const refs = new Map(), created = [], errors = [];
  for (let i = 0; i < p.items.length; i++) {
    const it = p.items[i];
    report(i, p.items.length, `${i}/${p.items.length}`);
    try {
      if (!refs.has(it.folder)) {
        let ref;
        try { ref = (await bridge.request('folder_id', { mailbox: p.mailbox, folder: it.folder })).ref; }
        catch (e) {
          if (!p.create || e.code !== 'NOTFOUND') throw e;
          ref = { __type: 'FolderId:#Exchange', Id: (await bridge.request('create_folder', { mailbox: p.mailbox, path: it.folder })).id };
        }
        refs.set(it.folder, ref);
      }
      const b64 = readFileSync(it.file).toString('base64');
      const r = await bridge.request('import_mime', { mailbox: p.mailbox, to_ref: refs.get(it.folder), b64, is_read: it.is_read,
        received: it.received, sent: it.sent, categories: it.categories }, 180000);
      created.push({ id: r.id, subject: it.subject, folder: it.folder });
    } catch (e) { errors.push({ subject: it.subject, file: relative(DIR, it.file).split(sep).join('/'), error: e.message }); }
  }
  const action_id = `a_${Date.now().toString(36)}_${randomBytes(3).toString('hex')}`;
  if (created.length) journalAppend({ action_id, at: new Date().toISOString(), mailbox: p.mailbox, description: `restaurar ${created.length} e-mail(s)`,
    origin: { tool: 'restore_mail', source: a.source }, items: [], created });
  return { restored: created.length, failed: errors.length || undefined, errors: errors.length ? errors.slice(0, 20) : undefined,
    action_id: created.length ? action_id : undefined,
    by_folder: created.reduce((m, x) => ((m[x.folder] = (m[x.folder] || 0) + 1), m), {}),
    note: created.length ? 'Para desfazer (mandar os restaurados para Itens Excluídos): outlook_undo com o action_id.' : undefined };
}
