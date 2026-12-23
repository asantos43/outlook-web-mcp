// Fase 3: organização (mover, lido, sinalizador, categorias, importância) com diário para desfazer.
// Toda alteração grava em ~/.outlook-web-mcp/journal.jsonl o estado ANTERIOR de cada e-mail; outlook_undo reverte.
import { createHash, randomBytes } from 'node:crypto';
import { appendFileSync, existsSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { accountDir } from './accounts.js';

// o diário de desfazer é de cada conta (accounts.js); sem contas, o de sempre
const JOURNAL = () => join(accountDir(), 'journal.jsonl');

export function journalAppend(entry) {
  appendFileSync(JOURNAL(), JSON.stringify(entry) + '\n');
}
export function journalRead() {
  if (!existsSync(JOURNAL())) return [];
  return readFileSync(JOURNAL(), 'utf8').split('\n').filter(Boolean).map((l) => { try { return JSON.parse(l); } catch { return null; } }).filter(Boolean);
}

const uniq = (a) => [...new Set(a)];

// Mover muda o id do e-mail. O diário guarda cada troca (id antigo → novo); aqui seguimos a cadeia até o id atual.
function latestIdResolver(entries) {
  const next = new Map();
  for (const e of entries) {
    for (const it of e.items || []) if (it.now_id && it.now_id !== it.id) next.set(it.id, it.now_id);
    for (const [from, to] of e.remap || []) if (to && to !== from) next.set(from, to);
  }
  return (id) => { let cur = id, guard = 0; while (next.has(cur) && guard++ < 1000) cur = next.get(cur); return cur; };
}
export const resolveId = (id) => latestIdResolver(journalRead())(id);
const ciHas = (list, x) => list.some((y) => y.toLowerCase() === x.toLowerCase());

// action: { move_to?, create_folder?, is_read?, flag?: 'flagged'|'complete'|'clear', flag_due?, set_categories?, add_categories?, remove_categories?, importance? }
export function describe(action) {
  const d = [];
  if (action.is_read != null) d.push(action.is_read ? 'marcar como lido' : 'marcar como não lido');
  if (action.flag) d.push({ flagged: 'sinalizar', complete: 'concluir sinalizador', clear: 'tirar sinalizador' }[action.flag] + (action.flag_due ? ` (prazo ${action.flag_due})` : ''));
  if (action.set_categories) d.push(`categorias = [${action.set_categories.join(', ')}]`);
  if (action.add_categories?.length) d.push(`+categoria ${action.add_categories.join(', ')}`);
  if (action.remove_categories?.length) d.push(`-categoria ${action.remove_categories.join(', ')}`);
  if (action.importance) d.push(`importância ${action.importance}`);
  if (action.move_to) d.push(`mover para "${action.move_to}"`);
  return d.join('; ') || 'nada';
}

function changeFor(st, action) {
  const c = { id: st.id };
  if (action.is_read != null && st.is_read !== action.is_read) c.is_read = action.is_read;
  if (action.importance && st.importance !== action.importance) c.importance = action.importance;
  if (action.set_categories || action.add_categories?.length || action.remove_categories?.length) {
    let cats = action.set_categories ? [...action.set_categories] : [...st.categories];
    for (const x of action.add_categories || []) if (!ciHas(cats, x)) cats.push(x);
    cats = cats.filter((x) => !ciHas(action.remove_categories || [], x));
    cats = uniq(cats);
    if (JSON.stringify(cats) !== JSON.stringify(st.categories)) c.categories = cats;
  }
  if (action.flag) {
    const status = { flagged: 'Flagged', complete: 'Complete', clear: 'NotFlagged' }[action.flag];
    if (status !== st.flag?.status || (status === 'Flagged' && action.flag_due)) {
      c.flag = { status };
      if (status === 'Flagged') { c.flag.start = new Date().toISOString(); if (action.flag_due) c.flag.due = /^\d{4}-\d{2}-\d{2}$/.test(action.flag_due) ? `${action.flag_due}T12:00:00` : action.flag_due; }
    }
  }
  return Object.keys(c).length > 1 ? c : null;
}

// Aplica a ação a ids (já escolhidos). Grava o diário. Ordem: atualizar campos e depois mover (mover muda o id).
export async function applyAction(bridge, mailbox, ids, action, origin) {
  const states = await bridge.request('get_state', { mailbox, ids }, 300000);
  const okStates = states.filter((s) => !s.error);
  const errors = states.filter((s) => s.error).map((s) => ({ id: s.id, error: `leitura: ${s.error}` }));
  const changes = okStates.map((s) => changeFor(s, action)).filter(Boolean);

  // 1) Tudo o que pode falhar ANTES de alterar qualquer coisa: pasta de origem e pasta de destino.
  let ref = null;
  if (action.move_to) {
    const noFolder = okStates.filter((s) => !s.folder_id);
    if (noFolder.length) throw new Error(`não consegui ler a pasta de origem de ${noFolder.length} e-mail(s); nada foi alterado`);
    try { ref = (await bridge.request('folder_id', { mailbox, folder: action.move_to })).ref; }
    catch (e) {
      if (!action.create_folder || e.code !== 'NOTFOUND') throw new Error(`pasta de destino: ${e.message}; nada foi alterado`);
      try { ref = { __type: 'FolderId:#Exchange', Id: (await bridge.request('create_folder', { mailbox, path: action.move_to })).id }; }
      catch (e2) {
        throw new Error(mailbox
          ? `não foi possível criar a pasta "${action.move_to}" no grupo (grupos do Microsoft 365 não aceitam pastas criadas pelo usuário). ` +
            'Use move_to "archive" ou marque com uma categoria. Nada foi alterado.'
          : `não foi possível criar a pasta "${action.move_to}": ${e2.message}. Nada foi alterado.`);
      }
    }
  }

  // 2) Alterações. O diário é gravado mesmo se algo falhar no meio (para sempre haver desfazer).
  const current = new Map(okStates.map((s) => [s.id, s.id]));
  const changedOk = new Set();
  let updated = 0, moved = 0, fatal = null;
  try {
    if (changes.length) {
      const r = await bridge.request('update_items', { mailbox, changes }, 300000);
      for (const x of r) if (x.error) errors.push({ id: x.id, error: `atualizar: ${x.error}` }); else { updated++; changedOk.add(x.id); }
    }
    if (ref) {
      const failed = new Set(errors.map((e) => e.id));
      const movable = okStates.filter((s) => !failed.has(s.id) && s.folder_id !== ref.Id).map((s) => s.id);
      if (movable.length) {
        const r = await bridge.request('move_items', { mailbox, ids: movable, to_ref: ref }, 300000);
        for (const x of r.results) {
          if (x.error) errors.push({ id: x.id, error: `mover: ${x.error}` });
          else { moved++; current.set(x.id, x.new_id || x.id); }
        }
      }
    }
  } catch (e) { fatal = e; }
  // Se a atualização em lote caiu no meio, não sabemos quais itens mudaram: registra todos os que iam mudar (desfazer só restaura o anterior).
  if (fatal && !updated) for (const c of changes) changedOk.add(c.id);
  const entry = {
    action_id: `a_${Date.now().toString(36)}_${randomBytes(3).toString('hex')}`, at: new Date().toISOString(),
    mailbox: mailbox || null, description: describe(action), origin, to_folder_id: ref?.Id || null, partial: fatal ? fatal.message : undefined,
    items: okStates.filter((s) => changedOk.has(s.id) || current.get(s.id) !== s.id).map((s) => ({
      id: s.id, now_id: current.get(s.id), subject: s.subject,
      before: { folder_id: s.folder_id, is_read: s.is_read, categories: s.categories, flag: s.flag, importance: s.importance },
      updated: changedOk.has(s.id), moved: current.get(s.id) !== s.id,
    })),
  };
  if (entry.items.length) journalAppend(entry);
  if (fatal) {
    throw new Error(`${fatal.message}. ${entry.items.length ? `Parte foi aplicada e está no diário: use outlook_undo com action_id ${entry.action_id}` : 'Nada foi alterado.'}`);
  }
  return { action_id: entry.items.length ? entry.action_id : null, action: entry.description, selected: ids.length, updated, moved,
    unchanged: okStates.length - entry.items.length, errors: errors.length ? errors.slice(0, 20) : undefined, error_count: errors.length || undefined };
}

export async function undoAction(bridge, actionId) {
  const all = journalRead();
  const entry = all.find((e) => e.action_id === actionId);
  if (!entry) throw new Error(`ação não encontrada no diário: ${actionId}`);
  if (all.some((e) => e.undo_of === actionId)) throw new Error(`a ação ${actionId} já foi desfeita`);
  const mailbox = entry.mailbox;
  const done = (extra) => journalAppend({ action_id: `u_${Date.now().toString(36)}`, at: new Date().toISOString(), undo_of: actionId, mailbox, moved_back: 0, restored: 0, errors: 0, remap: [], ...extra });
  if (entry.calendar_update) {
    // agenda: devolve os campos alterados ao valor anterior (sem avisar ninguém)
    const { id, before } = entry.calendar_update;
    await bridge.request('calendar_update', { mailbox, id: resolveId(id), set: before, notify: false }, 120000);
    done({ restored: 1 });
    return { undone: actionId, action: entry.description, restored: Object.keys(before) };
  }
  if (entry.calendar_deleted) {
    const r = await bridge.request('move_items', { mailbox, ids: [resolveId(entry.calendar_deleted.id)], to: 'calendar' }, 60000);
    const x = r.results[0];
    if (x.error) throw new Error(`não consegui devolver à agenda: ${x.error}`);
    done({ moved_back: 1, remap: [[x.id, x.new_id]] });
    return { undone: actionId, action: entry.description, back_to_calendar: true };
  }
  if (entry.created?.length) {
    // restauração: desfazer = levar os e-mails criados para Itens Excluídos
    const r = await bridge.request('move_items', { mailbox, ids: entry.created.map((x) => x.id), to: 'deleteditems' }, 300000);
    const errs = r.results.filter((x) => x.error);
    journalAppend({ action_id: `u_${Date.now().toString(36)}`, at: new Date().toISOString(), undo_of: actionId, mailbox, moved_back: r.results.length - errs.length, restored: 0, errors: errs.length, remap: [] });
    return { undone: actionId, action: entry.description, moved_to_deleted_items: r.results.length - errs.length, errors: errs.length ? errs.slice(0, 20) : undefined };
  }
  const errors = [];
  if (entry.items.some((x) => x.moved && !x.before.folder_id)) throw new Error('esta ação não registrou a pasta de origem (versão anterior à 0.3.1); mova de volta manualmente');
  const latest = latestIdResolver(all);
  const idNow = new Map(entry.items.map((it) => [it.id, latest(it.id)]));
  const remap = [];
  // 1) mover de volta, por pasta de origem
  const byFolder = new Map();
  for (const it of entry.items.filter((x) => x.moved)) {
    if (!byFolder.has(it.before.folder_id)) byFolder.set(it.before.folder_id, []);
    byFolder.get(it.before.folder_id).push(it);
  }
  let movedBack = 0;
  for (const [folderId, items] of byFolder) {
    const r = await bridge.request('move_items', { mailbox, ids: items.map((x) => idNow.get(x.id)), to_ref: { __type: 'FolderId:#Exchange', Id: folderId } }, 300000);
    r.results.forEach((x, i) => {
      if (x.error) errors.push({ subject: items[i].subject, error: x.error });
      else { movedBack++; idNow.set(items[i].id, x.new_id || x.id); remap.push([x.id, x.new_id || x.id]); }
    });
  }
  // 2) restaurar campos
  const changes = entry.items.filter((x) => x.updated).map((x) => ({
    id: idNow.get(x.id), is_read: x.before.is_read, categories: x.before.categories, importance: x.before.importance,
    flag: x.before.flag?.status === 'Flagged' ? { status: 'Flagged', start: x.before.flag.start, due: x.before.flag.due }
      : x.before.flag?.status === 'Complete' ? { status: 'Complete', completed: x.before.flag.completed } : { status: 'NotFlagged' },
  }));
  let restored = 0;
  if (changes.length) {
    const r = await bridge.request('update_items', { mailbox, changes }, 300000);
    for (const x of r) if (x.error) errors.push({ id: x.id, error: x.error }); else restored++;
  }
  journalAppend({ action_id: `u_${Date.now().toString(36)}`, at: new Date().toISOString(), undo_of: actionId, mailbox, moved_back: movedBack, restored, errors: errors.length, remap });
  return { undone: actionId, action: entry.description, moved_back: movedBack, restored, errors: errors.length ? errors.slice(0, 20) : undefined };
}

// ---- lote por filtro: simular primeiro, executar só com o token da simulação ----
const pendingBulk = new Map();   // token -> { key, ids, mailbox, action, expires }
const keyOf = (o) => createHash('sha256').update(JSON.stringify(o)).digest('hex');

export async function bulkPreview(bridge, a) {
  const filters = { since: a.since, until: a.until, sender: a.sender, subject: a.subject, body: a.body, has_attachments: a.has_attachments, is_read: a.is_read };
  if (!Object.values(filters).some((v) => v != null && v !== '')) throw new Error('informe ao menos um filtro (período, remetente, assunto…): lote sem filtro não é permitido');
  const max = a.max_items || 2000;
  const folders = await bridge.request('resolve_folders', { mailbox: a.mailbox, folder: a.folder });
  const items = [];
  for (const f of folders) {
    for (let off = 0; ;) {
      const page = await bridge.request('find_page', { mailbox: a.mailbox, ref: f.ref, label: f.label, filters, offset: off, max: 500 }, 180000);
      items.push(...page.items);
      off += page.items.length;
      if (!page.items.length || page.last || items.length > max) break;
    }
    if (items.length > max) break;
  }
  if (items.length > max) throw new Error(`o filtro pega mais de ${max} e-mails: restrinja o filtro ou aumente max_items`);
  const token = `t_${randomBytes(6).toString('hex')}`;
  const key = keyOf({ mailbox: a.mailbox, folder: a.folder, filters, action: a.action });
  for (const [t, v] of pendingBulk) if (v.expires < Date.now()) pendingBulk.delete(t);
  pendingBulk.set(token, { key, ids: items.map((x) => x.id), mailbox: a.mailbox || null, action: a.action, expires: Date.now() + 15 * 60000 });
  const senders = new Map();
  for (const x of items) senders.set(x.from, (senders.get(x.from) || 0) + 1);
  return {
    dry_run: true, matched: items.length, action: describe(a.action), confirm_token: items.length ? token : undefined,
    token_expires_in_min: items.length ? 15 : undefined,
    top_senders: [...senders].sort((x, y) => y[1] - x[1]).slice(0, 5).map(([s, n]) => ({ from: s, n })),
    sample: items.slice(0, 10).map((x) => ({ received: x.received, from: x.from, subject: x.subject, folder: x.folder })),
    next: items.length ? 'Mostre isto ao usuário. Para executar, chame de novo com os MESMOS parâmetros, dry_run=false e confirm_token.' : undefined,
  };
}

export async function bulkExecute(bridge, a) {
  const p = pendingBulk.get(a.confirm_token);
  if (!p || p.expires < Date.now()) throw new Error('confirm_token inválido ou expirado: rode a simulação (dry_run=true) de novo');
  const filters = { since: a.since, until: a.until, sender: a.sender, subject: a.subject, body: a.body, has_attachments: a.has_attachments, is_read: a.is_read };
  if (keyOf({ mailbox: a.mailbox, folder: a.folder, filters, action: a.action }) !== p.key) {
    throw new Error('os parâmetros mudaram desde a simulação: rode a simulação de novo');
  }
  pendingBulk.delete(a.confirm_token);
  // Age exatamente sobre os e-mails mostrados na simulação.
  return applyAction(bridge, p.mailbox, p.ids, p.action, { tool: 'bulk', filters, folder: a.folder || 'inbox' });
}
