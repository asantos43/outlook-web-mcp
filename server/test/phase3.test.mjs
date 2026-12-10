// Fase 3 sem navegador: caixa simulada em memória; organizar por id, lote (simulação + token) e desfazer.
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';
import { WebSocket } from 'ws';
import { mkdtempSync, readFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import assert from 'node:assert/strict';

const home = mkdtempSync(join(tmpdir(), 'owm-'));
const env = { ...process.env, OUTLOOK_WEB_MCP_MODE: 'extensao', OUTLOOK_WEB_MCP_HOME: home, OUTLOOK_WEB_MCP_PORT: '47397' };
const c = new Client({ name: 't', version: '1' });
await c.connect(new StdioClientTransport({ command: process.execPath, args: ['src/index.js'], env, stderr: 'pipe' }));
await new Promise((r) => setTimeout(r, 500));
const { token } = JSON.parse(readFileSync(join(home, 'config.json'), 'utf8'));

// caixa simulada
let seq = 0;
const box = new Map();
for (let i = 0; i < 8; i++) box.set(`m${i}`, { folder: 'INBOX', is_read: false, categories: i === 0 ? ['Old'] : [], flag: { status: 'NotFlagged' },
  importance: 'Normal', subject: `s${i}`, from: i < 5 ? 'noreply@bnk.com' : 'ana@x.com' });
const folders = { inbox: 'INBOX', archive: 'ARCH' };
const ws = new WebSocket('ws://127.0.0.1:47397/ext', { origin: 'chrome-extension://pjfopfpmdjhagemebnkhfpfojehhenjf' });
ws.on('open', () => ws.send(JSON.stringify({ type: 'hello', token })));
ws.on('message', (d) => {
  const m = JSON.parse(d); if (!m.method) return;
  const p = m.params; let result;
  switch (m.method) {
    case 'get_state': result = p.ids.map((id) => (box.has(id) ? { id, folder_id: box.get(id).folder, ...structuredClone(box.get(id)) } : { id, error: 'ErrorItemNotFound' })); break;
    case 'update_items': result = p.changes.map((ch) => {
      const it = box.get(ch.id); if (!it) return { id: ch.id, error: 'nf' };
      if (ch.is_read != null) it.is_read = ch.is_read; if (ch.categories) it.categories = ch.categories;
      if (ch.flag) it.flag = { status: ch.flag.status, due: ch.flag.due }; if (ch.importance) it.importance = ch.importance;
      return { id: ch.id };
    }); break;
    case 'move_items': if (p.to_ref.Id === 'BOOM') { ws.send(JSON.stringify({ id: m.id, error: { message: 'HTTP 500' } })); return; }
      result = { to: p.to_ref.Id, results: p.ids.map((id) => {
      const it = box.get(id); box.delete(id); it.folder = p.to_ref.Id; const nid = `n${++seq}`; box.set(nid, it); return { id, new_id: nid };
    }) }; break;
    case 'folder_id': if (p.folder === 'boom') result = { ref: { Id: 'BOOM' } };
      else if (folders[p.folder.toLowerCase()]) result = { ref: { Id: folders[p.folder.toLowerCase()] } };
      else { ws.send(JSON.stringify({ id: m.id, error: { message: 'pasta não encontrada', code: 'NOTFOUND' } })); return; } break;
    case 'create_folder': if (p.mailbox) { ws.send(JSON.stringify({ id: m.id, error: { message: 'ErrorInternalServerError' } })); return; }
      folders[p.path.toLowerCase()] = 'F_' + p.path; result = { id: 'F_' + p.path }; break;
    case 'resolve_folders': result = [{ ref: { Id: 'INBOX' }, label: 'inbox' }]; break;
    case 'find_page': result = { last: true, items: [...box].filter(([, v]) => v.folder === 'INBOX' && (!p.filters.sender || v.from.includes(p.filters.sender)))
      .map(([id, v]) => ({ id, from: v.from, subject: v.subject, received: '2026-11-01' })) }; break;
  }
  ws.send(JSON.stringify({ id: m.id, result }));
});
await new Promise((r) => setTimeout(r, 400));
const call = async (name, args) => { const r = await c.callTool({ name, arguments: args }); const t = r.content[0].text; return r.isError ? { err: t } : JSON.parse(t); };
const snap = () => JSON.stringify([...box.values()].map((v) => [v.subject, v.folder, v.is_read, v.categories, v.flag.status, v.importance]).sort());
const original = snap();

let r = await call('outlook_update_messages', { ids: ['m0', 'm6'], action: { is_read: true, add_categories: ['Financeiro'], flag: 'flagged', flag_due: '2026-12-10' } });
assert.equal(r.updated, 2); assert.deepEqual(box.get('m0').categories, ['Old', 'Financeiro']); assert.equal(box.get('m6').flag.status, 'Flagged');
console.log('update por id ✓', r.action);
const a1 = r.action_id;

r = await call('outlook_update_messages', { ids: ['m7'], action: { move_to: 'Inbox/Fornecedores', create_folder: true, is_read: true } });
assert.equal(r.moved, 1); assert.equal([...box.values()].find((v) => v.subject === 's7').folder, 'F_Inbox/Fornecedores'); console.log('mover + criar pasta ✓');
const a2 = r.action_id;

r = await call('outlook_bulk_update', { action: { move_to: 'archive', is_read: true } });
assert.match(r.err, /ao menos um filtro/); console.log('lote sem filtro recusado ✓');
const prev = await call('outlook_bulk_update', { sender: 'bnk', action: { move_to: 'archive', is_read: true } });
assert.equal(prev.matched, 5); assert(prev.confirm_token); assert.equal(box.get('m1').folder, 'INBOX'); console.log('simulação não altera nada ✓', prev.matched, 'e-mails');
r = await call('outlook_bulk_update', { sender: 'bnk', action: { move_to: 'archive', is_read: false }, dry_run: false, confirm_token: prev.confirm_token });
assert.match(r.err, /parâmetros mudaram/); console.log('ação diferente da simulada recusada ✓');
const prev2 = await call('outlook_bulk_update', { sender: 'bnk', action: { move_to: 'archive', is_read: true } });
r = await call('outlook_bulk_update', { sender: 'bnk', action: { move_to: 'archive', is_read: true }, dry_run: false, confirm_token: prev2.confirm_token });
assert.equal(r.moved, 5); assert.equal([...box.values()].filter((v) => v.folder === 'ARCH').length, 5); console.log('lote executado ✓', r.action);
const a3 = r.action_id;
r = await call('outlook_bulk_update', { sender: 'bnk', action: { move_to: 'archive', is_read: true }, dry_run: false, confirm_token: prev2.confirm_token });
assert.match(r.err, /inválido ou expirado/); console.log('token não reutilizável ✓');

const h = await call('outlook_history', {});
assert.equal(h.length, 3); console.log('histórico ✓', h.map((x) => x.action).join(' | '));
for (const id of [a3, a2, a1]) { r = await call('outlook_undo', { action_id: id }); assert(!r.err, r.err); }
assert.equal(snap(), original); console.log('desfazer as 3 ações → caixa idêntica à original ✓');
r = await call('outlook_undo', { action_id: a1 }); assert.match(r.err, /já foi desfeita/); console.log('desfazer duas vezes recusado ✓');
// fora de ordem: categoria em m-bnk, depois lote move tudo; desfaz a categoria primeiro (e-mail já em outra pasta), depois o lote
const ids = [...box].filter(([, v]) => v.subject === 's1').map(([id]) => id);
const b1 = (await call('outlook_update_messages', { ids, action: { add_categories: ['X'] } })).action_id;
const pv = await call('outlook_bulk_update', { sender: 'bnk', action: { move_to: 'archive' } });
const b2 = (await call('outlook_bulk_update', { sender: 'bnk', action: { move_to: 'archive' }, dry_run: false, confirm_token: pv.confirm_token })).action_id;
r = await call('outlook_undo', { action_id: b1 }); assert.equal(r.restored, 1, JSON.stringify(r));
assert.deepEqual([...box.values()].find((v) => v.subject === 's1').categories, []);
r = await call('outlook_undo', { action_id: b2 }); assert.equal(r.moved_back, 5);
assert.equal(snap(), original); console.log('desfazer fora de ordem (id mudou por move posterior) ✓');
// falha ao criar pasta em grupo: nada muda
const before = snap();
r = await call('outlook_update_messages', { mailbox: 'grupo@x.com', ids: [[...box.keys()][0]], action: { is_read: true, move_to: 'Inbox/Nova', create_folder: true } });
assert.match(r.err, /grupos do Microsoft 365 não aceitam.*Nada foi alterado/); assert.equal(snap(), before); console.log('pasta em grupo: recusado sem alterar nada ✓');
// falha no meio (depois de marcar lido): fica no diário e o desfazer restaura
const someIds = [...box.keys()].slice(0, 3);
r = await call('outlook_update_messages', { ids: someIds, action: { is_read: true, move_to: 'boom' } });
const aid = r.err.match(/action_id (a_[a-z0-9_]+)/)[1];
assert.notEqual(snap(), before);
r = await call('outlook_undo', { action_id: aid }); assert.equal(snap(), before); console.log('falha no meio: no diário e desfeito ✓');
await c.close(); ws.close(); console.log('TUDO OK'); process.exit(0);
