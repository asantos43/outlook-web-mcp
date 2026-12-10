// Backup contínuo e autoteste, sem navegador: um Outlook de mentira que pagina de 2 em 2.
import assert from 'node:assert/strict';
import { existsSync, mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const home = mkdtempSync(join(tmpdir(), 'owm-backup-'));
process.env.OUTLOOK_WEB_MCP_HOME = home;
const B = await import('../src/backup.js');
const { selfTest, scheduledSelfTest } = await import('../src/selftest.js');
const { restoreMail } = await import('../src/mailarchive.js');
const { buildMime } = await import('../src/compose.js');

const mail = (id, received, subject = id) => ({ id, received, subject, from: 'a@x.example', message_id: `<${id}@x>`, size: 10, is_read: true, categories: [] });
const boxes = {
  '': { inbox: [mail('m1', '2026-01-05T10:00:00Z'), mail('m2', '2026-03-01T10:00:00Z'), mail('m3', '2026-03-01T10:00:00Z'), mail('m4', '2026-03-01T10:00:00Z'), mail('m5', '2026-03-02T10:00:00Z')],
    sentitems: [mail('s1', '2026-02-01T10:00:00Z')] },
  'time@x.example': { inbox: [mail('g1', '2026-02-02T10:00:00Z', 'do grupo')] },
};
const calls = []; const broken = new Set(); let delay = 0;
const bridge = { async request(cmd, p = {}) {
  calls.push([cmd, p]);
  if (broken.has(cmd) || broken.has(`${cmd}:${p.id}`)) throw new Error(`quebrado: ${cmd}`);
  const box = boxes[p.mailbox || ''];
  switch (cmd) {
    case 'status': return { account: 'me@x.example' };
    case 'list_mailboxes': return { groups: [{ address: 'time@x.example', name: 'Time' }] };
    case 'list_folders': return { folders: [...Object.keys(box).map((k) => ({ id: k, path: k === 'inbox' ? 'Inbox' : 'Sent', well_known: k, total: box[k].length, system: false })),
      { id: 'lixo', path: 'Deleted', total: 9, system: true }] };
    case 'search': {
      const all = (box[p.folder || 'inbox'] || []).filter((m) => (!p.since || m.received >= p.since) && (!p.until || new Date(m.received) < new Date(p.until)))
        .sort((x, y) => y.received.localeCompare(x.received));
      const items = all.slice(p.offset || 0, (p.offset || 0) + 2);
      return { items, total: all.length, more: (p.offset || 0) + items.length < all.length };
    }
    case 'get_mime': if (delay) await new Promise((r) => setTimeout(r, delay));
      return { b64: buildMime({ subject: p.id, text: `corpo ${p.id}`, from: { address: 'a@x.example' } }).toString('base64') };
    case 'get_message': return { id: p.id, body: 'x', subject: 'Autoteste (editado)', change_key: 'c', attachments: [{ id: 'a1', name: 'teste.txt' }] };
    case 'get_state': return [{ id: p.ids[0], folder_id: 'F' }];
    case 'calendar_view': return { items: [] };
    case 'find_people': return { people: [] };
    case 'create_draft_mime': return { id: 'D1' };
    case 'update_draft': case 'add_attachments': case 'delete_attachments': return {};
    case 'move_items': return { results: [{ id: 'D1' }] };
    case 'resolve_folders': return [{ ref: { Id: 'F' }, label: p.folder }];
    case 'find_page': return { items: [], last: true };
    default: throw new Error(`comando desconhecido: ${cmd}`);
  }
} };
const count = (cmd) => calls.filter(([c]) => c === cmd).length;
const dir = join(home, 'disco');

// primeira execução: tudo, com paginação e várias mensagens no mesmo segundo
let r = await B.runBackup(bridge, { dir, caixas: ['todas'] });
assert.deepEqual(r.caixas.map((c) => [c.caixa, c.novos, c.completo]), [['me@x.example', 6, true], ['time@x.example', 1, true]]);
assert.equal(r.completo, true);
const mine = r.caixas[0].pasta;
assert(existsSync(join(mine, 'inbox', '2026-03')) && existsSync(join(mine, 'sentitems', '2026-02')) && existsSync(join(mine, 'LEIA-ME.txt')));
assert.equal(count('get_mime'), 7);
console.log('primeira execução: caixa e grupo inteiros, paginando; pastas de sistema fora ✓');

// de novo: nada baixado; e-mail novo: só ele
r = await B.runBackup(bridge, {});
assert.deepEqual([r.caixas[0].novos, r.caixas[1].novos, count('get_mime')], [0, 0, 7]);
assert(calls.filter(([c]) => c === 'search').at(-1)[1].since, 'a segunda execução pede só o período recente');
boxes[''].inbox.push(mail('m6', new Date().toISOString().slice(0, 19) + 'Z'));
r = await B.runBackup(bridge, {});
assert.deepEqual([r.caixas[0].novos, count('get_mime'), r.caixas[0].total_no_backup], [1, 8, 7]);
console.log('incremental: só o que é novo, com as caixas e a pasta lembradas ✓');

// falha num e-mail: fica pendente e entra na próxima, mesmo sendo antigo
boxes[''].inbox.push(mail('m7', '2025-05-05T10:00:00Z'));
broken.add('get_mime:m7');
r = await B.runBackup(bridge, { caixas: ['eu'], completo: true });
assert.deepEqual([r.caixas[0].total_falhas, r.completo], [1, false]); assert.match(r.caixas[0].falhas[0], /m7/);
broken.clear();
r = await B.runBackup(bridge, { caixas: ['eu'] });
assert.deepEqual([r.caixas[0].novos, r.caixas[0].total_falhas], [1, undefined]);
console.log('falha num e-mail é refeita depois ✓');

// interrompido no meio: continua de onde parou
const other = join(home, 'outro');
delay = 60;
r = await B.runBackup(bridge, { dir: other, caixas: ['eu'], max_minutos: 0.001 });
assert.equal(r.completo, false); assert(r.caixas[0].novos < 8); assert.match(r.next, /continuar/);
const first = r.caixas[0].novos; delay = 0;
writeFileSync(join(r.caixas[0].pasta, 'manifest.jsonl'), readFileSync(join(r.caixas[0].pasta, 'manifest.jsonl'), 'utf8') + '\n{"cortada', 'utf8');
r = await B.runBackup(bridge, { dir: other, caixas: ['eu'] });
assert.deepEqual([r.completo, first + r.caixas[0].novos, r.caixas[0].total_no_backup], [true, 8, 8]);
console.log('retoma de onde parou, mesmo com a última linha do índice cortada ✓');

// conferir: arquivo apagado é percebido e baixado de novo
B.saveBackupConfig({ ...B.loadBackupConfig(), dir, caixas: ['eu'] });
const month = join(mine, 'sentitems', '2026-02');
rmSync(join(month, readdirSync(month)[0]));
let c = B.checkBackup().caixas[0];
assert.deepEqual([c.com_problema, c.conferidos], [1, 7]);
r = await B.runBackup(bridge, {});
assert.equal(r.caixas[0].novos, 1); assert.equal(B.checkBackup().caixas[0].com_problema, 0);
console.log('conferir: acha o que sumiu e o backup repõe ✓');

// restaurar só uma subpasta aproveita o índice de cima (pasta original)
const preview = await restoreMail(bridge, { source: month });
assert.match(JSON.stringify(preview), /sentitems/);
console.log('restauração de uma subpasta mantém a pasta original ✓');

// agendamento: roda uma vez por dia, avisa a falha uma vez e a volta
const noon = new Date(2026, 5, 10, 12, 0).getTime();
assert.equal(B.dueSince('12:00', new Date(noon + 60000)), noon);
assert.equal(B.dueSince('12:00', new Date(noon - 60000)), noon - 86400000);
await B.backupAction(bridge, { acao: 'agendar', hora: '12:00', caixas: ['eu'] });
const notes = []; const notify = (n) => notes.push(n.titulo);
assert(await B.scheduledBackup(bridge, notify, noon + 60000));
assert.equal(await B.scheduledBackup(bridge, notify, noon + 3600000), null, 'já rodou hoje');
broken.add('list_folders');
await B.scheduledBackup(bridge, notify, noon + 86400000 + 60000);
await B.scheduledBackup(bridge, notify, noon + 86400000 + 40 * 60000);
assert.deepEqual(notes, ['Backup agendado falhou']);
broken.clear();
await B.scheduledBackup(bridge, notify, noon + 86400000 + 80 * 60000);
assert.deepEqual(notes, ['Backup agendado falhou', 'Backup voltou a funcionar']);
assert.equal(B.backupStatus().agenda.hora, '12:00');
await assert.rejects(B.backupAction(bridge, { acao: 'agendar', hora: '25:00' }), /HH:MM/);
console.log('agendado: uma vez por dia; falha avisada uma vez, e a volta ✓');

// autoteste
let t = await selfTest(bridge);
assert.equal(t.ok, true, JSON.stringify(t.itens.filter((x) => !x.ok)));
assert.equal(count('create_draft_mime'), 0, 'o padrão só lê');
t = await selfTest(bridge, { escrita: true });
assert.equal(t.ok, true, JSON.stringify(t.itens.filter((x) => !x.ok))); assert.equal(count('move_items'), 1);
broken.add('get_mime');
const state = {}; notes.length = 0;
await scheduledSelfTest(bridge, state, notify, 1e12);
assert.equal(await scheduledSelfTest(bridge, state, notify, 1e12 + 3600000), null, 'uma vez por dia');
await scheduledSelfTest(bridge, state, notify, 1e12 + 86400000);
broken.clear();
await scheduledSelfTest(bridge, state, notify, 1e12 + 2 * 86400000);
assert.deepEqual(notes, ['Autoteste: funções do Outlook falhando', 'Autoteste: tudo voltou a funcionar']);
broken.add('status');
assert.equal(await scheduledSelfTest(bridge, {}, notify, 1e12), null, 'sem navegador não é falha de função');
console.log('autoteste: acusa o que quebrou, uma vez, e só lê por padrão ✓');
console.log('TUDO OK');
process.exit(0);
