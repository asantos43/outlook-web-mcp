// Fase 2 sem navegador: exportação paginada (2 pastas, 2 páginas, corpos) e anexos (texto extraído).
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';
import { WebSocket } from 'ws';
import { mkdtempSync, readFileSync, existsSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import assert from 'node:assert/strict';

const home = mkdtempSync(join(tmpdir(), 'owm-'));
const env = { ...process.env, OUTLOOK_WEB_MCP_MODE: 'extensao', OUTLOOK_WEB_MCP_HOME: home, OUTLOOK_WEB_MCP_PORT: '47398' };
const c = new Client({ name: 't', version: '1' });
await c.connect(new StdioClientTransport({ command: process.execPath, args: ['src/index.js'], env, stderr: 'pipe' }));
await new Promise((r) => setTimeout(r, 500));
const { token } = JSON.parse(readFileSync(join(home, 'config.json'), 'utf8'));

const item = (f, i) => ({ id: `${f}-${i}`, folder: f, received: `2026-11-${String(10 + (i % 18)).padStart(2, '0')}T10:00:00-03:00`,
  from: i % 3 ? 'Ana <ana@x.com>' : 'boletos@banco.com', subject: `assunto ${i}`, preview: 'p' });
const ws = new WebSocket('ws://127.0.0.1:47398/ext', { origin: 'chrome-extension://pjfopfpmdjhagemebnkhfpfojehhenjf' });
ws.on('open', () => ws.send(JSON.stringify({ type: 'hello', token })));
ws.on('message', (d) => {
  const m = JSON.parse(d); if (!m.method) return;
  const p = m.params; let result;
  if (m.method === 'resolve_folders') result = [{ ref: { Id: 'A' }, label: 'Inbox' }, { ref: { Id: 'B' }, label: 'Inbox/Sub' }];
  else if (m.method === 'find_page') {
    const n = p.ref.Id === 'A' ? 700 : 30;
    const items = Array.from({ length: Math.max(0, Math.min(p.max, n - p.offset)) }, (_, k) => item(p.label, p.offset + k));
    result = { items, total: n, last: p.offset + items.length >= n };
  } else if (m.method === 'get_bodies') result = p.ids.map((id) => ({ id, body: 'corpo ' + id }));
  else if (m.method === 'get_message') result = { subject: 'Fatura', received: '2026-12-02T14:00:00', from: 'b3',
    attachments: [{ id: 'a1', name: 'logo.png', inline: true }, { id: 'a2', name: 'boleto.html', inline: false }, { id: 'a3', name: 'x.txt', inline: false }] };
  else if (m.method === 'get_mime') {
    const b = (x) => Buffer.from(x).toString('base64');
    const eml = ['From: b3', 'Subject: Fatura', 'MIME-Version: 1.0', 'Content-Type: multipart/mixed; boundary=X', '',
      '--X', 'Content-Type: text/plain', '', 'oi',
      '--X', 'Content-Type: image/png', 'Content-Disposition: inline; filename="logo.png"', 'Content-ID: <l>', 'Content-Transfer-Encoding: base64', '', b('png'),
      '--X', 'Content-Type: text/html; name="boleto.html"', 'Content-Disposition: attachment; filename="boleto.html"', 'Content-Transfer-Encoding: base64', '',
      b('<p>Linha: 23790.12345 60000.000000</p><p>Venc 10/12/2026</p>'),
      '--X', 'Content-Type: text/plain; charset=utf-8; name="x.txt"', 'Content-Disposition: attachment; filename="x.txt"', 'Content-Transfer-Encoding: base64', '', b('olá'),
      '--X--', ''].join(String.fromCharCode(13,10));
    result = { b64: b(eml) };
  }
  ws.send(JSON.stringify({ id: m.id, result }));
});
await new Promise((r) => setTimeout(r, 400));

let r = await c.callTool({ name: 'outlook_export_index', arguments: { folder: 'all', since: '2026-11-01', body_chars: 100 } });
const s = JSON.parse(r.content[0].text); console.log(JSON.stringify({ ...s, top_senders: s.top_senders.slice(0, 2) }));
assert.equal(s.count, 730); assert.equal(s.by_folder.Inbox, 700); assert.equal(s.by_folder['Inbox/Sub'], 30);
const lines = readFileSync(s.path, 'utf8').trim().split('\n').map(JSON.parse);
assert.equal(lines.length, 730); assert.equal(new Set(lines.map((l) => l.id)).size, 730);
assert.equal(lines[1].from_address, 'ana@x.com'); assert.equal(lines[1].from_name, 'Ana'); assert.equal(lines[0].from_address, 'boletos@banco.com');
assert.match(lines[5].body, /corpo/); console.log('export ✓ (730 linhas, sem duplicadas, remetente separado, corpos)');

r = await c.callTool({ name: 'outlook_export_index', arguments: { max_items: 100 } });
assert.equal(JSON.parse(r.content[0].text).count, 100); console.log('teto max_items ✓');

r = await c.callTool({ name: 'outlook_save_attachments', arguments: { message_id: 'M-12345678' } });
const a = JSON.parse(r.content[0].text); console.log(JSON.stringify(a.saved.map(({ name, text, bytes }) => ({ name, text, bytes }))));
assert.equal(a.saved.length, 2); assert.match(a.saved[0].text, /23790\.12345/); assert(existsSync(a.saved[0].path)); assert.equal(a.saved[1].text, 'olá');
console.log('anexos ✓ (inline ignorado, texto do HTML extraído)');
await c.close(); ws.close(); console.log('TUDO OK'); process.exit(0);
