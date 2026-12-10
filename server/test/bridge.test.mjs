// Teste local sem navegador: cliente MCP real ↔ servidor ↔ "extensão" falsa (ws com Origin da extensão).
// Também: segunda instância em modo relay, e recusa de Origin/token errados.
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';
import { WebSocket } from 'ws';
import { mkdtempSync, readFileSync, readdirSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import assert from 'node:assert/strict';

const home = mkdtempSync(join(tmpdir(), 'owm-'));
const env = { ...process.env, OUTLOOK_WEB_MCP_MODE: 'extensao', OUTLOOK_WEB_MCP_HOME: home, OUTLOOK_WEB_MCP_PORT: '47399' };
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

async function mcp() {
  const c = new Client({ name: 'test', version: '1' });
  await c.connect(new StdioClientTransport({ command: process.execPath, args: ['src/index.js'], env, stderr: 'pipe' }));
  return c;
}
const call = async (c, name, args = {}) => { const r = await c.callTool({ name, arguments: args }); return { err: !!r.isError, text: r.content[0].text }; };

const a = await mcp();
await sleep(500);
const { token } = JSON.parse(readFileSync(join(home, 'config.json'), 'utf8'));
const tools = (await a.listTools()).tools.map((t) => t.name);
{ // toda ferramenta aparece na documentação (README ou docs/)
  const root = new URL('../../', import.meta.url);
  const docs = ['README.md', ...readdirSync(new URL('docs/', root)).filter((f) => f.endsWith('.md')).map((f) => `docs/${f}`)].map((f) => readFileSync(new URL(f, root), 'utf8')).join(' ');
  assert.deepEqual(tools.filter((n) => !new RegExp(`${n}(?![a-z_])`).test(docs)), [], 'ferramentas sem documentação');
}
console.log('tools:', tools.join(', '));

let r = await call(a, 'outlook_search', {});
assert(r.err && /não está conectada/.test(r.text)); console.log('sem extensão → erro claro ✓');

const tryConnect = (origin, tok) => new Promise((res) => {
  const ws = new WebSocket('ws://127.0.0.1:47399/ext', origin ? { origin } : {});
  ws.on('open', () => ws.send(JSON.stringify({ type: 'hello', token: tok })));
  ws.on('message', (d) => { if (JSON.parse(d).type === 'welcome') res({ ok: true, ws }); });
  ws.on('close', (code) => res({ ok: false, code }));
  ws.on('error', () => res({ ok: false, code: 'refused' }));
});
assert(!(await tryConnect('https://evil.example', token)).ok); console.log('origem de site recusada ✓');
assert(!(await tryConnect(undefined, token)).ok); console.log('sem origem em /ext recusada ✓');
assert(!(await tryConnect('chrome-extension://pjfopfpmdjhagemebnkhfpfojehhenjf', 'x')).ok); console.log('token errado recusado ✓');

const ext = (await tryConnect('chrome-extension://pjfopfpmdjhagemebnkhfpfojehhenjf', token)).ws;
assert(ext); console.log('extensão conectada ✓');
ext.on('message', (d) => {
  const m = JSON.parse(d);
  if (!m.method) return;
  const result = m.method === 'search' ? { items: [{ id: 'X', subject: 'olá ' + (m.params.sender || '') }], total: 1 }
    : m.method === 'status' ? { account: 'me@x' } : null;
  ext.send(JSON.stringify(result ? { id: m.id, result } : { id: m.id, error: { message: 'falhou de propósito', code: 'X' } }));
});

r = await call(a, 'outlook_search', { sender: 'joão', since: '2026-11-01' });
assert(!r.err && /olá joão/.test(r.text)); console.log('search via ponte ✓', r.text);
r = await call(a, 'outlook_get_message', { id: 'abc' });
assert(r.err && /falhou de propósito/.test(r.text)); console.log('erro da extensão repassado ✓');
r = await call(a, 'outlook_status');
console.log('status:', r.text);

const b = await mcp();   // segunda sessão do Claude Code → relay
await sleep(800);
r = await call(b, 'outlook_search', { sender: 'relay' });
assert(!r.err && /olá relay/.test(r.text)); console.log('segunda instância (relay) ✓');

await a.close(); await sleep(2500);   // hub cai → relay assume a porta; extensão reconecta
const ext2 = (await tryConnect('chrome-extension://pjfopfpmdjhagemebnkhfpfojehhenjf', token)).ws;
ext2.on('message', (d) => { const m = JSON.parse(d); if (m.method) ext2.send(JSON.stringify({ id: m.id, result: { items: [], took_over: true } })); });
r = await call(b, 'outlook_search', {});
assert(/took_over/.test(r.text)); console.log('relay virou hub após a queda ✓');
await b.close(); ext.close(); ext2.close();
{ // sessão de rotina: só as ferramentas pedidas existem
  const c = new Client({ name: 'test', version: '1' });
  await c.connect(new StdioClientTransport({ command: process.execPath, args: ['src/index.js'], env: { ...env, OUTLOOK_WEB_MCP_TOOLS: 'outlook_search, outlook_send_to_me' }, stderr: 'pipe' }));
  assert.deepEqual((await c.listTools()).tools.map((t) => t.name).sort(), ['outlook_search', 'outlook_send_to_me']);
  const r = await c.callTool({ name: 'outlook_send_draft', arguments: { draft_id: 'x' } }).catch((e) => ({ isError: true, content: [{ text: e.message }] }));
  assert.ok(r.isError, 'ferramenta fora da lista não executa');
  await c.close();
  console.log('lista de ferramentas restrita ✓');
}
console.log('TUDO OK');
process.exit(0);
