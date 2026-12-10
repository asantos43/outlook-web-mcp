// O servidor padrão (sem --legacy) atende também o protocolo de 2025, inclusive com os avisos pelo channel:
// cliente que abre direto com initialize, e cliente que antes sonda server/discover e depois volta para o initialize.
// Fala JSON-RPC cru pelo stdio, sem SDK de cliente, para ver exatamente o que sai do servidor.
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { appendFileSync, mkdtempSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

let n = 0;
const t = async (name, fn) => { await fn(); n++; console.log('ok', name); };

function start(port) {
  const home = mkdtempSync(join(tmpdir(), 'owm-eras-'));
  writeFileSync(join(home, 'watch.json'), JSON.stringify({ enabled: true, interval_s: 3600 }));
  const p = spawn(process.execPath, ['src/index.js'], { env: { ...process.env, OUTLOOK_WEB_MCP_MODE: 'extensao', OUTLOOK_WEB_MCP_HOME: home, OUTLOOK_WEB_MCP_PORT: String(port) }, stdio: ['pipe', 'pipe', 'ignore'] });
  const got = [];
  let buf = '';
  p.stdout.on('data', (d) => {
    buf += d;
    let i;
    while ((i = buf.indexOf('\n')) >= 0) { const l = buf.slice(0, i); buf = buf.slice(i + 1); if (l.trim()) got.push(JSON.parse(l)); }
  });
  const send = (m) => p.stdin.write(JSON.stringify({ jsonrpc: '2.0', ...m }) + '\n');
  const until = async (pred, ms = 15000) => {
    const end = Date.now() + ms;
    while (Date.now() < end) { const m = got.find(pred); if (m) return m; await new Promise((r) => setTimeout(r, 50)); }
    throw new Error(`sem resposta em ${ms} ms: ${JSON.stringify(got).slice(0, 300)}`);
  };
  const alert = () => appendFileSync(join(home, 'events.jsonl'), JSON.stringify({ seq: 1, at: new Date().toISOString(), type: 'email', tags: ['regra'], id: '#1', from: 'bia@orion.com', subject: 'Chegou pelo channel', preview: '' }) + '\n');
  return { send, until, alert, stop: () => p.kill() };
}

const INIT = { method: 'initialize', params: { protocolVersion: '2025-11-25', capabilities: {}, clientInfo: { name: 't', version: '1' } } };
const DISCOVER = { method: 'server/discover', params: { _meta: { 'io.modelcontextprotocol/protocolVersion': '2026-07-28', 'io.modelcontextprotocol/clientInfo': { name: 't', version: '1' }, 'io.modelcontextprotocol/clientCapabilities': {} } } };

async function legacySession(port, probeFirst) {
  const s = start(port);
  try {
    if (probeFirst) { s.send({ id: 1, ...DISCOVER }); const d = await s.until((m) => m.id === 1); assert.ok(d.result, JSON.stringify(d)); }
    s.send({ id: 2, ...INIT });
    const init = await s.until((m) => m.id === 2);
    assert.equal(init.result?.protocolVersion, '2025-11-25', JSON.stringify(init));
    assert.ok(init.result.capabilities.experimental?.['claude/channel'], 'channel declarado');
    s.send({ method: 'notifications/initialized' });
    s.send({ id: 3, method: 'tools/list', params: {} });
    assert.ok((await s.until((m) => m.id === 3)).result.tools.length >= 45);
    s.send({ id: 4, method: 'tools/call', params: { name: 'outlook_watch', arguments: {} } });
    const hint = JSON.parse((await s.until((m) => m.id === 4)).result.content[0].text).como_chegam;
    assert.match(hint, /protocolo 2025.*dangerously-load-development-channels/);
    assert.doesNotMatch(hint, /outlook_wait_events/);   // cliente sem segundo plano travaria nela
    s.alert();
    const push = await s.until((m) => m.method === 'notifications/claude/channel');
    assert.match(push.params.content, /Chegou pelo channel/);
  } finally { s.stop(); }
}

await t('cliente de 2025 (initialize direto): ferramentas e aviso pelo channel, sem --legacy', () => legacySession(47381, false));
await t('cliente que sonda server/discover e volta para o initialize: mesma coisa', () => legacySession(47382, true));

await t('outlook_plugins e o prompt criar_plugin respondem pelo protocolo, como o agente chama', async () => {
  const s = start(8797);
  try {
    s.send({ id: 2, ...INIT });
    await s.until((m) => m.id === 2);
    s.send({ method: 'notifications/initialized' });
    const call = async (id, args) => { s.send({ id, method: 'tools/call', params: { name: 'outlook_plugins', arguments: args } }); return (await s.until((m) => m.id === id)).result; };
    assert.match((await call(3, { acao: 'guia' })).content[0].text, /# Criar um plugin de aviso/);
    const saved = await call(4, { acao: 'gravar', nome: 'meu', arquivos: { 'plugin.json': JSON.stringify({ nome: 'meu', regras: [{ id: 'r', gatilho: { tipo: 'email' } }] }) } });
    assert.equal(saved.isError, undefined, saved.content[0].text);
    const list = JSON.parse((await call(5, { acao: 'listar' })).content[0].text);
    assert.equal(list.plugins.find((p) => p.nome === 'meu').ligado, false);
    assert.ok((await call(6, { acao: 'ver', nome: 'nao-existe' })).isError);
    s.send({ id: 7, method: 'prompts/get', params: { name: 'criar_plugin', arguments: { pedido: 'acompanhar um convite' } } });
    assert.match((await s.until((m) => m.id === 7)).result.messages[0].content.text, /Pedido: acompanhar um convite/);
  } finally { s.stop(); }
});

console.log(`TUDO OK (${n} grupos)`);
process.exit(0);
