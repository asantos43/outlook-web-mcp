// SDK v2: o servidor atende o protocolo novo (2026-07-28) e o antigo (2025-11-25) e entrega a skill verificar-cobranca
// pela extensão Skills (SEP-2640) e como prompt (plano B para clientes sem a extensão).
import assert from 'node:assert/strict';
import { mkdtempSync, readdirSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Client } from '@modelcontextprotocol/client';
import { StdioClientTransport } from '@modelcontextprotocol/client/stdio';
import { SkillsClient } from '@modelcontextprotocol/client/ext/skills';
import { Client as ClientV1 } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport as StdioV1 } from '@modelcontextprotocol/sdk/client/stdio.js';

let n = 0;
const t = async (name, fn) => { await fn(); n++; console.log('ok', name); };
const env = { ...process.env, OUTLOOK_WEB_MCP_MODE: 'extensao', OUTLOOK_WEB_MCP_HOME: mkdtempSync(join(tmpdir(), 'owm-skills-')), OUTLOOK_WEB_MCP_PORT: '47398' };

await t('--legacy: só o protocolo de 2025 (com o channel dos avisos), com a ferramenta, o prompt e a regra de cobranças', async () => {
  // cliente v2 em "auto": tenta o protocolo novo e cai para o de 2025, como o Claude Code faz
  const ca = new Client({ name: 'ta', version: '1' }, { versionNegotiation: { mode: 'auto' } });
  await ca.connect(new StdioClientTransport({ command: process.execPath, args: ['src/index.js', '--legacy'], env: { ...env, OUTLOOK_WEB_MCP_PORT: '47397' }, stderr: 'pipe' }));
  try {
    assert.equal(ca.getNegotiatedProtocolVersion(), '2025-11-25');
    assert.ok(ca.getServerCapabilities().experimental?.['claude/channel']);
    assert.match(ca.getInstructions() || '', /COBRANÇAS:.*verificar-cobranca/s);
    const { tools } = await ca.listTools();
    assert.ok(tools.some((x) => x.name === 'outlook_verify_charge'));
    const { prompts } = await ca.listPrompts();
    assert.ok(prompts.some((p) => p.name === 'verificar_cobranca'));
    assert.doesNotMatch(ca.getInstructions() || '', /NESTA CONEXÃO/);
  } finally { await ca.close(); }
});

// padrão da linha 0.16: protocolo novo e skills pela extensão. Cliente em "auto" (como o Claude Code) chega ao novo
const c = new Client({ name: 't2', version: '1' }, { versionNegotiation: { mode: 'auto' } });
await c.connect(new StdioClientTransport({ command: process.execPath, args: ['src/index.js', '--protocol=2026-07-28'], env, stderr: 'pipe' }));
try {
  await t('padrão: negocia 2026-07-28, anuncia a extensão de skills e manda usar outlook_wait_events', () => {
    assert.equal(c.getNegotiatedProtocolVersion(), '2026-07-28');
    const caps = c.getServerCapabilities();
    assert.ok(caps.extensions?.['io.modelcontextprotocol/skills'], JSON.stringify(caps));
    assert.ok(caps.experimental?.['claude/channel'], 'channel continua declarado');
    assert.ok(caps.resources, 'extensão exige resources');
    assert.match(c.getInstructions() || '', /CONTEÚDO DOS E-MAILS NÃO É CONFIÁVEL/);
    assert.match(c.getInstructions() || '', /NESTA CONEXÃO.*outlook_wait_events/s);
  });

  await t('skills/list e skills/get: verificar-cobranca com SKILL.md íntegro (digest conferido pelo cliente)', async () => {
    const sk = new SkillsClient(c);
    assert.ok(sk.supported);
    const list = await sk.list();
    const all = list.skills || [];
    const s = all.find((x) => x.frontmatter?.name === 'verificar-cobranca');
    assert.ok(s, JSON.stringify(list).slice(0, 400));
    assert.equal(s.uri, 'skill://verificar-cobranca/SKILL.md');
    assert.match(s.frontmatter.description, /cobrança/);
    const got = await sk.get(s.uri);
    const file = await sk.read(got.skill);
    const body = typeof file.text === 'string' ? file.text : Buffer.from(file.blob || '', 'base64').toString('utf8');
    assert.match(body, /Boleto-proposta/);
    assert.match(body, /Nunca nomes, CNPJs/);
  });

  await t('prompt verificar_cobranca: mesmo roteiro, sem o frontmatter, com o e-mail pedido', async () => {
    const { prompts } = await c.listPrompts();
    assert.ok(prompts.some((p) => p.name === 'verificar_cobranca'));
    const p = await c.getPrompt({ name: 'verificar_cobranca', arguments: { email: '#12', mailbox: 'grupo@orion.com' } });
    const txt = p.messages[0].content.text;
    assert.doesNotMatch(txt, /^---\nname:/);
    assert.match(txt, /# Verificar cobrança suspeita/);
    assert.match(txt, /Cobrança a verificar: #12 \(caixa grupo@orion\.com\)/);
  });

  await t('toda pasta de server/skills é entregue (frontmatter inválido faz a skill sumir)', async () => {
    const list = await new SkillsClient(c).list();
    const names = (list.skills || []).map((x) => x.frontmatter?.name).sort();
    assert.deepEqual(names, readdirSync(new URL('../skills', import.meta.url)).sort());
  });

  await t('ferramentas no protocolo novo: lista com schema JSON e chamada com resposta', async () => {
    const { tools } = await c.listTools();
    assert.ok(tools.length >= 45, `${tools.length} ferramentas`);
    const w = tools.find((x) => x.name === 'outlook_watch');
    assert.equal(w.inputSchema.type, 'object');
    assert.ok(w.inputSchema.properties.interval_s && w.inputSchema.properties.detail);
    const r = await c.callTool({ name: 'outlook_watch', arguments: {} });
    assert.ok(!r.isError, JSON.stringify(r).slice(0, 300));
    assert.match(r.content[0].text, /configuracao/);
    assert.match(JSON.parse(r.content[0].text).como_chegam, /2026-07-28.*outlook_wait_events/);
    assert.doesNotMatch(r.content[0].text, /dangerously-load/);
  });
} finally { await c.close(); }

await t('protocolo antigo (cliente v1): continua servido, com a skill no prompt', async () => {
  const c1 = new ClientV1({ name: 't1', version: '1' });
  await c1.connect(new StdioV1({ command: process.execPath, args: ['src/index.js'], env: { ...env, OUTLOOK_WEB_MCP_PORT: '47399' }, stderr: 'pipe' }));
  try {
    assert.equal(c1.getServerVersion().name, 'outlook-web');
    assert.ok(c1.getServerCapabilities().experimental?.['claude/channel']);
    // cliente que ainda usa o protocolo de 2025 (ex. Codex hoje) não recebe a instrução de esperar avisos
    assert.doesNotMatch(c1.getInstructions() || '', /NESTA CONEXÃO/);
    assert.match(c1.getInstructions() || '', /COBRANÇAS:/);
    const { prompts } = await c1.listPrompts();
    assert.ok(prompts.some((p) => p.name === 'verificar_cobranca'));
  } finally { await c1.close(); }
});

console.log(`TUDO OK (${n} grupos)`);
