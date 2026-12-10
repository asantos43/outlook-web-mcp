#!/usr/bin/env node
// Liga/desliga o hook de avisos (tools/alerts-hook.mjs, em SessionStart e UserPromptSubmit) nas configurações do Claude
// Code do usuário, mesclando com o que já existe (backup antes de gravar). Só mexe nas entradas que apontam para
// alerts-hook.mjs. Usa a forma exec (command + args, sem shell).
//
//   node tools/claude-hook.mjs install   [--settings <arquivo>] [--node <node.exe>] [--background-ms <ms>]
//   node tools/claude-hook.mjs uninstall [--settings <arquivo>]
//
// --background-ms: também define CLAUDE_CODE_MCP_AUTO_BACKGROUND_MS (depois de quanto tempo o Claude Code passa uma
// chamada MCP para segundo plano; vale para TODAS as ferramentas MCP).
import { copyFileSync, existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { homedir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const arg = (k) => { const i = process.argv.indexOf(`--${k}`); return i > 0 ? process.argv[i + 1] : undefined; };
const action = process.argv[2];
const file = resolve(arg('settings') || join(homedir(), '.claude', 'settings.json'));
const hookScript = join(dirname(fileURLToPath(import.meta.url)), 'alerts-hook.mjs').replace(/\\/g, '/');
const node = (arg('node') || process.execPath).replace(/\\/g, '/');
const MARK = 'alerts-hook.mjs';

if (!['install', 'uninstall'].includes(action)) { console.error('uso: install|uninstall [--settings arq] [--node exe] [--background-ms ms]'); process.exit(2); }
let s = {};
if (existsSync(file)) {
  const raw = readFileSync(file, 'utf8');
  try { s = raw.trim() ? JSON.parse(raw) : {}; } catch (e) { console.error(`não mexi: ${file} não é JSON válido (${e.message})`); process.exit(1); }
  copyFileSync(file, `${file}.bak-outlook-web-mcp`);
}
const ours = (h) => [h?.command, ...(h?.args || [])].some((x) => String(x || '').includes(MARK));
s.hooks = { ...(s.hooks || {}) };
for (const event of ['SessionStart', 'UserPromptSubmit']) {
  const groups = (s.hooks[event] || []).map((g) => ({ ...g, hooks: (g.hooks || []).filter((h) => !ours(h)) })).filter((g) => g.hooks.length);
  if (action === 'install') groups.push({ hooks: [{ type: 'command', command: node, args: [hookScript], timeout: 10 }] });
  if (groups.length) s.hooks[event] = groups; else delete s.hooks[event];
}
if (!Object.keys(s.hooks).length) delete s.hooks;
if (action === 'install' && arg('background-ms')) s.env = { ...(s.env || {}), CLAUDE_CODE_MCP_AUTO_BACKGROUND_MS: String(Number(arg('background-ms'))) };
if (action === 'uninstall' && s.env?.CLAUDE_CODE_MCP_AUTO_BACKGROUND_MS && arg('keep-env') == null) {
  delete s.env.CLAUDE_CODE_MCP_AUTO_BACKGROUND_MS; if (!Object.keys(s.env).length) delete s.env;
}
mkdirSync(dirname(file), { recursive: true });
writeFileSync(file, JSON.stringify(s, null, 2) + '\n');
console.log(`${action === 'install' ? 'hook de avisos ligado' : 'hook de avisos desligado'}: ${file}`);
