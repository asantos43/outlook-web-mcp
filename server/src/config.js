// Configuração local: porta da ponte e token de pareamento, em ~/.outlook-web-mcp/config.json.
// O token só serve para a extensão (e outras instâncias deste servidor) provarem que são deste usuário.
import { randomBytes } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { homedir } from 'node:os';
import { join } from 'node:path';

export const EXTENSION_ID = 'pjfopfpmdjhagemebnkhfpfojehhenjf';   // ID fixo (chave em extension/manifest.json)
export const DIR = process.env.OUTLOOK_WEB_MCP_HOME || join(homedir(), '.outlook-web-mcp');
export const FILE = join(DIR, 'config.json');

export function loadConfig() {
  let cfg = {};
  if (existsSync(FILE)) {
    try { cfg = JSON.parse(readFileSync(FILE, 'utf8')); } catch { cfg = {}; }
  }
  let changed = false;
  if (!cfg.port) { cfg.port = 47321; changed = true; }
  if (!cfg.token || String(cfg.token).length < 32) { cfg.token = randomBytes(24).toString('base64url'); changed = true; }
  if (!Array.isArray(cfg.extension_ids) || !cfg.extension_ids.length) { cfg.extension_ids = [EXTENSION_ID]; changed = true; }
  if (changed) save(cfg);
  if (process.env.OUTLOOK_WEB_MCP_PORT) cfg.port = Number(process.env.OUTLOOK_WEB_MCP_PORT);
  const modo = process.env.OUTLOOK_WEB_MCP_MODE || cfg.modo;
  cfg.modo = MODES.includes(modo) ? modo : 'navegador';
  return cfg;
}

// Como o Outlook Web é alcançado: por um navegador que o próprio servidor controla (padrão) ou pela extensão.
export const MODES = ['navegador', 'extensao'];
function save(cfg) {
  mkdirSync(DIR, { recursive: true });
  writeFileSync(FILE, JSON.stringify(cfg, null, 2), { mode: 0o600 });
}
// grava a lista de contas (accounts.js valida); o resto do config.json fica como está
export function setAccounts(contas) {
  loadConfig();
  save({ ...JSON.parse(readFileSync(FILE, 'utf8')), contas });
}
export function setMode(modo) {
  if (!MODES.includes(modo)) throw new Error(`modo desconhecido: ${modo} (use ${MODES.join(' ou ')})`);
  loadConfig();
  save({ ...JSON.parse(readFileSync(FILE, 'utf8')), modo });
}
