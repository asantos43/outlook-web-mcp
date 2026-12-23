// Várias contas Microsoft no mesmo servidor. Não existe conta principal: com mais de uma conta cadastrada, toda chamada
// precisa dizer qual (argumento `account`, apelido #n que já guarda a conta, ou OUTLOOK_WEB_MCP_ACCOUNT na sessão).
// Sem nenhuma conta cadastrada, o servidor funciona como antes (conta única implícita, estado na pasta raiz).
//
// A conta da chamada viaja num AsyncLocalStorage: o código das ferramentas não precisa repassá-la; a ponte e os módulos
// de estado a leem de `currentAccount()`.
import { AsyncLocalStorage } from 'node:async_hooks';
import { existsSync, mkdirSync } from 'node:fs';
import { join } from 'node:path';
import { DIR, loadConfig, setAccounts } from './config.js';

const base = () => process.env.OUTLOOK_WEB_MCP_HOME || DIR;
// Endereço em que o navegador do MCP abre o Outlook, por tipo de conta.
export const START_URL = { corp: 'https://outlook.cloud.microsoft/mail/', pessoal: 'https://outlook.live.com/mail/' };

export const KINDS = ['corp', 'pessoal'];
const ID = /^[a-z0-9][a-z0-9_-]{0,31}$/;
const als = new AsyncLocalStorage();

export const isValidId = (id) => typeof id === 'string' && ID.test(id);

// Contas cadastradas em config.json (campo "contas": [{ id, tipo, perfil? }]). Entradas inválidas são recusadas com o motivo.
export function listAccounts(cfg = loadConfig()) {
  const raw = Array.isArray(cfg.contas) ? cfg.contas : [];
  const seen = new Set();
  return raw.map((c) => {
    if (!isValidId(c?.id)) throw new Error(`conta com id inválido em config.json: use letras minúsculas, números, "-" e "_" (até 32): ${JSON.stringify(c?.id)}`);
    if (seen.has(c.id)) throw new Error(`conta repetida em config.json: ${c.id}`);
    seen.add(c.id);
    const tipo = c.tipo || 'corp';
    if (!KINDS.includes(tipo)) throw new Error(`tipo de conta desconhecido (${c.id}): ${tipo} (use ${KINDS.join(' ou ')})`);
    return { id: c.id, tipo, perfil: c.perfil || join(base(), 'accounts', c.id, 'edge-profile'), url: START_URL[tipo] };
  });
}

// Qual conta vale para esta chamada. Ordem: argumento explícito, conta do apelido #n, conta fixada na sessão, conta única.
// Devolve null só no modo antigo (nenhuma conta cadastrada). Com várias contas e sem indicação, é erro (nunca "a primeira").
export function resolveAccount({ explicit, fromHandle, env = process.env.OUTLOOK_WEB_MCP_ACCOUNT, accounts = listAccounts() } = {}) {
  const ids = accounts.map((a) => a.id);
  const known = (id, de) => {
    if (!ids.length) throw new Error(`a conta "${id}" (${de}) não existe: nenhuma conta está cadastrada neste servidor`);
    if (!ids.includes(id)) throw new Error(`a conta "${id}" (${de}) não existe. Contas: ${ids.join(', ')}.`);
    return id;
  };
  const pinned = env && String(env).trim() ? String(env).trim() : null;
  if (pinned) known(pinned, 'fixada na sessão');
  if (explicit) {
    known(explicit, 'argumento account');
    if (pinned && explicit !== pinned) throw new Error(`esta sessão só pode usar a conta "${pinned}" (pediu "${explicit}")`);
    return explicit;
  }
  if (fromHandle) {
    known(fromHandle, 'apelido #n');
    if (pinned && fromHandle !== pinned) throw new Error(`este e-mail é da conta "${fromHandle}", mas a sessão só pode usar "${pinned}"`);
    return fromHandle;
  }
  if (pinned) return pinned;
  if (!ids.length) return null;
  if (ids.length === 1) return ids[0];
  throw new Error(`informe a conta (account): há ${ids.length} contas cadastradas e nenhuma é principal. Contas: ${ids.join(', ')}.`);
}

export const withAccount = (id, fn) => als.run({ account: id ?? null }, fn);
export const currentAccount = () => als.getStore()?.account ?? null;
export const inAccountContext = () => als.getStore() !== undefined;

// Pasta do estado da conta (apelidos, desfazer, corpus, vigia, assinaturas, backup...). Sem conta (modo antigo): a raiz.
export function accountDir(id = currentAccount()) {
  if (!id) return base();
  if (!isValidId(id)) throw new Error(`id de conta inválido: ${id}`);
  const dir = join(base(), 'accounts', id);
  mkdirSync(dir, { recursive: true });
  return dir;
}

// ---- cadastro (outlook_accounts): só o id e o tipo; a pasta do perfil é a padrão (um perfil personalizado se escreve em config.json à mão)
const rows = () => (loadConfig().contas || []).map((c) => ({ id: c.id, tipo: c.tipo || 'corp', ...(c.perfil ? { perfil: c.perfil } : {}) }));
export function describeAccounts() {
  return listAccounts().map((c) => ({ id: c.id, tipo: c.tipo, entrou: existsSync(c.perfil), perfil: c.perfil, pasta_de_dados: join(base(), 'accounts', c.id) }));
}
export function addAccount({ id, tipo = 'corp' }) {
  if (!isValidId(id)) throw new Error('id inválido: use letras minúsculas, números, "-" e "_" (até 32, começando por letra ou número)');
  if (!KINDS.includes(tipo)) throw new Error(`tipo desconhecido: ${tipo} (use ${KINDS.join(' ou ')})`);
  const cur = rows();
  if (cur.some((c) => c.id === id)) throw new Error(`a conta "${id}" já está cadastrada`);
  setAccounts([...cur, { id, tipo }]);
  return listAccounts().find((c) => c.id === id);
}
// tira só do cadastro: a pasta de dados e o login da conta ficam no disco (apague à mão se quiser)
export function removeAccount(id) {
  const cur = rows();
  if (!cur.some((c) => c.id === id)) throw new Error(`a conta "${id}" não está cadastrada`);
  setAccounts(cur.filter((c) => c.id !== id));
}
