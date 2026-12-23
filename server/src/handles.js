// IDs curtos ("#12") para os ids longos do Outlook (≈150 caracteres cada): as respostas das ferramentas trocam o id
// pelo apelido e todas as ferramentas aceitam o apelido de volta. O mapa fica em disco (sobrevive a /mcp).
import { existsSync, mkdirSync, readFileSync, writeFileSync, renameSync } from 'node:fs';
import { join } from 'node:path';
import { DIR } from './config.js';
import { currentAccount } from './accounts.js';

const FILE = () => join(process.env.OUTLOOK_WEB_MCP_HOME || DIR, 'handles.json');
let state = null, dirty = false, timer = null;

function load() {
  if (state) return state;
  state = { next: 1, items: [] };   // items[n] = [id, mailbox|null, conta|null]; os números são únicos entre contas
  try { if (existsSync(FILE())) state = JSON.parse(readFileSync(FILE(), 'utf8')); } catch { /* recomeça */ }
  state.byId = new Map();
  state.items.forEach((x, n) => { if (x) state.byId.set(x[0], n); });
  return state;
}
function save() {
  dirty = true;
  if (timer) return;
  timer = setTimeout(flushHandles, 300);
  timer.unref?.();
}
export function flushHandles() {
  clearTimeout(timer); timer = null;
  if (!dirty || !state) return;
  dirty = false;
  const f = FILE();
  mkdirSync(join(f, '..'), { recursive: true });
  writeFileSync(`${f}.tmp`, JSON.stringify({ next: state.next, items: state.items }));
  renameSync(`${f}.tmp`, f);
}
process.on('exit', flushHandles);

const LONG = (s) => typeof s === 'string' && s.length >= 40 && /^[A-Za-z0-9+/=_-]+$/.test(s);

// id longo → "#n" (cria se não existir). mailbox: caixa onde o e-mail está (null = a do usuário).
// A conta é a da chamada em curso (accounts.js): o apelido guarda de qual conta é o e-mail.
export function toHandle(id, mailbox) {
  if (!LONG(id)) return id;
  const s = load();
  const conta = currentAccount();
  let n = s.byId.get(id);
  if (n == null) {
    n = s.next++;
    s.items[n] = [id, mailbox || null, conta || null];
    s.byId.set(id, n);
    save();
  } else {
    let changed = false;
    if (mailbox && !s.items[n][1]) { s.items[n][1] = mailbox; changed = true; }
    if (conta && !s.items[n][2]) { s.items[n][2] = conta; changed = true; }
    if (changed) save();
  }
  return `#${n}`;
}

const HANDLE = /^#?(\d{1,9})$/;
export const isHandle = (v) => typeof v === 'string' && /^#\d{1,9}$/.test(v.trim());

// "#n" → { id, mailbox }; id longo → { id }; outra coisa → null
export function fromHandle(v) {
  if (typeof v !== 'string') return null;
  const m = HANDLE.exec(v.trim());
  if (!m || !v.trim().startsWith('#')) return LONG(v) ? { id: v } : null;
  const x = load().items[Number(m[1])];
  if (!x) throw new Error(`apelido desconhecido: ${v} (use um id ou um apelido devolvido por uma ferramenta)`);
  return { id: x[0], mailbox: x[1] || undefined, ...(x[2] ? { account: x[2] } : {}) };
}

// Argumentos das ferramentas: troca apelidos pelos ids e completa a caixa quando ela não foi informada.
const ID_KEYS = ['id', 'message_id', 'email_id', 'reply_to_id', 'forward_id', 'draft_id'];
export function resolveArgs(a) {
  if (!a || typeof a !== 'object') return a;
  const out = { ...a };
  let mb;
  const accounts = new Set();
  for (const k of ID_KEYS) {
    if (!isHandle(out[k])) continue;
    const h = fromHandle(out[k]); out[k] = h.id; mb ??= h.mailbox; if (h.account) accounts.add(h.account);
  }
  if (Array.isArray(out.ids)) out.ids = out.ids.map((v) => { if (!isHandle(v)) return v; const h = fromHandle(v); mb ??= h.mailbox; if (h.account) accounts.add(h.account); return h.id; });
  if (Array.isArray(out.items)) out.items = out.items.map((v) => { if (!isHandle(v)) return v; const h = fromHandle(v); if (h.account) accounts.add(h.account); return h.id; });
  // e-mails de contas diferentes numa mesma chamada: recusa (nada é misturado entre contas)
  if (accounts.size > 1) throw new Error(`os apelidos são de contas diferentes (${[...accounts].join(', ')}): faça uma chamada por conta`);
  if (accounts.size === 1) out._account_from_handle = [...accounts][0];
  // o grupo do e-mail vale só se a ferramenta tem "mailbox" e o usuário não escolheu outra
  if (mb && out.mailbox == null && !out.source_mailbox) out._mailbox_from_handle = mb;
  return out;
}

// Respostas: troca ids de e-mail pelos apelidos. Só em objetos com cara de e-mail (id + assunto/recebido/remetente)
// e nos campos email_id/ids; ids de pasta e de anexo ficam como estão.
export function shortenIds(obj, mailbox) {
  const walk = (v, mb) => {
    if (Array.isArray(v)) return v.map((x) => walk(x, mb));
    if (!v || typeof v !== 'object') return v;
    const o = {};
    const here = typeof v.mailbox === 'string' && v.mailbox.includes('@') ? v.mailbox : mb;
    const mailish = 'subject' in v || 'assunto' in v || 'received' in v || 'recebido' in v || 'from' in v || 'de' in v;
    for (const [k, x] of Object.entries(v)) {
      if ((k === 'id' && mailish) || k === 'email_id' || k === 'draft_id') o[k] = toHandle(x, here);
      else if ((k === 'ids' || k === 'email_ids') && Array.isArray(x)) o[k] = x.map((y) => toHandle(y, here));
      else o[k] = walk(x, here);
    }
    return o;
  };
  return walk(obj, mailbox);
}

export function _resetHandlesForTests() { state = null; dirty = false; clearTimeout(timer); timer = null; }
