// Resultados das ferramentas: o completo vai para disco (results/R<n>.json) e a resposta ao agente é compacta.
// outlook_result lê pedaços (caminho, filtro, campos, página) e outlook_result_diff compara duas execuções.
import { existsSync, mkdirSync, readFileSync, readdirSync, writeFileSync, unlinkSync, statSync } from 'node:fs';
import { join } from 'node:path';
import { DIR } from './config.js';
import { currentAccount } from './accounts.js';

const RDIR = () => join(process.env.OUTLOOK_WEB_MCP_HOME || DIR, 'results');
const KEEP = 300;   // guarda os últimos N resultados

// argumentos que não mudam "o que" foi pedido (para achar a execução anterior equivalente)
const VOLATILE = new Set(['detail', 'package', 'package_dir', 'zip', 'xlsx', 'dir', 'confirm_token', 'offline', 'source', 'budget']);
// a conta entra na chave: a comparação com a execução anterior nunca cruza contas (a pasta de resultados é única)
export const resultKey = (tool, args = {}) => `${tool}${currentAccount() ? `@${currentAccount()}` : ''}|${JSON.stringify(Object.keys(args).filter((k) => !VOLATILE.has(k) && !k.startsWith('_') && args[k] != null).sort().map((k) => [k, args[k]]))}`;

function nextId() {
  const d = RDIR();
  mkdirSync(d, { recursive: true });
  const f = join(d, '_seq');
  const n = (existsSync(f) ? Number(readFileSync(f, 'utf8')) || 0 : 0) + 1;
  writeFileSync(f, String(n));
  return `R${n}`;
}

export function saveResult(tool, args, data) {
  const id = nextId();
  const rec = { id, tool, key: resultKey(tool, args), args: Object.fromEntries(Object.entries(args || {}).filter(([k]) => !k.startsWith('_') && k !== 'confirm_token')), at: new Date().toISOString(), data };
  writeFileSync(join(RDIR(), `${id}.json`), JSON.stringify(rec));
  prune();
  return id;
}

function list() {
  const d = RDIR();
  if (!existsSync(d)) return [];
  return readdirSync(d).filter((f) => /^R\d+\.json$/.test(f)).map((f) => Number(f.slice(1, -5))).sort((a, b) => a - b);
}
function prune() {
  const all = list();
  for (const n of all.slice(0, Math.max(0, all.length - KEEP))) try { unlinkSync(join(RDIR(), `R${n}.json`)); } catch { /* */ }
}

export function loadResult(id) {
  const all = list();
  if (!all.length) throw new Error('nenhum resultado guardado ainda');
  const n = !id || id === 'last' ? all[all.length - 1] : Number(String(id).replace(/^R/i, ''));
  const f = join(RDIR(), `R${n}.json`);
  if (!existsSync(f)) throw new Error(`resultado ${id} não encontrado (guardo os últimos ${KEEP})`);
  return JSON.parse(readFileSync(f, 'utf8'));
}

// execução anterior com a mesma chave (mesma ferramenta e mesmos filtros)
export function previousResult(rec) {
  const all = list().filter((n) => n < Number(rec.id.slice(1))).reverse();
  for (const n of all.slice(0, 80)) {
    try { const r = JSON.parse(readFileSync(join(RDIR(), `R${n}.json`), 'utf8')); if (r.key === rec.key) return r; } catch { /* */ }
  }
  return null;
}

export function listResults(limit = 20) {
  return list().reverse().slice(0, limit).map((n) => {
    const f = join(RDIR(), `R${n}.json`);
    try { const r = JSON.parse(readFileSync(f, 'utf8')); return { id: r.id, tool: r.tool, at: r.at, args: r.args, kb: Math.round(statSync(f).size / 1024) }; }
    catch { return { id: `R${n}` }; }
  });
}

// ---------------------------------------------------------------- compactação genérica
const ABS_PATH = /^(?:[A-Za-z]:[\\/]|\\\\|\/(?:Users|home|tmp)\/)/;
const base = (p) => p.split(/[\\/]/).filter(Boolean).slice(-2).join('/');

// Reduz qualquer JSON até caber em ~budget caracteres: corta textos longos, encurta caminhos absolutos,
// limita listas (com "_mais") e, se preciso, aperta tudo de novo. A versão completa fica no result_id.
export function compact(data, budget = 6000) {
  const steps = [[240, 30, 6], [160, 20, 5], [100, 12, 4], [70, 8, 3], [50, 5, 3], [40, 3, 2]];
  let out = data;
  for (const [maxStr, maxArr, maxDepth] of steps) {
    out = shrink(data, { maxStr, maxArr, maxDepth });
    if (JSON.stringify(out).length <= budget) return out;
  }
  return out;
}
function shrink(v, o, depth = 0) {
  if (typeof v === 'string') {
    if (ABS_PATH.test(v) && v.length > 40) return `…/${base(v)}`;
    return v.length > o.maxStr ? `${v.slice(0, o.maxStr - 1)}…` : v;
  }
  if (Array.isArray(v)) {
    if (depth >= o.maxDepth) return `[${v.length} itens]`;
    const head = v.slice(0, o.maxArr).map((x) => shrink(x, o, depth + 1));
    return v.length > o.maxArr ? [...head, { _mais: v.length - o.maxArr }] : head;
  }
  if (v && typeof v === 'object') {
    if (depth >= o.maxDepth) return `{${Object.keys(v).length} campos}`;
    const r = {};
    for (const [k, x] of Object.entries(v)) if (x !== undefined && x !== null && x !== '') r[k] = shrink(x, o, depth + 1);
    return r;
  }
  return v;
}

// ---------------------------------------------------------------- leitura por partes
// caminho: "boletos", "boletos[3]", "seguranca.suspeitos", "" (raiz)
export function getPath(data, path) {
  if (!path) return data;
  let cur = data;
  for (const part of String(path).match(/[^.[\]]+/g) || []) {
    if (cur == null) break;
    cur = Array.isArray(cur) && /^-?\d+$/.test(part) ? cur.at(Number(part)) : cur[part];
  }
  return cur;
}

// filtro: ["campo=valor", "campo~regex", "campo>10", "campo<10", "campo!=x", "campo?" (existe)]; campos com "." para aninhados
export function matchWhere(item, where = []) {
  return where.every((w) => {
    const m = /^([\w.[\]]+)\s*(!=|!~|!\?|>=|<=|=|~|>|<|\?)\s*(.*)$/.exec(w);
    if (!m) throw new Error(`filtro inválido: ${w} (use campo=valor, campo!=valor, campo~regex, campo!~regex, campo>n, campo? (preenchido), campo!? (vazio))`);
    const [, f, op, val] = m;
    const v = getPath(item, f);
    const s = v == null ? '' : typeof v === 'object' ? JSON.stringify(v) : String(v);
    switch (op) {
      case '?': return v != null && v !== '' && !(Array.isArray(v) && !v.length);
      case '!?': return !(v != null && v !== '' && !(Array.isArray(v) && !v.length));
      case '!~': return !new RegExp(val, 'i').test(s);
      case '=': return s.toLowerCase() === val.toLowerCase();
      case '!=': return s.toLowerCase() !== val.toLowerCase();
      case '~': return new RegExp(val, 'i').test(s);
      default: {
        const a = Number(v), b = Number(val);
        const [x, y] = Number.isFinite(a) && Number.isFinite(b) ? [a, b] : [s, val];
        return op === '>' ? x > y : op === '<' ? x < y : op === '>=' ? x >= y : x <= y;
      }
    }
  });
}

const pick = (o, fields) => (fields?.length && o && typeof o === 'object' ? Object.fromEntries(fields.map((f) => [f, getPath(o, f)]).filter(([, v]) => v !== undefined)) : o);

// tabela compacta: cabeçalho + uma linha por item, colunas separadas por " | "
export function asTable(rows, fields) {
  const cols = fields?.length ? fields : [...new Set(rows.flatMap((r) => (r && typeof r === 'object' ? Object.keys(r) : [])))].slice(0, 10);
  const cell = (v) => (v == null ? '' : typeof v === 'object' ? JSON.stringify(v) : String(v)).replace(/\s+/g, ' ').slice(0, 120);
  return [cols.join(' | '), ...rows.map((r) => cols.map((c) => cell(getPath(r, c))).join(' | '))].join('\n');
}

export function queryResult(rec, { path, where, fields, offset = 0, limit = 50, format, sort, budget = 12000, group_by, distinct, sum } = {}) {
  let v = getPath(rec.data, path);
  const meta = { result_id: rec.id, tool: rec.tool, at: rec.at, path: path || '' };
  if (!Array.isArray(v)) {
    if (v && typeof v === 'object' && !path) {
      // raiz: mapa do resultado (chaves, tipos e tamanhos) para escolher o caminho
      meta.keys = Object.fromEntries(Object.entries(v).map(([k, x]) => [k, Array.isArray(x) ? `lista[${x.length}]` : x && typeof x === 'object' ? `{${Object.keys(x).join(',').slice(0, 80)}}` : x]));
      return compact(meta, budget);
    }
    return compact({ ...meta, value: pick(v, fields) }, budget);
  }
  let rows = where?.length ? v.filter((x) => matchWhere(x, where)) : v;
  if (sort) {
    const desc = sort.startsWith('-'), f = sort.replace(/^[-+]/, '');
    rows = [...rows].sort((a, b) => { const x = getPath(a, f), y = getPath(b, f); return (x > y ? 1 : x < y ? -1 : 0) * (desc ? -1 : 1); });
  }
  // distinct: uma linha por valor dos campos (a primeira), com "_repetidos"
  if (distinct?.length) {
    const seen = new Map();
    for (const x of rows) { const k = JSON.stringify(distinct.map((f) => getPath(x, f))); if (seen.has(k)) seen.get(k)._repetidos++; else seen.set(k, { ...x, _repetidos: 0 }); }
    rows = [...seen.values()];
  }
  // group_by: tabela de contagem (e soma de "sum") por valor dos campos, da maior para a menor
  if (group_by?.length) {
    const g = new Map();
    for (const x of rows) {
      const key = group_by.map((f) => { const v = getPath(x, f); return v == null || v === '' ? '(vazio)' : typeof v === 'object' ? JSON.stringify(v) : String(v); });
      const k = JSON.stringify(key);
      if (!g.has(k)) g.set(k, { ...Object.fromEntries(group_by.map((f, i) => [f, key[i]])), n: 0, ...(sum ? { [`soma_${sum}`]: 0 } : {}) });
      const e = g.get(k); e.n++;
      if (sum) e[`soma_${sum}`] = Math.round((e[`soma_${sum}`] + (Number(getPath(x, sum)) || 0)) * 100) / 100;
    }
    const groups = [...g.values()].sort((p, q) => q.n - p.n);
    const pg = groups.slice(offset, offset + limit);
    const base = { ...meta, total: v.length, matched: rows.length, grupos: groups.length, offset, returned: pg.length, next_offset: offset + pg.length < groups.length ? offset + pg.length : undefined };
    return format === 'json' ? compact({ ...base, items: pg }, budget) : { ...base, table: asTable(pg, [...group_by, 'n', ...(sum ? [`soma_${sum}`] : [])]) };
  }
  const page = rows.slice(offset, offset + limit).map((x) => pick(x, fields));
  const out = { ...meta, total: v.length, matched: rows.length, offset, returned: page.length, next_offset: offset + page.length < rows.length ? offset + page.length : undefined };
  if (format === 'table') return { ...out, table: asTable(page, fields) };
  return compact({ ...out, items: page }, budget);
}

// ---------------------------------------------------------------- comparação entre execuções
const ID_FIELDS = ['linha_digitavel', 'email_id', 'id', 'cnpj', 'path', 'arquivo', 'key', 'nome'];
const itemKey = (x) => {
  if (!x || typeof x !== 'object') return JSON.stringify(x);
  for (const f of ID_FIELDS) if (x[f] != null && typeof x[f] !== 'object') return `${f}:${x[f]}`;
  return JSON.stringify([x.tipo, x.assunto ?? x.subject, x.recebido ?? x.received, x.texto ?? x.de ?? x.from]);
};
const label = (x) => (x && typeof x === 'object'
  ? [x.tipo, x.de ?? x.from ?? x.remetente, x.assunto ?? x.subject ?? x.texto, x.valor != null ? `R$ ${x.valor}` : null, x.vencimento].filter(Boolean).join(' · ').slice(0, 140)
  : String(x));
const flat = (o, pre = '', out = {}, depth = 0) => {
  if (o && typeof o === 'object' && !Array.isArray(o) && depth < 4) { for (const [k, v] of Object.entries(o)) flat(v, pre ? `${pre}.${k}` : k, out, depth + 1); }
  else out[pre] = Array.isArray(o) ? `lista[${o.length}]` : o;
  return out;
};

export function diffResults(a, b, { maxLines = 40 } = {}) {
  // a = anterior, b = atual
  const lines = [];
  const A = a.data || {}, B = b.data || {};
  const keys = [...new Set([...Object.keys(A), ...Object.keys(B)])];
  const counts = {};
  for (const k of keys) {
    const x = A[k], y = B[k];
    if (Array.isArray(x) || Array.isArray(y)) {
      const mx = new Map((x || []).map((i) => [itemKey(i), i])), my = new Map((y || []).map((i) => [itemKey(i), i]));
      const add = [...my.keys()].filter((q) => !mx.has(q)), del = [...mx.keys()].filter((q) => !my.has(q));
      const chg = [...my.keys()].filter((q) => mx.has(q) && JSON.stringify(mx.get(q)) !== JSON.stringify(my.get(q)));
      if (add.length || del.length || chg.length) counts[k] = { novos: add.length || undefined, sairam: del.length || undefined, mudaram: chg.length || undefined };
      for (const q of add) lines.push(`+ ${k}: ${label(my.get(q))}`);
      for (const q of del) lines.push(`- ${k}: ${label(mx.get(q))}`);
      for (const q of chg) {
        const fx = flat(mx.get(q)), fy = flat(my.get(q));
        const ch = [...new Set([...Object.keys(fx), ...Object.keys(fy)])].filter((f) => JSON.stringify(fx[f]) !== JSON.stringify(fy[f]))
          .slice(0, 4).map((f) => `${f}: ${short(fx[f])} → ${short(fy[f])}`);
        lines.push(`~ ${k}: ${label(my.get(q))} [${ch.join('; ')}]`);
      }
    } else {
      const fx = flat(x, k), fy = flat(y, k);
      for (const f of new Set([...Object.keys(fx), ...Object.keys(fy)])) {
        if (JSON.stringify(fx[f]) !== JSON.stringify(fy[f])) lines.push(`~ ${f}: ${short(fx[f])} → ${short(fy[f])}`);
      }
    }
  }
  return { de: a.id, para: b.id, iguais: !lines.length || undefined, contagem: Object.keys(counts).length ? counts : undefined,
    mudancas: lines.slice(0, maxLines), mais: lines.length > maxLines ? lines.length - maxLines : undefined };
}
const short = (v) => { const s = v === undefined ? '∅' : typeof v === 'object' ? JSON.stringify(v) : String(v); return s.length > 60 ? `${s.slice(0, 59)}…` : s; };
