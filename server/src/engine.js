// Núcleo dos plugins de aviso: carrega, monta os fatos sob demanda, avalia condições e junta os vereditos.
// Não conhece assunto nenhum (um teste confere): o que importa e como se diz vem dos plugins. Contrato em
// docs/desenho-plugins.md.
import { existsSync, mkdirSync, readdirSync, readFileSync, renameSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { dirname, join, sep } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { DIR } from './config.js';
import { accountDir } from './accounts.js';
import { isClock, validDays } from './clock.js';

export const BUILTIN_DIR = fileURLToPath(new URL('../plugins', import.meta.url));
export const userDir = () => join(DIR, 'plugins');

// O que o núcleo sabe disparar. Um gatilho fora desta lista é erro (e não um aviso que nunca chega).
export const TRIGGERS = ['email', 'agenda:antes', 'agenda:convite', 'agenda:mudanca', 'horario', 'ausencia', 'demora'];
const triggerName = (g) => (g.tipo === 'agenda' ? `agenda:${g.momento}` : g.tipo);

const low = (s) => String(s ?? '').toLowerCase();
const present = (v) => v !== undefined && v !== null && v !== '' && !(Array.isArray(v) && !v.length);

export const OPS = {
  igual: (v, x) => v === x || (present(v) && low(v) === low(x)),
  contem: (v, x) => low(v).includes(low(x)),
  regex: (v, x) => new RegExp(x, 'i').test(String(v ?? '')),
  maior: (v, x) => present(v) && Number(v) > Number(x),
  minimo: (v, x) => present(v) && Number(v) >= Number(x),
  menor: (v, x) => present(v) && Number(v) < Number(x),
  existe: (v, x) => present(v) === !!x,
};

// valor literal ou { "param": "nome" }
export const valueOf = (x, params = {}) => (x && typeof x === 'object' && 'param' in x ? params[x.param] : x);

export async function matches(cond, fact, params = {}) {
  if (!cond) return true;
  if (cond.todos) { for (const c of cond.todos) if (!(await matches(c, fact, params))) return false; return true; }
  if (cond.algum) { for (const c of cond.algum) if (await matches(c, fact, params)) return true; return false; }
  if (cond.nao) return !(await matches(cond.nao, fact, params));
  const op = Object.keys(OPS).find((k) => k in cond);
  if (!cond.fato || !op) throw new Error(`condição inválida: ${JSON.stringify(cond)}`);
  return OPS[op](await fact(cond.fato), valueOf(cond[op], params));
}

// Fatos de um item: os do núcleo (base) e os criados por plugins (extratores, calculados uma vez e só se pedidos).
// Um campo que é função só é calculado quando alguém o pede.
export function makeFacts(base, plugins, ctxFor) {
  const groups = new Map(), values = new Map();
  const extractors = new Map();
  for (const p of plugins) for (const [name, fn] of Object.entries(p.fatos || {})) extractors.set(name, { fn, plugin: p });
  const memo = (map, key, make) => { if (!map.has(key)) map.set(key, Promise.resolve().then(make)); return map.get(key); };
  return async function fact(path) {
    const [group, ...rest] = String(path).split('.');
    let value;
    if (group in base) value = base[group];
    else {
      const x = extractors.get(group);
      if (!x) throw new Error(`fato desconhecido: ${path}`);
      value = await memo(groups, group, () => x.fn(ctxFor(x.plugin)));
    }
    let at = group;
    for (const key of rest) {
      at += `.${key}`;
      value = value?.[key];
      if (typeof value === 'function') { const f = value; value = await memo(values, at, () => f()); }
    }
    return value;
  };
}

const FILTERS = {
  reais: (v) => Number(v).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
  data: (v) => String(v).slice(0, 10).split('-').reverse().join('/'),
};
// "texto {fato|filtro}": se algum fato não existir, a linha inteira é omitida
export async function render(template, fact) {
  if (!template) return null;
  const parts = String(template).split(/(\{[^{}]+\})/);
  const out = [];
  for (const part of parts) {
    const m = /^\{([^{}|]+)(?:\|([a-z]+))?\}$/.exec(part);
    if (!m) { out.push(part); continue; }
    const v = await fact(m[1]);
    if (!present(v)) return null;
    out.push(m[2] ? FILTERS[m[2]](v) : String(v));
  }
  return out.join('') || null;
}

const ACTIONS = new Set(['ignorar', 'avisar', 'destacar']);
// gatilhos por tempo: o que falta ou está mal escrito é erro ao gravar, não um aviso que nunca chega
function validateTime(r, params) {
  const g = r.gatilho, v = (x) => valueOf(x, params), need = (ok, what) => { if (!ok) throw new Error(`regra ${r.id}: "${g.tipo}" precisa de ${what}`); };
  if (g.tipo === 'horario') need(isClock(v(g.hora)), '"gatilho.hora" ("HH:MM")');
  if (g.tipo === 'ausencia') {
    need(g.esperado, '"gatilho.esperado" (condição que reconhece o que deve chegar)');
    need(isClock(v(g.ate)), '"gatilho.ate" ("HH:MM")');
    need(g.desde === undefined || isClock(v(g.desde)), '"gatilho.desde" no formato "HH:MM"');
  }
  if (g.tipo === 'horario' || g.tipo === 'ausencia') need(validDays(v(g.dias)), '"gatilho.dias": "todos", "uteis" ou lista como ["segunda","sexta"]');
  if (g.tipo === 'demora') {
    need(Number(v(g.horas)) > 0, '"gatilho.horas" (número maior que zero)');
    need(r.condicao, '"condicao" dizendo de quem se espera resposta (ex.: email.de). Sem ela, boletins e propaganda entrariam todos');
  }
}
function validate(p) {
  if (!Array.isArray(p.regras)) throw new Error('plugin.json precisa de "regras" (lista)');
  for (const r of p.regras) {
    if (!r.id || !r.gatilho?.tipo) throw new Error('cada regra precisa de "id" e "gatilho.tipo"');
    if (!TRIGGERS.includes(triggerName(r.gatilho))) throw new Error(`regra ${r.id}: gatilho "${triggerName(r.gatilho)}" não existe (há: ${TRIGGERS.join(', ')})`);
    if (r.gatilho.momento === 'mudanca' && !r.gatilho.acompanhar) throw new Error(`regra ${r.id}: "mudanca" precisa de "gatilho.acompanhar" (condição que escolhe os compromissos)`);
    validateTime(r, p.parametros);
    if (!ACTIONS.has(r.resultado?.acao || 'avisar')) throw new Error(`regra ${r.id}: ação desconhecida "${r.resultado.acao}"`);
    if (r.validador && !p.validadores?.[r.validador]) throw new Error(`regra ${r.id}: validador "${r.validador}" não existe no plugin.js`);
  }
}

// Plugins de fábrica e do usuário; um do usuário com o mesmo nome substitui o de fábrica. Um plugin quebrado vem com "erro".
export async function loadPlugins(dirs = [BUILTIN_DIR, userDir()]) {
  const byName = new Map();
  for (const dir of dirs) {
    if (!existsSync(dir)) continue;
    for (const entry of readdirSync(dir)) {
      const manifest = join(dir, entry, 'plugin.json');
      if (!existsSync(manifest)) continue;
      let p = { nome: entry };
      let base = byName.get(entry);   // pela pasta: vale mesmo se o plugin.json estiver ilegível
      try {
        const own = JSON.parse(readFileSync(manifest, 'utf8'));
        base = byName.get(own.nome || entry);   // mesmo nome de um já carregado (o de fábrica): parte dele
        const { dir: _d, origem: _o, fatos: _f, validadores: _v, erro: _e, ...inherited } = base || {};
        p = { nome: entry, ...inherited, ...own };
        const code = join(dir, entry, 'plugin.js');
        // a data do arquivo no endereço faz o Node reler um plugin.js alterado sem reiniciar o servidor
        const mod = existsSync(code) ? await import(`${pathToFileURL(code).href}?v=${statSync(code).mtimeMs}`) : {};
        // o código de fábrica continua valendo; o plugin.js do usuário acrescenta ou troca o que quiser
        Object.assign(p, { fatos: { ...base?.fatos, ...mod.fatos }, validadores: { ...base?.validadores, ...mod.validadores } });
        validate(p);
      } catch (e) {
        // a versão do usuário de um plugin de fábrica quebrou: o de fábrica continua valendo, com o erro à mostra
        p = base ? { ...base, erro: `sua versão tem erro, valendo a de fábrica: ${e.message}` } : { nome: p.nome || entry, erro: e.message, regras: [], fatos: {}, validadores: {} };
      }
      p.dir = join(dir, entry);
      p.origem = dir === BUILTIN_DIR ? 'fabrica' : 'usuario';
      if (base && !p.erro) p.substitui_fabrica = true;
      byName.set(p.nome, p);
    }
  }
  return [...byName.values()].sort((a, b) => (a.ordem ?? 100) - (b.ordem ?? 100) || a.nome.localeCompare(b.nome));
}

// Ligado e parâmetros: padrões do plugin < chaves antigas do watch.json (compat) < watch.json plugins.<nome>
export function settingsOf(plugin, cfg = {}) {
  const own = cfg.plugins?.[plugin.nome] || {};
  const compat = plugin.compat || {};
  const ligado = own.ligado ?? (compat.ligado ? cfg[compat.ligado] : undefined) ?? plugin.ligado ?? true;
  const parametros = { ...(plugin.parametros || {}) };
  for (const [name, key] of Object.entries(compat.parametros || {})) if (cfg[key] !== undefined) parametros[name] = cfg[key];
  return { ligado: !!ligado, parametros: { ...parametros, ...own.parametros } };
}

// regras ativas de um gatilho, com os parâmetros de cada plugin
export function rulesFor(plugins, cfg, tipo, momento) {
  const out = [];
  for (const plugin of plugins) {
    const s = settingsOf(plugin, cfg);
    if (!s.ligado) continue;
    for (const rule of plugin.regras) {
      if (rule.gatilho.tipo !== tipo || (momento && rule.gatilho.momento !== momento)) continue;
      if (rule.ligada !== undefined && !valueOf(rule.ligada, s.parametros)) continue;
      out.push({ plugin, rule, params: s.parametros });
    }
  }
  return out;
}

// Avalia as regras sobre um item. fact: de makeFacts. Devolve { vereditos, erros }.
export async function evaluate({ rules, fact, ctxFor }) {
  const vereditos = [], erros = [];
  for (const { plugin, rule, params } of rules) {
    try {
      if (!(await matches(rule.condicao, fact, params))) continue;
      let extra = {};
      if (rule.validador) {
        extra = await plugin.validadores[rule.validador](ctxFor(plugin));
        if (!extra) continue;
      }
      const res = rule.resultado || {};
      const linhas = [];
      for (const t of res.linhas || []) { const line = await render(t, fact); if (line) linhas.push(line); }
      const dados = {};
      for (const [field, path] of Object.entries(res.anexar || {})) { const v = await fact(path); if (present(v)) dados[field] = v; }
      vereditos.push({ plugin: plugin.nome, regra: rule.id, acao: res.acao || 'avisar', etiqueta: res.etiqueta,
        titulo: extra.titulo || (await render(res.titulo, fact)) || undefined, linhas: [...linhas, ...(extra.linhas || [])],
        chave: (await render(res.chave, fact)) || undefined, dados });
    } catch (e) { erros.push({ plugin: plugin.nome, regra: rule.id, erro: String(e.message || e).slice(0, 300) }); }
  }
  // "ignorar" cala só o próprio plugin
  const muted = new Set(vereditos.filter((v) => v.acao === 'ignorar').map((v) => v.plugin));
  return { vereditos: vereditos.filter((v) => !muted.has(v.plugin)), erros };
}

// memória de cada plugin (um JSON em ~/.outlook-web-mcp/plugin-data)
export function memoryOf(name) {
  const file = join(accountDir(), 'plugin-data', `${String(name).replace(/[^\w.-]/g, '_')}.json`);   // memória do plugin: por conta
  const read = () => { try { return JSON.parse(readFileSync(file, 'utf8')); } catch { return {}; } };
  return {
    ler: (key) => read()[key],
    gravar: (key, value) => { const all = read(); all[key] = value; mkdirSync(join(accountDir(), 'plugin-data'), { recursive: true }); writeFileSync(file, JSON.stringify(all)); },
  };
}

// muda quando algum arquivo dos plugins do usuário muda: o vigia recarrega
export function userStamp(dir = userDir()) {
  if (!existsSync(dir)) return '';
  return readdirSync(dir, { recursive: true }).map(String).sort().map((f) => { try { return `${f}:${statSync(join(dir, f)).mtimeMs}`; } catch { return f; } }).join('|');
}

// Exemplos (exemplos/*.json): { gatilho, fatos, espera: "avisa" | "nao_avisa" }. Os fatos dados substituem os calculados,
// então o exemplo testa as regras e validadores sem Outlook.
export async function runExamples(plugin, others = []) {
  const dir = join(plugin.dir, 'exemplos');
  if (!existsSync(dir)) return [];
  const out = [];
  for (const file of readdirSync(dir).filter((f) => f.endsWith('.json')).sort()) {
    try {
      const x = JSON.parse(readFileSync(join(dir, file), 'utf8'));
      const trigger = x.gatilho || 'email';
      const params = { ...(plugin.parametros || {}), ...x.parametros };
      const rules = plugin.regras.filter((r) => triggerName(r.gatilho) === trigger && (r.ligada === undefined || valueOf(r.ligada, params)))
        .map((rule) => ({ plugin, rule, params }));
      const memory = new Map(Object.entries(x.memoria || {}));
      let fact;
      const ctxFor = () => ({ item: x.item || {}, mailbox: null, parametros: params, usuario: x.fatos?.usuario || {}, servicos: {},
        ponte: { request: () => Promise.reject(new Error('um exemplo não acessa o Outlook: ponha o fato em "fatos"')) },
        memoria: { ler: (k) => memory.get(k), gravar: (k, v) => memory.set(k, v) }, fato: (p) => fact(p), log: () => {}, falha: (e) => { throw e; } });
      fact = makeFacts({ marcas: {}, ...x.fatos }, [...others, plugin], ctxFor);
      let chosen = rules;
      if (trigger === 'agenda:mudanca') {   // como no vigia: só os compromissos que a regra acompanha
        chosen = [];
        for (const x2 of rules) if (await matches(x2.rule.gatilho.acompanhar, fact, params)) chosen.push(x2);
      }
      if (trigger === 'ausencia' && x.fatos?.email) {   // o e-mail do exemplo é o que chegou: se é o esperado, não há aviso
        const missing = [];
        for (const x2 of chosen) if (!(await matches(x2.rule.gatilho.esperado, fact, params))) missing.push(x2);
        chosen = missing;
      }
      const r = await evaluate({ rules: chosen, fact, ctxFor });
      const got = r.vereditos.length ? 'avisa' : 'nao_avisa';
      out.push({ exemplo: file, espera: x.espera, obteve: got, ok: !r.erros.length && got === x.espera, erro: r.erros[0]?.erro,
        aviso: r.vereditos.length ? r.vereditos.flatMap((v) => [v.titulo, ...v.linhas].filter(Boolean)) : undefined });
    } catch (e) { out.push({ exemplo: file, ok: false, erro: e.message }); }
  }
  return out;
}

const NAME = /^[a-z0-9][a-z0-9-]{1,40}$/;
const FILE = /^(plugin\.json|plugin\.js|SKILL\.md|exemplos\/[\w.-]+\.json)$/;
const pluginFiles = (dir) => (existsSync(dir) ? Object.fromEntries(readdirSync(dir, { recursive: true }).map(String)
  .filter((f) => statSync(join(dir, f)).isFile()).map((f) => [f.split(sep).join('/'), readFileSync(join(dir, f), 'utf8')])) : {});

// Monta o plugin numa pasta ao lado, com o que já existe mais o que veio, carrega e entrega a "use". Nada do que está
// valendo é tocado; a pasta some no fim (a menos que "use" a tenha movido).
export async function withDraft(name, files, use) {
  if (!NAME.test(name)) throw new Error('nome do plugin: letras minúsculas, números e hífen');
  for (const f of Object.keys(files)) if (!FILE.test(f)) throw new Error(`arquivo não permitido: ${f} (use plugin.json, plugin.js, SKILL.md, exemplos/*.json)`);
  const root = join(DIR, 'plugins-novos', `${process.pid}-${Date.now().toString(36)}`), tmp = join(root, name);
  const all = { ...pluginFiles(join(userDir(), name)), ...files };   // o que não for enviado é mantido
  if (!all['plugin.json']) throw new Error('falta plugin.json');
  try {
    for (const [f, content] of Object.entries(all)) { mkdirSync(dirname(join(tmp, f)), { recursive: true }); writeFileSync(join(tmp, f), content); }
    const factory = await loadPlugins([BUILTIN_DIR]);
    const plugin = (await loadPlugins([BUILTIN_DIR, root])).find((p) => p.dir === tmp);
    if (!plugin) throw new Error(`o "nome" no plugin.json deve ser "${name}"`);
    if (plugin.erro) throw new Error(plugin.erro);
    if (plugin.nome !== name) throw new Error(`o "nome" no plugin.json ("${plugin.nome}") deve ser "${name}"`);
    return await use({ plugin, tmp, others: factory.filter((p) => p.nome !== name), files: all });
  } finally { rmSync(root, { recursive: true, force: true }); }
}

// Grava um plugin do usuário: só substitui o que está valendo depois de carregar sem erro.
export const savePlugin = (name, files) => withDraft(name, files, async ({ plugin, tmp, others, files: all }) => {
  const target = join(userDir(), name);
  const examples = await runExamples(plugin, others);
  mkdirSync(userDir(), { recursive: true });
  const old = `${tmp}.anterior`;   // o que valia só é descartado depois de o novo estar no lugar
  if (existsSync(target)) renameSync(target, old);
  try { renameSync(tmp, target); }
  catch (e) { if (existsSync(old)) renameSync(old, target); throw e; }
  return { pasta: target, regras: plugin.regras.map((r) => `${r.id} (${triggerName(r.gatilho)})`), tem_codigo: !!all['plugin.js'],
    substitui_fabrica: plugin.substitui_fabrica, exemplos: examples };
});

// Os passos que o usuário quer que o agente execute quando o plugin avisar (SKILL.md na pasta do plugin; a do usuário
// vale sobre a de fábrica). Lidos na hora da entrega: uma mudança vale no aviso seguinte.
const MAX_STEPS = 6000;
export function instructionsOf(name) {
  if (!NAME.test(String(name))) return undefined;
  for (const dir of [userDir(), BUILTIN_DIR]) {
    const file = join(dir, name, 'SKILL.md');
    if (!existsSync(file)) continue;
    let text = readFileSync(file, 'utf8').trim();
    if (text.startsWith('---')) { const end = text.indexOf('---', 3); if (end > 0) text = text.slice(end + 3).trim(); }
    return text.length > MAX_STEPS ? `${text.slice(0, MAX_STEPS)} (cortado: instruções longas demais)` : text || undefined;
  }
  return undefined;
}

// Arquivos de um plugin carregado (para ler antes de mudar)
export const readPlugin = (plugin) => pluginFiles(plugin.dir);

// Tira um plugin do usuário sem apagar: vai para plugins-removidos (e o de fábrica de mesmo nome volta a valer).
export function removePlugin(name) {
  if (!NAME.test(name)) throw new Error('nome inválido');
  const from = join(userDir(), name);
  if (!existsSync(from)) throw new Error(`"${name}" não é um plugin do usuário (os de fábrica só são ligados ou desligados)`);
  const to = join(DIR, 'plugins-removidos', `${name}-${Date.now()}`);
  mkdirSync(dirname(to), { recursive: true });
  renameSync(from, to);
  return { guardado_em: to };
}
