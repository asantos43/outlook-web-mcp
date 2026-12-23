// Várias contas: roteamento da ponte (um navegador por conta, relay com a conta), apelidos #n com conta e o registro das
// ferramentas (`account` obrigatório com mais de uma conta, sem conta principal).
import assert from 'node:assert/strict';
import { mkdtempSync, writeFileSync, readFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';

const home = mkdtempSync(join(tmpdir(), 'owm-contas2-'));
process.env.OUTLOOK_WEB_MCP_HOME = home;
delete process.env.OUTLOOK_WEB_MCP_MODE;
delete process.env.OUTLOOK_WEB_MCP_ACCOUNT;
const PORT = 47397;
const { loadConfig } = await import('../src/config.js');
const cfg0 = loadConfig();
const cfgFile = join(home, 'config.json');
const setContas = (contas) => writeFileSync(cfgFile, JSON.stringify({ ...JSON.parse(readFileSync(cfgFile, 'utf8')), contas }));
setContas([{ id: 'work' }, { id: 'home', tipo: 'pessoal' }]);

const { Bridge } = await import('../src/bridge.js');
const { withAccount } = await import('../src/accounts.js');
const H = await import('../src/handles.js');

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
let n = 0;
const t = async (name, fn) => { await fn(); n++; console.log('ok', name); };

// navegador falso: só diz quem respondeu
const made = [];
const fake = (acc) => {
  const d = { acc, calls: [], stopped: false,
    request: async (method, params) => { d.calls.push(method); return { quem: acc.id, tipo: acc.tipo, url: acc.url, method, params }; },
    signIn: async () => ({ login: acc.id }), status: () => ({ aberto: true, de: acc.id }), stop: async () => { d.stopped = true; } };
  made.push(d);
  return d;
};
const hubCfg = { ...cfg0, port: PORT, modo: 'navegador' };
const hub = new Bridge(hubCfg, { makeDriver: fake });
hub.start();
for (let i = 0; i < 100 && hub.mode !== 'hub'; i++) await sleep(20);
assert.equal(hub.mode, 'hub');

await t('cada conta tem o seu navegador, com perfil e endereço do seu tipo', async () => {
  const a = await withAccount('work', () => hub.request('search', { q: 1 }));
  const b = await withAccount('home', () => hub.request('search', { q: 2 }));
  assert.equal(a.quem, 'work'); assert.equal(b.quem, 'home');
  assert.match(a.url, /outlook\.cloud\.microsoft/); assert.match(b.url, /outlook\.live\.com/);
  assert.equal(made.length, 2, 'um navegador por conta, criado sob demanda');
  await withAccount('work', () => hub.request('list_folders'));
  assert.equal(made.length, 2, 'reaproveita o da conta');
  assert.deepEqual(made.find((d) => d.acc.id === 'work').calls, ['search', 'list_folders']);
  assert.deepEqual(made.find((d) => d.acc.id === 'home').calls, ['search']);
});

await t('conta que não está cadastrada é recusada; login vai para o navegador da conta', async () => {
  await assert.rejects(withAccount('fantasma', () => hub.request('search')), /não está cadastrada/);
  assert.deepEqual(await withAccount('home', () => hub.request('__login')), { login: 'home' });
});

await t('status com contas: lista cada uma, sem abrir navegador novo', async () => {
  const antes = made.length;
  const st = await hub.request('__bridge_status');
  assert.deepEqual(st.contas.map((c) => [c.id, c.tipo, c.navegador.aberto]), [['work', 'corp', true], ['home', 'pessoal', true]]);
  assert.equal(st.navegador, undefined);
  assert.equal(made.length, antes);
});

await t('relay: a conta da chamada viaja até o navegador certo do hub', async () => {
  const relay = new Bridge({ ...hubCfg }, { makeDriver: () => { throw new Error('o relay não abre navegador'); } });
  relay.start();
  for (let i = 0; i < 150 && !relay.hub; i++) await sleep(20);
  assert.equal(relay.mode, 'relay');
  const r = await withAccount('home', () => relay.request('get_message', { id: 'x' }));
  assert.equal(r.quem, 'home');
  const w = await withAccount('work', () => relay.request('get_message', { id: 'y' }));
  assert.equal(w.quem, 'work');
});

await t('modo extensão não aceita conta (uma aba = uma conta)', async () => {
  const ext = new Bridge({ ...cfg0, port: PORT + 1, modo: 'extensao' });
  ext.start();
  for (let i = 0; i < 100 && ext.mode !== 'hub'; i++) await sleep(20);
  await assert.rejects(withAccount('work', () => ext.request('search')), /só funcionam no modo navegador/);
  await ext.stop();
});

await t('apelidos: guardam a conta; conta e caixa voltam juntas; contas diferentes na mesma chamada são recusadas', async () => {
  H._resetHandlesForTests();
  const idW = 'AAMkAGEXEMPLOwork' + 'A'.repeat(40), idH = 'AAMkAGEXEMPLOhome' + 'B'.repeat(40);
  const hw = withAccount('work', () => H.toHandle(idW, 'grupo@orion.example'));
  const hh = withAccount('home', () => H.toHandle(idH, null));
  assert.notEqual(hw, hh, 'números únicos entre contas');
  assert.deepEqual(H.fromHandle(hw), { id: idW, mailbox: 'grupo@orion.example', account: 'work' });
  assert.deepEqual(H.fromHandle(hh), { id: idH, mailbox: undefined, account: 'home' });
  const r = H.resolveArgs({ id: hh });
  assert.equal(r._account_from_handle, 'home');
  assert.throws(() => H.resolveArgs({ ids: [hw, hh] }), /contas diferentes/);
  assert.equal(H.resolveArgs({ ids: [hw] })._account_from_handle, 'work');
  assert.equal(H.resolveArgs({ id: 'AAMk' + 'C'.repeat(60) })._account_from_handle, undefined, 'id sem apelido não traz conta');
  // sem conta (modo antigo) o formato dos apelidos não muda
  const legado = H.toHandle('AAMkLEGADO' + 'D'.repeat(50), null);
  assert.deepEqual(H.fromHandle(legado), { id: 'AAMkLEGADO' + 'D'.repeat(50), mailbox: undefined });
});

await t('estado separado por conta: diário de desfazer, marcas e resultados não se misturam', async () => {
  const { journalAppend, journalRead } = await import('../src/ops.js');
  const { setMarks, readMarks } = await import('../src/registry.js');
  const { saveResult, loadResult, previousResult, resultKey } = await import('../src/results.js');
  await withAccount('work', async () => { journalAppend({ op: 'mover', n: 1 }); setMarks(['k-work'], { status: 'pago' }); });
  await withAccount('home', async () => { journalAppend({ op: 'lido', n: 2 }); });
  assert.deepEqual(await withAccount('work', async () => journalRead().map((e) => e.n)), [1]);
  assert.deepEqual(await withAccount('home', async () => journalRead().map((e) => e.n)), [2]);
  assert.ok(Object.keys(await withAccount('work', async () => readMarks())).length >= 1);
  assert.deepEqual(Object.keys(await withAccount('home', async () => readMarks())), [], 'marcas de uma conta não aparecem na outra');
  assert.deepEqual(journalRead(), [], 'sem conta (modo antigo) é outra pasta');
  // resultados: a comparação "desde a última execução" nunca cruza contas
  const args = { q: 'x' };
  assert.notEqual(await withAccount('work', async () => resultKey('outlook_find_bills', args)), await withAccount('home', async () => resultKey('outlook_find_bills', args)));
  const idW = await withAccount('work', async () => saveResult('outlook_find_bills', args, { n: 1 }));
  const idH = await withAccount('home', async () => saveResult('outlook_find_bills', args, { n: 2 }));
  assert.equal(previousResult(loadResult(idH)), null, 'a execução da outra conta não é "a anterior"');
  assert.notEqual(idW, idH);
});

await t('vigia por conta: configuração, estado e eventos separados; cada aviso diz a conta; cada vigia confere a sua conta', async () => {
  const W = await import('../src/watch.js');
  const hist = [];
  const mkBridge = (acc) => ({ request: async (cmd) => { hist.push([acc, cmd]); if (cmd === 'status') return { account: `${acc}@orion.example` }; return { items: [], value: [] }; } });
  // configuração por conta
  withAccount('work', () => W.saveConfig({ ...W.DEFAULTS, enabled: true, interval_s: 30 }));
  assert.equal(withAccount('work', () => W.loadConfig().enabled), true);
  assert.equal(withAccount('home', () => W.loadConfig().enabled), false, 'ligar o vigia de uma conta não liga o da outra');
  // eventos e numeração por conta, com o nome da conta no aviso
  const ew = withAccount('work', () => W.appendEvent({ type: 'sistema', titulo: 'aviso A' }));
  const eh = withAccount('home', () => W.appendEvent({ type: 'sistema', titulo: 'aviso B' }));
  assert.equal(ew.seq, 1); assert.equal(eh.seq, 1, 'cada conta numera os seus avisos');
  assert.equal(ew.conta, 'work'); assert.match(W.describeEvent(ew), /^\[conta work\] aviso A/);
  assert.deepEqual(withAccount('work', () => W.readEvents().map((e) => e.titulo)), ['aviso A']);
  assert.deepEqual(withAccount('home', () => W.readEvents().map((e) => e.titulo)), ['aviso B']);
  assert.equal(withAccount(null, () => W.readEvents().length), 0, 'sem conta (modo antigo) é a pasta de sempre');
  // espera de avisos: a de uma conta só vê os avisos dela
  const w = await withAccount('home', () => W.waitEvents({ after: 0, timeout_ms: 2000, poll_ms: 50 }));
  assert.deepEqual(w.eventos.map((e) => e.texto), ['[conta home] aviso B']);
  const tk = withAccount('work', () => W.takeEvents({ all: true }));
  assert.deepEqual(tk.eventos.map((e) => e.titulo), ['aviso A']);
  // cada vigia roda no contexto da sua conta (a ponte vê a conta certa) e trava em pasta própria
  const { currentAccount } = await import('../src/accounts.js');
  const seen = [];
  const mk = (acc) => W.createWatcher({ account: acc, version: '9.9.9', plugins: [], bridge: { request: async (cmd) => { seen.push([acc, currentAccount(), cmd]); if (cmd === 'status') return { account: `${acc}@orion.example` }; return { items: [], value: [] }; } } });
  withAccount('home', () => W.saveConfig({ ...W.DEFAULTS, enabled: true, interval_s: 30 }));
  const ww = mk('work'), wh = mk('home');
  await ww.tick(); await wh.tick();
  assert.ok(seen.length >= 2 && seen.every(([acc, ctx]) => acc === ctx), 'a ponte é chamada dentro da conta do vigia');
  assert.ok(seen.some(([acc]) => acc === 'work') && seen.some(([acc]) => acc === 'home'));
  assert.equal(ww.status().conta, 'work');
  const { existsSync } = await import('node:fs');
  assert.ok(existsSync(join(home, 'accounts', 'work', 'watch.lock')) && existsSync(join(home, 'accounts', 'home', 'watch.lock')), 'uma trava por conta');
  assert.ok(!existsSync(join(home, 'watch.lock')));
});

await t('rotinas por conta: pasta própria, -Conta no script, e cada conta só enxerga as suas tarefas', async () => {
  const { createRoutines } = await import('../src/routines.js');
  const { mkdirSync: mk, writeFileSync: wf, existsSync: ex } = await import('node:fs');
  const tpl = join(home, 'modelos'); mk(tpl, { recursive: true }); wf(join(tpl, 'resumo-diario.md'), 'texto pronto');
  const tasks = [], calls = [];
  const run = async (args) => {
    if (args[0] === '-Estado') return JSON.stringify(tasks);
    calls.push(args);
    const get = (flag) => args[args.indexOf(flag) + 1];
    if (args.includes('-Registrar')) tasks.push({ nome: get('-Nome'), conta: get('-Conta') || null, estado: 'Ready', hora: get('-Hora'), dias: get('-Dias').split(','), proxima: '2026-12-09 18:00' });
    return '';
  };
  const r = createRoutines({ templates: tpl, run, platform: 'win32' });
  const apply = async (a) => { const p = await r(a); assert.ok(p.confirm_needed); return r({ ...a, confirm_token: p.confirm_token }); };
  await withAccount('work', () => apply({ acao: 'criar', nome: 'resumo-diario' }));
  assert.deepEqual(calls.at(-1), ['-Nome', 'resumo-diario', '-Registrar', '-Hora', '18:00', '-Dias', 'seg,ter,qua,qui,sex', '-SoParaMim', '-Conta', 'work']);
  assert.ok(ex(join(home, 'accounts', 'work', 'rotinas', 'resumo-diario.json')), 'o que a rotina grava fica na pasta da conta');
  // outra conta pode ter uma rotina com o mesmo nome; não vê a da primeira
  const lh = await withAccount('home', () => r({ acao: 'listar' }));
  assert.deepEqual(lh.rotinas, []);
  await withAccount('home', () => apply({ acao: 'criar', nome: 'resumo-diario' }));
  assert.equal(calls.at(-1).at(-1), 'home');
  const lw = await withAccount('work', () => r({ acao: 'listar' }));
  assert.deepEqual(lw.rotinas.map((x) => x.nome), ['resumo-diario']);
  assert.equal(lw.rotinas[0].agendada.hora, '18:00');
  // pausar na conta certa: o script recebe a conta
  await withAccount('home', () => apply({ acao: 'pausar', nome: 'resumo-diario' }));
  assert.deepEqual(calls.at(-1), ['-Nome', 'resumo-diario', '-Pausar', '-Conta', 'home']);
  // modo antigo (sem conta): não vê as tarefas das contas e não manda -Conta
  const l0 = await r({ acao: 'listar' });
  assert.deepEqual(l0.rotinas, []);
});

await t('migração: move o que era da conta única para accounts/<id>, cadastra, passa os apelidos e não sobrescreve nada', async () => {
  const { planMigration, applyMigration } = await import('../src/migrate.js');
  const { mkdirSync: mk, writeFileSync: wf, readFileSync: rd, existsSync: ex, mkdtempSync: mt } = await import('node:fs');
  const h = mt(join(tmpdir(), 'owm-migr-'));
  wf(join(h, 'config.json'), JSON.stringify({ port: 1, token: 'x'.repeat(40), contas: [] }));
  wf(join(h, 'journal.jsonl'), '{"n":1}\n'); wf(join(h, 'signatures.json'), '{}'); wf(join(h, 'watch.json'), '{"enabled":true}');
  mk(join(h, 'edge-profile', 'Default'), { recursive: true }); wf(join(h, 'edge-profile', 'Default', 'Cookies'), 'c');
  mk(join(h, 'rotinas'), { recursive: true }); wf(join(h, 'rotinas', 'resumo-diario.md'), 'texto');
  mk(join(h, 'results'), { recursive: true }); wf(join(h, 'results', 'R1.json'), '{}');
  wf(join(h, 'handles.json'), JSON.stringify({ next: 3, items: [null, ['A'.repeat(60), null], ['B'.repeat(60), 'grupo@orion.example'], ['C'.repeat(60), null, 'home']] }));
  const p = planMigration(h, 'work');
  assert.deepEqual(p.mover.sort(), ['edge-profile', 'journal.jsonl', 'rotinas', 'signatures.json', 'watch.json']);
  assert.deepEqual(p.problemas, []);
  assert.throws(() => planMigration(h, 'Ruim Id'), /id inválido/);
  // conflito: não sobrescreve
  mk(join(h, 'accounts', 'work'), { recursive: true }); wf(join(h, 'accounts', 'work', 'journal.jsonl'), 'ja existia');
  assert.throws(() => applyMigration(h, 'work'), /nada será sobrescrito/);
  assert.equal(rd(join(h, 'journal.jsonl'), 'utf8'), '{"n":1}\n', 'nada foi movido');
  wf(join(h, 'accounts', 'work', 'journal.jsonl'), ''); (await import('node:fs')).rmSync(join(h, 'accounts', 'work', 'journal.jsonl'));
  const r = applyMigration(h, 'work', 'corp');
  assert.equal(r.apelidos_atualizados, 2);
  assert.ok(ex(join(h, 'accounts', 'work', 'edge-profile', 'Default', 'Cookies')) && ex(join(h, 'accounts', 'work', 'rotinas', 'resumo-diario.md')));
  assert.ok(!ex(join(h, 'journal.jsonl')) && !ex(join(h, 'edge-profile')));
  assert.ok(ex(join(h, 'results', 'R1.json')), 'resultados ficam onde estão');
  const cfg = JSON.parse(rd(join(h, 'config.json'), 'utf8'));
  assert.deepEqual(cfg.contas, [{ id: 'work', tipo: 'corp' }]); assert.equal(cfg.port, 1);
  const hs = JSON.parse(rd(join(h, 'handles.json'), 'utf8'));
  assert.deepEqual(hs.items.slice(1).map((x) => [x[1], x[2]]), [[null, 'work'], ['grupo@orion.example', 'work'], [null, 'home']], 'os já ligados a uma conta não mudam');
  // repetir não faz nada e não quebra
  assert.deepEqual(planMigration(h, 'work').mover, []);
});

await hub.stop();
assert.ok(made.every((d) => d.stopped), 'parar a ponte para todos os navegadores');

// ---- o servidor de verdade (modo extensão: nenhum navegador é aberto), com duas contas cadastradas
const env = { ...process.env, OUTLOOK_WEB_MCP_MODE: 'extensao', OUTLOOK_WEB_MCP_HOME: home, OUTLOOK_WEB_MCP_PORT: String(PORT + 2) };
delete env.OUTLOOK_WEB_MCP_ACCOUNT;
async function mcp(extra = {}) {
  const c = new Client({ name: 'test', version: '1' });
  await c.connect(new StdioClientTransport({ command: process.execPath, args: ['src/index.js'], env: { ...env, ...extra }, stderr: 'pipe' }));
  return c;
}
const call = async (c, name, args = {}) => { const r = await c.callTool({ name, arguments: args }); return { err: !!r.isError, text: r.content[0].text }; };

await t('ferramentas: `account` aparece onde há conta e não nas ferramentas locais', async () => {
  const c = await mcp();
  const tools = (await c.listTools()).tools;
  const has = (n) => 'account' in (tools.find((x) => x.name === n).inputSchema.properties || {});
  for (const nome of ['outlook_search', 'outlook_get_message', 'outlook_create_draft', 'outlook_send_draft', 'outlook_login', 'outlook_sync', 'outlook_watch', 'outlook_wait_events', 'outlook_events', 'outlook_plugins', 'outlook_mark', 'outlook_routines']) assert.ok(has(nome), `${nome} deveria aceitar account`);
  for (const nome of ['outlook_result', 'outlook_check_files', 'outlook_read_attachment', 'outlook_accounts']) assert.ok(!has(nome), `${nome} não deveria pedir account`);
  assert.ok(has('outlook_status'), 'o status aceita account (opcional)');
  await c.close();
});

await t('sem conta principal: com duas contas, pedir sem `account` dá erro que lista as contas', async () => {
  const c = await mcp();
  const r = await call(c, 'outlook_search', { folder: 'inbox' });
  assert.ok(r.err);
  assert.match(r.text, /informe a conta/); assert.match(r.text, /work, home/); assert.match(r.text, /nenhuma é principal/);
  const x = await call(c, 'outlook_search', { account: 'nada' });
  assert.ok(x.err); assert.match(x.text, /não existe/);
  await c.close();
});

await t('com a conta dita, a chamada chega à ponte (aqui: modo extensão recusa conta, o que prova o caminho)', async () => {
  const c = await mcp();
  const r = await call(c, 'outlook_search', { account: 'work', folder: 'inbox' });
  assert.ok(r.err); assert.match(r.text, /só funcionam no modo navegador/);
  await c.close();
});

await t('sessão fixada (rotina): só a própria conta; a escolha é implícita e as outras são recusadas', async () => {
  const c = await mcp({ OUTLOOK_WEB_MCP_ACCOUNT: 'home' });
  const ok = await call(c, 'outlook_search', { folder: 'inbox' });
  assert.match(ok.text, /só funcionam no modo navegador/, 'chegou à ponte sem precisar de account');
  const outra = await call(c, 'outlook_search', { account: 'work' });
  assert.ok(outra.err); assert.match(outra.text, /só pode usar a conta "home"/);
  await c.close();
});

await t('outlook_accounts: listar; adicionar e remover pedem prévia + token e só mudam o cadastro', async () => {
  const c = await mcp();
  const l = JSON.parse((await call(c, 'outlook_accounts')).text);
  assert.deepEqual(l.contas.map((x) => [x.id, x.tipo, x.entrou]), [['work', 'corp', false], ['home', 'pessoal', false]]);
  // adicionar: prévia, nada gravado; token de outro pedido não vale
  const p = JSON.parse((await call(c, 'outlook_accounts', { acao: 'adicionar', id: 'extra', tipo: 'pessoal' })).text);
  assert.ok(p.confirm_needed && p.confirm_token);
  assert.equal(JSON.parse(readFileSync(cfgFile, 'utf8')).contas.length, 2);
  const errado = await call(c, 'outlook_accounts', { acao: 'adicionar', id: 'outra', tipo: 'pessoal', confirm_token: p.confirm_token });
  assert.ok(errado.err); assert.match(errado.text, /mudou desde a prévia/);
  const again = await call(c, 'outlook_accounts', { acao: 'adicionar', id: 'extra', tipo: 'pessoal', confirm_token: p.confirm_token });
  assert.ok(again.err); assert.match(again.text, /inválido ou vencido/, 'o token de um pedido recusado fica queimado');
  const p1 = JSON.parse((await call(c, 'outlook_accounts', { acao: 'adicionar', id: 'extra', tipo: 'pessoal' })).text);
  const ok = JSON.parse((await call(c, 'outlook_accounts', { acao: 'adicionar', id: 'extra', tipo: 'pessoal', confirm_token: p1.confirm_token })).text);
  assert.equal(ok.adicionada, 'extra'); assert.match(ok.proximo_passo, /outlook_login account=extra/);
  assert.deepEqual(JSON.parse(readFileSync(cfgFile, 'utf8')).contas.map((x) => x.id), ['work', 'home', 'extra']);
  assert.ok(JSON.parse(readFileSync(cfgFile, 'utf8')).token, 'o resto do config.json fica como está');
  // repetida e id inválido são recusados; token usado não vale de novo
  assert.match((await call(c, 'outlook_accounts', { acao: 'adicionar', id: 'extra' })).text, /já está cadastrada/);
  const ruim = await call(c, 'outlook_accounts', { acao: 'adicionar', id: 'Ruim Id' });
  assert.ok(ruim.err === false, 'a prévia aceita o pedido');
  const pr = JSON.parse(ruim.text);
  const ap = await call(c, 'outlook_accounts', { acao: 'adicionar', id: 'Ruim Id', confirm_token: pr.confirm_token });
  assert.ok(ap.err); assert.match(ap.text, /id inválido/);
  // remover
  const r = JSON.parse((await call(c, 'outlook_accounts', { acao: 'remover', id: 'extra' })).text);
  assert.match(r.aviso, /pasta de dados/);
  const rr = JSON.parse((await call(c, 'outlook_accounts', { acao: 'remover', id: 'extra', confirm_token: r.confirm_token })).text);
  assert.equal(rr.removida, 'extra');
  assert.deepEqual(JSON.parse(readFileSync(cfgFile, 'utf8')).contas.map((x) => x.id), ['work', 'home']);
  assert.match((await call(c, 'outlook_accounts', { acao: 'remover', id: 'nada' })).text, /não está cadastrada/);
  await c.close();
});

await t('uma conta só: vale sozinha, sem `account`', async () => {
  setContas([{ id: 'unica' }]);
  const c = await mcp();
  const r = await call(c, 'outlook_search', { folder: 'inbox' });
  assert.match(r.text, /só funcionam no modo navegador/);
  await c.close();
  setContas([]);
});

console.log(`TUDO OK (${n} grupos)`);
process.exit(0);
