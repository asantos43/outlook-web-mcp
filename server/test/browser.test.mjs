// Modo sem extensão: decisões do BrowserDriver (navegador falso), a ponte no modo navegador e, se houver Edge/Chrome,
// o controle real por pipe numa página local.
import assert from 'node:assert/strict';
import { mkdtempSync, rmSync, readFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { WebSocket } from 'ws';

const home = mkdtempSync(join(tmpdir(), 'owmcp-browser-'));
process.env.OUTLOOK_WEB_MCP_HOME = home;
delete process.env.OUTLOOK_WEB_MCP_MODE;
delete process.env.OUTLOOK_WEB_MCP_PORT;
const { BrowserDriver } = await import('../src/browser.js');
const { Bridge } = await import('../src/bridge.js');
const { loadConfig, setMode, FILE } = await import('../src/config.js');
const { launchEdge, pageScript } = await import('../src/edge.js');
const { findBrowser } = await import('../src/pdf.js');

const wait = (ms) => new Promise((r) => setTimeout(r, ms));
const until = async (cond) => { for (let i = 0; i < 400 && !cond(); i++) await wait(5); assert.ok(cond(), 'não aconteceu a tempo'); };
let groups = 0;
const t = async (name, fn) => { await fn(); groups++; console.log('ok', name); };

function world() {
  const w = { launched: [], calls: [], host: 'outlook.cloud.microsoft', account: 'ana@orion.example',
    reply: (m) => ({ ok: true, result: { m } }) };
  w.launch = async ({ visible }) => {
    const exits = [];
    const s = {
      visible, closed: false, reloads: 0, windows: [],
      minimize: async (yes) => { s.windows.push(yes ? 'minimiza' : 'mostra'); },
      state: async () => { if (s.closed) throw new Error('fechado'); return { host: w.host, account: w.account }; },
      call: async (m, p) => { w.calls.push(m); return w.reply(m, p, s); },
      reload: async () => { s.reloads++; },
      close: async () => { if (!s.closed) { s.closed = true; exits.forEach((f) => f()); } },
      onExit: (f) => exits.push(f),
    };
    w.launched.push(s);
    return s;
  };
  w.driver = new BrowserDriver({ launch: w.launch, profile: 'x', times: { tick: 5, loginGrace: 40, start: 400, login: 2000, hidden: 60, maxAge: 1e9 } });
  return w;
}

await t('abre oculto no primeiro pedido, reaproveita e reabre se o navegador morrer', async () => {
  const w = world();
  assert.deepEqual(await w.driver.request('search', { limit: 1 }), { m: 'search' });
  await w.driver.request('list_folders');
  assert.deepEqual(w.launched.map((s) => s.visible), [false]);
  await w.launched[0].close();
  await w.driver.request('search');
  assert.equal(w.launched.length, 2);
});

await t('navegador que sai ao abrir: tenta de novo; se continuar, o erro aparece', async () => {
  const w = world();
  let fails = 3;
  const d = new BrowserDriver({ launch: async (o) => { if (fails-- > 0) throw new Error('saiu'); return w.launch(o); }, profile: 'x', times: { tick: 5, start: 400 } });
  assert.deepEqual(await d.request('search'), { m: 'search' });
  fails = 99;
  await d.stop();
  await assert.rejects(d.request('search'), /saiu/);
  assert.equal(fails, 95);
});

await t('pedidos simultâneos abrem um navegador só; código ainda não carregado é esperado', async () => {
  const w = world();
  let notYet = 3;
  w.reply = (m) => (notYet-- > 0 ? { notLoaded: true } : { ok: true, result: m });
  assert.deepEqual(await Promise.all([w.driver.request('search'), w.driver.request('get_message')]), ['search', 'get_message']);
  assert.equal(w.launched.length, 1);
});

await t('sem login: abre a janela uma vez, avisa, fecha sozinha e volta ao oculto', async () => {
  const w = world();
  w.host = 'login.microsoftonline.com'; w.account = null;
  await assert.rejects(w.driver.request('search'), (e) => e.code === 'LOGIN' && /janela do Edge/.test(e.message));
  await until(() => w.launched.some((s) => s.visible));
  await assert.rejects(w.driver.request('search'), (e) => e.code === 'LOGIN');
  assert.equal(w.launched.length, 2);
  assert.equal(w.driver.status().janela_de_login, true);
  w.host = 'outlook.cloud.microsoft'; w.account = 'ana@orion.example';
  await w.driver.loginDone;
  assert.ok(w.launched[1].closed && !w.driver.status().precisa_login);
  await w.driver.request('search');
  assert.deepEqual(w.launched.map((s) => s.visible), [false, true, false]);
  w.host = 'login.microsoftonline.com'; w.account = null;              // expirou de novo mais tarde: abre sozinha outra vez
  await assert.rejects(w.driver.request('search'), (e) => /janela do Edge/.test(e.message));
  await until(() => w.launched.filter((s) => s.visible).length === 2);
  await w.driver.stop();
});

await t('a janela só mostra o login: minimiza na volta ao Outlook e reaparece se ele travar', async () => {
  const w = world();
  w.host = 'login.microsoftonline.com'; w.account = null;
  await w.driver.login();
  const s = w.launched[0];
  await wait(30);
  assert.deepEqual(s.windows, []);
  w.host = 'outlook.cloud.microsoft';                                   // entrou, mas o Outlook ainda não respondeu
  await until(() => s.windows.length === 1);
  await until(() => s.windows.length === 2);
  await wait(30);
  assert.deepEqual(s.windows, ['minimiza', 'mostra']);
  w.account = 'ana@orion.example';
  await w.driver.loginDone;
  assert.ok(s.closed && w.driver.loggedIn);
  const already = world();                                              // já logado: a janela não é mexida antes de fechar
  await already.driver.login();
  await already.driver.loginDone;
  assert.deepEqual(already.launched[0].windows, []);
});

await t('outlook_login: conectado não abre nada; sem login abre uma janela só; outro erro é repassado', async () => {
  const w = world();
  assert.deepEqual(await w.driver.signIn(), { ja_conectado: true, conta: 'ana@orion.example' });
  assert.deepEqual(w.launched.map((s) => s.visible), [false]);
  const out = world();
  out.host = 'login.microsoftonline.com'; out.account = null;
  assert.equal((await out.driver.signIn()).janela_aberta, true);
  assert.equal((await out.driver.signIn()).janela_aberta, true);         // de novo, com a janela já aberta
  await until(() => out.launched.some((s) => s.visible));
  assert.equal(out.launched.filter((s) => s.visible).length, 1);
  await out.driver.stop();
  const off = world();
  off.host = 'chromewebdata'; off.account = null;
  await assert.rejects(off.driver.signIn(), /não carregou/);
  assert.ok(off.launched.every((s) => !s.visible));
});

await t('janela fechada sem entrar: não reabre sozinha, só a pedido', async () => {
  const w = world();
  w.host = 'sts.empresa.example'; w.account = null;                    // login da própria empresa
  await assert.rejects(w.driver.request('search'), { code: 'LOGIN' });
  await until(() => w.launched.some((s) => s.visible));
  await w.launched[1].close();
  await w.driver.loginDone;
  await assert.rejects(w.driver.request('search'), (e) => /outlook_login/.test(e.message));
  assert.equal(w.launched.filter((s) => s.visible).length, 1);
  await w.driver.login();
  assert.equal(w.launched.filter((s) => s.visible).length, 2);
  await w.driver.stop();
});

await t('passagem rápida pela tela de login (entrada automática) não abre janela; sem internet também não', async () => {
  const w = world();
  w.host = 'login.microsoftonline.com'; w.account = null;
  setTimeout(() => { w.host = 'outlook.cloud.microsoft'; w.account = 'ana@orion.example'; }, 15);
  await w.driver.request('search');
  assert.deepEqual(w.launched.map((s) => s.visible), [false]);
  const off = world();
  off.host = 'chromewebdata'; off.account = null;
  await assert.rejects(off.driver.request('search'), /não carregou/);
  assert.deepEqual(off.launched.map((s) => [s.visible, s.closed]), [[false, true]]);
});

await t('sessão expirada: recarrega e repete só leitura; envio nunca é repetido', async () => {
  const w = world();
  await w.driver.request('status');
  await wait(130);
  let n = 0;
  w.reply = () => (n++ ? { ok: true, result: 'agora foi' } : { ok: false, code: 'SESSION', error: 'Sessão expirada.' });
  assert.equal(await w.driver.request('search'), 'agora foi');
  assert.equal(w.launched[0].reloads, 1);
  w.calls.length = 0;
  w.reply = () => ({ ok: false, code: 'SESSION', error: 'Sessão expirada.' });
  await assert.rejects(w.driver.request('send_item', { id: '1' }), /nada é repetido/);
  assert.deepEqual(w.calls, ['send_item']);
  await assert.rejects(w.driver.request('debug_net_trace'), /só existe no modo extensão/);
});

await t('navegador é o padrão; a escolha fica gravada e a variável de ambiente não', async () => {
  assert.equal(loadConfig().modo, 'navegador');
  setMode('extensao');
  assert.equal(loadConfig().modo, 'extensao');
  process.env.OUTLOOK_WEB_MCP_MODE = 'navegador';
  assert.equal(loadConfig().modo, 'navegador');
  delete process.env.OUTLOOK_WEB_MCP_MODE;
  assert.equal(JSON.parse(readFileSync(FILE, 'utf8')).modo, 'extensao');
  setMode('navegador');
  assert.throws(() => setMode('outro'), /desconhecido/);
});

await t('ponte no modo navegador: o hub atende, as outras sessões repassam, sem extensão', async () => {
  const cfg = { ...loadConfig(), port: 48000 + Math.floor(Math.random() * 1000) };
  const seen = [];
  const driver = { request: async (m, p) => { seen.push(m); return { m, p }; }, status: () => ({ aberto: true }), signIn: async () => ({ janela_aberta: true }), stop: async () => {} };
  const hub = new Bridge(cfg, { driver });
  hub.start();
  await until(() => hub.mode === 'hub');
  const relay = new Bridge(cfg, { driver: { request: () => { throw new Error('o relay não abre navegador'); } } });
  relay.start();
  await until(() => !!relay.hub);
  assert.deepEqual(await relay.request('search', { limit: 2 }), { m: 'search', p: { limit: 2 } });
  assert.equal((await relay.request('__bridge_status')).modo, 'navegador');
  assert.equal((await relay.request('__login')).janela_aberta, true);
  assert.deepEqual(seen, ['search']);
  const refused = await new Promise((resolve) => {
    const ws = new WebSocket(`ws://127.0.0.1:${cfg.port}/ext`, { origin: `chrome-extension://${cfg.extension_ids[0]}` });
    ws.on('open', () => { ws.close(); resolve(false); }).on('error', () => resolve(true));
  });
  assert.ok(refused, 'no modo navegador a extensão não entra');
  const ext = new Bridge({ ...cfg, modo: 'extensao', port: cfg.port + 1001 });
  ext.start();
  await until(() => ext.mode === 'hub');
  await assert.rejects(ext.request('__login'), /modo navegador/);
});

await t('a página recebe os mesmos scripts da extensão', async () => {
  const s = pageScript();
  for (const mark of ['__owmAuthHooked', 'O.handle', 'calendar_view']) assert.ok(s.includes(mark), mark);
  new Function(s);                                                      // sintaxe do conjunto
});

let browser = null;
try { browser = findBrowser(); } catch { /* sem navegador: pula */ }
if (browser) {
  await t('controle real por pipe: injeta, chama com acentos e fecha', async () => {
    const profile = join(home, 'perfil');
    const s = await launchEdge({ profile, url: 'data:text/html,<p>teste</p>',
      script: 'window.__owm = { handle: async (m, p) => ({ ok: true, result: { m, p, texto: "ação ".repeat(20000) } }) };' });
    let r;
    for (let i = 0; i < 100 && (r = await s.call('eco', { n: 1 }, 10000))?.notLoaded; i++) await wait(50);
    assert.equal(r.result.m, 'eco');
    assert.equal(r.result.texto, 'ação '.repeat(20000));
    let exited = false;
    s.onExit(() => { exited = true; });
    await s.close();
    await until(() => exited);
  });
}

try { rmSync(home, { recursive: true, force: true, maxRetries: 5, retryDelay: 200 }); } catch { /* o navegador ainda solta o perfil */ }
console.log(`TUDO OK (${groups} grupos)`);
process.exit(0);
