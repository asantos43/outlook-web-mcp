// Edge (ou Chrome) controlado pelo servidor, para o modo sem extensão: perfil próprio e depuração por pipe (nenhuma
// porta aberta: só este processo fala com o navegador). Na página entram os mesmos scripts da extensão, sem mudança.
import { spawn } from 'node:child_process';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { StringDecoder } from 'node:string_decoder';
import { fileURLToPath } from 'node:url';
import { findBrowser } from './pdf.js';

export const OUTLOOK_URL = 'https://outlook.cloud.microsoft/mail/';
const OUTLOOK_HOSTS = ['outlook.cloud.microsoft', 'outlook.office.com', 'outlook.office365.com', 'outlook.live.com'];
export const isOutlookHost = (h) => OUTLOOK_HOSTS.includes(h);

const SCRIPTS = fileURLToPath(new URL('../../extension/src/', import.meta.url));
export function pageScript() {
  const src = (f) => readFileSync(join(SCRIPTS, f), 'utf8');
  return [`if (window === window.top && ${JSON.stringify(OUTLOOK_HOSTS)}.includes(location.hostname)) {`, src('auth-hook.js'),
    "document.addEventListener('DOMContentLoaded', () => {", src('owa-core.js'), src('commands.js'), src('calendar.js'), '});', '}'].join('\n');
}

// Abre o navegador no Outlook. Devolve o que o BrowserDriver usa: state, call, reload, close e onExit.
// Visível (só para o login) é uma janela de aplicativo: sem abas, favoritos nem menus do navegador.
// O endereço inicial não pode ser about:blank: com ele o Edge ignora o --app e abre uma janela comum.
export async function launchEdge({ profile, visible = false, url = OUTLOOK_URL, script = pageScript(), extra = [] }) {
  const args = ['--remote-debugging-pipe', `--user-data-dir=${profile}`, '--no-first-run', '--no-default-browser-check', '--disable-background-mode',
    '--disable-background-timer-throttling', '--disable-backgrounding-occluded-windows', '--disable-renderer-backgrounding', ...extra,
    ...(visible ? ['--window-size=520,760', '--app=data:text/html,<title>Outlook</title>'] : ['--window-size=1280,900', '--headless=new', 'about:blank'])];
  const ch = spawn(findBrowser(), args, { stdio: ['ignore', 'ignore', 'ignore', 'pipe', 'pipe'] });
  let seq = 0, buf = '', gone = false, code = null;
  const dec = new StringDecoder('utf8'), pending = new Map(), exits = [];
  const died = () => {
    if (gone) return;
    gone = true;
    for (const p of pending.values()) p.reject(new Error('o navegador fechou'));
    pending.clear();
    for (const f of exits) f();
  };
  ch.on('error', died); ch.on('exit', (c) => { code = c; died(); });
  ch.stdio[3].on('error', () => {});
  ch.stdio[4].on('error', () => {});
  ch.stdio[4].on('close', died);
  ch.stdio[4].on('data', (d) => {
    buf += dec.write(d);
    for (let i; (i = buf.indexOf('\0')) >= 0;) {
      let m; try { m = JSON.parse(buf.slice(0, i)); } catch { m = {}; }
      buf = buf.slice(i + 1);
      const p = pending.get(m.id);
      if (p) { pending.delete(m.id); m.error ? p.reject(new Error(m.error.message)) : p.resolve(m.result); }
    }
  });
  const send = (method, params = {}, sessionId, ms = 30000) => new Promise((resolve, reject) => {
    if (gone) return reject(new Error('o navegador fechou'));
    const id = ++seq;
    const timer = setTimeout(() => { pending.delete(id); reject(new Error(`sem resposta do navegador em ${ms / 1000}s`)); }, ms);
    pending.set(id, { resolve: (v) => { clearTimeout(timer); resolve(v); }, reject: (e) => { clearTimeout(timer); reject(e); } });
    ch.stdio[3].write(JSON.stringify({ id, method, params, sessionId }) + '\0');
  });
  const close = async () => {
    await send('Browser.close', {}, undefined, 8000).catch(() => {});
    if (!gone) await new Promise((r) => { const t = setTimeout(() => { ch.kill(); r(); }, 5000); exits.push(() => { clearTimeout(t); r(); }); });
  };
  // a janela de aplicativo já nasce com a página; a oculta ganha uma
  const appPage = async () => {
    for (let i = 0; i < 100; i++) {
      const { targetInfos } = await send('Target.getTargets');
      const page = targetInfos.find((t) => t.type === 'page');
      if (page) return page.targetId;
      await new Promise((r) => setTimeout(r, 100));
    }
    throw new Error('a janela não abriu');
  };
  let sessionId, targetId;
  try {
    targetId = visible ? await appPage() : (await send('Target.createTarget', { url: 'about:blank' })).targetId;
    ({ sessionId } = await send('Target.attachToTarget', { targetId, flatten: true }));
    await send('Page.enable', {}, sessionId);
    await send('Page.addScriptToEvaluateOnNewDocument', { source: script }, sessionId);
    await send('Page.navigate', { url }, sessionId, 60000);
  } catch (e) {
    await close();
    if (code === null) await new Promise((r) => setTimeout(r, 300));      // o código de saída chega logo depois do pipe
    throw new Error(`não consegui controlar o navegador (${e.message}${code === null ? '' : `, código ${code}`}). O perfil do MCP pode estar aberto em outro processo, ou a empresa bloqueia a depuração remota.`);
  }
  const evaluate = async (expression, ms) => {
    const r = await send('Runtime.evaluate', { expression, awaitPromise: true, returnByValue: true }, sessionId, ms);
    if (r.exceptionDetails) throw new Error(r.exceptionDetails.exception?.description?.slice(0, 200) || 'erro na página');
    return r.result.value;
  };
  return {
    // host da página e conta capturada (nada de caminho ou parâmetros: os do login levam códigos)
    state: () => evaluate('({ host: location.hostname, account: window.__owm && window.__owm.core ? window.__owm.core.currentAccount() : null })', 8000),
    call: (method, params, ms) => evaluate(`window.__owm && window.__owm.handle ? window.__owm.handle(${JSON.stringify(method)}, ${JSON.stringify(params || {})}) : { notLoaded: true }`, ms),
    evaluate,
    reload: () => send('Page.reload', {}, sessionId),
    minimize: async (yes) => {
      const { windowId } = await send('Browser.getWindowForTarget', { targetId });
      await send('Browser.setWindowBounds', { windowId, bounds: { windowState: yes ? 'minimized' : 'normal' } });
    },
    close,
    onExit: (f) => (gone ? f() : exits.push(f)),
  };
}
