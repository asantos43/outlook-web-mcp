// Service worker: mantém a conexão com o servidor MCP local (ws://127.0.0.1:<porta>/ext) e executa
// cada comando na aba do Outlook Web (world MAIN), onde estão a sessão e o código de commands.js.
const OUTLOOK = ['https://outlook.cloud.microsoft/*', 'https://outlook.office.com/*', 'https://outlook.office365.com/*'];
const VERSION = chrome.runtime.getManifest().version;

let ws = null, pingTimer = null, lastTabId = null;
const state = { connected: false, error: null, at: 0, requests: 0 };

const setState = (patch) => { Object.assign(state, patch, { at: Date.now() }); chrome.storage.session.set({ state }).catch(() => {}); };
const config = async () => (await chrome.storage.local.get({ port: 47321, token: '' }));

// Uma aba parada pode ser descartada ou congelada pelo navegador, e aí os comandos ficam sem resposta.
const PROBE_MS = 8000, RELOAD_EVERY_MS = 5 * 60000;
const reloadedAt = new Map();

const keep = (tab) => { if (tab.autoDiscardable) chrome.tabs.update(tab.id, { autoDiscardable: false }).catch(() => {}); };

// A aba responde? Uma congelada não devolve nada. Se a sondagem der erro, segue: o comando mostra o erro.
async function alive(tab) {
  if (tab.discarded) return false;
  let timer;
  const probe = chrome.scripting.executeScript({ target: { tabId: tab.id }, world: 'MAIN', func: () => true }).then(() => true, () => true);
  const late = new Promise((resolve) => { timer = setTimeout(() => resolve(false), PROBE_MS); });
  try { return await Promise.race([probe, late]); } finally { clearTimeout(timer); }
}

// Recarrega a aba que não responde, desde que o usuário não esteja olhando para ela. Devolve o que dizer.
async function revive(tab) {
  const win = await chrome.windows.get(tab.windowId).catch(() => null);
  const why = tab.discarded ? 'descartada pelo navegador' : tab.frozen ? 'congelada pelo navegador' : 'sem responder';
  if (tab.active && win?.focused) return `a aba do Outlook está ${why}. Recarregue a aba (F5).`;
  if (Date.now() - (reloadedAt.get(tab.id) || 0) < RELOAD_EVERY_MS) return `a aba do Outlook continua ${why} depois de recarregada. Abra a aba e recarregue (F5).`;
  reloadedAt.set(tab.id, Date.now());
  await chrome.tabs.reload(tab.id);
  return `a aba do Outlook estava ${why}; foi recarregada e o próximo comando já deve funcionar.`;
}

async function outlookTabs() {
  const tabs = await chrome.tabs.query({ url: OUTLOOK });
  tabs.forEach(keep);
  // A última que funcionou primeiro; depois a mais recente.
  return tabs.sort((a, b) => (b.id === lastTabId) - (a.id === lastTabId) || (b.lastAccessed || 0) - (a.lastAccessed || 0));
}

async function info() {
  const tabs = await chrome.tabs.query({ url: OUTLOOK }).catch(() => []);
  tabs.forEach(keep);
  return { version: VERSION, outlook_tabs: tabs.length };
}

// Diagnóstico: observa (sem alterar) as chamadas de escrita do OWA, inclusive as feitas por workers da página.
// Só na memória do service worker; ação + estrutura do corpo, textos longos cortados, sem cabeçalhos.
const netTrace = [];
const SKIP = /^(GetConversationItems|FindConversation|FindItem|GetItem|FindFolder|GetFolder|GetAccessTokenforResource|SubscribeToNotification|GetOwaUserConfiguration|LogDatapoint|Ping|GetAttachmentPreviews|LoadExtensionCustomProperties|GetMailTips|GetCalendarProcessing|GetExtensibilityContext|GetInboxRule)$/i;
const shape = (v, d = 0) => {
  if (d > 14) return '…';
  if (typeof v === 'string') return v.length > 60 ? v.slice(0, 40) + `…(${v.length})` : v;
  if (Array.isArray(v)) return v.slice(0, 5).map((x) => shape(x, d + 1));
  if (v && typeof v === 'object') { const o = {}; for (const k of Object.keys(v)) o[k] = shape(v[k], d + 1); return o; }
  return v;
};
chrome.webRequest.onBeforeRequest.addListener((det) => {
  try {
    if (det.method !== 'POST' || !/\/owa\/|service\.svc|\/ows\/|startupdata|\/api\//i.test(det.url)) return;
    const action = (/[?&]action=([^&]+)/.exec(det.url) || [])[1] || det.url.replace(/^https?:\/\/[^/]+/, '').split('?')[0];
    if (SKIP.test(action)) return;
    let raw = '';
    for (const part of det.requestBody?.raw || []) if (part.bytes) raw += new TextDecoder().decode(part.bytes);
    let body = null; try { body = raw ? shape(JSON.parse(raw)) : (det.requestBody?.formData ? Object.keys(det.requestBody.formData) : null); } catch (e) { body = raw.slice(0, 300); }
    netTrace.push({ at: new Date(det.timeStamp).toISOString(), action, initiator: det.initiator, type: det.type, url: det.url.replace(/^https?:\/\/[^/]+/, '').slice(0, 140), body });
    if (netTrace.length > 60) netTrace.shift();
  } catch (e) {}
}, { urls: ['https://outlook.cloud.microsoft/*', 'https://outlook.office.com/*', 'https://outlook.office365.com/*'] }, ['requestBody']);

async function execute(method, params) {
  if (method === 'debug_net_trace') return params?.clear ? (netTrace.length = 0, []) : netTrace.slice(-(params?.last || 20));
  const tabs = await outlookTabs();
  if (!tabs.length) throw new Error('Nenhuma aba do Outlook Web aberta. Abra https://outlook.cloud.microsoft no navegador.');
  let lastErr = 'o código da extensão não está carregado na aba do Outlook. Recarregue a aba (F5).';
  let stuck = null;
  for (const tab of tabs) {
    if (!(await alive(tab))) { stuck ||= tab; continue; }
    let r;
    try {
      [r] = await chrome.scripting.executeScript({
        target: { tabId: tab.id }, world: 'MAIN',
        func: (m, p) => (window.__owm && window.__owm.handle ? window.__owm.handle(m, p) : { ok: false, notLoaded: true }),
        args: [method, params || {}],
      });
    } catch (e) { lastErr = e.message; continue; }
    const res = r && r.result;
    if (!res || res.notLoaded) continue;
    lastTabId = tab.id;
    if (!res.ok) { const e = new Error(res.error); e.code = res.code; throw e; }
    return res.result;
  }
  if (stuck) throw new Error(await revive(stuck));
  throw new Error(lastErr);
}

async function connect() {
  if (ws && (ws.readyState === WebSocket.OPEN || ws.readyState === WebSocket.CONNECTING)) return;
  const { port, token } = await config();
  if (!token) { setState({ connected: false, error: 'Sem token: abra o popup da extensão e cole o token de "npm run pair".' }); return; }
  let sock;
  try { sock = new WebSocket(`ws://127.0.0.1:${port}/ext`); } catch (e) { setState({ connected: false, error: e.message }); return; }
  ws = sock;
  sock.onopen = async () => sock.send(JSON.stringify({ type: 'hello', token, info: await info() }));
  sock.onmessage = async (ev) => {
    let m; try { m = JSON.parse(ev.data); } catch { return; }
    if (m.type === 'welcome') {
      setState({ connected: true, error: null });
      clearInterval(pingTimer);
      // Mensagens a cada 20 s mantêm o service worker vivo (Chrome 116+) enquanto conectado.
      pingTimer = setInterval(async () => { if (sock.readyState === WebSocket.OPEN) sock.send(JSON.stringify({ type: 'ping', info: await info() })); }, 20000);
      return;
    }
    if (m.type === 'pong' || m.id == null || !m.method) return;
    setState({ requests: state.requests + 1 });
    try { sock.send(JSON.stringify({ id: m.id, result: await execute(m.method, m.params) })); }
    catch (e) { sock.send(JSON.stringify({ id: m.id, error: { message: e.message, code: e.code } })); }
  };
  sock.onclose = (ev) => {
    if (ws === sock) ws = null;
    clearInterval(pingTimer);
    const why = ev.code === 4003 ? 'token inválido: confira o token no popup.'
      : ev.code === 1006 ? 'servidor MCP não está rodando (ele sobe junto com o Claude Code ou o Codex).' : `conexão fechada (${ev.code} ${ev.reason || ''})`;
    setState({ connected: false, error: why });
  };
  sock.onerror = () => {};
}

// Reconexão: alarme a cada 30 s (acorda o service worker se ele tiver dormido).
chrome.alarms.create('owm-reconnect', { periodInMinutes: 0.5 });
chrome.alarms.onAlarm.addListener((a) => { if (a.name === 'owm-reconnect') connect(); });
chrome.runtime.onStartup.addListener(connect);
chrome.runtime.onInstalled.addListener(async (d) => {
  connect();
  if (d.reason === 'install' || d.reason === 'update') {        // injeta o código novo nas abas já abertas
    for (const t of await chrome.tabs.query({ url: OUTLOOK })) chrome.tabs.reload(t.id);
  }
});
chrome.runtime.onMessage.addListener((msg, _s, reply) => {
  if (msg === 'reconnect') { if (ws) ws.close(); ws = null; connect().then(() => reply(true)); return true; }
  if (msg === 'state') { reply(state); return false; }
});
connect();
