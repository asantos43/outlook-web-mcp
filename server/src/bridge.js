// Ponte local entre o servidor MCP e o Outlook Web: por um navegador oculto que o próprio hub controla (modo
// "navegador", o padrão; browser.js) ou pela extensão (modo "extensao"). As outras instâncias falam com o hub do mesmo jeito.
//
// Hub: a primeira instância abre ws://127.0.0.1:<porta>.
//   /ext   — a extensão (Origin precisa ser chrome-extension://<ID permitido>) + token no "hello".
//   /relay — outras instâncias deste servidor (outra sessão do Claude Code ou do Codex); sem Origin (navegador sempre manda) + token.
// Relay: se a porta já está em uso, esta instância repassa os pedidos ao hub. Se o hub cair, tenta virar hub.
import { timingSafeEqual } from 'node:crypto';
import { WebSocketServer, WebSocket } from 'ws';
import { BrowserDriver } from './browser.js';
import { currentAccount, listAccounts, withAccount } from './accounts.js';

const log = (...a) => process.stderr.write('[outlook-web-mcp] ' + a.join(' ') + '\n');
const sameToken = (a, b) => {
  const x = Buffer.from(String(a || '')), y = Buffer.from(String(b || ''));
  return x.length === y.length && timingSafeEqual(x, y);
};

export class Bridge {
  constructor(cfg, { driver, makeDriver } = {}) {
    this.cfg = cfg;
    this.browser = cfg.modo === 'navegador';
    this.driver = driver || null;            // conta única implícita (nenhuma conta cadastrada)
    this.drivers = new Map();                // id da conta -> navegador dela (um perfil por conta)
    this.makeDriver = makeDriver || ((acc) => new BrowserDriver({ log, profile: acc.perfil, url: acc.url }));
    this.mode = 'starting';
    this.ext = null;            // { ws, info, at }
    this.pending = new Map();   // id -> { resolve, reject, timer }
    this.seq = 0;
  }

  start() { this.#becomeHub(); }

  #becomeHub() {
    const wss = new WebSocketServer({
      host: '127.0.0.1', port: this.cfg.port, maxPayload: 64 * 1024 * 1024,
      verifyClient: ({ req }) => {
        const origin = req.headers.origin;
        if (req.url === '/ext') return !this.browser && !!origin && this.cfg.extension_ids.some((id) => origin === `chrome-extension://${id}`);
        if (req.url === '/relay') return !origin;
        return false;
      },
    });
    wss.on('listening', () => { this.mode = 'hub'; this.wss = wss; log(`ponte ouvindo em 127.0.0.1:${this.cfg.port}`); });
    wss.on('error', (e) => {
      if (e.code === 'EADDRINUSE') { wss.close(); this.#becomeRelay(); }
      else log('erro na ponte:', e.message);
    });
    wss.on('connection', (ws, req) => this.#onConnection(ws, req.url));
  }

  #onConnection(ws, path) {
    let authed = false;
    const helloTimer = setTimeout(() => { if (!authed) ws.close(4001, 'hello timeout'); }, 5000);
    ws.on('message', (raw) => {
      let m; try { m = JSON.parse(raw); } catch { return; }
      if (!authed) {
        if (m.type !== 'hello' || !sameToken(m.token, this.cfg.token)) { ws.close(4003, 'token inválido'); return; }
        authed = true; clearTimeout(helloTimer);
        if (path === '/ext') {
          if (this.ext && this.ext.ws !== ws) this.ext.ws.close(4000, 'substituída por nova conexão');
          this.ext = { ws, info: m.info || {}, at: Date.now() };
          log('extensão conectada', m.info?.version ? `v${m.info.version}` : '');
        }
        ws.send(JSON.stringify({ type: 'welcome' }));
        return;
      }
      if (path === '/ext') {
        if (m.type === 'ping') { this.ext.at = Date.now(); if (m.info) this.ext.info = m.info; ws.send(JSON.stringify({ type: 'pong' })); return; }
        if (m.id != null) this.#settle(m);
      } else if (m.id != null && m.method) {      // pedido vindo de um relay (a conta viaja junto)
        withAccount(m.account ?? null, () => this.request(m.method, m.params, m.timeoutMs))
          .then((result) => ws.send(JSON.stringify({ id: m.id, result })))
          .catch((e) => ws.send(JSON.stringify({ id: m.id, error: { message: e.message, code: e.code } })));
      }
    });
    ws.on('close', () => {
      clearTimeout(helloTimer);
      if (this.ext && this.ext.ws === ws) { this.ext = null; log('extensão desconectada'); this.#failAll('a extensão desconectou'); }
    });
  }

  #becomeRelay() {
    this.mode = 'relay';
    const ws = new WebSocket(`ws://127.0.0.1:${this.cfg.port}/relay`, { maxPayload: 64 * 1024 * 1024 });
    ws.on('open', () => ws.send(JSON.stringify({ type: 'hello', token: this.cfg.token })));
    ws.on('message', (raw) => {
      let m; try { m = JSON.parse(raw); } catch { return; }
      if (m.type === 'welcome') { this.hub = ws; log('repassando pedidos para a ponte de outra instância'); return; }
      if (m.id != null) this.#settle(m);
    });
    ws.on('close', () => {
      if (this.hub === ws) this.hub = null;
      this.#failAll('a ponte (outra instância) fechou');
      setTimeout(() => this.#becomeHub(), 500 + Math.random() * 1000);   // tenta assumir a porta
    });
    ws.on('error', () => {});
  }

  #settle(m) {
    const p = this.pending.get(m.id);
    if (!p) return;
    this.pending.delete(m.id); clearTimeout(p.timer);
    if (m.error) { const e = new Error(m.error.message || 'erro'); e.code = m.error.code; p.reject(e); }
    else p.resolve(m.result);
  }

  #failAll(why) {
    for (const [id, p] of this.pending) { clearTimeout(p.timer); p.reject(new Error(why)); this.pending.delete(id); }
  }

  // Navegador da conta da chamada. Sem conta (nenhuma cadastrada): o navegador único de sempre.
  #drive(account = currentAccount()) {
    if (!account) return (this.driver ||= new BrowserDriver({ log }));
    let d = this.drivers.get(account);
    if (!d) {
      const acc = listAccounts().find((a) => a.id === account);
      if (!acc) throw new Error(`a conta "${account}" não está cadastrada`);
      d = this.makeDriver(acc);
      this.drivers.set(account, d);
    }
    return d;
  }

  async stop() { await Promise.all([this.driver, ...this.drivers.values()].map((d) => d?.stop())); }

  status() {
    if (this.mode === 'hub') {
      if (this.browser) {
        const contas = listAccounts();
        // com contas cadastradas: o estado de cada uma (sem abrir navegador só para olhar)
        return { bridge: 'hub', port: this.cfg.port, modo: 'navegador',
          ...(contas.length ? { contas: contas.map((a) => ({ id: a.id, tipo: a.tipo, navegador: this.drivers.has(a.id) ? this.drivers.get(a.id).status() : { aberto: false } })) }
            : { navegador: this.#drive(null).status() }) };
      }
      return { bridge: 'hub', port: this.cfg.port, extension_connected: !!this.ext,
        extension: this.ext ? { ...this.ext.info, last_seen_s: Math.round((Date.now() - this.ext.at) / 1000) } : null };
    }
    return { bridge: this.mode, port: this.cfg.port, hub_connected: !!this.hub };
  }

  // Envia um comando para a extensão (direto, ou via hub) e espera a resposta.
  request(method, params = {}, timeoutMs = 120000) {
    return new Promise((resolve, reject) => {
      let target;
      const account = currentAccount();
      if (this.mode === 'hub') {
        if (method === '__bridge_status') return resolve(this.status());
        if (account && !this.browser) return reject(new Error('várias contas só funcionam no modo navegador (no modo extensão, a aba do usuário é a única conta)'));
        if (method === '__login') {
          if (!this.browser) return reject(new Error('o login pela janela é do modo navegador; no modo extensão, entre no Outlook Web (https://outlook.cloud.microsoft) no seu navegador e deixe a aba aberta'));
          try { return this.#drive(account).signIn().then(resolve, reject); } catch (e) { return reject(e); }
        }
        if (this.browser) { try { return this.#drive(account).request(method, params, timeoutMs).then(resolve, reject); } catch (e) { return reject(e); } }
        target = this.ext?.ws;
        if (!target) return reject(new Error(
          'A extensão Outlook Web MCP não está conectada. Abra o Outlook Web no Chrome/Edge com a extensão instalada e pareada ' +
          '(ícone da extensão → cole o token de `npm run pair`).'));
      } else {
        target = this.hub;
        if (!target) return reject(new Error('Ponte indisponível (outra instância do servidor está iniciando). Tente de novo em alguns segundos.'));
      }
      const id = ++this.seq;
      // modo navegador: o primeiro pedido espera o navegador abrir
      const timer = setTimeout(() => { this.pending.delete(id); reject(new Error(`sem resposta em ${timeoutMs / 1000}s (${method})`)); }, timeoutMs + (this.browser ? 60000 : 0));
      this.pending.set(id, { resolve, reject, timer });
      target.send(JSON.stringify({ id, method, params, timeoutMs, account }));
    });
  }
}
