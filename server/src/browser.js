// Modo sem extensão: um navegador oculto, com perfil próprio, faz o papel da aba do Outlook. A janela só aparece quando
// é preciso entrar na conta. As decisões ficam aqui; o navegador em si está em edge.js (nos testes, um falso).
import { join } from 'node:path';
import { DIR } from './config.js';
import { isOutlookHost, launchEdge } from './edge.js';

export const PROFILE = () => process.env.OUTLOOK_WEB_MCP_PROFILE || join(DIR, 'edge-profile');

// só estes podem ser repetidos sozinhos depois de renovar a sessão; o que escreve ou envia nunca é repetido
const READ_ONLY = new Set(['status', 'list_mailboxes', 'list_folders', 'search', 'get_message', 'resolve_folders', 'find_page', 'get_state', 'find_people',
  'folder_id', 'get_bodies', 'get_attachment', 'get_mime', 'calendar_view', 'calendar_get', 'free_busy', 'debug_trace']);

const TIMES = { tick: 1000, loginGrace: 12000, start: 60000, login: 15 * 60000, hidden: 30000, maxAge: 12 * 3600000 };
const wait = (ms) => new Promise((r) => setTimeout(r, ms));
const fail = (code, msg) => Object.assign(new Error(msg), { code });
const ASK = 'Entre na sua conta na janela do Edge que o MCP abriu (responda "Sim" a "Continuar conectado?") e repita o pedido.';
const HOW = 'Para abrir a janela de login, use a ferramenta outlook_login.';

export class BrowserDriver {
  constructor({ launch = launchEdge, profile = PROFILE(), log = () => {}, times = {}, url } = {}) {
    Object.assign(this, { launch, profile, log, url, t: { ...TIMES, ...times } });   // url: onde abrir (conta pessoal ≠ corporativa)
    this.session = null;       // navegador oculto em uso
    this.starting = null;
    this.window = null;        // janela de login aberta
    this.needsLogin = false;
    this.asked = false;        // a janela já foi aberta sozinha desde o último acesso que deu certo
    this.loadedAt = 0;
    this.busy = 0;
    this.error = null;
  }

  status() {
    return { aberto: !!this.session, janela_de_login: !!this.window, precisa_login: this.needsLogin, erro: this.error || undefined };
  }

  async request(method, params = {}, timeoutMs = 120000) {
    if (method === 'debug_net_trace') throw fail('UNSUPPORTED', 'o rastreio de rede só existe no modo extensão (use outlook_debug_trace sem network)');
    const s = await this.#ready();
    this.busy++;
    try { return await this.#call(s, method, params, timeoutMs); }
    catch (e) {
      if (e.code !== 'SESSION') throw e;
      this.log('sessão do Outlook expirada: recarregando a página');
      await this.#reload(s);
      const again = await this.#ready();
      if (READ_ONLY.has(method)) return await this.#call(again, method, params, timeoutMs);
      throw fail('SESSION', `${e.message} A página foi recarregada; confira o resultado antes de repetir (nada é repetido sozinho).`);
    } finally { this.busy--; }
  }

  async #call(s, method, params, timeoutMs) {
    // a página pode estar recarregando por conta própria: enquanto o código não entrou, nada foi executado
    for (let i = 0; ; i++) {
      const r = await s.call(method, params, timeoutMs);
      if (r && !r.notLoaded) { if (r.ok) return r.result; throw fail(r.code, r.error); }
      if (i >= 20) throw new Error('o Outlook não terminou de carregar no navegador do MCP');
      await wait(this.t.tick);
    }
  }

  async #ready() {
    if (this.window) throw fail('LOGIN', ASK);
    if (this.starting) return this.starting;
    const s = this.session;
    if (s) {
      const st = await s.state().catch(() => null);
      const old = Date.now() - this.loadedAt > this.t.maxAge && !this.busy;
      if (st?.account && isOutlookHost(st.host) && !old) return s;
      if (!st) { await this.#drop(); }                                  // página travada ou navegador morto
      else if (old) { await this.#reload(s); }
    }
    if (!this.starting) this.starting = this.#start().finally(() => { this.starting = null; });
    return this.starting;
  }

  async #reload(s) {
    if (Date.now() - this.loadedAt < this.t.tick * 20) return;          // outro pedido acabou de recarregar
    this.loadedAt = Date.now();
    await s.reload().catch(() => {});
    await wait(this.t.tick * 3);                                        // a página antiga ainda responde por um instante
  }

  async #open(visible) {
    let s;
    // o Edge às vezes sai ao abrir (perfil ainda ocupado, atualização): visto ao vivo por alguns segundos
    for (const pause of [2, 5, 10, 0]) {
      try { s = await this.launch({ profile: this.profile, visible, ...(this.url ? { url: this.url } : {}) }); break; }
      catch (e) { if (!pause) throw e; this.log('o navegador não abriu, tentando de novo:', e.message); await wait(this.t.tick * pause); }
    }
    s.onExit(() => { if (this.session === s) this.session = null; });
    return s;
  }

  async #drop() {
    const s = this.session;
    this.session = null;
    if (s) await s.close().catch(() => {});
  }

  async #start() {
    let s = this.session;
    try {
      if (!s) { s = await this.#open(false); this.session = s; this.loadedAt = Date.now(); }
      const t0 = Date.now();
      let awaySince = 0, host = '';
      while (Date.now() - t0 < this.t.start) {
        const st = await s.state().catch(() => null);
        if (st) {
          host = st.host;
          if (st.account && isOutlookHost(st.host)) { this.needsLogin = false; this.asked = false; this.error = null; return s; }
          // fora do Outlook por um tempo = tela de login (da Microsoft ou da empresa); passagem rápida é login automático
          const away = /\./.test(st.host) && !isOutlookHost(st.host);
          awaySince = away ? awaySince || Date.now() : 0;
          if (awaySince && Date.now() - awaySince >= this.t.loginGrace) break;
        }
        await wait(this.t.tick);
      }
      if (!awaySince) throw new Error(`o Outlook não carregou no navegador do MCP (página: ${host || 'sem conexão'}). Confira a internet e tente de novo.`);
    } catch (e) {
      this.error = e.message;
      await this.#drop();
      throw e;
    }
    this.needsLogin = true;
    await this.#drop();
    const opened = !this.asked;          // sozinha, só uma vez: depois, a pedido
    if (opened) this.login().catch((e) => this.log('login:', e.message));
    throw fail('LOGIN', opened ? ASK : `O MCP precisa que você entre na conta de novo. ${HOW}`);
  }

  // Pedido do usuário (outlook_login): se o acesso já funciona, não mexe em nada; senão abre a janela.
  async signIn() {
    if (!this.window && !this.needsLogin) {
      try {
        await this.request('list_folders', {}, 30000);                   // só vale uma leitura de verdade no servidor
        const st = await this.session?.state().catch(() => null);
        return { ja_conectado: true, conta: st?.account || undefined };
      } catch (e) { if (e.code !== 'LOGIN' && e.code !== 'SESSION') throw e; }
    }
    return this.login();
  }

  // Janela visível para entrar na conta. Fecha sozinha quando o Outlook abre; o próximo pedido volta a usar o oculto.
  async login() {
    if (this.window) return { janela_aberta: true, o_que_fazer: ASK };
    this.asked = true;
    this.loggedIn = false;
    const opening = (async () => { await this.#drop(); return this.#open(true); })();
    this.window = opening;
    let s;
    try { s = await opening; }
    catch (e) { this.window = null; this.error = e.message; throw e; }
    let closed = false;
    s.onExit(() => { closed = true; });
    this.loginDone = (async () => {
      const t0 = Date.now();
      let away = false, hiddenAt = 0, gaveBack = false;
      while (!closed && Date.now() - t0 < this.t.login) {
        const st = await s.state().catch(() => null);
        if (st?.account && isOutlookHost(st.host)) { this.loggedIn = true; this.needsLogin = false; this.asked = false; this.error = null; this.log('login concluído'); await wait(this.t.tick * 3); break; }
        // só a sequência de login fica à vista: de volta ao Outlook, a janela é minimizada enquanto termina
        if (st && /\./.test(st.host) && !isOutlookHost(st.host)) {
          away = true;
          if (hiddenAt) { hiddenAt = 0; await s.minimize(false).catch(() => {}); }
        } else if (st && isOutlookHost(st.host) && away && !gaveBack) {
          if (!hiddenAt) { hiddenAt = Date.now(); await s.minimize(true).catch(() => {}); }
          else if (Date.now() - hiddenAt > this.t.hidden) { gaveBack = true; hiddenAt = 0; await s.minimize(false).catch(() => {}); }   // o Outlook quer algo
        }
        await wait(this.t.tick);
      }
      await s.close().catch(() => {});
      this.window = null;
    })();
    return { janela_aberta: true, o_que_fazer: ASK };
  }

  async stop() {
    const w = this.window;
    this.window = null;
    if (w) await Promise.resolve(w).then((s) => s.close()).catch(() => {});
    await this.#drop();
  }
}
