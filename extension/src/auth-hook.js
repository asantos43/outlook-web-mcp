// Roda no contexto da página (world MAIN), antes do Outlook Web carregar.
// Observa as chamadas do próprio OWA para /owa/service.svc e guarda o último cabeçalho Authorization
// (o OWA renova o token sozinho; sempre usamos o mais recente). Nada sai do navegador.
(() => {
  if (window.__owmAuthHooked) return;
  window.__owmAuthHooked = true;

  const isOwa = (u) => !!u && String(u).includes('/owa/service.svc');
  // Conta dona do token (o Outlook pode ter mais de uma conta aberta): lê o "upn" do JWT, só localmente.
  const accountOf = (auth) => {
    try {
      const p = auth.split(' ')[1].split('.')[1].replace(/-/g, '+').replace(/_/g, '/');
      const j = JSON.parse(atob(p + '==='.slice((p.length + 3) % 4)));
      return String(j.upn || j.preferred_username || j.unique_name || j.email || window.__owmIdentity || '?').toLowerCase();
    } catch (e) { return window.__owmIdentity || '?'; }   // conta pessoal: sem JWT; o endereço vem de owa-core.js (resolveIdentity)
  };
  window.__owmAuths = window.__owmAuths || {};
  const store = (auth, sid, ver) => {
    if (!auth || !/^(bearer|msauth1\.0) /i.test(auth)) return;   // MSAuth1.0: conta pessoal (Outlook.com), token que não é JWT
    const acct = accountOf(auth);
    const prev = window.__owmAuths[acct] || {};
    const a = { account: acct, authorization: auth, sessionId: sid || prev.sessionId, clientVersion: ver || prev.clientVersion, at: Date.now() };
    window.__owmAuths[acct] = a;
    window.__owmAuth = a;                               // mais recente (qualquer conta)
  };

  // Diagnóstico: últimas 40 chamadas do próprio OWA (ação + estrutura do corpo; textos longos cortados; sem cabeçalhos de autenticação).
  // Fica só na memória da página; lido pela ferramenta outlook_debug_trace.
  window.__owmTrace = window.__owmTrace || [];
  const shape = (v, d = 0) => {
    if (d > 12) return '…';
    if (typeof v === 'string') return v.length > 60 ? v.slice(0, 40) + `…(${v.length})` : v;
    if (Array.isArray(v)) return v.slice(0, 5).map((x) => shape(x, d + 1));
    if (v && typeof v === 'object') { const o = {}; for (const k of Object.keys(v)) o[k] = shape(v[k], d + 1); return o; }
    return v;
  };
  const trace = (url, headers, body) => {
    try {
      const action = (/[?&]action=([^&]+)/.exec(url) || [])[1] || headers.get('action');
      if (!action || /^(GetConversationItems|FindConversation|FindItem|GetItem|FindFolder|GetFolder|GetAccessTokenforResource|SubscribeToNotification|GetOwaUserConfiguration|LogDatapoint|Ping)$/i.test(action)) return;
      let raw = typeof body === 'string' ? body : null;
      if (!raw && headers.get('x-owa-urlpostdata')) raw = decodeURIComponent(headers.get('x-owa-urlpostdata'));
      let parsed = null; try { parsed = raw ? shape(JSON.parse(raw)) : null; } catch (e) { parsed = String(raw).slice(0, 200); }
      window.__owmTrace.push({ at: new Date().toISOString(), action, url: String(url).replace(/^https?:\/\/[^/]+/, '').slice(0, 120), body: parsed });
      if (window.__owmTrace.length > 40) window.__owmTrace.shift();
    } catch (e) {}
  };

  const origFetch = window.fetch;
  window.__owmFetch = origFetch.bind(window);          // a extensão usa o fetch original (não se auto-captura)
  window.fetch = function (input, init) {
    try {
      const url = typeof input === 'string' || input instanceof URL ? String(input) : input && input.url;
      if (isOwa(url)) {
        const h = new Headers((init && init.headers) || (input instanceof Request ? input.headers : undefined));
        store(h.get('authorization'), h.get('x-owa-sessionid'), h.get('x-client-version'));
        trace(url, h, init && init.body);
      }
    } catch (e) { /* nunca atrapalhar o OWA */ }
    return origFetch.apply(this, arguments);
  };

  const xo = XMLHttpRequest.prototype.open, xs = XMLHttpRequest.prototype.setRequestHeader, xsend = XMLHttpRequest.prototype.send;
  XMLHttpRequest.prototype.open = function (m, u) { this.__owmUrl = u; this.__owmH = null; return xo.apply(this, arguments); };
  XMLHttpRequest.prototype.setRequestHeader = function (k, v) {
    try { if (isOwa(this.__owmUrl)) { (this.__owmH = this.__owmH || {})[String(k).toLowerCase()] = v; } } catch (e) {}
    return xs.apply(this, arguments);
  };
  XMLHttpRequest.prototype.send = function () {
    try { const h = this.__owmH; if (h) { store(h['authorization'], h['x-owa-sessionid'], h['x-client-version']); trace(this.__owmUrl, new Headers(h), arguments[0]); } } catch (e) {}
    return xsend.apply(this, arguments);
  };
})();
