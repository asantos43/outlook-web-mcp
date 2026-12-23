// Chamadas internas do Outlook Web (/owa/service.svc), com a sessão capturada por auth-hook.js.
// Base validada no Outlook Email Archiver (30/11/2026):
//  - grupos: cabeçalhos x-owa-explicitlogonuser + x-anchormailbox = endereço do grupo
//  - prefer IdType="EntryId" em TODAS as chamadas (senão vêm IDs imutáveis AAkA… e Move/Delete falham)
(() => {
  const O = (window.__owm = window.__owm || {});
  const ENTRYID = 'IdType="EntryId", exchange.behavior="IncludeThirdPartyOnlineMeetingProviders"';
  const HDR = {
    __type: 'JsonRequestHeaders:#Exchange', RequestServerVersion: 'V2018_01_08',
    TimeZoneContext: { __type: 'TimeZoneContext:#Exchange', TimeZoneDefinition: { __type: 'TimeZoneDefinitionType:#Exchange', Id: 'E. South America Standard Time' } },
  };
  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  const err = (code, msg) => Object.assign(new Error(msg), { code });

  const P = (f) => ({ __type: 'PropertyUri:#Exchange', FieldURI: f });
  const XP = (tag, type) => ({ __type: 'ExtendedPropertyUri:#Exchange', PropertyTag: tag, PropertyType: type });

  const auths = () => Object.values(window.__owmAuths || {});
  function pickAuth(mailbox) {
    const all = auths();
    if (!all.length) return null;
    const dom = (mailbox || '').split('@')[1];
    const same = all.filter((a) => dom && a.account.endsWith('@' + dom)).sort((x, y) => y.at - x.at);
    return same[0] || all.sort((x, y) => y.at - x.at)[0];
  }

  async function waitAuth(after, mailbox, maxMs) {
    const t0 = Date.now();
    while (!((pickAuth(mailbox) || {}).at > after)) {
      if (Date.now() - t0 > maxMs) {
        throw err('SESSION', 'Sessão do Outlook ainda não capturada (ou expirada). Clique em qualquer pasta do Outlook Web na aba aberta e tente de novo.');
      }
      await sleep(500);
    }
  }

  // opts.once: sem nova tentativa em erro de rede/5xx (envio não pode duplicar). 401/440 ainda reautentica (pedido não foi processado).
  async function call(action, body, mailbox, opts = {}) {
    const doFetch = window.__owmFetch || window.fetch.bind(window);
    let last = '';
    for (let attempt = 0; attempt < 5; attempt++) {
      if (!pickAuth(mailbox)) await waitAuth(0, mailbox, 20000);
      const A = pickAuth(mailbox);
      const headers = {
        action, 'content-type': 'application/json; charset=utf-8', authorization: A.authorization,
        'x-req-source': 'Mail', 'x-owa-actionsource': action, prefer: ENTRYID,
      };
      if (A.sessionId) headers['x-owa-sessionid'] = A.sessionId;
      if (A.clientVersion) headers['x-client-version'] = A.clientVersion;
      if (mailbox) { headers['x-owa-explicitlogonuser'] = mailbox; headers['x-anchormailbox'] = mailbox; }
      let r;
      try {
        r = await doFetch(`/owa/service.svc?action=${action}&app=Mail`, {
          method: 'POST', headers, credentials: 'include',
          body: JSON.stringify({ __type: `${action}JsonRequest:#Exchange`, Header: HDR, Body: body }),
        });
      } catch (e) {
        if (opts.once) throw err('UNCERTAIN', `${action}: falha de rede, resultado incerto (${e.message})`);
        last = 'rede: ' + e.message; await sleep(2000 * (attempt + 1)); continue;
      }
      if (r.status === 401 || r.status === 440) { await waitAuth(A.at, mailbox, 30000); continue; }
      const text = await r.text();
      if (/OwaExplicitLogonException|ErrorNonExistentMailbox/i.test(text) || (mailbox && /ErrorAccessDenied/i.test(text))) {
        throw err('NOACCESS', `sem acesso à caixa ${mailbox || ''} (${action}, HTTP ${r.status}). Em grupos, o usuário precisa ser MEMBRO.`);
      }
      // opts.probe: teste de formato (propriedade/ação aceita?) — erro do servidor volta na hora, sem novas tentativas
      if (opts.probe && !r.ok) throw new Error(`${action} HTTP ${r.status}: ${text.slice(0, 300)}`);
      if (r.status === 429 || r.status >= 500) {
        last = `HTTP ${r.status}: ${text.slice(0, 200)}`;
        if (opts.once) throw err('UNCERTAIN', `${action}: ${last}`);
        const ra = parseInt(r.headers.get('retry-after') || '0', 10);
        await sleep(Math.max(ra * 1000, 2000 * (attempt + 1))); continue;
      }
      if (!r.ok) throw new Error(`${action} HTTP ${r.status}: ${text.slice(0, 300)}`);
      const json = JSON.parse(text);
      if (opts.raw) return json.Body ?? json;   // respostas fora do padrão ResponseMessages (ex. disponibilidade)
      return json.Body?.ResponseMessages?.Items || [];
    }
    throw err('RETRIES', `${action}: muitas tentativas sem sucesso (${last})`);
  }

  const ok = (m, what) => {
    if (m?.ResponseClass !== 'Success') throw new Error(`${what}: ${m?.ResponseCode || '?'} ${m?.MessageText || ''}`.trim());
    return m;
  };

  // Ação sem corpo padrão (ex.: lista de grupos), usada só para descobrir qual ação o tenant aceita.
  async function rawAction(action, body) {
    const doFetch = window.__owmFetch || window.fetch.bind(window);
    if (!pickAuth(null)) await waitAuth(0, null, 20000);
    const A = pickAuth(null);
    const headers = { action, 'content-type': 'application/json; charset=utf-8', authorization: A.authorization, 'x-req-source': 'Mail', 'x-owa-actionsource': action, prefer: ENTRYID };
    if (A.sessionId) headers['x-owa-sessionid'] = A.sessionId;
    if (A.clientVersion) headers['x-client-version'] = A.clientVersion;
    const r = await doFetch(`/owa/service.svc?action=${action}&app=Mail`, { method: 'POST', headers, credentials: 'include',
      body: JSON.stringify({ __type: `${action}JsonRequest:#Exchange`, Header: HDR, Body: body }) });
    const text = await r.text();
    if (!r.ok) throw new Error(`HTTP ${r.status}: ${text.slice(0, 160)}`);
    return JSON.parse(text);
  }

  // Conta pessoal (Outlook.com): o token (MSAuth1.0) não é um JWT e não traz o endereço. Descobre-o pela configuração do próprio
  // Outlook (GetOwaUserConfiguration → SessionSettings); se não vier, por `fallback` (o remetente dos itens enviados).
  // Só endereços de e-mail válidos valem; nunca se adivinha.
  const EMAIL = /^[^\s@<>"]+@[^\s@<>"]+\.[^\s@<>"]+$/;
  const findSettings = (o, d = 0) => {
    if (!o || typeof o !== 'object' || d > 6) return null;
    if (o.SessionSettings && typeof o.SessionSettings === 'object') return o.SessionSettings;
    for (const v of Object.values(o)) { const r = findSettings(v, d + 1); if (r) return r; }
    return null;
  };
  const ownAddress = (resp) => {
    const s = findSettings(resp);
    if (!s) return null;
    for (const k of ['UserEmailAddress', 'PrimarySmtpAddress', 'LogonEmailAddress', 'UserPrincipalName']) {
      const v = typeof s[k] === 'string' ? s[k].trim() : '';
      if (EMAIL.test(v)) return v.toLowerCase();
    }
    return null;
  };
  async function resolveIdentity(fallback) {
    if (window.__owmIdentity) return window.__owmIdentity;
    if (!(window.__owmAuths || {})['?']) return null;   // só quando há token sem endereço
    let addr = null;
    try { addr = ownAddress(await rawAction('GetOwaUserConfiguration', { __type: 'GetOwaUserConfigurationRequest:#Exchange' })); } catch (e) { /* plano B */ }
    if (!addr && fallback) { try { addr = await fallback(); } catch (e) { /* segue sem */ } }
    if (!addr || !EMAIL.test(addr)) return null;
    addr = addr.toLowerCase();
    window.__owmIdentity = addr;   // auth-hook.js passa a rotular os próximos tokens com este endereço
    const old = window.__owmAuths['?'];
    if (old) { delete window.__owmAuths['?']; window.__owmAuths[addr] = { ...(window.__owmAuths[addr] || {}), ...old, account: addr }; }
    return addr;
  }

  const currentAccount = () => (pickAuth(null) || {}).account || null;

  O.core = { call, ok, rawAction, P, XP, pickAuth, auths, currentAccount, resolveIdentity, ownAddress, err, sleep };
})();
