// Conta pessoal (Outlook.com): o token MSAuth1.0 não traz o endereço; a página o descobre pela configuração do Outlook
// (ou, no plano B, pelo remetente dos itens enviados) e passa a rotular os tokens com ele. Roda os scripts reais numa janela falsa.
import assert from 'node:assert/strict';
import vm from 'node:vm';
import { readFileSync } from 'node:fs';

const src = (f) => readFileSync(new URL(`../../extension/src/${f}`, import.meta.url), 'utf8');
let n = 0;
const t = async (name, fn) => { await fn(); n++; console.log('ok', name); };

// janela falsa: fetch devolve o que o teste mandar; o hook de token observa as chamadas como no OWA
function page(handler) {
  const calls = [];
  const win = { location: { host: 'outlook.live.com' }, Headers, URL, Request: class {}, XMLHttpRequest: class { open() {} setRequestHeader() {} send() {} }, atob, JSON, Object, Promise, setTimeout, console };
  win.window = win;
  win.fetch = async (url, init) => { calls.push({ url: String(url), action: init?.headers?.action }); return handler(String(url), init); };
  win.document = { addEventListener() {} };
  vm.createContext(win);
  vm.runInContext(src('auth-hook.js'), win);
  vm.runInContext(src('owa-core.js'), win);
  return { win, calls };
}
const respond = (obj, status = 200) => ({ ok: status < 300, status, text: async () => JSON.stringify(obj), headers: new Headers() });
const login = (win, auth = 'MSAuth1.0 usertoken=abc') => win.fetch('/owa/service.svc?action=FindFolder', { headers: { authorization: auth, 'x-owa-sessionid': 's1' } });

await t('sem identidade, o token pessoal fica como "?" (como antes)', async () => {
  const { win } = page(() => respond({}));
  await login(win);
  assert.deepEqual(Object.keys(win.__owmAuths), ['?']);
});

await t('configuração do Outlook traz o endereço: a conta passa a ter nome e os novos tokens usam o mesmo rótulo', async () => {
  const { win, calls } = page((url) => respond(/GetOwaUserConfiguration/.test(url)
    ? { Body: { SessionSettings: { UserEmailAddress: 'Fulana@Orion.Example', UserPrincipalName: 'x' } } } : {}));
  await login(win);
  const addr = await win.__owm.core.resolveIdentity();
  assert.equal(addr, 'fulana@orion.example');
  assert.deepEqual(Object.keys(win.__owmAuths), ['fulana@orion.example']);
  assert.equal(win.__owm.core.currentAccount(), 'fulana@orion.example');
  assert.ok(calls.some((c) => /GetOwaUserConfiguration/.test(c.url)));
  // o OWA renova o token: continua na mesma conta, sem recriar "?"
  await login(win, 'MSAuth1.0 usertoken=renovado');
  assert.deepEqual(Object.keys(win.__owmAuths), ['fulana@orion.example']);
  assert.match(win.__owmAuths['fulana@orion.example'].authorization, /renovado/);
  // depois de resolvido, não pergunta de novo
  const antes = calls.length;
  assert.equal(await win.__owm.core.resolveIdentity(), 'fulana@orion.example');
  assert.equal(calls.length, antes);
});

await t('configuração sem endereço (ou com lixo): usa o plano B; sem plano B, continua "?" e não inventa', async () => {
  const semConfig = () => respond({ Body: { SessionSettings: { UserEmailAddress: 'não é endereço' }, Outros: [{ SmtpAddress: 'estranho@orion.example' }] } });
  let p = page(semConfig); await login(p.win);
  assert.equal(await p.win.__owm.core.resolveIdentity(async () => 'Fulana@Orion.Example'), 'fulana@orion.example');
  p = page(semConfig); await login(p.win);
  assert.equal(await p.win.__owm.core.resolveIdentity(), null, 'um SmtpAddress qualquer na resposta não vale');
  assert.deepEqual(Object.keys(p.win.__owmAuths), ['?']);
  p = page(() => respond({}, 500)); await login(p.win);   // erro do servidor
  assert.equal(await p.win.__owm.core.resolveIdentity(async () => { throw new Error('sem enviados'); }), null);
  assert.equal(await p.win.__owm.core.resolveIdentity(async () => 'lixo'), null, 'plano B também precisa ser um e-mail');
});

await t('conta corporativa (JWT) não faz nenhuma chamada extra', async () => {
  const jwt = 'Bearer x.' + Buffer.from(JSON.stringify({ upn: 'Gente@Orion.Example' })).toString('base64url') + '.z';
  const { win, calls } = page(() => respond({}));
  await login(win, jwt);
  assert.deepEqual(Object.keys(win.__owmAuths), ['gente@orion.example']);
  assert.equal(await win.__owm.core.resolveIdentity(async () => 'outro@orion.example'), null);
  assert.ok(!calls.some((c) => /GetOwaUserConfiguration/.test(c.url)));
});

console.log(`TUDO OK (${n} grupos)`);
