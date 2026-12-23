// Contas: cadastro, escolha da conta (sem conta principal), contexto por chamada e pasta de estado por conta.
import assert from 'node:assert/strict';
import { existsSync, mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
const home = mkdtempSync(join(tmpdir(), 'owm-contas-'));
process.env.OUTLOOK_WEB_MCP_HOME = home;
delete process.env.OUTLOOK_WEB_MCP_ACCOUNT;
const A = await import('../src/accounts.js');

let n = 0;
const t = async (name, fn) => { await fn(); n++; console.log('ok', name); };
const cfg = (contas) => ({ contas });
const two = A.listAccounts(cfg([{ id: 'work' }, { id: 'home', tipo: 'pessoal' }]));

await t('cadastro: tipo padrão corp, perfil próprio por conta, ids inválidos ou repetidos recusados', () => {
  assert.equal(two[0].tipo, 'corp');
  assert.equal(two[1].tipo, 'pessoal');
  assert.ok(two[0].perfil.endsWith(join('accounts', 'work', 'edge-profile')));
  assert.notEqual(two[0].perfil, two[1].perfil);
  assert.deepEqual(A.listAccounts(cfg([{ id: 'x', perfil: 'C:\\perfil-antigo' }]))[0].perfil, 'C:\\perfil-antigo');
  assert.throws(() => A.listAccounts(cfg([{ id: 'Work Mail' }])), /id inválido/);
  assert.throws(() => A.listAccounts(cfg([{ id: '../fora' }])), /id inválido/);
  assert.throws(() => A.listAccounts(cfg([{ id: 'a' }, { id: 'a' }])), /repetida/);
  assert.throws(() => A.listAccounts(cfg([{ id: 'a', tipo: 'outro' }])), /tipo de conta desconhecido/);
  assert.deepEqual(A.listAccounts({}), []);
});

await t('sem contas cadastradas: modo antigo, conta nula, estado na raiz', () => {
  assert.equal(A.resolveAccount({ accounts: [], env: '' }), null);
  assert.equal(A.accountDir(null), home);
});

await t('uma conta só: vale sozinha, sem precisar dizer qual', () => {
  assert.equal(A.resolveAccount({ accounts: [two[0]], env: '' }), 'work');
});

await t('várias contas e nenhuma indicação: erro que lista as contas (nunca a primeira)', () => {
  assert.throws(() => A.resolveAccount({ accounts: two, env: '' }), (e) => /nenhuma é principal/.test(e.message) && /work, home/.test(e.message));
});

await t('ordem: argumento > apelido #n; conta desconhecida é recusada', () => {
  assert.equal(A.resolveAccount({ accounts: two, env: '', explicit: 'home' }), 'home');
  assert.equal(A.resolveAccount({ accounts: two, env: '', fromHandle: 'work' }), 'work');
  assert.equal(A.resolveAccount({ accounts: two, env: '', explicit: 'home', fromHandle: 'work' }), 'home');
  assert.throws(() => A.resolveAccount({ accounts: two, env: '', explicit: 'nada' }), /não existe/);
  assert.throws(() => A.resolveAccount({ accounts: [], env: '', explicit: 'work' }), /nenhuma conta está cadastrada/);
});

await t('sessão fixada (rotina): só enxerga a própria conta; as outras são recusadas', () => {
  assert.equal(A.resolveAccount({ accounts: two, env: 'home' }), 'home');
  assert.equal(A.resolveAccount({ accounts: two, env: 'home', explicit: 'home' }), 'home');
  assert.throws(() => A.resolveAccount({ accounts: two, env: 'home', explicit: 'work' }), /só pode usar a conta "home"/);
  assert.throws(() => A.resolveAccount({ accounts: two, env: 'home', fromHandle: 'work' }), /só pode usar "home"/);
  assert.throws(() => A.resolveAccount({ accounts: two, env: 'fantasma' }), /não existe/);
});

await t('contexto: a conta acompanha a chamada, inclusive após await, e duas chamadas não se misturam', async () => {
  assert.equal(A.currentAccount(), null);
  assert.equal(A.inAccountContext(), false);
  const wait = (ms) => new Promise((r) => setTimeout(r, ms));
  const seen = [];
  await Promise.all([
    A.withAccount('work', async () => { await wait(20); seen.push(['work', A.currentAccount()]); }),
    A.withAccount('home', async () => { await wait(5); seen.push(['home', A.currentAccount()]); }),
  ]);
  for (const [esperada, vista] of seen) assert.equal(vista, esperada);
  assert.equal(A.currentAccount(), null, 'fora da chamada volta a ser nula');
});

await t('pasta de estado: uma por conta, criada sob demanda, nunca fora de accounts/', () => {
  const w = A.accountDir('work'), h = A.accountDir('home');
  assert.ok(existsSync(w) && existsSync(h));
  assert.notEqual(w, h);
  assert.ok(w.startsWith(join(home, 'accounts')));
  assert.throws(() => A.accountDir('..'), /inválido/);
  assert.equal(A.withAccount('home', () => A.accountDir()), h, 'sem argumento usa a conta da chamada');
});

await t('config.json: contas cadastradas são lidas e o resto do arquivo é preservado', async () => {
  const { loadConfig } = await import('../src/config.js');
  loadConfig();                                  // cria config.json com porta e token
  const file = join(home, 'config.json');
  const atual = JSON.parse(readFileSync(file, 'utf8'));
  writeFileSync(file, JSON.stringify({ ...atual, contas: [{ id: 'work' }, { id: 'home', tipo: 'pessoal' }] }));
  const ids = A.listAccounts().map((a) => a.id);
  assert.deepEqual(ids, ['work', 'home']);
  const depois = JSON.parse(readFileSync(file, 'utf8'));
  assert.equal(depois.token, atual.token, 'o token não muda');
});

console.log(`TUDO OK (${n} grupos)`);
