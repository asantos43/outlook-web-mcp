// Hook de avisos (tools/alerts-hook.mjs) e sua instalação (tools/claude-hook.mjs).
// Executa o hook como o Claude Code executa a forma exec (programa + args, sem shell), com o que está no settings.json.
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { appendFileSync, mkdirSync, mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';

let n = 0;
const t = async (name, fn) => { await fn(); n++; console.log('ok', name); };
const tool = (f) => fileURLToPath(new URL(`../../tools/${f}`, import.meta.url));
// pasta com espaço no nome: sem shell, não precisa de aspas
const dir = mkdtempSync(join(tmpdir(), 'owm hook '));
const settings = join(dir, 'settings.json');
const run = (args) => spawnSync(process.execPath, [tool('claude-hook.mjs'), ...args, '--settings', settings], { encoding: 'utf8' });
const read = () => JSON.parse(readFileSync(settings, 'utf8'));
const ours = (s, ev) => (s.hooks?.[ev] || []).flatMap((g) => g.hooks).filter((h) => JSON.stringify(h).includes('alerts-hook.mjs'));

await t('instalar: forma exec nos dois eventos, preserva o que existe, troca a entrada antiga em formato de shell, não duplica', () => {
  writeFileSync(settings, JSON.stringify({ model: 'x', hooks: {
    UserPromptSubmit: [{ hooks: [{ type: 'command', command: 'echo outro' }] }, { hooks: [{ type: 'command', command: '"C:/n/node.exe" "C:/a/tools/alerts-hook.mjs"' }] }],
    Stop: [{ hooks: [{ type: 'command', command: 'x' }] }] } }));
  assert.equal(run(['install']).status, 0);
  assert.equal(run(['install', '--background-ms', '10000']).status, 0);
  const s = read();
  for (const ev of ['SessionStart', 'UserPromptSubmit']) {
    const h = ours(s, ev);
    assert.equal(h.length, 1, ev);
    assert.ok(Array.isArray(h[0].args) && h[0].args[0].endsWith('/tools/alerts-hook.mjs'), 'forma exec');
    assert.doesNotMatch(h[0].command, /"/);
  }
  assert.equal(s.hooks.UserPromptSubmit[0].hooks[0].command, 'echo outro');
  assert.equal(s.hooks.Stop.length, 1);
  assert.equal(s.env.CLAUDE_CODE_MCP_AUTO_BACKGROUND_MS, '10000');
});

const home = mkdtempSync(join(tmpdir(), 'owm hook home '));
const ev = (seq, extra = {}) => appendFileSync(join(home, 'events.jsonl'),
  JSON.stringify({ seq, at: new Date().toISOString(), type: 'email', tags: ['regra'], id: `#${seq}`, from: 'bia@orion.com', subject: `Aviso ${seq}`, ...extra }) + '\n');
// roda o comando que ficou no settings.json, do jeito que o Claude Code roda a forma exec
const hook = (event, session = 's1', entrypoint = 'cli') => {
  const h = ours(read(), event)[0];
  const r = spawnSync(h.command, h.args, { encoding: 'utf8', input: JSON.stringify({ session_id: session, hook_event_name: event }),
    env: { ...process.env, OUTLOOK_WEB_MCP_HOME: home, CLAUDE_CODE_ENTRYPOINT: entrypoint } });
  assert.equal(r.status, 0, r.stderr);
  return r.stdout ? JSON.parse(r.stdout).hookSpecificOutput : null;
};

await t('SessionStart: lembra de ligar a espera só com os avisos ligados', () => {
  assert.equal(hook('SessionStart'), null);
  writeFileSync(join(home, 'watch.json'), JSON.stringify({ enabled: true }));
  const o = hook('SessionStart');
  assert.equal(o.hookEventName, 'SessionStart');
  assert.match(o.additionalContext, /NESTA CONEXÃO.*outlook_wait_events/);
});

await t('sessão sem interação (claude -p / SDK): nada é injetado nem consumido', () => {
  ev(1);
  assert.equal(hook('SessionStart', 'p', 'sdk-cli'), null);
  assert.equal(hook('UserPromptSubmit', 'p', 'sdk-cli'), null);
  assert.match(hook('UserPromptSubmit', 's1').additionalContext, /Aviso 1/);
});

await t('não repete; sessão nova recebe só o que ninguém recebeu (e recente), nunca o histórico', () => {
  assert.equal(hook('UserPromptSubmit', 's1'), null);
  assert.equal(hook('UserPromptSubmit', 's2'), null, 'o 1 já foi entregue pelo hook de outra sessão');
  ev(2, { at: new Date(Date.now() - 48 * 3600e3).toISOString() });
  ev(3);
  const o = hook('UserPromptSubmit', 's3');
  assert.match(o.additionalContext, /Aviso 3/);
  assert.doesNotMatch(o.additionalContext, /Aviso [12]\b/);
  // sessão já aberta recebe o seu, mesmo que outra sessão já tenha recebido
  assert.match(hook('UserPromptSubmit', 's1').additionalContext, /Aviso 3/);
});

await t('o que a espera entregou (read_seq) não volta pelo hook', () => {
  ev(4);
  writeFileSync(join(home, 'watch-state.json'), JSON.stringify({ read_seq: 4 }));
  assert.equal(hook('UserPromptSubmit', 's1'), null);
  assert.equal(hook('UserPromptSubmit', 's4'), null);
});

await t('várias contas: avisos de cada conta, com a conta no texto e cursores separados (as numerações se repetem)', () => {
  const acc = (id, seq, extra = {}) => {
    mkdirSync(join(home, 'accounts', id), { recursive: true });
    appendFileSync(join(home, 'accounts', id, 'events.jsonl'), JSON.stringify({ seq, at: new Date().toISOString(), type: 'email', tags: ['x'], id: `#${seq}`, from: 'bia@orion.com', subject: `Conta ${id} aviso ${seq}`, ...extra }) + '\n');
  };
  acc('work', 1); acc('home', 1);   // mesma numeração nas duas contas
  const o = hook('UserPromptSubmit', 'sc');
  assert.match(o.additionalContext, /\[conta work\].*Conta work aviso 1/);
  assert.match(o.additionalContext, /\[conta home\].*Conta home aviso 1/);
  assert.equal(hook('UserPromptSubmit', 'sc'), null, 'não repete');
  acc('home', 2);
  const p = hook('UserPromptSubmit', 'sc');
  assert.match(p.additionalContext, /Conta home aviso 2/);
  assert.doesNotMatch(p.additionalContext, /Conta work/);
  // o que a espera de uma conta já entregou não volta por ela, mas a outra continua recebendo
  acc('work', 2); acc('home', 3);
  writeFileSync(join(home, 'accounts', 'home', 'watch-state.json'), JSON.stringify({ read_seq: 3 }));
  const q = hook('UserPromptSubmit', 'sc');
  assert.match(q.additionalContext, /Conta work aviso 2/);
  assert.doesNotMatch(q.additionalContext, /Conta home/);
  // lembrete de abertura: uma espera por conta
  writeFileSync(join(home, 'accounts', 'work', 'watch.json'), JSON.stringify({ enabled: true }));
  assert.match(hook('SessionStart').additionalContext, /uma espera por conta/);
});

await t('desinstalar remove só as nossas entradas e a variável', () => {
  assert.equal(run(['uninstall']).status, 0);
  const s = read();
  assert.equal(ours(s, 'SessionStart').length + ours(s, 'UserPromptSubmit').length, 0);
  assert.equal(s.hooks.UserPromptSubmit[0].hooks[0].command, 'echo outro');
  assert.equal(s.hooks.SessionStart, undefined);
  assert.equal(s.env, undefined);
});

console.log(`TUDO OK (${n} grupos)`);
