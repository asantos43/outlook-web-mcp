// Extensão: aba do Outlook congelada ou descartada não deixa o comando pendurado, e é recarregada se ninguém a olha.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import vm from 'node:vm';

const source = readFileSync(new URL('../../extension/src/background.js', import.meta.url), 'utf8');
const never = () => new Promise(() => {});
const noop = { addListener() {} };

function load({ tabs, focused = false, frozenIds = [] }) {
  const log = { reloaded: [], kept: [] };
  let clock = 1000000;
  const chrome = {
    runtime: { getManifest: () => ({ version: 'x' }), onStartup: noop, onInstalled: noop, onMessage: noop },
    storage: { local: { get: async (d) => d }, session: { set: async () => {} } },
    webRequest: { onBeforeRequest: noop },
    alarms: { create() {}, onAlarm: noop },
    windows: { get: async () => ({ focused }) },
    tabs: {
      query: async () => tabs.map((t) => ({ autoDiscardable: true, windowId: 1, ...t })),
      update: async (id, p) => { log.kept.push([id, p.autoDiscardable]); },
      reload: async (id) => { log.reloaded.push(id); },
    },
    scripting: { executeScript: ({ target, args }) => (frozenIds.includes(target.tabId) ? never()
      : Promise.resolve([{ result: args ? { ok: true, result: `respondeu a aba ${target.tabId}` } : true }])) },
  };
  const context = { chrome, setTimeout: (fn) => setTimeout(fn, 20), clearTimeout, setInterval: () => 0, clearInterval: () => {}, Date: { now: () => clock },
    WebSocket: class {}, TextDecoder };
  vm.createContext(context);
  vm.runInContext(`${source}\n;globalThis.run = execute;`, context);
  return { run: context.run, log, advance: (ms) => { clock += ms; } };
}

let n = 0;
const t = async (name, fn) => { await fn(); n++; console.log('ok', name); };

await t('aba que responde: comando segue e ela é marcada para não ser descartada', async () => {
  const x = load({ tabs: [{ id: 1 }] });
  assert.equal(await x.run('status'), 'respondeu a aba 1');
  assert.deepEqual([x.log.kept, x.log.reloaded], [[[1, false]], []]);
});

await t('aba congelada e fora de vista: erro claro, uma recarga, e não recarrega de novo em seguida', async () => {
  const x = load({ tabs: [{ id: 1, frozen: true }], frozenIds: [1] });
  await assert.rejects(() => x.run('status'), /congelada pelo navegador; foi recarregada/);
  await assert.rejects(() => x.run('status'), /continua congelada.*F5/);
  assert.deepEqual(x.log.reloaded, [1]);
  x.advance(6 * 60000);
  await assert.rejects(() => x.run('status'), /foi recarregada/);
  assert.deepEqual(x.log.reloaded, [1, 1]);
});

await t('usuário olhando a aba: nunca recarrega', async () => {
  const x = load({ tabs: [{ id: 1, active: true }], focused: true, frozenIds: [1] });
  await assert.rejects(() => x.run('status'), /sem responder\. Recarregue a aba \(F5\)/);
  assert.deepEqual(x.log.reloaded, []);
});

await t('outra aba boa atende; aba descartada nem é sondada', async () => {
  const x = load({ tabs: [{ id: 1, discarded: true }, { id: 2 }] });
  assert.equal(await x.run('status'), 'respondeu a aba 2');
  assert.deepEqual(x.log.reloaded, []);
  const y = load({ tabs: [{ id: 1, discarded: true }] });
  await assert.rejects(() => y.run('status'), /descartada pelo navegador; foi recarregada/);
});

console.log(`TUDO OK (${n} grupos)`);
