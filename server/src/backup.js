// Backup contínuo: uma pasta por caixa que só cresce. Cada e-mail é gravado em .eml e anotado no manifest.jsonl na mesma hora,
// então interromper não perde nada: a próxima execução pula o que já está lá. Mesmo formato do outlook_archive_mail
// (outlook_restore_mail devolve ao Outlook). Só LÊ a caixa; nunca apaga nada dela nem do backup.
import { createHash } from 'node:crypto';
import { appendFileSync, existsSync, mkdirSync, readFileSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { accountDir } from './accounts.js';
import { safeName } from './files.js';

const CONFIG = () => join(accountDir(), 'backup.json');   // agenda e pasta do backup: por conta
const MARGIN_MS = 7 * 86400000;      // cada execução relista a última semana antes da anterior
const FULL_EVERY_MS = 30 * 86400000; // e, de mês em mês, tudo (pega o que foi movido ou importado com data antiga)
const PARALLEL = 3;
const sha = (b) => createHash('sha256').update(b).digest('hex');
const readJson = (f, d) => { try { return JSON.parse(readFileSync(f, 'utf8')); } catch { return d; } };
const writeJson = (f, v) => { mkdirSync(dirname(f), { recursive: true }); writeFileSync(f, JSON.stringify(v, null, 1)); };
export const loadBackupConfig = () => readJson(CONFIG(), {});
export const saveBackupConfig = (c) => writeJson(CONFIG(), c);

const alive = (pid) => { try { process.kill(pid, 0); return true; } catch (e) { return e.code === 'EPERM'; } };
const held = new Set();
// um backup por pasta de cada vez (várias sessões do agente podem estar abertas)
function lock(dir) {
  const f = join(dir, 'em-andamento.lock');
  const cur = readJson(f, null);
  if (held.has(f) || (cur && cur.pid !== process.pid && Date.now() - cur.at < 10 * 60000 && alive(cur.pid))) return null;
  held.add(f);
  mkdirSync(dir, { recursive: true });
  const beat = () => writeFileSync(f, JSON.stringify({ pid: process.pid, at: Date.now() }));
  beat();
  return { beat, release: () => { held.delete(f); rmSync(f, { force: true }); } };
}

const second = (d) => String(new Date(d).toISOString()).slice(0, 19);
const keyOf = (r) => `${String(r.message_id || '').trim().toLowerCase() || `${r.subject}|${r.from}|${r.size}`}|${second(r.received)}`;
const manifestOf = (dir) => {
  const f = join(dir, 'manifest.jsonl');
  if (!existsSync(f)) return [];
  return readFileSync(f, 'utf8').split('\n').map((l) => { try { return JSON.parse(l); } catch { return null; } }).filter(Boolean);   // linha cortada: refaz
};

function writeEml(dir, address, row, folder, buf, key) {
  const recv = new Date(row.received).toISOString();
  const parts = folder.split('/').map((s) => safeName(s, 60).toLowerCase());
  const file = [...parts, recv.slice(0, 7), `${recv.slice(0, 10)}_${recv.slice(11, 19).replace(/:/g, '')}_${safeName(row.subject || 'sem assunto', 60)}_${sha(key).slice(0, 8)}.eml`].join('/');
  mkdirSync(dirname(join(dir, file)), { recursive: true });
  writeFileSync(join(dir, file), buf);
  const line = { type: 'archived', key, mailbox: address, folder, message_id: row.message_id || null, received: row.received, subject: row.subject || '', from: row.from || null,
    has_attachments: row.has_attachments, file, bytes: buf.length, sha256: sha(buf), archived_at: new Date().toISOString(), is_read: row.is_read,
    categories: row.categories || [], flag: row.flag ? { status: row.flag } : undefined, importance: row.importance };
  appendFileSync(join(dir, 'manifest.jsonl'), '\n' + JSON.stringify(line));   // quebra antes: uma linha cortada não estraga a próxima
  return line;
}

const rootOf = (cfg, dir) => dir || cfg.dir || join(accountDir(), 'backups');
const dirOf = (root, address) => join(root, safeName(address, 80).toLowerCase());

// "eu", endereços de grupo ou "todas" → [{ address, mailbox (null = do usuário) }]
async function resolveBoxes(bridge, names) {
  const account = (await bridge.request('status', {}, 15000)).account.toLowerCase();
  const list = (names?.length ? names : ['eu']).map((x) => x.toLowerCase());
  let wanted = list;
  if (list.includes('todas')) {
    const { groups = [] } = await bridge.request('list_mailboxes', {}, 60000);
    wanted = ['eu', ...groups.map((g) => g.address.toLowerCase())];
  }
  const seen = new Set();
  return wanted.map((x) => (x === 'eu' || x === account ? { address: account, mailbox: undefined } : { address: x, mailbox: x }))
    .filter((b) => !seen.has(b.address) && seen.add(b.address));
}

async function backupBox(bridge, box, dir, { full, deadline, report }) {
  const guard = lock(dir);
  if (!guard) return { caixa: box.address, em_andamento: 'já há um backup desta caixa rodando' };
  const state = readJson(join(dir, 'estado.json'), {});
  const started = Date.now();
  const relist = full || !state.ultima_listagem_completa || started - state.ultima_listagem_completa > FULL_EVERY_MS;
  const since = relist || !state.completo_ate ? undefined : new Date(state.completo_ate - MARGIN_MS).toISOString();
  const done = new Set(manifestOf(dir).map((e) => e.key));
  const pending = new Map((state.pendentes || []).map((p) => [p.key, p]));
  const out = { caixa: box.address, novos: 0, ja_tinha: 0, bytes: 0, falhas: [] };
  let stopped = false;
  const over = () => deadline && Date.now() > deadline;

  const fetchOne = async (row, folder) => {
    const key = keyOf(row);
    if (done.has(key)) { pending.delete(key); return; }
    done.add(key);
    try {
      const { b64 } = await bridge.request('get_mime', { mailbox: box.mailbox, id: row.id }, 180000);
      out.bytes += writeEml(dir, box.address, row, folder, Buffer.from(b64, 'base64'), key).bytes;
      out.novos++;
      pending.delete(key);
    } catch (e) {
      done.delete(key);
      pending.set(key, { key, folder, row, erro: e.message.slice(0, 200) });   // tenta de novo na próxima execução
    }
    guard.beat();
  };
  const each = async (rows) => {
    for (let i = 0; i < rows.length && !(stopped = over()); i += PARALLEL) {
      await Promise.all(rows.slice(i, i + PARALLEL).map(([row, folder]) => fetchOne(row, folder)));
      report(out.novos, undefined, `${box.address}: ${out.novos} novos`);
    }
  };

  try {
    await each([...pending.values()].map((p) => [p.row, p.folder]));
    const { folders } = await bridge.request('list_folders', { mailbox: box.mailbox }, 120000);
    for (const f of folders.filter((x) => !x.system && x.total !== 0)) {
      if (stopped || (stopped = over())) break;
      const seen = new Set();
      for (let until, offset = 0; ;) {
        const r = await bridge.request('search', { mailbox: box.mailbox, folder: f.id, since, until, offset, limit: 500 }, 180000);
        const items = (r.items || []).filter((x) => !seen.has(x.id));
        items.forEach((x) => seen.add(x.id));
        out.ja_tinha += items.filter((x) => done.has(keyOf(x))).length;
        await each(items.filter((x) => !done.has(keyOf(x))).map((x) => [x, f.well_known || f.path]));
        if (stopped || !r.more || !r.items?.length) break;
        // avança por data (deslocar por posição falha em pastas enormes ou que recebem e-mail durante a cópia)
        const next = new Date(new Date(r.items.at(-1).received).getTime() + 1000).toISOString();
        if (next === until) offset += r.items.length; else { until = next; offset = 0; }
      }
    }
    const complete = !stopped;
    if (complete) { state.completo_ate = started; if (relist) state.ultima_listagem_completa = started; }
    state.pendentes = [...pending.values()];
    const total = manifestOf(dir).length;
    state.ultima = { em: new Date().toISOString(), completo: complete, novos: out.novos, total, falhas: pending.size };
    writeJson(join(dir, 'estado.json'), state);
    if (!existsSync(join(dir, 'LEIA-ME.txt'))) {
      writeFileSync(join(dir, 'LEIA-ME.txt'), [`Backup da caixa ${box.address} (Outlook Web MCP).`, '',
        'Cada e-mail está em .eml (abre no Outlook/Thunderbird), por pasta e mês. manifest.jsonl tem pasta, datas, lido, categorias e SHA-256.',
        'Para devolver ao Outlook: outlook_restore_mail com o caminho desta pasta ou de uma subpasta.',
        'Os arquivos não são cifrados: guarde em local protegido.', ''].join('\r\n'));
    }
    return { ...out, completo: complete, total_no_backup: total, falhas: [...pending.values()].slice(0, 5).map((p) => `${p.row.subject}: ${p.erro}`),
      total_falhas: pending.size || undefined, pasta: dir };
  } finally { guard.release(); }
}

export async function runBackup(bridge, a, report = () => {}) {
  const cfg = loadBackupConfig();
  const root = rootOf(cfg, a.dir);
  const boxes = await resolveBoxes(bridge, a.caixas || cfg.caixas);
  const deadline = a.max_minutos ? Date.now() + a.max_minutos * 60000 : null;
  const results = [];
  for (const box of boxes) {
    if (deadline && Date.now() > deadline) { results.push({ caixa: box.address, completo: false, nao_iniciada: true }); continue; }
    try { results.push(await backupBox(bridge, box, dirOf(root, box.address), { full: a.completo, deadline, report })); }
    catch (e) { results.push({ caixa: box.address, completo: false, erro: e.message.slice(0, 300) }); }
  }
  // as caixas e a pasta escolhidas passam a ser o padrão (e são as que aparecem no status)
  saveBackupConfig({ ...loadBackupConfig(), ...(a.dir ? { dir: a.dir } : {}), ...(a.caixas ? { caixas: a.caixas } : {}),
    conhecidas: [...new Set([...(cfg.conhecidas || []), ...boxes.map((b) => b.address)])] });
  const unfinished = results.filter((r) => !r.completo && !r.erro);
  return { caixas: results, completo: results.every((r) => r.completo && !r.total_falhas),
    next: unfinished.length ? 'Parou no limite de tempo: rode de novo para continuar de onde parou.' : undefined };
}

export function backupStatus(a = {}) {
  const cfg = loadBackupConfig();
  const root = rootOf(cfg, a.dir);
  return {
    pasta: root,
    caixas: (cfg.conhecidas || []).map((address) => ({ caixa: address, ...(readJson(join(dirOf(root, address), 'estado.json'), {}).ultima || { nunca: true }) })),
    agenda: cfg.agenda ? { hora: cfg.agenda.hora, caixas: cfg.agenda.caixas, ultimo_ok: cfg.agenda.ultimo_ok, ultimo_erro: cfg.agenda.erro } : 'não agendado',
  };
}

// Confere cada arquivo do backup; o que sumiu ou mudou sai do índice e é baixado de novo na próxima execução.
export function checkBackup(a = {}) {
  const cfg = loadBackupConfig();
  const root = rootOf(cfg, a.dir);
  return { caixas: (cfg.conhecidas || []).map((address) => {
    const dir = dirOf(root, address);
    const all = manifestOf(dir);
    const bad = all.filter((e) => { try { const p = join(dir, e.file); return statSync(p).size !== e.bytes || sha(readFileSync(p)) !== e.sha256; } catch { return true; } });
    if (bad.length) {
      const gone = new Set(bad);
      writeFileSync(join(dir, 'manifest.jsonl'), all.filter((e) => !gone.has(e)).map((e) => '\n' + JSON.stringify(e)).join(''));
      const state = readJson(join(dir, 'estado.json'), {});
      delete state.completo_ate; delete state.ultima_listagem_completa;
      writeJson(join(dir, 'estado.json'), state);
    }
    return { caixa: address, conferidos: all.length - bad.length, com_problema: bad.length, exemplos: bad.slice(0, 5).map((e) => e.file),
      next: bad.length ? 'Rode o backup de novo para baixar o que faltou.' : undefined };
  }) };
}

// ---------- agendamento ----------
// Último horário marcado que já passou (hoje ou ontem).
export function dueSince(hora, now = new Date()) {
  const [h, m] = hora.split(':').map(Number);
  const d = new Date(now); d.setHours(h, m, 0, 0);
  if (d > now) d.setDate(d.getDate() - 1);
  return d.getTime();
}

// Chamado de minuto em minuto. Roda o backup do dia (ou o que ficou para trás com o agente fechado) e avisa uma vez se falhar.
export async function scheduledBackup(bridge, notify, now = Date.now()) {
  const agenda = loadBackupConfig().agenda;
  if (!agenda) return null;
  const due = dueSince(agenda.hora, new Date(now));
  if ((agenda.ultimo_ok || 0) >= due || now - (agenda.tentativa || 0) < 30 * 60000) return null;
  const set = (patch) => { const c = loadBackupConfig(); if (c.agenda) saveBackupConfig({ ...c, agenda: { ...c.agenda, ...patch } }); };
  set({ tentativa: now });
  let problem = null, result = null;
  try {
    result = await runBackup(bridge, { caixas: agenda.caixas });
    if (result.caixas.some((r) => r.em_andamento)) return null;
    const bad = result.caixas.filter((r) => r.erro || r.total_falhas);
    if (bad.length) problem = bad.map((r) => `${r.caixa}: ${r.erro || `${r.total_falhas} e-mail(s) não copiado(s)`}`).join('; ');
  } catch (e) { problem = e.message; }
  if (!problem) {
    set({ ultimo_ok: now, erro: undefined, avisado: undefined });
    if (agenda.avisado) notify({ titulo: 'Backup voltou a funcionar', linhas: [`Concluído: ${result.caixas.reduce((n, r) => n + r.novos, 0)} e-mail(s) novo(s).`] });
  } else {
    set({ erro: problem.slice(0, 400), avisado: due });
    if (agenda.avisado !== due) notify({ titulo: 'Backup agendado falhou', linhas: [problem.slice(0, 400), 'Tento de novo em 30 minutos. Detalhes: outlook_backup acao=status.'] });
  }
  return result;
}

export async function backupAction(bridge, a, report) {
  const acao = a.acao || 'executar';
  if (acao === 'status') return backupStatus(a);
  if (acao === 'conferir') return checkBackup(a);
  if (acao === 'desagendar') { const c = loadBackupConfig(); delete c.agenda; saveBackupConfig(c); return { agendado: false }; }
  if (acao === 'agendar') {
    if (!/^([01]\d|2[0-3]):[0-5]\d$/.test(a.hora || '')) throw new Error('agendar precisa de "hora" no formato HH:MM');
    const c = loadBackupConfig();
    const caixas = a.caixas || c.caixas || ['eu'];
    saveBackupConfig({ ...c, ...(a.dir ? { dir: a.dir } : {}), caixas, agenda: { hora: a.hora, caixas } });
    return { agendado: true, hora: a.hora, caixas, atencao: 'Roda com uma sessão do agente aberta (no modo extensão, também com o navegador conectado); se estiver fechado na hora, roda na próxima vez que abrir. Se falhar, chega um aviso.' };
  }
  return runBackup(bridge, { ...a, max_minutos: a.max_minutos ?? 30 }, report);
}
