// Migração do modo "uma conta só" (estado solto na pasta de dados) para uma conta cadastrada (accounts/<id>/).
// Move o que é da conta: login do navegador, diário de desfazer, registro de envios, assinaturas, avisos, backup, cópia local,
// marcas, rotinas... Os apelidos #n antigos passam a valer para essa conta. Não apaga nada: tudo é movido, e o que já foi
// movido é pulado se a execução for repetida.
// Quem chama (tools/migrar-conta.mjs) é o próprio usuário, com o servidor fechado: mover o perfil do navegador com ele aberto falha.
import { existsSync, mkdirSync, readFileSync, renameSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { isValidId, KINDS } from './accounts.js';

export const FILES = ['journal.jsonl', 'sent.jsonl', 'deleted.jsonl', 'signatures.json', 'signatures-history.json', 'watch.json', 'watch-state.json',
  'events.jsonl', 'backup.json', 'selftest.json'];
export const DIRS = ['edge-profile', 'corpus', 'registry', 'plugin-data', 'rotinas', 'archives', 'downloads', 'exports', 'packages', 'reports', 'restore'];

const alive = (pid) => { try { process.kill(pid, 0); return true; } catch (e) { return e.code === 'EPERM'; } };

// O que seria movido e o que impede a migração.
export function planMigration(home, id, tipo = 'corp') {
  if (!isValidId(id)) throw new Error('id inválido: use letras minúsculas, números, "-" e "_" (até 32)');
  if (!KINDS.includes(tipo)) throw new Error(`tipo desconhecido: ${tipo}`);
  const dest = join(home, 'accounts', id);
  const mover = [...FILES, ...DIRS].filter((n) => existsSync(join(home, n)));
  const conflitos = mover.filter((n) => existsSync(join(dest, n)));
  const problemas = [];
  try {
    const lock = JSON.parse(readFileSync(join(home, 'watch.lock'), 'utf8'));
    if (lock.pid && lock.pid !== process.pid && alive(lock.pid) && Date.now() - lock.at < 5 * 60000) problemas.push(`há um servidor do outlook-web em execução (pid ${lock.pid}): feche as sessões do agente antes`);
  } catch { /* sem trava */ }
  for (const c of conflitos) problemas.push(`já existe accounts/${id}/${c}: nada será sobrescrito (remova ou renomeie)`);
  return { id, tipo, destino: dest, mover, problemas };
}

export function applyMigration(home, id, tipo = 'corp') {
  const plan = planMigration(home, id, tipo);
  if (plan.problemas.length) throw new Error(plan.problemas.join('; '));
  mkdirSync(plan.destino, { recursive: true });
  const feitos = [];
  for (const n of plan.mover) {
    try { renameSync(join(home, n), join(plan.destino, n)); feitos.push(n); }
    catch (e) { throw new Error(`parei em ${n}: ${e.code || e.message} (algo ainda o usa? feche o agente e o navegador do MCP). Já movidos: ${feitos.join(', ') || 'nada'}; repita o comando para continuar`); }
  }
  // cadastro em config.json (o resto do arquivo fica como está)
  const cfgFile = join(home, 'config.json');
  const cfg = existsSync(cfgFile) ? JSON.parse(readFileSync(cfgFile, 'utf8')) : {};
  const contas = Array.isArray(cfg.contas) ? cfg.contas : [];
  if (!contas.some((c) => c.id === id)) { contas.push({ id, tipo }); writeFileSync(cfgFile, JSON.stringify({ ...cfg, contas }, null, 2), { mode: 0o600 }); }
  // apelidos antigos (sem conta) passam a ser desta conta
  const hf = join(home, 'handles.json');
  let apelidos = 0;
  if (existsSync(hf)) {
    const h = JSON.parse(readFileSync(hf, 'utf8'));
    for (const it of h.items || []) if (it && !it[2]) { it[2] = id; it[1] = it[1] ?? null; apelidos++; }
    writeFileSync(hf, JSON.stringify(h));
  }
  return { ...plan, movidos: feitos, apelidos_atualizados: apelidos };
}
