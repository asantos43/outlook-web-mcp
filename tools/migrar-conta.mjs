#!/usr/bin/env node
// Passa o que o outlook-web já guardava (modo "uma conta só") para uma conta cadastrada, para usar várias contas.
//
//   node tools/migrar-conta.mjs --id work [--tipo corp]            só mostra o que seria feito
//   node tools/migrar-conta.mjs --id work [--tipo corp] --aplicar  faz (feche antes todas as sessões do Claude/Codex)
//
// Move login do navegador, diário de desfazer, registro de envios, assinaturas, avisos, backup, cópia local, marcas e rotinas
// para %USERPROFILE%\.outlook-web-mcp\accounts\<id>\, cadastra a conta em config.json e passa os apelidos #n antigos para ela.
// As rotinas agendadas do Windows (sem conta) são recriadas como rotinas dessa conta e as antigas são removidas.
// Nada é apagado: só movido. Rodar de novo continua de onde parou.
import { execFileSync } from 'node:child_process';
import { homedir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { applyMigration, planMigration } from '../server/src/migrate.js';

const arg = (n) => { const i = process.argv.indexOf(`--${n}`); return i >= 0 ? process.argv[i + 1] : undefined; };
const id = arg('id'), tipo = arg('tipo') || 'corp', aplicar = process.argv.includes('--aplicar');
const home = process.env.OUTLOOK_WEB_MCP_HOME || join(homedir(), '.outlook-web-mcp');
if (!id) { console.error('uso: node tools/migrar-conta.mjs --id <conta> [--tipo corp|pessoal] [--aplicar]'); process.exit(2); }

const script = fileURLToPath(new URL('./rotina.ps1', import.meta.url));
const ps = (args) => execFileSync('powershell.exe', ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', script, ...args], { encoding: 'utf8', windowsHide: true }).trim();
const tarefasAntigas = () => { try { return JSON.parse(ps(['-Estado']) || '[]').filter((t) => !t.conta); } catch { return []; } };

try {
  const plan = planMigration(home, id, tipo);
  console.log(`Conta "${id}" (${tipo}) em ${plan.destino}`);
  console.log(plan.mover.length ? `Seria movido: ${plan.mover.join(', ')}` : 'Nada a mover na pasta de dados.');
  const tarefas = process.platform === 'win32' ? tarefasAntigas() : [];
  if (tarefas.length) console.log(`Rotinas agendadas a recriar na conta: ${tarefas.map((t) => `${t.nome} (${t.hora})`).join(', ')}`);
  if (plan.problemas.length) { console.error(`\nNão dá para migrar agora:\n- ${plan.problemas.join('\n- ')}`); process.exit(1); }
  if (!aplicar) { console.log('\nSó simulação. Para fazer, repita com --aplicar (com as sessões do agente fechadas).'); process.exit(0); }

  const r = applyMigration(home, id, tipo);
  console.log(`\nMovido: ${r.movidos.join(', ') || 'nada'}. Apelidos atualizados: ${r.apelidos_atualizados}. Conta cadastrada em config.json.`);
  for (const t of tarefas) {
    // cria a da conta antes de tirar a antiga: nunca fica sem a rotina
    ps(['-Nome', t.nome, '-Conta', id, '-Registrar', '-Hora', t.hora, '-Dias', (t.dias || []).join(',')]);
    if (t.estado === 'Disabled') ps(['-Nome', t.nome, '-Conta', id, '-Pausar']);
    ps(['-Nome', t.nome, '-Remover']);
    console.log(`Rotina "${t.nome}" agora é da conta "${id}" (${t.hora}${t.estado === 'Disabled' ? ', pausada' : ''}).`);
  }
  console.log(`\nPronto. Abra o agente de novo. Com várias contas, as ferramentas pedem account (ou usam o apelido #n); veja outlook_accounts.`);
} catch (e) { console.error(`Erro: ${e.message}`); process.exit(1); }
