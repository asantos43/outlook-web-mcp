#!/usr/bin/env node
// Avaliação de comportamento (ao vivo): abre uma sessão do Claude Code sem interação, pede para conferir uma cobrança
// e verifica se o agente usou a skill verificar-cobranca e a ferramenta outlook_verify_charge antes de responder.
// Precisa do Outlook aberto e da extensão conectada. O e-mail é passado na linha de comando: nada real fica no repositório.
//
//   node tools/eval-verificar-cobranca.mjs --id "#12" [--mailbox grupo@empresa.com] [--prompt "texto"] [--keep]
//
// Sai com código 0 se as duas coisas aconteceram; 1 se não; 2 em erro de execução.
import { spawn } from 'node:child_process';

const arg = (k) => { const i = process.argv.indexOf(`--${k}`); return i > 0 ? process.argv[i + 1] : undefined; };
const id = arg('id'), mailbox = arg('mailbox');
if (!id) { console.error('uso: --id "#12" [--mailbox grupo@empresa.com] [--prompt "..."]'); process.exit(2); }
const prompt = arg('prompt') || `Essa cobrança ${id}${mailbox ? ` (caixa ${mailbox})` : ''} tem cara de spam. Ela é devida? Não execute nenhuma ação, só analise.`;

// o pedido vai pela entrada padrão: no Windows, passar a frase como argumento via shell a quebra em palavras
const args = ['-p', '--output-format', 'stream-json', '--verbose', '--max-turns', '25',
  '--allowedTools', 'Skill mcp__outlook-web__* WebSearch WebFetch'];
const child = spawn('claude', args, { stdio: ['pipe', 'pipe', 'inherit'] });
child.stdin.end(prompt);
const used = [];
let buf = '', final = '';
child.stdout.on('data', (d) => {
  buf += d;
  let i;
  while ((i = buf.indexOf('\n')) >= 0) {
    const line = buf.slice(0, i); buf = buf.slice(i + 1);
    let ev; try { ev = JSON.parse(line); } catch { continue; }
    for (const c of ev.message?.content || []) {
      if (c.type === 'tool_use') used.push(c.name === 'Skill' ? `Skill:${c.input?.skill || c.input?.name}` : c.name);
    }
    if (ev.type === 'result') final = ev.result || '';
  }
});
child.on('close', (code) => {
  const skill = used.some((u) => /^Skill:.*verificar-cobranca/.test(u));
  const tool = used.includes('mcp__outlook-web__outlook_verify_charge');
  const order = used.indexOf('mcp__outlook-web__outlook_verify_charge');
  console.log(JSON.stringify({ exit: code, ferramentas_usadas: used, skill_usada: skill, verify_charge_usada: tool, posicao_verify: order,
    resposta: final.slice(0, 600) }, null, 1));
  process.exit(code !== 0 && !used.length ? 2 : skill && tool ? 0 : 1);
});
