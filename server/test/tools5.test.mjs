// Ferramentas de documentos e pacotes via MCP, com extensão simulada:
// strip_quotes, save_attachments (resumo) + read_attachment, outlook_package (eml, anexos, índices, boletos, zip).
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';
import { WebSocket } from 'ws';
import { existsSync, mkdtempSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import assert from 'node:assert/strict';
import { buildMime } from '../src/compose.js';

// guia de arrecadação fictícia com verificadores certos: ref '6' tem valor, '7' é só referência
{
  const { findBoletos } = await import('../src/boleto.js');
  const a = (await import('node:assert/strict')).default;
  const dv = (s) => { let sum = 0, w = 2; for (let i = s.length - 1; i >= 0; i--) { const p = +s[i] * w; sum += p > 9 ? p - 9 : p; w = w === 2 ? 1 : 2; } return (10 - (sum % 10)) % 10; };
  const guia = (ref) => { const head = `81${ref}`, rest = '00000001234' + '12345678901234567890123456789'; const bar = head + dv(head + rest) + rest;
    return [0, 11, 22, 33].map((i) => bar.slice(i, i + 11) + dv(bar.slice(i, i + 11))).join(''); };
  const csv = (l) => `"X",1,${l.slice(0, 10)},${l.slice(10, 30)},${l.slice(30)},"USD"`;
  a.equal(findBoletos(csv(guia('7'))).length, 0, 'planilha: guia sem valor achada juntando dígitos soltos não vale');
  a.equal(findBoletos(csv(guia('6')))[0]?.valor, 12.34, 'com valor plausível, continua valendo');
  a.equal(findBoletos(guia('7')).length, 1, 'linha escrita por inteiro vale mesmo sem valor');
}

// boleto bancário válido (Bradesco, 21/12/2026, R$ 13,60)
const mod10 = (s) => { let sum = 0, w = 2; for (let i = s.length - 1; i >= 0; i--) { const p = +s[i] * w; sum += p > 9 ? Math.floor(p / 10) + (p % 10) : p; w = w === 2 ? 1 : 2; } return (10 - (sum % 10)) % 10; };
const mod11 = (s) => { let sum = 0, w = 2; for (let i = s.length - 1; i >= 0; i--) { sum += +s[i] * w; w = w === 9 ? 2 : w + 1; } const d = 11 - (sum % 11); return d === 0 || d === 10 || d === 11 ? 1 : d; };
const fator = String((Date.UTC(2026, 11, 21) - Date.UTC(2025, 1, 22)) / 86400000 + 1000);
const free = '1234567890123456789012345', valor = '0000001360';
const k = mod11('2379' + fator + valor + free);
const f1 = '2379' + free.slice(0, 5), f2 = free.slice(5, 15), f3 = free.slice(15, 25);
const LINHA = `${f1.slice(0, 5)}.${f1.slice(5)}${mod10(f1)} ${f2.slice(0, 5)}.${f2.slice(5)}${mod10(f2)} ${f3.slice(0, 5)}.${f3.slice(5)}${mod10(f3)} ${k} ${fator}${valor}`;

const home = mkdtempSync(join(tmpdir(), 'owm5-'));
const fake = join(home, 'fake-md.mjs');
writeFileSync(fake, "process.stdout.write('# Proposta\\nResumo.\\n\\n## Preço\\nR$ 5.000,00 por mês.\\n\\n## Prazo\\n12 meses.\\n');");
const env = { ...process.env, OUTLOOK_WEB_MCP_MODE: 'extensao', OUTLOOK_WEB_MCP_HOME: home, OUTLOOK_WEB_MCP_PORT: '47395', OUTLOOK_WEB_MCP_MARKITDOWN: JSON.stringify([process.execPath, fake]) };
const c = new Client({ name: 't', version: '1' });
await c.connect(new StdioClientTransport({ command: process.execPath, args: ['src/index.js'], env, stderr: 'pipe' }));
await new Promise((r) => setTimeout(r, 500));
const { token } = JSON.parse(readFileSync(join(home, 'config.json'), 'utf8'));

const mimeFor = (id) => buildMime({
  from: { name: 'Cobrança Kappa', address: 'cobranca@kappa.com.br' }, to: [{ address: 'financeiro@orion.com' }], subject: `Fatura ${id} – novembro`,
  html: `<p>Segue a fatura.</p>`, attachments: [
    { type: 'text/html', body: Buffer.from(`<p>Boleto</p><p>${LINHA}</p>`), filename: 'boleto.html' },
    { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', body: Buffer.from(`docx-${id}`), filename: 'proposta.docx' },
  ] });
const BODY = 'Pode seguir, obrigado.\n\nAna\n\n________________________________\nDe: João <j@x.com>\nEnviado: segunda\nPara: Ana\nAssunto: RE: cotação\n\n' + 'texto antigo '.repeat(500);
const ws = new WebSocket('ws://127.0.0.1:47395/ext', { origin: 'chrome-extension://pjfopfpmdjhagemebnkhfpfojehhenjf' });
ws.on('open', () => ws.send(JSON.stringify({ type: 'hello', token })));
ws.on('message', (d) => {
  const m = JSON.parse(d); if (!m.method) return; const p = m.params; let result;
  switch (m.method) {
    case 'get_message': result = { id: p.id, subject: `Fatura ${p.id} – novembro`, from: 'Cobrança Kappa <cobranca@kappa.com.br>', received: '2026-11-20T10:00:00-03:00',
      body: BODY, attachments: [{ id: 'A1', name: 'boleto.html', content_type: 'text/html', inline: false }, { id: 'A2', name: 'proposta.docx', inline: false }] }; break;
    case 'get_mime': result = { b64: mimeFor(p.id).toString('base64') }; break;
    case 'search': result = { items: (p.offset ? [] : ['M1', 'M2', 'M3']).map((id) => ({ id })), more: false }; break;
  }
  ws.send(JSON.stringify({ id: m.id, result }));
});
await new Promise((r) => setTimeout(r, 400));
const call = async (name, args) => { const r = await c.callTool({ name, arguments: args }); const t = r.content[0].text; return r.isError ? { err: t } : JSON.parse(t); };

// strip_quotes
let r = await call('outlook_get_message', { id: 'M1', strip_quotes: true });
assert.equal(r.body, 'Pode seguir, obrigado.\n\nAna'); assert(r.quoted_chars_removed > 6000);
console.log(`strip_quotes: ${BODY.length} → ${r.body.length} caracteres ✓`);

// save_attachments → resumo; read_attachment → seção / busca
r = await call('outlook_save_attachments', { message_id: 'M1' });
const [html, docx] = r.saved;
assert.equal(html.boletos.length, 1); assert.equal(html.boletos[0].valor, 13.6); assert.equal(html.boletos[0].vencimento, '2026-12-21');
assert.equal(docx.kind, 'office'); assert.equal(docx.sections, 3); assert(docx.outline.some((x) => /Preço/.test(x)));
r = await call('outlook_read_attachment', { path: docx.path, section: 'Preço' }); assert.match(r.text, /5\.000,00/); assert.doesNotMatch(r.text, /12 meses/);
r = await call('outlook_read_attachment', { path: docx.path, query: 'prazo' }); assert.equal(r.total_hits, 1);
r = await call('outlook_read_attachment', { path: join(tmpdir(), 'x.txt') }); assert.match(r.err, /só leio/);
console.log('anexos: boleto lido, docx resumido em seções, leitura por seção/busca, fora da pasta recusado ✓');

// package: sem filtro → recusa
r = await call('outlook_package', {}); assert.match(r.err, /não empacoto a caixa inteira/);
// por filtro
r = await call('outlook_package', { since: '2026-11-01', name: 'cobrancas nov' });
assert.equal(r.emails, 3); assert.equal(r.attachments, 6); assert.equal(r.boletos.n, 1); assert.equal(r.boletos.total, 13.6);   // mesmo boleto nos 3 → 1
assert(existsSync(r.zip.path)); assert.equal(r.xlsx, 'indice.xlsx');
const files = readdirSync(r.folder);
for (const f of ['emails', 'anexos', 'indice.xlsx', 'indice_emails.csv', 'indice_anexos.csv', 'boletos.csv', 'manifest.json', 'LEIA-ME.txt']) assert(files.includes(f), f);
assert.equal(readdirSync(join(r.folder, 'emails')).length, 3);
const man = JSON.parse(readFileSync(join(r.folder, 'manifest.json'), 'utf8'));
assert.equal(man.files.length, 6); assert.match(man.files[0].sha256, /^[0-9a-f]{64}$/);
const csv = readFileSync(join(r.folder, 'boletos.csv'), 'utf8'); assert(csv.startsWith('﻿Vencimento;Valor')); assert.match(csv, /13,6/);
console.log(`pacote: 3 e-mails, 6 anexos, 1 boleto (deduplicado), xlsx + csv + manifesto, zip ${r.zip.bytes} bytes ✓`);
// por ids, sem anexos
r = await call('outlook_package', { ids: ['M2'], include_attachments: false, zip: false });
assert.equal(r.emails, 1); assert.equal(r.attachments, 0); assert.equal(r.zip, undefined);
console.log('pacote por ids, sem anexos e sem zip ✓');

await c.close(); ws.close(); console.log('TUDO OK'); process.exit(0);
