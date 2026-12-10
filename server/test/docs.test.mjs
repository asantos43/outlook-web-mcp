// docs.js sem rede: conversão (MarkItDown simulado), seções, abas → CSV, resumo, leitura por seção/busca, cache, imagens, EML.
import assert from 'node:assert/strict';
import { existsSync, mkdtempSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const home = mkdtempSync(join(tmpdir(), 'owm-docs-'));
process.env.OUTLOOK_WEB_MCP_HOME = home;
const fake = join(home, 'fake-markitdown.mjs');
writeFileSync(fake, `
const f = process.argv[2].toLowerCase();
if (f.endsWith('.xlsx')) process.stdout.write('## Boletos\\n| Vencimento | Valor | Beneficiário |\\n| --- | --- | --- |\\n| 2026-12-10 | 10,00 | Zeta |\\n| 2027-01-12 | 57,40 | Kappa \\\\| Ações |\\n\\n## Resumo\\n| Total |\\n| --- |\\n| 23,60 |\\n');
else if (f.endsWith('.pptx')) process.stdout.write('<!-- Slide number: 1 -->\\n# Resultados de Novembro\\ntexto 1\\n\\n<!-- Slide number: 2 -->\\n# Próximos passos\\nrevisão da cotação\\n');
else process.stdout.write('# Contrato de Prestação\\nIntrodução.\\n\\n## Cláusula 1 – Objeto\\nO objeto é a gestão.\\n\\n## Cláusula 2 – Preço\\nValor mensal de R$ 1.000,00.\\n');
`);
process.env.OUTLOOK_WEB_MCP_MARKITDOWN = JSON.stringify([process.execPath, fake]);

const { analyzeFile, summarize, readDoc, insideDataDir } = await import('../src/docs.js');
const dl = join(home, 'downloads'); mkdirSync(dl, { recursive: true });
const put = (name, data = 'x') => { const p = join(dl, name); writeFileSync(p, data); return p; };

// Word
const docx = put('contrato.docx', 'docx-1');
let m = await analyzeFile(docx);
assert.equal(m.kind, 'office'); assert.equal(m.converter, 'markitdown');
assert.deepEqual(m.sections.map((s) => s.title), ['Contrato de Prestação', 'Cláusula 1 – Objeto', 'Cláusula 2 – Preço']);
let s = summarize(m, { excerptChars: 40 });
assert.equal(s.sections, 3); assert(s.excerpt_truncated); assert.match(s.how_to_read, /outlook_read_attachment/);
let r = await readDoc({ path: docx, section: 'preço' });
assert.match(r.text, /R\$ 1\.000,00/); assert.doesNotMatch(r.text, /objeto é/);
r = await readDoc({ path: docx, query: 'clausula' });   // sem acento acha "Cláusula"
assert.equal(r.total_hits, 2); assert.match(r.hits[0].section, /Cláusula 1/);
console.log('Word: seções por título, leitura por seção, busca sem acento ✓');

// Cache
m = await analyzeFile(docx); assert.equal(m.cached, true); console.log('cache por sha256 ✓');

// Excel → abas + CSV
const xlsx = put('contas.xlsx', 'xlsx-1');
m = await analyzeFile(xlsx);
assert.equal(m.sheets.length, 2); assert.equal(m.sheets[0].name, 'Boletos'); assert.equal(m.sheets[0].rows, 2);
assert.deepEqual(m.sheets[0].header, ['Vencimento', 'Valor', 'Beneficiário']);
assert.equal(m.sheets[0].sample[1][2], 'Kappa | Ações');   // pipe escapado dentro da célula
const csv = readFileSync(m.sheets[0].csv, 'utf8');
assert(csv.startsWith('﻿')); assert.match(csv, /"10,00"/);
s = summarize(m); assert.equal(s.excerpt, undefined); assert.equal(s.sheets[0].rows, 2);
console.log('Excel: abas, cabeçalho, amostra, CSV (BOM, aspas) e sem despejar a planilha no resumo ✓');

// PowerPoint
const pptx = put('apresentacao.pptx', 'pptx-1');
m = await analyzeFile(pptx);
assert.deepEqual(m.sections.map((x) => x.title), ['Slide 1: Resultados de Novembro', 'Slide 2: Próximos passos']);
r = await readDoc({ path: pptx, section: 2 }); assert.match(r.text, /revisão da cotação/);
console.log('PowerPoint: um item por slide com título ✓');

// Texto longo: offset/next_offset
const long = put('log.txt', 'linha\n'.repeat(3000));
r = await readDoc({ path: long, max_chars: 1000 }); assert.equal(r.text.length, 1000); assert.equal(r.next_offset, 1000);
console.log('texto longo: leitura paginada ✓');

// EML anexado
const eml = put('encaminhado.eml', 'From: Ana <ana@x.com>\r\nTo: eu@y.com\r\nSubject: =?UTF-8?B?Q290YcOnw6Nv?=\r\nContent-Type: text/plain; charset=utf-8\r\n\r\nSegue a cotação.\r\n');
m = await analyzeFile(eml); r = await readDoc({ path: eml });
assert.match(r.text, /# Cotação/); assert.match(r.text, /Segue a cotação/); console.log('EML anexado: cabeçalho + texto ✓');

// Formato antigo e desconhecido
m = await analyzeFile(put('velho.doc')); assert.match(m.note, /formato antigo/);
m = await analyzeFile(put('dados.bin')); assert.match(m.note, /sem extração/);
console.log('formatos sem conversão: aviso claro ✓');

// Segurança: fora da pasta de dados
await assert.rejects(readDoc({ path: join(tmpdir(), 'qualquer.txt') }), /só leio arquivos dentro/);
assert.equal(insideDataDir(join(home, '..', 'x')), false);
console.log('leitura restrita à pasta de dados ✓');

// Imagem (Windows): BMP 2000x100 → prévia com lado maior 1568
if (process.platform === 'win32') {
  const w = 2000, h = 400, row = Math.ceil((w * 3) / 4) * 4, size = 54 + row * h;
  const b = Buffer.alloc(size); b.write('BM'); b.writeUInt32LE(size, 2); b.writeUInt32LE(54, 10); b.writeUInt32LE(40, 14);
  b.writeInt32LE(w, 18); b.writeInt32LE(h, 22); b.writeUInt16LE(1, 26); b.writeUInt16LE(24, 28); b.fill(0x80, 54);
  const img = put('foto.bmp', b);
  m = await analyzeFile(img);
  assert.equal(m.image.width, 2000); assert.equal(m.image.preview_width, 1568); assert(existsSync(m.image.preview_path));
  assert(m.image.preview_bytes < size);
  s = summarize(m); assert.match(s.how_to_view, /preview_path/);
  console.log(`imagem: ${w}x${h} → ${m.image.preview_width}x${m.image.preview_height}, ${size} → ${m.image.preview_bytes} bytes ✓`);
}
// logo pequeno (não marcado como inline): sem prévia
m = await analyzeFile(put('logo.jpg', Buffer.alloc(5000, 1)));
assert.equal(m.image.likely_logo, true); assert.equal(summarize(m).how_to_view, undefined);
console.log('imagem pequena → provável logo, sem prévia ✓');

// planilha de relatório: título, cabeçalho no meio, aviso legal, sem dados
process.env.OUTLOOK_WEB_MCP_MARKITDOWN = JSON.stringify([process.execPath, '-e',
  "process.stdout.write('| | | |\\n| --- | --- | --- |\\n| | --- | |\\n| All Accounts 12/02 | **Orion** | |\\n| **Date** | **Account** | **Qty** |\\n| ' + 'Disclaimer '.repeat(30) + '| | |\\n')"]);
m = await analyzeFile(put('relatorio.xls', 'xls-x'));
assert.deepEqual(m.sheets[0].header, ['Date', 'Account', 'Qty']); assert.equal(m.sheets[0].rows, 0);
assert.match(m.sheets[0].title, /All Accounts/); assert.match(m.sheets[0].notes, /1 aviso/); assert.match(m.sheets[0].empty, /sem linhas/);
console.log('planilha de relatório: título, cabeçalho real, aviso removido, "sem dados" ✓');

// Word/PowerPoint reais (formato visto ao vivo): imagens, tabelas de layout vazias, slides sem "# "
const fx = join(process.env.OUTLOOK_WEB_MCP_HOME, 'fixture.md');
process.env.OWM_FX = fx;
process.env.OUTLOOK_WEB_MCP_MARKITDOWN = JSON.stringify([process.execPath, '-e',
  "process.stdout.write(require('fs').readFileSync(process.env.OWM_FX, 'utf8'))"]);
writeFileSync(fx, [
  '|  |  |', '| --- | --- |', '|  | |', '| **ANEXO A** | |', '',
  '![](data:image/jpeg;base64...)', '', 'THIS AGREEMENT is entered into on [●].', '',
  '# TERMINATION', '', 'Thirty (30) days prior written notice.', '',
].join('\n'));
m = await analyzeFile(put('contrato.docx', 'docx-real'));
let doc = readFileSync(join(process.env.OUTLOOK_WEB_MCP_HOME, 'cache', m.sha256, 'doc.md'), 'utf8');
assert(!doc.includes('data:image')); assert(!/^\|\s*\|\s*\|$/m.test(doc)); assert.match(doc, /^\| \*\*ANEXO A\*\* \| \|$/m);
assert.deepEqual(m.sections.map((s) => s.title), ['Início', 'TERMINATION']);
console.log('Word: imagem base64 e tabela de layout vazia removidas ✓');

writeFileSync(fx, [
  '<!-- Slide number: 1 -->', '', 'Visão geral', 'Julho 2021', '', '![Picture 3](Picture3.jpg)', '',
  '<!-- Slide number: 2 -->', '', '55 58 59', '', '![A graph with a line going up](Picture10.jpg)', 'Metas do período', '',
  '<!-- Slide number: 3 -->', '# Próximos passos', 'A = B x C', '',
].join('\n'));
m = await analyzeFile(put('deck.pptx', 'pptx-real'));
assert.deepEqual(m.sections.map((s) => s.title), ['Slide 1: Visão geral', 'Slide 2: Metas do período', 'Slide 3: Próximos passos']);
doc = readFileSync(join(process.env.OUTLOOK_WEB_MCP_HOME, 'cache', m.sha256, 'doc.md'), 'utf8');
assert(!doc.includes('Picture3.jpg')); assert.match(doc, /\[imagem: A graph with a line going up\]/);
console.log('PowerPoint: título do slide pela 1ª linha de texto, imagens sem descrição removidas ✓');
console.log('TUDO OK');
