// v0.8: economia de contexto e análises em escala, genéricas para todas as ferramentas:
// apelidos (#n), resposta compacta + result_id, outlook_result/diff, corpus local (sync, consulta, offline),
// explain, fixtures, marcas (pago) e cadastro de fornecedores (conta do beneficiário), conferência de arquivos.
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';
import { WebSocket } from 'ws';
import { mkdtempSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import assert from 'node:assert/strict';

const home = mkdtempSync(join(tmpdir(), 'owm8-'));
process.env.OUTLOOK_WEB_MCP_HOME = home;
let n = 0; const ok = (name) => { n++; console.log('ok', name); };

// ---------- unidades ----------
const H = await import('../src/handles.js');
const R = await import('../src/results.js');
const Reg = await import('../src/registry.js');
const A = await import('../src/analyze.js');
{
  const long = 'AAMkAGEXEMPLO00000000000000000000000000000000000BGAAAAAAEXEMPLOexemploEXEMPLO/nsBwA0000000000000000=';
  const h1 = H.toHandle(long, 'fin@x.com');
  assert.match(h1, /^#\d+$/); assert.equal(H.toHandle(long), h1);
  assert.deepEqual(H.fromHandle(h1), { id: long, mailbox: 'fin@x.com' });
  const a = H.resolveArgs({ ids: [h1, 'curto'], id: h1 });
  assert.deepEqual(a.ids, [long, 'curto']); assert.equal(a.id, long); assert.equal(a._mailbox_from_handle, 'fin@x.com');
  const s = H.shortenIds({ items: [{ id: long, subject: 'x' }], folders: [{ id: long + 'F', path: 'Inbox' }], alertas: [{ email_id: long }] });
  assert.equal(s.items[0].id, h1); assert.equal(s.folders[0].id, long + 'F'); assert.equal(s.alertas[0].email_id, h1);
  assert.throws(() => H.fromHandle('#999999'), /apelido desconhecido/);
  ok('apelidos: ida e volta, caixa lembrada, só ids de e-mail são trocados');
}
{
  const big = { lista: Array.from({ length: 300 }, (_, i) => ({ i, texto: 'x'.repeat(400), arquivo: `C:\\Users\\u\\Downloads\\pasta\\sub\\arquivo_${i}.pdf` })) };
  const c = R.compact(big, 6000);
  assert.ok(JSON.stringify(c).length <= 6000, JSON.stringify(c).length);
  assert.ok(c.lista.at(-1)._mais > 0);
  const r1 = R.saveResult('t', { since: '2026-01-01', detail: 'full' }, { boletos: [{ linha_digitavel: '1', valor: 10, fornecedor: 'A' }, { linha_digitavel: '2', valor: 2000, fornecedor: 'Corp' }], resumo: { total: 2010 } });
  const r2 = R.saveResult('t', { since: '2026-01-01' }, { boletos: [{ linha_digitavel: '2', valor: 2500, fornecedor: 'Corp' }, { linha_digitavel: '3', valor: 5, fornecedor: 'B' }], resumo: { total: 2505 } });
  const q = R.queryResult(R.loadResult(r1), { path: 'boletos', where: ['valor>100', 'fornecedor~corp'], fields: ['valor'] });
  assert.equal(q.matched, 1); assert.deepEqual(q.items, [{ valor: 2000 }]);
  assert.match(R.queryResult(R.loadResult(r1), { path: 'boletos', format: 'table', fields: ['fornecedor', 'valor'] }).table, /^fornecedor \| valor\nA \| 10\nCorp \| 2000$/);
  assert.equal(R.queryResult(R.loadResult(r1), {}).keys.boletos, 'lista[2]');
  const prev = R.previousResult(R.loadResult(r2));
  assert.equal(prev.id, r1);   // "detail" não muda a chave
  const d = R.diffResults(prev, R.loadResult(r2));
  assert.deepEqual(d.contagem.boletos, { novos: 1, sairam: 1, mudaram: 1 });
  assert.ok(d.mudancas.some((l) => /^~ boletos: .*valor: 2000 → 2500/.test(l)), d.mudancas.join('\n'));
  assert.ok(d.mudancas.some((l) => l === '~ resumo.total: 2010 → 2505'));
  ok('resultados: compactação no orçamento, leitura por caminho/filtro/tabela, execução anterior e diferença item a item');
}
{
  // conta do beneficiário (códigos de barras no layout real: Santander da Nimbus, Bradesco e arrecadação; dados fictícios)
  assert.equal(Reg.beneficiaryKey('03393164100001000009012345000000000749000101'), '033:0123450');
  assert.equal(Reg.beneficiaryKey('23799163200000013601234090000987654300043210'), '237:1234-0004321');
  assert.equal(Reg.beneficiaryKey('84690000001000005040999999999990123456789000'), 'arrec:4:0504');
  const mk = (linha, cb, valor) => ({ _fornecedor: 'Nimbus', linha_digitavel: linha, codigo_barras: cb, valor, vencimento: '2026-11-25', remetente: 'x <a@corp.com>', email_id: 'e' });
  Reg.learnSuppliers([mk('1', '03393164100001000009012345000000000749000101', 1000), mk('2', '03398164100001650209012345000000000748880101', 1650.2),
    mk('3', '03398164100001650209012345000000000748880101', 1200)]);
  assert.equal(Reg.readSuppliers().Nimbus.contas['033:0123450'], 3);
  // mesmo fornecedor, outra conta no Santander (campo livre trocado) e valor 10x
  const al = Reg.checkSuppliers([mk('9', '03393164100001650209011111000000000748880101', 16502)]);
  assert.deepEqual(al.map((x) => x.tipo), ['conta_beneficiario_mudou', 'valor_fora_do_padrao']);
  assert.match(al[0].texto, /033:0123450 → 033:0111110/);
  assert.deepEqual(Reg.checkSuppliers([mk('2', '03398164100001650209012345000000000748880101', 1650.2)]), []);   // já visto
  assert.equal(Reg.markKey('23791.23405 90000.987652 43000.432104 9 16320000001360'), 'boleto:23791234059000098765243000432104916320000001360');
  ok('fornecedores: conta do beneficiário por banco, alerta de troca de conta e de valor fora do padrão');
}
{
  const anb = 'Não identificamos o pagamento das mensalidades abaixo.\nPrefixo No. Titulo      CNPJ    DT Emissao      Vencimento      Vlr.Titulo\nCON     10000   12.345.678/0001-95      05/11/2026      16/11/2026      2222,00';
  const c = A.analyzeContent({ subject: 'COBRANÇA ASSOMEF', from: 'ASSOMEF <support@assomef.zendesk.com>', body: anb });
  assert.equal(c.tipo, 'cobranca'); assert.ok(c.por_que.length >= 2, c.por_que.join(' / '));
  assert.deepEqual(c.vencimentos, ['2026-11-16']); assert.match(c.valores[0], /^BRL 2222/);
  // palavra de cobrança dentro de endereço/link não conta (visto ao vivo: "faturamento@nimbus.com.br")
  const nf = A.analyzeContent({ subject: 'Aviso', from: 'x <a@b.com>', body: 'Dúvidas: faturamento@corp.com.br ou https://corp.com.br/cobranca/portal. Obrigado.' });
  assert.ok(!nf.por_que.some((w) => /COBRA/.test(w)), nf.por_que.join(' / '));
  assert.notEqual(nf.tipo, 'cobranca');
  // visto ao vivo: aviso de calendário, sem valor; antes só virava "aviso" porque "comunicado" estava num link
  const ant = A.analyzeContent({ subject: 'Calendário de faturamento do fim do ano', from: 'comunicado@rdx.net.br',
    body: 'Visualizar como página web<https://x.com/comunicado/1>\nHaverá antecipação do faturamento no mês de dezembro. Dúvidas: faturamento@rdx.net.br' });
  assert.equal(ant.tipo, 'aviso', ant.por_que.join(' / '));
  const fx = A.saveFixture('assomef', { subject: 'COBRANÇA ASSOMEF', from: 'ASSOMEF <support@assomef.zendesk.com>', body: anb, docs: [] }, { redactPersonal: true });
  assert.equal(A.checkFixtures().ok, 1);
  const f = JSON.parse(readFileSync(fx.fixture, 'utf8')); f.expected.tipo = 'aviso'; writeFileSync(fx.fixture, JSON.stringify(f));
  const ch = A.checkFixtures();
  assert.equal(ch.diferentes.length, 1); assert.match(ch.diferentes[0].mudou[0], /tipo: "aviso" → "cobranca"/);
  assert.equal(A.checkFixtures({ accept: true }).diferentes[0].aceito, true);
  assert.equal(A.checkFixtures().ok, 1);
  ok('explain/fixtures: análise com motivos, fixture guardada, mudança detectada e aceita');
}

// ---------- ponta a ponta pelo MCP, com 1.200 e-mails de ids longos ----------
const mod10 = (s) => { let sum = 0, w = 2; for (let i = s.length - 1; i >= 0; i--) { const p = +s[i] * w; sum += p > 9 ? Math.floor(p / 10) + (p % 10) : p; w = w === 2 ? 1 : 2; } return (10 - (sum % 10)) % 10; };
const mod11 = (s) => { let sum = 0, w = 2; for (let i = s.length - 1; i >= 0; i--) { sum += +s[i] * w; w = w === 9 ? 2 : w + 1; } const d = 11 - (sum % 11); return d === 0 || d === 10 || d === 11 ? 1 : d; };
const linha = (free, valor) => {
  const fator = '1500', k = mod11('2379' + fator + valor + free);
  const f1 = '2379' + free.slice(0, 5), f2 = free.slice(5, 15), f3 = free.slice(15, 25);
  return `${f1}${mod10(f1)}${f2}${mod10(f2)}${f3}${mod10(f3)}${k}${fator}${valor}`;
};
const L1 = linha('1234567890123456789012345', '0000275010');
const ID = (i) => `AAMkLONG${String(i).padStart(6, '0')}${'x'.repeat(60)}=`;
const DOM = ['corp.com', 'kappa.com.br', 'news.com', 'zeta.com.br', 'delta.com'];
const N = 1200;
const mails = Array.from({ length: N }, (_, i) => {
  const bill = i < 3;
  return { id: ID(i), from: `Remetente ${i % 5} <r${i % 5}@${DOM[i % 5]}>`, subject: bill ? `Fatura ${i} boleto` : `Notícia ${i}`,
    received: new Date(Date.UTC(2026, 10, 30) - i * 3600e3).toISOString(), preview: bill ? 'fatura' : 'texto', has_attachments: false,
    body: bill ? `Segue o boleto.\nLinha digitável ${L1}\nTotal R$ 2.750,10` : `Texto ${i} sobre ${i % 7 === 0 ? 'reunião de orçamento' : 'assuntos gerais'}.` };
});
const byId = new Map(mails.map((m) => [m.id, m]));
const calls = { get_bodies: 0, get_mime: 0, find_page: 0 };
const mime = (m) => Buffer.from([`From: ${m.from}`, `Subject: ${m.subject}`, `Date: ${new Date(m.received).toUTCString()}`, 'MIME-Version: 1.0', 'Content-Type: text/plain; charset=utf-8', '', m.body, ''].join('\r\n'));

const env = { ...process.env, OUTLOOK_WEB_MCP_MODE: 'extensao', OUTLOOK_WEB_MCP_HOME: home, OUTLOOK_WEB_MCP_PORT: '47396' };
const c = new Client({ name: 't', version: '1' });
await c.connect(new StdioClientTransport({ command: process.execPath, args: ['src/index.js'], env, stderr: 'pipe' }));
await new Promise((r) => setTimeout(r, 500));
const { token } = JSON.parse(readFileSync(join(home, 'config.json'), 'utf8'));
const ws = new WebSocket('ws://127.0.0.1:47396/ext', { origin: 'chrome-extension://pjfopfpmdjhagemebnkhfpfojehhenjf' });
ws.on('open', () => ws.send(JSON.stringify({ type: 'hello', token })));
ws.on('message', (d) => {
  const m = JSON.parse(d); if (!m.method) return; const p = m.params || {}; let result;
  if (calls[m.method] != null) calls[m.method]++;
  switch (m.method) {
    case 'status': result = { account: 'eu@orion.com' }; break;
    case 'resolve_folders': result = [{ ref: { Id: 'inbox' }, label: 'inbox' }]; break;
    case 'find_page': { const items = mails.slice(p.offset, p.offset + p.max).map(({ body, ...x }) => ({ ...x, folder: 'inbox' })); result = { items, total: N, last: p.offset + items.length >= N }; break; }
    case 'get_bodies': result = p.ids.map((id) => ({ id, body: byId.get(id).body })); break;
    case 'get_mime': result = { b64: mime(byId.get(p.id)).toString('base64') }; break;
    case 'search': result = { items: [], total: 0 }; break;
    default: result = {};
  }
  ws.send(JSON.stringify({ id: m.id, result }));
});
await new Promise((r) => setTimeout(r, 400));
const call = async (name, args) => { const r = await c.callTool({ name, arguments: args }); const t = r.content[0].text; return r.isError ? { err: t } : JSON.parse(t); };
const size = (o) => JSON.stringify(o).length;

// 1) sync em lote: 1.200 e-mails, corpos em lotes de 50, paralelo
let r = await call('outlook_sync', { since: '2026-01-01' });
assert.ok(!r.err, r.err);
assert.equal(r.caixas[0].emails, N); assert.equal(r.caixas[0].corpos_baixados, N); assert.equal(calls.get_bodies, N / 50);
assert.equal(r.caixas[0].no_corpus.com_corpo, N);
r = await call('outlook_sync', { since: '2026-01-01' });   // retomável: nada a baixar de novo
assert.equal(r.caixas[0].corpos_baixados, 0); assert.equal(calls.get_bodies, N / 50);
ok(`sync: ${N} e-mails no corpus em ${r.segundos}s na 2ª passada, sem baixar de novo`);

// 2) consultas locais: agrupamento, busca em texto, só apelidos
r = await call('outlook_corpus', { group_by: 'domain' });
assert.equal(r.emails, N); assert.match(r.tabela, /^chave \| n \|/); assert.match(r.tabela, /corp\.com \| 240 \|/);
assert.ok(size(r) < 1500, size(r));
r = await call('outlook_corpus', { text: 'reunião de orçamento', limit: 5 });
assert.equal(r.emails, mails.filter((m) => /orçamento/.test(m.body)).length); assert.match(r.tabela.split('\n')[1], /^#\d+ \| 2026-/); assert.match(r.tabela, /«.*orçamento/);
const idsOnly = await call('outlook_corpus', { from_regex: 'kappa\\.com', ids_only: true, limit: 3 });
assert.equal(idsOnly.emails, 240); assert.ok(idsOnly.ids.every((x) => /^#\d+$/.test(x)));
r = await call('outlook_corpus', { group_by: ['month', 'domain'], limit: 3 });
assert.match(r.agrupado_por, /month \+ domain/);
ok('corpus: agrupamento por domínio, busca em texto com trecho, apelidos, agrupamento composto — tudo local e curto');

// 3) find_bills online (grava MIME no corpus) e offline (sem chamar a extensão); comparação automática
const before = { ...calls };
r = await call('outlook_find_bills', { since: '2026-01-01', security: false, max_messages: 2000 });
assert.ok(!r.err, r.err);
assert.ok(r.result_id); assert.equal(r.resumo.boletos, 1);
assert.match(r.boletos, /^id \| venc \| fornecedor \| valor/); assert.match(r.boletos, /#\d+ \| .*2\.750,10/);
assert.equal(calls.get_bodies, before.get_bodies);   // corpos vieram do corpus
const online = r;
const mid = { ...calls };
r = await call('outlook_find_bills', { since: '2026-01-01', security: false, max_messages: 2000, offline: true });
assert.ok(!r.err, r.err);
assert.deepEqual([calls.get_bodies, calls.get_mime, calls.find_page], [mid.get_bodies, mid.get_mime, mid.find_page]);
assert.equal(r.resumo.total, online.resumo.total);
assert.match(String(r.mudancas_desde_ultima), /^igual à execução R\d+/);
ok('find_bills: tabela compacta com apelidos; offline repete sem tocar na extensão; "igual à execução anterior"');

// 4) ler o completo por partes
r = await call('outlook_result', { result_id: online.result_id, path: 'boletos', fields: ['valor', 'linha_digitavel', 'email_id'] });
assert.equal(r.items[0].valor, 2750.1); assert.match(r.items[0].email_id, /^#\d+$/);
const billHandle = r.items[0].email_id;
r = await call('outlook_result', { list: true });
assert.ok(r.length >= 2);
ok('outlook_result: pedaço do resultado completo, com apelidos');

// 5) marca "pago" (pelo apelido) → sai das contas em aberto; a diferença aparece sozinha
r = await call('outlook_mark', { items: [billHandle], status: 'pago', note: 'pago 02/12' });
assert.equal(r.marcados, 1);
r = await call('outlook_find_bills', { since: '2026-01-01', security: false, max_messages: 2000, offline: true });
assert.equal(r.resumo.boletos, 0); assert.match(r.ja_marcados[0], /^pago em \d{4}-\d{2}-\d{2}: .*2\.750,10/);
assert.ok(r.mudancas_desde_ultima.mudancas.some((l) => /^- boletos:/.test(l)), JSON.stringify(r.mudancas_desde_ultima));
r = await call('outlook_mark', { action: 'list' });
assert.match(r.marcas[0], /^#\d+ \| pago \| /);
ok('marcas: "pago" tira o boleto do total, lista em ja_marcados e a mudança vem no diff automático');

// 6) explain e fixture pelo apelido, offline
r = await call('outlook_explain', { id: billHandle, offline: true });
assert.ok(!r.err, r.err);
assert.equal(r.conteudo.boletos[0].valor, 2750.1); assert.ok(r.conteudo.por_que.length);
assert.ok(size(r) < 6500, size(r));
r = await call('outlook_fixture', { action: 'capture', id: billHandle, name: 'boleto-corp', offline: true });
assert.equal(r.esperado.boletos, 1);
r = await call('outlook_fixture', { action: 'check', only: 'boleto-corp' });
assert.deepEqual([r.fixtures, r.ok], [1, 1]);
ok('explain/fixture via MCP: motivos e boleto, caso real guardado e conferido, sem rede');

// 6b) apelido sem a caixa (visto ao vivo: find_bills com mailboxes=[grupo]) ainda acha o e-mail no corpus de outra caixa
{
  const C = await import('../src/corpus.js');
  C.upsertRows('grupo@x.com', [{ id: 'AAMkIDDOGRUPO' + 'y'.repeat(50), subject: 's', received: '2026-11-01T00:00:00Z' }]);
  C.putBody('grupo@x.com', 'AAMkIDDOGRUPO' + 'y'.repeat(50), 'corpo do grupo');
  assert.equal(C.getBody(null, 'AAMkIDDOGRUPO' + 'y'.repeat(50)), 'corpo do grupo');
}
ok('corpus: e-mail encontrado em outra caixa quando o apelido não guardou a caixa');

// 7) resposta grande de qualquer ferramenta vira compacta + result_id
r = await call('outlook_export_index', { since: '2026-01-01' });
assert.ok(r.result_id && r.count === N, JSON.stringify(r).slice(0, 300));
ok('camada comum: qualquer ferramenta guarda o resultado e devolve result_id');

// 8) conferência de arquivos em texto (pasta + docx com link quebrado), se houver Python
const { findPython, writeDocx } = await import('../src/report.js');
if (findPython()) {
  const docx = join(home, 'conf', 'doc.docx');
  const w = await writeDocx({ title: 'T', blocks: [{ type: 'h1', text: 'Seção' }, { type: 'p', text: 'ver [arquivo](falta.pdf)' },
    { type: 'table', columns: [{ title: 'Arquivo' }], rows: [['falta.pdf|falta.pdf']], link_column: 0 }] }, docx);
  assert.ok(!w?.error, JSON.stringify(w));
  r = await call('outlook_check_files', { path: docx });
  assert.equal(r.tipo, 'docx'); assert.ok(r.titulos.includes('Seção'), JSON.stringify(r));
  r = await call('outlook_check_files', { path: join(home, 'conf') });
  assert.equal(r.tipo, 'pasta'); assert.equal(r.por_extensao['.docx'], 1);
  ok('check_files: Word e pasta conferidos em texto');
}

ws.close(); await c.close();
console.log(`TUDO OK (${n} grupos)`);
process.exit(0);
