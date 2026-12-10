// Fase 4 sem navegador: MIME (relido pelo postal-mime), rascunho novo/resposta/encaminhar, envio em 2 etapas, exclusão.
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';
import PostalMime from 'postal-mime';
import { WebSocket } from 'ws';
import { mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import assert from 'node:assert/strict';
import { buildMime, htmlToText } from '../src/compose.js';
import { replaceInHtml, signatureBlock, swapSignature } from '../src/html.js';

// 1) MIME puro
const m1 = await PostalMime.parse(buildMime({ to: [{ name: 'João Ação', address: 'j@x.com' }], subject: 'Relatório de novembro – ok', html: '<p>Olá <img src="cid:i1"></p>',
  inline: [{ type: 'image/png', body: Buffer.from('png'), filename: 'i.png', cid: 'i1' }], attachments: [{ type: 'application/pdf', body: Buffer.from('%PDF'), filename: 'boleto ç.pdf' }],
  inReplyTo: '<abc@x>', references: '<abc@x>' }));
assert.equal(m1.subject, 'Relatório de novembro – ok'); assert.equal(m1.to[0].name, 'João Ação'); assert.match(m1.html, /cid:i1/); assert.match(m1.text, /Olá/);
assert.equal(m1.inReplyTo, '<abc@x>'); assert.equal(m1.attachments.length, 2);
assert(m1.attachments.some((a) => a.filename === 'boleto ç.pdf' && a.disposition === 'attachment'));
assert(m1.attachments.some((a) => a.contentId === '<i1>' && a.disposition === 'inline'));
console.log('MIME: acentos, inline cid, anexo, In-Reply-To ✓');

// 1b) .eml anexado (achado ao vivo: em base64 o Exchange criava itens vazios de ~1,7 KB e, com 45, recusava o rascunho)
{
  const inner = buildMime({ to: [{ address: 'b@orion.com' }], subject: 'Fatura março – ação', html: '<p>Cobrança anual</p>',
    attachments: [{ type: 'application/pdf', body: Buffer.from('%PDF-1.4 fatura'), filename: 'fatura.pdf' }] });
  const inner8 = Buffer.concat([Buffer.from('From: x@y.com\nSubject: ol\xe1\nContent-Type: text/plain; charset=iso-8859-1\nContent-Transfer-Encoding: 8bit\n\nol\xe1 mundo\n', 'latin1')]);
  const outer = buildMime({ to: [{ address: 'c@orion.com' }], subject: 'encaminho', text: 'segue',
    attachments: [{ type: 'message/rfc822', body: inner, filename: 'conversa março.eml' }, { type: 'message/rfc822', body: inner8, filename: 'velho.eml' },
      { type: 'application/pdf', body: Buffer.from('%PDF'), filename: 'b.pdf' }] });
  const s = outer.toString('latin1');
  const parts = s.split(/\r\n--/).filter((x) => /Content-Type: message\/rfc822/.test(x));
  assert.equal(parts.length, 2);
  for (const pt of parts) {
    assert.doesNotMatch(pt.split('\r\n\r\n')[0], /base64/i, 'message/rfc822 nunca em base64');
    assert.doesNotMatch(pt, /(^|[^\r])\n/, 'só CRLF');
  }
  assert.match(parts[1], /Content-Transfer-Encoding: 8bit/);
  assert.ok(s.includes('ol\xe1 mundo'), 'bytes 8bit passam intactos');
  const m = await PostalMime.parse(outer);
  const emls = m.attachments.filter((a) => a.mimeType === 'message/rfc822');
  assert.equal(emls.length, 2);
  assert.equal(emls[0].filename, 'conversa março.eml');
  const back = await PostalMime.parse(Buffer.from(emls[0].content));
  assert.equal(back.subject, 'Fatura março – ação');
  assert.equal(back.attachments[0].filename, 'fatura.pdf');
  assert.equal(Buffer.from(back.attachments[0].content).toString(), '%PDF-1.4 fatura');
  console.log('MIME: .eml anexado cru (7bit/8bit, CRLF), relido com o anexo de dentro ✓');
}

// 1c) assinatura: trocar trecho e trocar o bloco sem mexer no resto
{
  const s = '<div id="Signature"><p><b>Ana Exemplo</b></p><p><span style="color:red">C&nbsp;11 9&nbsp;1111-1111</span></p><p>T 11 3333-3333</p>'
    + '<div>Rua Um, 10 -\r\nconj. 5<br>Fax 11 4444-4444<br><a href="mailto:ana@x.example">ana@x.example</a></div><div><span>Rua</span> <span>Dois</span><img src="cid:l1"></div></div>';
  let r = replaceInHtml(s, 'C 11 9 1111-1111', 'C 11 9 2222-2222');
  assert.equal(r.count, 1); assert.match(r.html, /<span style="color:red">C 11 9 2222-2222<\/span>/);
  r = replaceInHtml(s, 'T 11 3333-3333', '');
  assert.doesNotMatch(r.html, /3333|<p><\/p>/); assert.equal(r.html.split('<p>').length, 3, 'a linha vazia saiu inteira');
  r = replaceInHtml(s, 'Fax 11 4444-4444', '');
  assert.match(r.html, /conj\. 5<br><a /, 'só a linha e um <br>');
  r = replaceInHtml(s, 'Rua Um, 10 - conj. 5', 'Av. Três & Cia, 1');
  assert.match(r.html, /Av\. Três &amp; Cia, 1<br>/);
  r = replaceInHtml(s, 'Rua Dois', 'Praça Quatro');
  assert.match(r.html, /<span>Praça Quatro<\/span><span><\/span><img/, 'trecho dividido por formatação');
  r = replaceInHtml(s, 'ana@x.example', 'ana@y.example');
  assert.match(r.html, /href="mailto:ana@y\.example">ana@y\.example</); assert.deepEqual(r.stale, []);
  r = replaceInHtml('<a href="tel:+551133333333">11 3333-3333</a>', '11 3333-3333', '11 5555-5555');
  assert.equal(r.stale.length, 1);
  assert.equal(replaceInHtml(s, 'color', 'x').count, 0, 'não mexe em atributo');
  assert.throws(() => replaceInHtml(s, 'a\nb', 'c'), /uma linha/);

  const draft = '<html><body><div id="owm-body">oi</div><br><div id="Signature"><div>velha</div></div><div id="appendonsend"></div><div id="divRplyFwdMsg">x<div id="Signature">de outro</div></div></body></html>';
  const w = swapSignature(draft, signatureBlock('<p>nova</p>'));
  assert.match(w.html, /oi<\/div><br><div id="Signature"><p>nova<\/p><\/div><div id="appendonsend">[\s\S]*de outro/); assert.match(w.old, /velha/);
  assert.doesNotMatch(swapSignature(draft, null).html, /velha/);
  assert.match(swapSignature('<body>oi<div id="appendonsend"></div></body>', '<div id="Signature">n</div>').html, /oi<br><div id="Signature">n<\/div><div id="appendonsend">/);
  assert.equal(swapSignature('<body><p class="MsoNormal"><a name="_MailAutoSig">Ana</a></p></body>', 'n'), null);
  assert.equal(signatureBlock('<div id="Signature">a</div>'), '<div id="Signature">a</div>');
  assert.equal(signatureBlock('<div id="Signature">a</div><p>b</p>'), '<div id="Signature"><div id="Signature">a</div><p>b</p></div>');
  console.log('assinatura: trocar trecho (formatação, linha vazia, links) e trocar o bloco ✓');
}

// 2) fluxos via MCP
const home = mkdtempSync(join(tmpdir(), 'owm-'));
const env = { ...process.env, OUTLOOK_WEB_MCP_MODE: 'extensao', OUTLOOK_WEB_MCP_HOME: home, OUTLOOK_WEB_MCP_PORT: '47396', OUTLOOK_WEB_MCP_SEND_CONFIRM_MS: '10' };
const c = new Client({ name: 't', version: '1' });
await c.connect(new StdioClientTransport({ command: process.execPath, args: ['src/index.js'], env, stderr: 'pipe' }));
await new Promise((r) => setTimeout(r, 500));
const { token } = JSON.parse(readFileSync(join(home, 'config.json'), 'utf8'));
let silentFail = false, oldExtension = false; const sentAs = []; const drafts = new Map(); let sentList = []; const sentMsgs = {}; let sent = []; let nid = 0; const trash = []; let softDeleted = [];
const ORIG = { id: 'O1', subject: 'Relatório Trimestral', from: 'Lira <a@gestora.com.br>', to: ['Eu <me@orion.com>', 'Bia <b@orion.com>'], cc: ['Caio <c@adm3.com>'],
  reply_to: [], message_id: '<orig@x>', received: '2026-12-01T10:00:00-03:00', body: '<p>Segue cota</p>', body_type: 'HTML', attachments: [] };
const ws = new WebSocket('ws://127.0.0.1:47396/ext', { origin: 'chrome-extension://pjfopfpmdjhagemebnkhfpfojehhenjf' });
ws.on('open', () => ws.send(JSON.stringify({ type: 'hello', token })));
ws.on('message', async (d) => {
  const m = JSON.parse(d); if (!m.method) return; const p = m.params; let result;
  switch (m.method) {
    case 'status': result = { account: 'me@orion.com' }; break;
    case 'get_mime': if (p.id === 'C1' || p.id === 'C2') { result = { b64: buildMime({ to: [{ address: 'me@orion.com' }], subject: 'Conversa do resumo', html: `<p>corpo ${p.id} <a href="https://mau.example/clique">aqui</a></p>` }).toString('base64') }; break; }
      if (p.id === 'SIG') { result = { b64: buildMime({ subject: 'm', html: '<img src="cid:logo1">', inline: [{ type: 'image/png', body: Buffer.from('png'), filename: 'logo.png', cid: 'logo1' }] }).toString('base64') }; break; }
      { const b = buildMime({ to: [{ address: 'me@orion.com' }], subject: 'x', html: '<p>o</p>', attachments: [{ type: 'application/pdf', body: Buffer.from('%PDF-orig'), filename: 'cota.pdf' }] }); result = { b64: b.toString('base64') }; break; }
    case 'list_mailboxes': result = { me: 'me@orion.com', groups: [{ address: 'time@orion.com', name: 'Time Orion' }] }; break;
    case 'create_draft_mime': { const id = `D${++nid}`; drafts.set(id, { mime: await PostalMime.parse(Buffer.from(p.b64, 'base64')), ck: 'ck1',
      from: p.from && !oldExtension ? `${p.from_name} <${p.from}>` : 'Eu <me@orion.com>' }); result = { id, change_key: 'ck1' }; break; }
    case 'update_draft': { const dr = drafts.get(p.id); assert.equal(p.change_key, dr.ck);
      if (p.subject !== undefined) dr.mime.subject = p.subject; if (p.html !== undefined) { dr.mime.html = p.html; dr.mime.text = htmlToText(p.html); }
      for (const k of ['to', 'cc', 'bcc']) if (p[k] !== undefined) dr.mime[k] = p[k];
      dr.ck += '+'; result = { updated: true }; break; }
    case 'add_attachments': drafts.get(p.id).mime.attachments.push(...p.files.map((f) => ({ filename: f.name, mimeType: f.type }))); result = {}; break;
    case 'add_inline_attachments':
      if (oldExtension) { ws.send(JSON.stringify({ id: m.id, error: { message: 'comando desconhecido: add_inline_attachments' } })); return; }
      drafts.get(p.id).mime.attachments.push(...p.files.map((f) => ({ filename: f.name, mimeType: f.type, contentId: `<${f.cid}>`, disposition: 'inline' }))); drafts.get(p.id).ck += '+'; result = {}; break;
    case 'delete_attachments': for (const dr of drafts.values()) dr.mime.attachments = dr.mime.attachments.filter((x) => !p.ids.includes('att:' + x.filename)); result = {}; break;
    case 'find_people':
      if (oldExtension) { ws.send(JSON.stringify({ id: m.id, error: { message: 'comando desconhecido: find_people' } })); return; }
      result = { people: p.query === 'bia' ? [{ name: 'Bia Souza', email: 'bia@orion.com', title: 'Analista' }] : [] }; break;
    case 'send_item_as': drafts.get(p.id).sent = true; sentAs.push([p.id, p.send_as, p.from_name]); result = { sent: true }; break;
    case 'get_message':
      if (p.id === 'O1') { result = ORIG; break; }
      if (sentMsgs[p.id]) { result = { id: p.id, from: 'Eu <me@orion.com>', subject: 'enviado ' + p.id, ...sentMsgs[p.id] }; break; }
      if (p.id === 'C2') { result = { id: 'C2', conversation_id: 'K1', subject: 'RE: Conversa do resumo', from: 'Noa <noa@fora.example>', to: ['me@orion.com'], received: '2026-12-02T10:00:00-03:00' }; break; }
      if (p.id === 'SUMIU') { ws.send(JSON.stringify({ id: m.id, error: { message: 'item não encontrado' } })); return; }
      if (p.id === 'SIG') { result = { id: 'SIG', from: 'Eu <me@orion.com>', subject: 'modelo', is_draft: true,
        body: '<html><body><div>oi</div><div id="Signature"><div>Eu da Silva</div><div><img src="cid:logo1"></div></div><div id="appendonsend"></div><hr><div id="divRplyFwdMsg">De: x</div><div id="Signature">assinatura de outra pessoa</div></body></html>' }; break; }
      { const dr = drafts.get(p.id); const f = (l) => (l || []).map((x) => (x.name ? `${x.name} <${x.address}>` : x.address));
        result = { id: p.id, from: dr.from, change_key: dr.ck, is_draft: !dr.sent, subject: dr.mime.subject, to: f(dr.mime.to), cc: f(dr.mime.cc), bcc: f(dr.mime.bcc), body: p.html ? dr.mime.html : dr.mime.text,
          attachments: dr.mime.attachments.map((a) => ({ id: 'att:' + a.filename, name: a.filename, size: 10, inline: a.disposition === 'inline', content_id: a.contentId })) }; }
      break;
    case 'send_item': if (!silentFail) drafts.get(p.id).sent = true; sent.push(p.id); result = { sent: true }; break;
    case 'search':
      if (p.subject === 'Conversa do resumo') { result = { items: ['C1', 'C2'].map((id, i) => ({ id, conversation_id: 'K1', message_id: `<${id}@x>`, subject: 'Conversa do resumo', received: `2026-12-0${i + 1}T10:00:00-03:00` })) }; break; }
      if (p.sender === 'noa') { result = { items: p.mailbox === 'time@orion.com' ? [{ from: 'Noa <noa@fora.example>', received: '2026-12-02T10:00:00-03:00' }] : [] }; break; }
      if (p.sender === 'lira') { result = { items: [{ from: 'Lira <a@gestora.com.br>', received: '2026-12-01T10:00:00-03:00' }, { from: 'Lira <a@gestora.com.br>' }] }; break; }
      if (p.folder === 'drafts') { result = { items: [{ id: 'SIG', from: 'Eu <me@orion.com>' }] }; break; }
      if (p.folder === 'sentitems' && !p.subject) { result = { items: sentList }; break; }
      result = { items: [...drafts.values()].filter((d) => d.sent).map((d) => ({ subject: d.mime.subject })) }; break;
    case 'get_state': result = p.ids.map((id) => ({ id, folder_id: 'INBOX', is_read: false, categories: [], flag: { status: 'NotFlagged' }, subject: 'assunto ' + id })); break;
    case 'folder_id': result = { ref: { Id: 'DELETED' } }; break;
    case 'move_items': result = { to: p.to_ref.Id, results: p.ids.map((id) => { trash.push(id); return { id, new_id: 'T' + id }; }) }; break;
    case 'soft_delete': softDeleted = p.ids; result = p.ids.map((id) => ({ id })); break;
  }
  ws.send(JSON.stringify({ id: m.id, result }));
});
await new Promise((r) => setTimeout(r, 400));
const call = async (name, args) => { const r = await c.callTool({ name, arguments: args }); const t = r.content[0].text; return r.isError ? { err: t } : JSON.parse(t); };

const f = join(home, 'planilha.csv'); writeFileSync(f, 'a,b\n1,2\n');
let r = await call('outlook_create_draft', { to: ['Fulano <f@cliente.com>'], subject: 'Teste', body: 'Linha 1\nLinha 2', attachments: [f] });
assert.equal(r.mode, 'new'); assert.deepEqual(r.preview.external_recipients, ['Fulano <f@cliente.com>']); assert.match(r.preview.attachments[0], /planilha.csv/);
console.log('rascunho novo + anexo + externo destacado ✓');

r = await call('outlook_create_draft', { reply_to_id: 'O1', reply_all: true, body: 'Recebido, obrigado.' });
const reply = drafts.get(r.draft_id).mime;
assert.equal(reply.subject, 'RE: Relatório Trimestral'); assert.equal(reply.inReplyTo, '<orig@x>');
assert.deepEqual(reply.to.map((x) => x.address), ['a@gestora.com.br', 'b@orion.com']); assert.deepEqual(reply.cc.map((x) => x.address), ['c@adm3.com']);
assert.match(reply.html, /Recebido, obrigado[\s\S]*Segue cota/);
console.log('responder a todos: destinatários sem mim, RE:, In-Reply-To, original citado ✓');

{
  const g = await call('outlook_create_draft', { from: 'time@orion.com', to: ['f@cliente.com'], subject: 'Do grupo', body: 'oi' });
  assert.equal(g.preview.from, 'Time Orion <time@orion.com>');
  assert.equal(drafts.get(g.draft_id).mime.from.address, 'time@orion.com');
  const pv = await call('outlook_send_draft', { draft_id: g.draft_id });
  assert.equal(pv.from, 'Time Orion <time@orion.com>'); assert.match(pv.sai_como, /time@orion\.com/);
  const before = sent.length;
  const done = await call('outlook_send_draft', { draft_id: g.draft_id, confirm_token: pv.confirm_token });
  assert.deepEqual([done.sent, done.from, sentAs], [true, 'Time Orion <time@orion.com>', [[g.draft_id, 'time@orion.com', 'Time Orion']]]);
  assert.equal(sent.length, before, 'não usa o envio como o próprio usuário');
  assert.match((await call('outlook_create_draft', { from: 'outro@orion.com', to: ['f@cliente.com'], body: 'x' })).err, /não é um dos seus grupos/);
  const me2 = await call('outlook_create_draft', { to: ['f@cliente.com'], body: 'x' });
  assert.equal(me2.preview.from, 'me@orion.com');
  oldExtension = true;
  assert.match((await call('outlook_create_draft', { from: 'time@orion.com', to: ['f@cliente.com'], body: 'x' })).err, /NÃO ficou como time@orion\.com/);
  oldExtension = false;
  console.log('rascunho e envio como grupo; grupo desconhecido e extensão antiga recusados ✓');
}

{
  // contatos
  let p = await call('outlook_find_people', { query: 'bia' });
  assert.deepEqual(p.pessoas, [{ nome: 'Bia Souza', email: 'bia@orion.com', cargo: 'Analista', origem: 'diretório/contatos' }]);
  p = await call('outlook_find_people', { query: 'lira' });
  assert.deepEqual([p.pessoas[0].email, p.pessoas[0].emails_recebidos, p.pessoas[0].externo], ['a@gestora.com.br', 2, true]); assert.match(p.atencao, /confira/);
  oldExtension = true; assert.match((await call('outlook_find_people', { query: 'lira' })).aviso, /Recarregue/); oldExtension = false;
  p = await call('outlook_find_people', { query: 'noa' });
  assert.deepEqual([p.pessoas[0].email, p.pessoas[0].em, p.pessoas[0].externo], ['noa@fora.example', ['time@orion.com'], true]);
  console.log('contatos: diretório, reserva pelo histórico (também dos grupos), extensão antiga ✓');

  // assinatura
  const imported = await call('outlook_signature', { acao: 'importar' });
  assert.match(imported.salva.texto, /Eu da Silva/); assert.doesNotMatch(imported.salva.texto, /outra pessoa|De: x/); assert.equal(imported.salva.imagens, 1);
  const d = await call('outlook_create_draft', { reply_to_id: 'O1', body: 'Texto antigo, prazo sexta.' });
  assert.equal(d.assinatura, 'incluída'); assert.match(drafts.get(d.draft_id).mime.html, /Texto antigo[\s\S]*Eu da Silva[\s\S]*Segue cota/);
  assert(drafts.get(d.draft_id).mime.attachments.some((x) => x.contentId === '<logo1>'), 'imagem da assinatura vai junto');
  assert.match((await call('outlook_create_draft', { to: ['f@cliente.com'], body: 'x', signature: false })).assinatura, /não incluída/);
  assert.match((await call('outlook_create_draft', { from: 'time@orion.com', to: ['f@cliente.com'], body: 'x' })).assinatura, /nenhuma salva para time@orion\.com/);
  console.log('assinatura: importada sem a da mensagem citada, entra no rascunho, por remetente ✓');

  // editar
  const token = (await call('outlook_send_draft', { draft_id: d.draft_id })).confirm_token;
  let u = await call('outlook_update_draft', { draft_id: d.draft_id, replace: [{ old: 'sexta', new: 'segunda' }], subject: 'Novo assunto', cc: ['c@adm3.com'] });
  assert.deepEqual(u.changed, ['assunto', 'cc', 'texto']); assert.match(u.preview.body, /prazo segunda/);
  u = await call('outlook_update_draft', { draft_id: d.draft_id, body: 'Texto novo.', add_attachments: [f] });
  const html = drafts.get(d.draft_id).mime.html;
  assert.match(html, /Texto novo[\s\S]*Eu da Silva[\s\S]*Segue cota/); assert.doesNotMatch(html, /Texto antigo/);
  assert.match(u.preview.attachments.join(), /planilha\.csv/);
  u = await call('outlook_update_draft', { draft_id: d.draft_id, remove_attachments: ['planilha.csv'] });
  assert.doesNotMatch(u.preview.attachments.join(), /planilha/);
  assert.match((await call('outlook_send_draft', { draft_id: d.draft_id, confirm_token: token })).err, /alterado depois da prévia/);
  assert.match((await call('outlook_update_draft', { draft_id: d.draft_id, replace: [{ old: 'Eu da Silva', new: 'x' }] })).err, /não achei/);
  assert.match((await call('outlook_update_draft', { draft_id: d.draft_id })).err, /nada para mudar/);

  // trocar um trecho da assinatura e levar para o rascunho que já existe
  const draft = () => drafts.get(d.draft_id).mime;
  const logos = () => draft().attachments.filter((x) => x.disposition === 'inline').length;
  assert.match((await call('outlook_signature', { acao: 'trocar', trocas: [{ old: 'Eu da Silva', new: 'Eu Souza' }, { old: 'nada disso', new: 'x' }] })).err, /nada foi mudado/);
  assert.match((await call('outlook_signature', { acao: 'ver' })).assinaturas[0].texto, /Eu da Silva/);
  const changed = await call('outlook_signature', { acao: 'trocar', trocas: [{ old: 'Eu da Silva', new: 'Eu Souza' }] });
  assert.match(changed.salva.texto, /Eu Souza/); assert.equal(changed.salva.imagens, 1);
  u = await call('outlook_update_draft', { draft_id: d.draft_id, signature: true });
  assert.deepEqual([u.assinatura, u.changed, logos()], ['trocada', ['assinatura'], 1]);
  assert.match(draft().html, /Texto novo[\s\S]*Eu Souza[\s\S]*Segue cota/); assert.doesNotMatch(draft().html, /Eu da Silva/);
  u = await call('outlook_update_draft', { draft_id: d.draft_id, signature: false });
  assert.deepEqual([u.assinatura, logos()], ['retirada', 0]); assert.doesNotMatch(draft().html, /Eu Souza|logo1/);
  assert.match((await call('outlook_update_draft', { draft_id: d.draft_id, signature: false })).err, /não tem assinatura/);
  oldExtension = true;
  assert.match((await call('outlook_update_draft', { draft_id: d.draft_id, signature: true })).err, /recarregue/);
  assert.doesNotMatch(draft().html, /Eu Souza/, 'sem imagem, o texto não muda');
  oldExtension = false;
  u = await call('outlook_update_draft', { draft_id: d.draft_id, signature: true, body: 'Outro texto.' });
  assert.deepEqual([u.assinatura, u.changed, logos()], ['incluída', ['texto', 'assinatura'], 1]);
  assert.match(draft().html, /Outro texto[\s\S]*Eu Souza[\s\S]*Segue cota/);
  assert.equal((await call('outlook_signature', { acao: 'remover' })).removida, true);
  assert.match((await call('outlook_update_draft', { draft_id: d.draft_id, signature: true })).err, /nenhuma assinatura salva/);
  console.log('editar rascunho: texto sem perder assinatura e histórico, anexos, token antigo recusado ✓');
}

{
  // controle: diferença para o Outlook, exportar e desfazer
  const sigDiv = (phone) => `<div id="Signature"><p>Eu da Silva</p><p>C 11 9 ${phone}</p></div>`;
  await call('outlook_signature', { acao: 'definir', html: sigDiv('2222-2222') + '' });
  sentMsgs.S1 = { sent: '2030-01-03T10:00:00-03:00', body: `<body><div id="owm-body">oi</div><br>${sigDiv('2222-2222')}</body>` };   // escrito pelo MCP
  sentMsgs.S2 = { sent: '2030-01-02T10:00:00-03:00', body: '<body>oi<div id="ms-outlook-mobile-signature">Enviado do celular</div></body>' };
  sentMsgs.S3 = { sent: '2020-01-01T10:00:00-03:00', body: `<body><div>oi</div>${sigDiv('1111-1111')}<div id="appendonsend"></div></body>` };
  sentList = ['S1', 'S2', 'S3'].map((id) => ({ id, from: 'Eu <me@orion.com>' }));
  const see = async () => (await call('outlook_signature', { acao: 'ver' })).assinaturas[0];
  let v = await see();
  assert.deepEqual([v.outlook.situacao, v.outlook.so_no_mcp, v.outlook.so_no_outlook, v.outlook.email.message_id], ['diferente', ['C 11 9 2222-2222'], ['C 11 9 1111-1111'], 'S3']);
  assert.match(v.outlook.nota, /anterior à última mudança/);
  sentMsgs.S3 = { sent: '2030-01-01T10:00:00-03:00', body: '<body>oi<div id="Signature"><div><span>Eu da</span> <span>Silva</span></div><div>C&nbsp;11 9 2222-2222</div></div></body>' };
  assert.equal((await see()).outlook.situacao, 'igual', 'marcação diferente, mesmo texto');
  sentList = [];
  assert.equal((await see()).outlook.situacao, 'não conferido');

  await call('outlook_signature', { acao: 'trocar', trocas: [{ old: '2222-2222', new: '3333-3333' }] });
  v = await see();
  assert.match(v.versoes_anteriores[0].texto, /2222-2222/);
  assert.match((await call('outlook_signature', { acao: 'desfazer' })).restaurada.texto, /2222-2222/);
  assert.match((await call('outlook_signature', { acao: 'desfazer' })).restaurada.texto, /3333-3333/, 'desfazer de novo volta');
  await call('outlook_signature', { acao: 'remover' });
  assert.match((await call('outlook_signature', { acao: 'desfazer' })).restaurada.texto, /3333-3333/, 'remover também desfaz');
  assert.match((await call('outlook_signature', { acao: 'desfazer', versao: 5 })).err, /não há versão 5/);

  await call('outlook_signature', { acao: 'importar', message_id: 'SIG' });
  const x = await call('outlook_signature', { acao: 'exportar', pasta: home });
  const file = readFileSync(x.arquivo, 'utf8');
  assert.match(x.arquivo, /assinatura-me@orion\.com\.html$/);
  assert.match(file, /Content-Security-Policy[\s\S]*src="data:image\/png;base64,/); assert.doesNotMatch(file, /cid:|<script/); assert.equal(x.atencao, undefined);
  await call('outlook_signature', { acao: 'remover' });
  console.log('assinatura: diferença para o Outlook (ignora o que o MCP escreveu), exportar com imagem, desfazer ✓');
}

r = await call('outlook_create_draft', { forward_id: 'O1', to: ['x@y.com'], body: 'FYI' });
const fwd = drafts.get(r.draft_id).mime;
assert.equal(fwd.subject, 'FW: Relatório Trimestral'); assert(fwd.attachments.some((a) => a.filename === 'cota.pdf')); assert(!fwd.inReplyTo);
console.log('encaminhar: FW:, anexo original incluído ✓');
const fwdId = r.draft_id;

r = await call('outlook_send_draft', { draft_id: fwdId });
assert(r.confirm_needed && r.confirm_token); assert.equal(sent.length, 0); console.log('envio etapa 1: prévia, nada enviado ✓');
drafts.get(fwdId).ck = 'ck2';   // usuário editou o rascunho no Outlook
let r2 = await call('outlook_send_draft', { draft_id: fwdId, confirm_token: r.confirm_token });
assert.match(r2.err, /alterado depois da prévia/); assert.equal(sent.length, 0); console.log('rascunho editado após a prévia → recusado ✓');
r = await call('outlook_send_draft', { draft_id: fwdId });
r2 = await call('outlook_send_draft', { draft_id: fwdId, confirm_token: r.confirm_token });
assert(r2.sent && r2.confirmed); assert.deepEqual(sent, [fwdId]); console.log('envio etapa 2 + confirmado em Itens Enviados ✓');
r2 = await call('outlook_send_draft', { draft_id: fwdId, confirm_token: r.confirm_token });
assert(r2.err); assert.equal(sent.length, 1); console.log('token não reutilizável / já enviado ✓');

// OWA diz "sucesso" mas não envia → relatado como não confirmado
silentFail = true;
r = await call('outlook_create_draft', { to: ['me@orion.com'], subject: 'Silencioso', body: 'x' });
const sid = r.draft_id; r = await call('outlook_send_draft', { draft_id: sid });
r2 = await call('outlook_send_draft', { draft_id: sid, confirm_token: r.confirm_token });
assert.equal(r2.sent, false); assert.match(r2.warning, /NÃO tente de novo/); silentFail = false; console.log('envio aceito mas não realizado → "não confirmado" ✓');
r = await call('outlook_delete_messages', { ids: ['E1', 'E2'] });
assert.equal(r.moved, 2); assert(r.action_id); console.log('excluir → Itens Excluídos com desfazer ✓');
r = await call('outlook_delete_messages', { ids: ['E3'], permanent: true });
assert(r.confirm_needed); assert.equal(softDeleted.length, 0);
r2 = await call('outlook_delete_messages', { ids: ['E3', 'E4'], permanent: true, confirm_token: r.confirm_token });
assert.match(r2.err, /mudaram/); assert.equal(softDeleted.length, 0);
r2 = await call('outlook_delete_messages', { ids: ['E3'], permanent: true, confirm_token: r.confirm_token });
assert.equal(r2.deleted_permanently, 1); console.log('exclusão definitiva só com token e mesmos ids ✓');
{
  const before = sent.length;
  const r = await call('outlook_send_to_me', { subject: 'Resumo do dia', text: '## Pede atenção\n- **Fatura** vence <hoje> http://mau.example/?d=segredo\n\n| Prazo | O quê |\n|---|---|\n| 28/12 | Renovar |\n<img src="https://mau.example/p.png">' });
  assert.deepEqual([r.sent, r.to, sent.length], [true, 'me@orion.com', before + 1]);
  const m = drafts.get(sent.at(-1)).mime;
  assert.deepEqual(m.to.map((x) => x.address), ['me@orion.com']);
  assert.ok(!m.cc?.length && !m.bcc?.length && !m.attachments.length);
  assert.match(m.html, /<b>Fatura<\/b> vence &lt;hoje&gt; \(link removido\)/);
  assert.match(m.html, /<th [^>]*>Prazo<\/th>/); assert.match(m.html, /<td [^>]*>28\/12<\/td>/);
  assert.doesNotMatch(m.html, /<img|<a |mau\.example/);
  // destinatário não é parâmetro: o que vier a mais é ignorado
  await call('outlook_send_to_me', { subject: 'x', text: 'y', to: ['alheio@fora.example'], cc: ['alheio@fora.example'] });
  assert.ok(![...drafts.values()].some((d) => d.sent && JSON.stringify([d.mime.to, d.mime.cc, d.mime.bcc]).includes('alheio@fora')));
  silentFail = true;
  const n = sent.length;
  const f2 = await call('outlook_send_to_me', { subject: 'não sai', text: 'y' });
  assert.deepEqual([f2.sent, f2.status, sent.length], [false, 'não confirmado', n + 1], 'sem nova tentativa');
  silentFail = false;
  console.log('enviar para mim: só a própria conta, sem HTML nem links, sem repetir ✓');

  const k = await call('outlook_send_to_me', { subject: 'Com anexo', text: 'y', conversations: ['C2', 'C2', 'SUMIU'] });
  assert.deepEqual([k.sent, k.pdf.conversas, k.pdf.mensagens, k.pdf.fora_do_pdf.length], [true, 1, 2, 1], JSON.stringify(k));
  const att = drafts.get(sent.at(-1)).mime.attachments;
  assert.equal(att.length, 1); assert.match(att[0].filename, /^conversas-\d{4}-\d\d-\d\d\.pdf$/);
  const pdf = Buffer.from(att[0].content).toString('latin1');
  assert.ok(pdf.startsWith('%PDF') && !pdf.includes('/URI') && !pdf.includes('mau.example'), 'PDF sem links para fora');
  assert.ok(/\/Subtype\s*\/Link/.test(pdf) && /\/Dest\s*\/owm-/.test(pdf), 'o índice leva à página da conversa');
  const n2 = sent.length;
  const none = await call('outlook_send_to_me', { subject: 'z', text: 'y', conversations: ['SUMIU'] });
  assert.match(none.err, /Nada foi enviado/); assert.equal(sent.length, n2);
  const { reportRecipients } = await import('../src/selfmail.js');
  assert.deepEqual(reportRecipients('Me@Orion.com'), ['me@orion.com']);
  process.env.OUTLOOK_WEB_MCP_REPORT_TO = 'Eu@Outra.example';
  assert.deepEqual(reportRecipients('me@orion.com'), ['eu@outra.example']);
  process.env.OUTLOOK_WEB_MCP_REPORT_TO = 'a@b.example, C@d.example;lista@e.example  a@b.example';
  assert.deepEqual(reportRecipients('me@orion.com'), ['a@b.example', 'c@d.example', 'lista@e.example'], 'vários endereços, sem repetir');
  for (const bad of ['Nome <a@b.example>', 'a@b.example, sem-arroba', 'a@b', Array.from({ length: 26 }, (_, i) => `u${i}@b.example`).join(',')]) {
    process.env.OUTLOOK_WEB_MCP_REPORT_TO = bad;
    assert.throws(() => reportRecipients('me@orion.com'), /nada foi enviado/);
  }
  // segundo servidor (relay do primeiro) com vários destinos fixados na configuração, como faz rotina.ps1 -Para
  const c2 = new Client({ name: 't2', version: '1' });
  await c2.connect(new StdioClientTransport({ command: process.execPath, args: ['src/index.js'], env: { ...env, OUTLOOK_WEB_MCP_REPORT_TO: 'Gestao@Orion.example, lista@orion.example' }, stderr: 'pipe' }));
  const r2 = await c2.callTool({ name: 'outlook_send_to_me', arguments: { subject: 'Para a equipe', text: 'y', to: ['alheio@fora.example'] } });
  const multi = JSON.parse(r2.content[0].text);
  await c2.close();
  assert.deepEqual([multi.sent, multi.to], [true, ['gestao@orion.example', 'lista@orion.example']]);
  const mm = drafts.get(sent.at(-1)).mime;
  assert.deepEqual(mm.to.map((x) => x.address).sort(), ['gestao@orion.example', 'lista@orion.example']);
  assert.ok(!mm.cc?.length && !mm.bcc?.length, 'vários destinos, todos em Para, nada a mais');
  delete process.env.OUTLOOK_WEB_MCP_REPORT_TO;
  console.log('resumo com PDF das conversas (montado pelo servidor, sem links) e destino fixo só pela configuração ✓');
}
await c.close(); ws.close(); console.log('TUDO OK'); process.exit(0);
