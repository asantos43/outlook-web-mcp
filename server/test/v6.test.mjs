// v0.6: risco (cabeçalhos, links, anexos), compactados (limites, zip-slip, senha, executáveis), OCR (simulado),
// Defender (simulado), scan_threats, arquivar e restaurar com bridge simulado. Nada aqui grava malware de verdade.
import { existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { execFileSync } from 'node:child_process';
import assert from 'node:assert/strict';

const home = mkdtempSync(join(tmpdir(), 'owm6-'));
process.env.OUTLOOK_WEB_MCP_HOME = home;
const risk = await import('../src/risk.js');
const { plan, listArchive, decodeZipName } = await import('../src/archive.js');
const { analyzeFile, summarize, readDoc } = await import('../src/docs.js');
const { analyzeMime, scanThreats, defenderScan } = await import('../src/scan.js');
const { archiveMail, restoreMail } = await import('../src/mailarchive.js');
const { undoAction } = await import('../src/ops.js');
let n = 0; const ok = (name) => { n++; console.log('ok', name); };

// ---------- nomes e conteúdo ----------
const codes = (l) => l.map((s) => s.code);
assert.ok(codes(risk.nameRisk('fatura.pdf.exe')).includes('double_ext'));
assert.ok(codes(risk.nameRisk('fatura.pdf.exe')).includes('exec'));
assert.ok(codes(risk.nameRisk('nota‮fdp.exe')).includes('rtlo'));
assert.ok(codes(risk.nameRisk('planilha.xlsm')).includes('macro_ext'));
assert.equal(risk.nameRisk('relatorio.pdf').length, 0);
assert.ok(codes(risk.contentRisk(Buffer.from('MZ\x90\x00abc', 'latin1'), 'boleto.pdf')).includes('pe_disguised'));
assert.ok(codes(risk.contentRisk(Buffer.from('%PDF-1.4 /OpenAction /JavaScript (app.alert)', 'latin1'), 'x.pdf')).includes('pdf_js'));
assert.ok(codes(risk.contentRisk(Buffer.from('<html><form><input type="password"></form></html>'), 'login.html')).includes('html_password'));
assert.equal(risk.contentRisk(Buffer.from('%PDF-1.4 texto normal'), 'ok.pdf').length, 0);
ok('nome e conteúdo de anexos');

// ---------- domínios ----------
assert.equal(risk.baseDomain('mail.orioncapital.com.br'), 'orioncapital.com.br');
assert.equal(risk.lookalike('orioncapitai.com.br', ['orioncapital.com.br']), 'orioncapital.com.br');
assert.equal(risk.lookalike('orion-capital.com.br', ['orioncapital.com.br']), 'orioncapital.com.br');
assert.equal(risk.lookalike('orioncapital.com.br.evil.io', ['orioncapital.com.br']), 'orioncapital.com.br');
assert.equal(risk.lookalike('google.com', ['orioncapital.com.br']), null);
assert.equal(risk.lookalike('orioncapital.com.br', ['orioncapital.com.br']), null);
ok('domínios parecidos');

// ---------- e-mails ----------
const eml = (headers, html) => Buffer.from([...headers, 'MIME-Version: 1.0', 'Content-Type: text/html; charset=utf-8', '', html].join('\r\n'));
const own = ['orioncapital.com.br'];
const phish = await analyzeMime(eml([
  'From: "Microsoft 365 suporte@orioncapital.com.br" <alerta@orioncapitai.com.br>',
  'Reply-To: recuperar@gmail.com',
  'Subject: Sua senha expira hoje',
  'Authentication-Results: spf=fail smtp.mailfrom=orioncapitai.com.br; dkim=none; dmarc=fail action=none header.from=orioncapitai.com.br; compauth=fail reason=000',
  'X-Forefront-Antispam-Report: CIP:1.2.3.4;CTRY:XX;SFV:SPM;SCL:6;CAT:PHSH;',
], '<p>Sua senha expira hoje. <a href="https://nam12.safelinks.protection.outlook.com/?url=http%3A%2F%2F185.10.10.10%2Flogin&data=x">https://login.microsoftonline.com</a></p>'), { ownDomains: own });
const pc = codes(phish.signals);
for (const c of ['ms_phish', 'dmarc_fail', 'spf_fail', 'lookalike', 'display_spoof', 'reply_to', 'mismatch', 'ip_link', 'text'])
  assert.ok(pc.includes(c), `faltou sinal ${c}: ${pc}`);
assert.equal(risk.scoreOf(phish.signals).level, 'alto');
const clean = await analyzeMime(eml([
  'From: Ana <ana@orioncapital.com.br>', 'Subject: reunião', 'Authentication-Results: spf=pass; dkim=pass; dmarc=pass action=none; compauth=pass',
  'X-Forefront-Antispam-Report: SFV:NSPM;SCL:1;CAT:NONE;',
], '<p>Amanhã 10h. <a href="https://orioncapital.com.br/agenda">orioncapital.com.br/agenda</a></p>'), { ownDomains: own });
assert.deepEqual(clean.signals, []);
const bec = await analyzeMime(eml(['From: Fornecedor <fin@fornecedor.com>', 'Subject: dados', 'Authentication-Results: spf=pass; dmarc=pass'],
  '<p>Informamos a alteração dos dados bancários: favor depositar na nova conta para pagamento.</p>'), { ownDomains: own });
assert.ok(bec.signals.some((s) => /bancári/.test(s.msg)));
ok('cabeçalhos, links e texto');

// ---------- compactados: limites ----------
assert.match(plan({ entries: [{ name: 'a.txt', size: 400 * 1048576 }], bytes: 5e6 }).refuse, /MB/);
assert.match(plan({ entries: [{ name: 'a.txt', size: 60 * 1048576 }], bytes: 100000 }).refuse, /zip bomb/);
assert.match(plan({ entries: Array.from({ length: 2500 }, (_, i) => ({ name: `f${i}`, size: 1 })), bytes: 1e5 }).refuse, /arquivos/);
const sk = plan({ entries: [{ name: '../fora.txt', size: 1 }, { name: 'x.js', size: 1 }, { name: 'ok.txt', size: 1 }], bytes: 100 }).skip;
assert.deepEqual(sk.map((s) => s.name), ['../fora.txt', 'x.js']);
ok('limites (zip bomb, tamanho, quantidade, zip-slip)');

// ---------- nomes de entradas zip ----------
{
  const { crc32 } = await import('node:zlib');
  const cp = Buffer.from([0x50, 0x6f, 0x73, 0x69, 0x87, 0xc6, 0x6f]);                 // "Posição" em CP850
  assert.equal(decodeZipName(cp), 'Posição');
  assert.equal(decodeZipName(Buffer.from('Relatório.pdf', 'utf8')), 'Relatório.pdf');   // UTF-8 sem o bit
  assert.equal(decodeZipName(Buffer.from('Notificação.pdf', 'utf8'), 0x800), 'Notificação.pdf');
  assert.equal(decodeZipName(Buffer.from('plain.txt')), 'plain.txt');
  if (crc32) {
    const uni = Buffer.from('Ação.txt', 'utf8'), raw = Buffer.from('A??o.txt');
    const x = Buffer.alloc(9 + uni.length); x.writeUInt16LE(0x7075, 0); x.writeUInt16LE(5 + uni.length, 2); x[4] = 1;
    x.writeUInt32LE(crc32(raw), 5); uni.copy(x, 9);
    assert.equal(decodeZipName(raw, 0, x), 'Ação.txt');
    x.writeUInt32LE(0, 5);                                                              // CRC não confere: ignora o 0x7075
    assert.equal(decodeZipName(raw, 0, x), 'A??o.txt');
  }
  ok('nomes zip: UTF-8, CP850, campo Unicode Path (0x7075)');
}

// ---------- compactados: zip real (Python ou PowerShell para criar) ----------
const work = join(home, 'downloads'); mkdirSync(work, { recursive: true });
const py = ['python', 'python3', 'py'].find((p) => { try { execFileSync(p, ['--version'], { stdio: 'ignore' }); return true; } catch { return false; } });
if (py) {
  const mk = (zip, files, enc = false) => execFileSync(py, ['-I', '-c', `
import zipfile, sys, json
files = json.loads(sys.argv[2])
with zipfile.ZipFile(sys.argv[1], 'w', zipfile.ZIP_DEFLATED) as z:
    for n, t in files.items(): z.writestr(n, t)
if sys.argv[3] == '1':
    b = bytearray(open(sys.argv[1], 'rb').read())
    i = 0
    while True:
        i = b.find(b'PK\\x01\\x02', i)
        if i < 0: break
        b[i + 8] |= 1; i += 4
    i = 0
    while True:
        i = b.find(b'PK\\x03\\x04', i)
        if i < 0: break
        b[i + 6] |= 1; i += 4
    open(sys.argv[1], 'wb').write(bytes(b))
`, zip, JSON.stringify(files), enc ? '1' : '0']);
  const z1 = join(work, 'anexos.zip');
  mk(z1, { 'docs/leia.txt': 'Proposta comercial\nValor R$ 10,00', '../fora.txt': 'escapou', 'setup.exe': 'MZfake', 'Nota.PDF.JS': 'alert(1)', 'interno.zip': '' });
  const m = await analyzeFile(z1);
  assert.equal(m.kind, 'archive');
  assert.ok(m.archive.members.some((x) => x.path === 'docs/leia.txt' && x.text_chars > 10), JSON.stringify(m.archive));
  assert.ok(!existsSync(join(home, 'fora.txt')) && !existsSync(join(work, 'fora.txt')), 'zip-slip escapou');
  const extracted = (d) => readdirSync(d, { recursive: true }).map(String);
  const dest = m.archive.members[0].file.replace(/[\\/]docs[\\/]leia\.txt$/, '');
  assert.ok(!extracted(dest).some((f) => /\.exe$|\.js$/i.test(f)), 'executável extraído');
  assert.equal(m.risk.level !== 'baixo', true);
  const s = summarize(m, { excerptChars: 100 });
  assert.ok(s.archive.members.length >= 1 && s.how_to_read_archive);
  const r = await readDoc({ path: z1, section: 'docs/leia.txt' });
  assert.match(r.text, /Proposta comercial/);
  ok('zip: extrai, ignora executáveis e zip-slip, lê por seção');

  const z2 = join(work, 'senha.zip');
  mk(z2, { 'fatura.pdf': '%PDF-1.4' }, true);
  const l2 = await listArchive(z2);
  assert.equal(l2.encrypted, true);
  const m2 = await analyzeFile(z2);
  assert.equal(m2.archive.encrypted, true);
  assert.ok(m2.risk.signals.some((x) => /senha/.test(x)));
  ok('zip com senha sinalizado, não extraído');

  // nome sem o bit UTF-8, gravado na página OEM (CP850) ("Posi\x87ao")
  const z3 = join(work, 'oem.zip');
  mk(z3, { 'Posi_ao De Teste.txt': 'Relatorio de passivo' });
  const b3 = readFileSync(z3);
  for (let i = 0; (i = b3.indexOf('Posi_ao', i, 'latin1')) >= 0; i++) b3[i + 4] = 0x87;
  writeFileSync(z3, b3);
  const l3 = await listArchive(z3);
  assert.deepEqual(l3.entries.map((e) => e.name), ['Posiçao De Teste.txt']);
  const m3 = await analyzeFile(z3);
  assert.ok(m3.archive.members.some((x) => x.path === 'Posiçao De Teste.txt' && x.text_chars > 5), JSON.stringify(m3.archive.members));
  ok('zip com nome em CP850 (sem bit UTF-8) lido certo');
} else console.log('(sem Python: testes de zip real pulados)');

// ---------- OCR simulado ----------
if (process.platform === 'win32') {
  const fakeOcr = join(home, 'fake-ocr.mjs');
  writeFileSync(fakeOcr, `const a = process.argv; const out = a[a.indexOf('-Out') + 1];
require('fs').writeFileSync(out, JSON.stringify({ lang: 'pt-BR', page_count: 1, pages: [{ n: 1, text: 'NOTA FISCAL DIGITALIZADA\\nValor total R$ 99,90', ms: 5 }] }));`.replace('require(\'fs\')', '(await import("node:fs"))'));
  process.env.OUTLOOK_WEB_MCP_OCR_CMD = JSON.stringify([process.execPath, fakeOcr]);
  // PDF mínimo sem texto (só uma página vazia)
  const pdf = join(work, 'scan.pdf');
  writeFileSync(pdf, '%PDF-1.4\n1 0 obj<</Type/Catalog/Pages 2 0 R>>endobj\n2 0 obj<</Type/Pages/Kids[3 0 R]/Count 1>>endobj\n3 0 obj<</Type/Page/Parent 2 0 R/MediaBox[0 0 200 200]>>endobj\ntrailer<</Root 1 0 R>>\n%%EOF\n');
  const m = await analyzeFile(pdf);
  if (m.error) console.log('(pdftotext indisponível: OCR de PDF pulado)', m.error.slice(0, 80));
  else {
    assert.equal(m.converter, 'pdftotext+ocr', JSON.stringify(m));
    assert.match(readFileSync(join(home, 'cache', m.sha256, 'doc.md'), 'utf8'), /NOTA FISCAL/);
    assert.ok(summarize(m).ocr);
    ok('PDF digitalizado → OCR');
  }
}

// ---------- Defender simulado ----------
const fakeMp = join(home, 'fake-mp.mjs');
writeFileSync(fakeMp, `const dir = process.argv[process.argv.indexOf('-File') + 1];
if (/limpo/.test(dir)) process.exit(0);
console.log('Scan starting...\\nScan finished.\\nScanning ' + dir + ' found 1 threats.\\n----- Threat information -----\\nThreat                  : Trojan:Win32/Teste\\nResources               : 1 total\\n    file                : ' + dir + '\\\\\\\\fatura.pdf.exe\\n');
process.exit(2);`);
process.env.OUTLOOK_WEB_MCP_MPCMDRUN = process.execPath;
process.env.OUTLOOK_WEB_MCP_MPCMDRUN_ARGS = JSON.stringify([fakeMp]);
const d1 = await defenderScan(join(home, 'q1'));
assert.equal(d1.infected, true); assert.equal(d1.threats[0].threat, 'Trojan:Win32/Teste'); assert.deepEqual(d1.threats[0].files, ['fatura.pdf.exe']);
assert.equal((await defenderScan(join(home, 'limpo'))).infected, false);
ok('Defender (saída simulada)');

// ---------- bridge simulado: caixa com 3 e-mails ----------
const { buildMime } = await import('../src/compose.js');
const box = new Map();   // id -> { folder, mime(Buffer), is_read, categories, subject, received, message_id }
const put = (id, o) => box.set(id, o);
put('m1', { folder: 'inbox', subject: 'Contrato antigo', received: '2024-03-10T12:00:00Z', message_id: '<m1@x>', is_read: true, categories: ['Jurídico'],
  mime: eml(['From: a@fornecedor.com', 'To: b@orioncapital.com.br', 'Subject: Contrato antigo', 'Message-ID: <m1@x>', 'Date: Sun, 10 Mar 2024 12:00:00 +0000'], '<p>texto 1</p>') });
put('m2', { folder: 'Inbox/Clientes', subject: 'Relatório', received: '2024-05-01T09:00:00Z', message_id: '<m2@x>', is_read: false, categories: [],
  mime: eml(['From: c@cliente.com', 'Subject: Relatório', 'Message-ID: <m2@x>', 'Date: Wed, 01 May 2024 09:00:00 +0000'], '<p>texto 2</p>') });
put('m3', { folder: 'inbox', subject: 'Sua senha expira', received: new Date().toISOString(), message_id: '<m3@x>', is_read: false, categories: [],
  mime: phishMime() });
function phishMime() { return eml(['From: "TI" <ti@orioncapitai.com.br>', 'Subject: Sua senha expira', 'Message-ID: <m3@x>',
  'Authentication-Results: spf=fail; dmarc=fail; compauth=fail', 'X-Forefront-Antispam-Report: SFV:SPM;SCL:5;CAT:PHSH;'],
  '<p>Sua senha expira hoje <a href="http://10.0.0.1/login">https://portal.office.com</a></p>'); }
let nextId = 100;
const calls = [];
const row = (id, x) => ({ id, folder: x.folder, received: x.received, from: 'x', subject: x.subject, is_read: x.is_read, categories: x.categories.length ? x.categories : undefined, message_id: x.message_id, has_attachments: false });
const inRange = (x, f) => (!f?.since || x.received >= new Date(f.since).toISOString()) && (!f?.until || x.received < new Date(new Date(f.until).getTime() + (/T/.test(f.until) ? 0 : 86400000)).toISOString());
const bridge = { async request(method, p) {
  calls.push(method);
  switch (method) {
    case 'status': return { account: 'eu@orioncapital.com.br' };
    case 'search': {
      const items = [...box].filter(([, x]) => !x.deleted && (p.folder === 'all' || x.folder === (p.folder || 'inbox')) && inRange(x, p) && (!p.subject || x.subject.includes(p.subject))).map(([id, x]) => row(id, x));
      return { items: items.slice(p.offset || 0, (p.offset || 0) + (p.limit || 50)), more: false };
    }
    case 'get_mime': return { b64: box.get(p.id).mime.toString('base64') };
    case 'soft_delete': return p.ids.map((id) => (box.delete(id) ? { id } : { id, error: 'não encontrado' }));
    case 'get_state': return p.ids.map((id) => { const x = box.get(id); if (!x) return { id, error: 'não encontrado' }; return { id, folder_id: `F:${x.folder}`, is_read: x.is_read, categories: x.categories, flag: { status: 'NotFlagged' }, importance: 'Normal', subject: x.subject }; });
    case 'list_folders': return { folders: ['inbox', 'Inbox/Clientes', 'deleteditems'].map((f) => ({ id: `F:${f}`, path: f, well_known: f === 'inbox' || f === 'deleteditems' ? f : undefined })) };
    case 'folder_id': case 'resolve_folders': {
      const f = p.folder; if (!['inbox', 'Inbox/Clientes', 'deleteditems'].includes(f)) { const e = new Error(`pasta não encontrada: "${f}"`); e.code = 'NOTFOUND'; throw e; }
      const ref = { __type: 'FolderId:#Exchange', Id: `F:${f}` };
      return method === 'folder_id' ? { ref } : [{ ref, label: f }];
    }
    case 'find_page': { const f = p.ref.Id.slice(2); return { items: [...box].filter(([, x]) => !x.deleted && x.folder === f && inRange(x, p.filters)).map(([id, x]) => row(id, x)), last: true }; }
    case 'move_items': {
      const to = p.to_ref ? p.to_ref.Id.slice(2) : p.to;
      return { results: p.ids.map((id) => { const x = box.get(id); box.delete(id); const nid = `n${nextId++}`; box.set(nid, { ...x, folder: to }); return { id, new_id: nid }; }) };
    }
    case 'update_items': return p.changes.map((c) => ({ id: c.id }));
    case 'import_mime': {
      const raw = Buffer.from(p.b64, 'base64').toString();
      const mid = /Message-ID: (\S+)/i.exec(raw)?.[1];
      const id = `r${nextId++}`;
      box.set(id, { folder: p.to_ref.Id.slice(2), subject: /Subject: (.*)/.exec(raw)?.[1], received: p.received, message_id: mid, is_read: p.is_read, categories: p.categories || [], mime: Buffer.from(raw) });
      return { id, to: p.to_ref.Id };
    }
    case 'create_folder': return { id: `F:${p.path}` };
    default: throw new Error(`método inesperado ${method}`);
  }
} };

// scan_threats
const sc = await scanThreats(bridge, { folder: 'inbox', since: '2020-01-01' });
assert.equal(sc.scanned, 2);
assert.equal(sc.results.length, 1); assert.equal(sc.results[0].id, 'm3'); assert.equal(sc.results[0].level, 'alto');
assert.ok(sc.own_domains.includes('orioncapital.com.br'));
assert.ok(!calls.includes('move_items') && !calls.includes('update_items'), 'scan alterou algo');
ok('scan_threats (só leitura, acha o phishing)');

// arquivar (só leitura) + remoção com token
const before = box.size;
const ar = await archiveMail(bridge, { folder: 'all', until: '2024-12-31', remove_after: true });
assert.equal(ar.archived, 2);
assert.equal(ar.zip.verified, 2, JSON.stringify(ar.zip));
assert.equal(box.size, before);
assert.ok([...box.values()].every((x) => x.folder !== 'deleteditems'), 'arquivar removeu sem confirmação');
const man = readFileSync(join(ar.folder, 'manifest.jsonl'), 'utf8').trim().split('\n').map((l) => JSON.parse(l));
assert.deepEqual(man.map((x) => x.folder).sort(), ['Inbox/Clientes', 'inbox']);
assert.ok(man.find((x) => x.folder === 'inbox').categories.includes('Jurídico'));
await assert.rejects(() => archiveMail(bridge, { confirm_token: 't_errado' }), /inválido/);
const rm = await archiveMail(bridge, { confirm_token: ar.remove.confirm_token });
assert.equal(rm.removed, 2);
assert.equal([...box.values()].filter((x) => x.folder === 'deleteditems').length, 2);
await assert.rejects(() => archiveMail(bridge, { confirm_token: ar.remove.confirm_token }), /inválido/);   // token de uso único
ok('arquivar: zip conferido, remoção só com token');

// restaurar do zip: prévia → execução → duplicados → desfazer
for (const [id, x] of box) if (x.folder === 'deleteditems') box.delete(id);   // "esvazia" a lixeira
const pv = await restoreMail(bridge, { source: ar.zip.path });
assert.equal(pv.dry_run, true); assert.equal(pv.to_restore, 2);
assert.ok(pv.folders.some((f) => f.folder === 'Inbox/Clientes'));
assert.ok(!calls.includes('import_mime'), 'prévia importou');
const ex = await restoreMail(bridge, { source: ar.zip.path, confirm_token: pv.confirm_token });
assert.equal(ex.restored, 2);
const restored = [...box.values()].filter((x) => x.message_id === '<m1@x>')[0];
assert.equal(restored.folder, 'inbox'); assert.deepEqual(restored.categories, ['Jurídico']); assert.equal(restored.received, '2024-03-10T12:00:00Z');
assert.equal([...box.values()].find((x) => x.message_id === '<m2@x>').is_read, false);
const pv2 = await restoreMail(bridge, { source: ar.zip.path });
assert.equal(pv2.to_restore, 0); assert.equal(pv2.folders.reduce((s, f) => s + (f.duplicates || 0), 0), 2);
const un = await undoAction(bridge, ex.action_id);
assert.equal(un.moved_to_deleted_items, 2);

// limpar caixa: medir → vários grupos num arquivo → exclusão definitiva só com token (e retomada pelo arquivo)
const { mailboxUsage, subjectPattern } = await import('../src/usage.js');
assert.equal(subjectPattern('RE: ENC: Boletim 12/03/2026'), 'Boletim #/#/#');
const mk = (id, subject, size) => box.set(id, { folder: 'inbox', subject, received: '2024-05-01T12:00:00Z', message_id: `<${id}@x>`, is_read: true,
  categories: [], size, mime: eml([`Subject: ${subject}`, `Message-ID: <${id}@x>`], `<p>${id}</p>`) });
box.clear();
mk('b1', 'Boletim 1', 10); mk('b2', 'Boletim 2', 10); mk('o1', 'Oferta A', 10); mk('c1', 'Confirmação 9', 10);
const usageBridge = { request: async (method, p) => {
  if (method === 'resolve_folders') return [{ ref: { Id: 'F:inbox' }, label: 'inbox' }];
  if (method === 'list_folders') return { folders: [{ path: 'Deleted Items', well_known: 'deleteditems', total: 3 }] };
  if (method === 'find_page') return { items: [...box].map(([id, x]) => ({ ...row(id, x), from: 'Boletins <news@fornecedor.example>', size: 1024 * 1024 })), last: true };
  throw new Error(`método inesperado ${method}`);
} };
const us = await mailboxUsage(usageBridge, { path: join(mkdtempSync(join(tmpdir(), 'owm-uso-')), 'i.jsonl') });
assert.equal(us.count, 4); assert.equal(us.mb, 4);
assert.equal(us.top_senders[0].sender, 'news@fornecedor.example');
assert.deepEqual([us.top_patterns[0].subject, us.top_patterns[0].count, us.top_patterns[0].mb], ['Boletim #', 2, 2]);
assert.deepEqual(us.not_measured, [{ folder: 'Deleted Items', count: 3 }]);
ok('mailbox_usage: totais por remetente e assunto (só lê)');

await assert.rejects(() => archiveMail(bridge, { groups: [{}] }), /caixa inteira/);
await assert.rejects(() => archiveMail(bridge, { subject: 'Boletim', permanent: true }), /remove_after/);
const lim = await archiveMail(bridge, { groups: [{ subject: 'Boletim' }, { subject: 'Oferta' }, { subject: 'Boletim 1' }], remove_after: true, permanent: true });
assert.equal(lim.archived, 3);
assert.deepEqual(lim.by_group.map((g) => g.count), [2, 1, 0]);
assert.equal(lim.remove.would_delete_permanently, 3);
assert.equal(box.size, 4, 'preparar apagou sem confirmação');
// token perdido (ex. /mcp reconectado): outro a partir do arquivo, sem baixar de novo
const mimes = calls.filter((m) => m === 'get_mime').length;
box.delete('o1');
const de = await archiveMail(bridge, { from_archive: lim.zip.path, permanent: true });
assert.equal(de.still_in_mailbox, 2); assert.equal(de.remove.would_delete_permanently, 2);
assert.equal(calls.filter((m) => m === 'get_mime').length, mimes, 'baixou de novo');
const gone = await archiveMail(bridge, { confirm_token: de.remove.confirm_token });
assert.equal(gone.deleted_permanently, 2); assert.equal(gone.errors, undefined);
assert.deepEqual([...box.keys()], ['c1'], 'só o que não foi escolhido fica');
await assert.rejects(() => archiveMail(bridge, { confirm_token: de.remove.confirm_token }), /inválido/);
ok('arquivar por grupos + exclusão definitiva só com token');

mk('b3', 'Boletim 3', 10);
await assert.rejects(() => archiveMail(bridge, { subject: 'Boletim', copy: false }), /remove_after/);
const baixados = calls.filter((m) => m === 'get_mime').length;
const sc2 = await archiveMail(bridge, { groups: [{ subject: 'Boletim' }], copy: false, remove_after: true, permanent: true });
assert.equal(sc2.copied, false); assert.equal(sc2.selected, 1); assert.equal(sc2.zip, undefined);
assert.match(sc2.remove.warning, /SEM CÓPIA/);
assert.ok(box.has('b3'), 'preparar apagou sem confirmação');
const gone2 = await archiveMail(bridge, { confirm_token: sc2.remove.confirm_token });
assert.equal(gone2.deleted_permanently, 1); assert.equal(gone2.archive, undefined);
assert.ok(!box.has('b3'));
assert.equal(calls.filter((m) => m === 'get_mime').length, baixados, 'baixou sem o usuário querer cópia');
mk('b4', 'Boletim 4', 10);
const sc3 = await archiveMail(bridge, { subject: 'Boletim', copy: false, remove_after: true });
assert.equal(sc3.remove.would_move_to_deleted_items, 1);
assert.equal((await archiveMail(bridge, { confirm_token: sc3.remove.confirm_token })).removed, 1);
ok('remover sem cópia: só com token, nada é baixado');
ok('restaurar: prévia, execução com pasta/lido/categorias/data originais, duplicados, desfazer');

// restaurar .eml solto num grupo → inbox; pasta inexistente sem create_folder é recusada
const loose = join(work, 'solto.eml'); writeFileSync(loose, eml(['From: z@z.com', 'Subject: solto', 'Message-ID: <solto@x>', 'Date: Mon, 01 Jan 2024 10:00:00 +0000'], '<p>oi</p>'));
const pg = await restoreMail(bridge, { source: loose, mailbox: 'grupo@orioncapital.com.br' });
assert.equal(pg.to_restore, 1); assert.equal(pg.folders[0].folder, 'inbox');
const pf = await restoreMail(bridge, { source: loose, folder: 'Restaurados/2024' });
assert.equal(pf.to_restore, 0); assert.match(pf.missing_folders, /não existem/);
const pf2 = await restoreMail(bridge, { source: loose, folder: 'Restaurados/2024', create_folder: true });
assert.equal(pf2.to_restore, 1);
ok('restaurar: .eml solto, grupo, pasta nova');

// ---------- zip com senha de remetente conhecido e autenticado ----------
{
  const { senderTrust, relaxEncryptedRisk, onlyEncryptedRisk, PRIOR_MIN } = risk;
  const enc = { score: 70, level: 'alto', signals: ['compactado com senha: o conteúdo não pode ser verificado (truque comum para driblar o antivírus)'] };
  const ok1 = senderTrust({ header: { dmarc: 'pass', scl: 1 }, headerSignals: [{ pts: 20, code: 'reply_to' }], prior: 40, from: 'noreply@banco.com.br' });
  assert.equal(ok1.trusted, true);
  const r1 = relaxEncryptedRisk(enc, ok1);
  assert.equal(r1.level, 'baixo'); assert.equal(r1.original.level, 'alto'); assert.match(r1.signals[0], /remetente conhecido/);
  // cada condição sozinha derruba a confiança
  assert.equal(senderTrust({ header: { dmarc: 'fail' }, prior: 40 }).trusted, false);
  assert.equal(senderTrust({ header: { dmarc: 'pass', scl: 5 }, prior: 40 }).trusted, false);
  assert.equal(senderTrust({ header: { dmarc: 'pass' }, headerSignals: [{ pts: 55, code: 'lookalike' }], prior: 40 }).trusted, false);
  assert.equal(senderTrust({ header: { dmarc: 'pass' }, prior: PRIOR_MIN - 1 }).trusted, false);
  assert.match(senderTrust({ header: { dmarc: 'pass' }, prior: 0 }).why.join(), /mínimo/);
  // outro sinal além da senha (executável dentro): não alivia
  const mixed = { ...enc, signals: [...enc.signals, 'setup.exe: executável/perigoso (.exe): não extraído'] };
  assert.equal(onlyEncryptedRisk(mixed), false);
  assert.equal(relaxEncryptedRisk(mixed, ok1), mixed);
  assert.equal(relaxEncryptedRisk(enc, { trusted: false }), enc);

  // scan_threats: mesmo zip com senha, remetente com e sem histórico
  const zipEnc = (() => {
    const name = Buffer.from('relatorio.pdf'), data = Buffer.from('%PDF-1.4 cifrado');
    const lh = Buffer.alloc(30); lh.writeUInt32LE(0x04034b50, 0); lh.writeUInt16LE(20, 4); lh.writeUInt16LE(1, 6);
    lh.writeUInt32LE(data.length, 18); lh.writeUInt32LE(data.length, 22); lh.writeUInt16LE(name.length, 26);
    const cd = Buffer.alloc(46); cd.writeUInt32LE(0x02014b50, 0); cd.writeUInt16LE(20, 4); cd.writeUInt16LE(20, 6); cd.writeUInt16LE(1, 8);
    cd.writeUInt32LE(data.length, 20); cd.writeUInt32LE(data.length, 24); cd.writeUInt16LE(name.length, 28);
    const local = Buffer.concat([lh, name, data]), central = Buffer.concat([cd, name]);
    const eo = Buffer.alloc(22); eo.writeUInt32LE(0x06054b50, 0); eo.writeUInt16LE(1, 8); eo.writeUInt16LE(1, 10);
    eo.writeUInt32LE(central.length, 12); eo.writeUInt32LE(local.length, 16);
    return Buffer.concat([local, central, eo]);
  })();
  const mimeZip = (from, dmarc) => Buffer.from([
    `Authentication-Results: spf=pass smtp.mailfrom=banco.com.br; dkim=pass header.d=banco.com.br; dmarc=${dmarc} action=none header.from=banco.com.br;compauth=pass reason=100`,
    'X-Forefront-Antispam-Report: CIP:1.2.3.4;SFV:NSPM;SCL:1;', `From: Banco <${from}>`, 'To: equipe@orioncapital.com.br',
    'Subject: Relatorios diarios', 'Date: Wed, 23 Sep 2026 05:12:17 -0300', 'MIME-Version: 1.0',
    'Content-Type: multipart/mixed; boundary="b1"', '', '--b1', 'Content-Type: text/plain; charset=utf-8', '', 'Segue arquivo.', '',
    '--b1', 'Content-Type: application/zip; name="Arquivos.zip"', 'Content-Disposition: attachment; filename="Arquivos.zip"',
    'Content-Transfer-Encoding: base64', '', zipEnc.toString('base64'), '--b1--', ''].join('\r\n'));
  const zbox = new Map([['z1', { from: 'noreply@banco.com.br', dmarc: 'pass', prior: 30 }], ['z2', { from: 'novo@banco.com.br', dmarc: 'pass', prior: 0 }],
    ['z3', { from: 'noreply@banco.com.br', dmarc: 'fail', prior: 30 }]]);
  const zbridge = { async request(method, p) {
    if (method === 'status') return { account: 'eu@orioncapital.com.br' };
    if (method === 'get_mime') { const x = zbox.get(p.id); return { b64: mimeZip(x.from, x.dmarc).toString('base64') }; }
    if (method === 'search' && p.sender) { assert.equal(p.folder, 'all'); assert.ok(p.until && p.has_attachments);
      return { items: [], total: [...zbox.values()].find((x) => x.from === p.sender)?.prior ?? 0, more: false }; }
    if (method === 'search') return { items: [...zbox].map(([id]) => ({ id, received: '2026-09-23T05:12:17-03:00' })), more: false };
    throw new Error(`método inesperado ${method}`);
  } };
  const zs = await scanThreats(zbridge, { folder: 'inbox', since: '2026-09-01', only_risky: false });
  const lv = Object.fromEntries(zs.results.map((r) => [r.id, r]));
  assert.equal(lv.z1.level, 'baixo', JSON.stringify(lv.z1)); assert.ok(lv.z1.reasons.some((x) => /conhecido e autenticado/.test(x)));
  assert.equal(lv.z2.level, 'médio', JSON.stringify(lv.z2));       // sem histórico: senha continua valendo 40
  assert.notEqual(lv.z3.level, 'baixo');                           // DMARC falhou
  ok('zip com senha: remetente conhecido e autenticado alivia o risco (save e scan)');
}

// falso "Registro BR" de conta invadida (autentica normalmente)
const fakeReg = await analyzeMime(eml(['From: Registro BR <almoxarifado@hospitalexemplo.com.br>', 'Reply-To: chavesexemplo@chavesexemplo.com.br',
  'Subject: Documentos do seu domínio', 'Authentication-Results: spf=pass; dkim=pass; dmarc=pass'],
  '<p>A fatura de renovação do domínio está VENCIDA e o serviço será desativado. URGENTE</p>'), { ownDomains: own });
assert.equal(risk.scoreOf(fakeReg.signals).level, 'alto');
assert.ok(fakeReg.signals.some((s) => s.code === 'brand_spoof'));
const realReg = await analyzeMime(eml(['From: Registro.br <nao-responda@registro.br>', 'Subject: Renovação', 'Authentication-Results: dmarc=pass'], '<p>Seu domínio foi renovado.</p>'), { ownDomains: own });
assert.equal(risk.scoreOf(realReg.signals).level, 'baixo');
ok('marca imitada por conta invadida (DMARC ok)');

// ---------- casos que já deram falso positivo, sem perder os golpes ----------
{
  const { analyzeMime } = await import('../src/scan.js');
  const lv = async (h, html) => { const r = await analyzeMime(eml(h, html)); return { codes: r.signals.map((s) => s.code), sc: (await import('../src/risk.js')).scoreOf(r.signals) }; };
  // NetSuite enviando NFS-e em nome do fornecedor, respostas para o fornecedor: baixo
  const ns = await lv(['From: "JOAO (joaoteste@nimbus.com.br)" <system@sent-via.netsuite.com>', 'Reply-To: joaoteste@nimbus.com.br',
    'Subject: Emissão NFS-e', 'Authentication-Results: spf=pass; dkim=pass; dmarc=pass'], '<p>Segue a nota fiscal e o boleto.</p>');
  assert.equal(ns.sc.level, 'baixo', JSON.stringify(ns)); assert.ok(!ns.codes.includes('display_spoof'));
  // mesmo truque de domínio qualquer: continua suspeito
  const fake = await lv(['From: "joaoteste@nimbus.com.br" <cobranca@boletos-online.top>', 'Reply-To: joaoteste@nimbus.com.br',
    'Subject: Emissão NFS-e', 'Authentication-Results: spf=pass; dkim=pass; dmarc=pass'], '<p>Segue o boleto.</p>');
  assert.ok(fake.codes.includes('display_spoof'), JSON.stringify(fake));
  // NetSuite sem autenticação: continua suspeito
  const nsFail = await lv(['From: "x (joaoteste@nimbus.com.br)" <system@sent-via.netsuite.com>', 'Reply-To: joaoteste@nimbus.com.br',
    'Subject: NFS-e', 'Authentication-Results: spf=fail; dkim=none; dmarc=fail'], '<p>boleto</p>');
  assert.ok(nsFail.codes.includes('display_spoof'), JSON.stringify(nsFail));
  // operadora cita Itaú (débito automático) e o link vai para zetatelecom: não é brand_login
  const zeta = await lv(['From: conta@zeta.com.br', 'Subject: Conta eletrônica', 'Authentication-Results: dmarc=pass'],
    '<p>Débito automático Itaú.</p><a href="https://www.zetatelecom.com.br/minha-conta/login">Acesse sua conta</a>');
  assert.ok(!zeta.codes.includes('brand_login'), JSON.stringify(zeta));
  // domínio com "conta" no nome (luzcontabil) e caminho sem palavra de login: não é brand_login
  const ign = await lv(['From: cobranca@nimbus.com.br', 'Subject: RES: contrato', 'Authentication-Results: dmarc=pass'],
    '<p>Pagamento no Itaú.</p><a href="https://www.luzcontabil.com.br/">luzcontabil</a>');
  assert.ok(!ign.codes.includes('brand_login'), JSON.stringify(ign));
  // rastreador de cliques do Amazon SES: não é link enganoso
  const ses = await lv(['From: naoresponda@sisgf.com.br', 'Subject: Videoconferência', 'Authentication-Results: dmarc=pass'],
    '<a href="https://abc123xy.r.us-east-1.awstrack.me/L0/https:%2F%2Fcertx.com/1/abc">https://certx.com/video</a>');
  assert.ok(!ses.codes.includes('mismatch'), JSON.stringify(ses));
  // link do Google Maps com "contabil" no caminho: não é login
  const maps = await lv(['From: cobranca@nimbus.com.br', 'Subject: RES: contrato'],
    '<p>Pagamento no Itaú.</p><a href="https://www.google.com/maps/dir/luz+contabil/@-23.0,-46.0,7z">mapa</a>');
  assert.ok(!maps.codes.includes('brand_login'), JSON.stringify(maps));
  // "ATENDIMENTO CAIXA:" de domínio qualquer: marca imitada (alto com o resto); "Caixa de entrada" no nome não
  const cx = await lv(['From: "ATENDIMENTO CAIXA:" <contato@invadido.com.br>', 'Reply-To: x@mailbox.org', 'Subject: validade do seu dispositivo'], '<p>Gerenciador Caixa</p>');
  assert.ok(cx.codes.includes('brand_spoof') && cx.sc.level === 'alto', JSON.stringify(cx));
  const cx2 = await lv(['From: "Caixa de entrada compartilhada" <a@empresa.com.br>', 'Subject: oi'], '<p>oi</p>');
  assert.ok(!cx2.codes.includes('brand_spoof'));
  // golpes que precisam continuar sendo pegos
  const ph = await lv(['From: "Itaú" <aviso@seguranca-cliente.top>', 'Subject: Sua conta será bloqueada'],
    '<p>Itaú: atualize seus dados.</p><a href="https://itau-atualiza.top/login">Acessar</a> <a href="https://evil.top/x">https://www.itau.com.br</a>');
  assert.ok(ph.codes.includes('brand_login') && ph.codes.includes('mismatch'), JSON.stringify(ph));
  ok('falsos positivos de cobrança (plataforma de envio, operadora, rastreador SES) sem perder golpes');
}

// ---------- find_bills com segurança: phishing com boleto marcado + Defender (simulado) acusando um anexo ----------
{
  const { findBills } = await import('../src/bills.js');
  const mod10 = (s) => { let sum = 0, w = 2; for (let i = s.length - 1; i >= 0; i--) { const p = +s[i] * w; sum += p > 9 ? Math.floor(p / 10) + (p % 10) : p; w = w === 2 ? 1 : 2; } return (10 - (sum % 10)) % 10; };
  const mod11 = (s) => { let sum = 0, w = 2; for (let i = s.length - 1; i >= 0; i--) { sum += +s[i] * w; w = w === 9 ? 2 : w + 1; } const d = 11 - (sum % 11); return d === 0 || d === 10 || d === 11 ? 1 : d; };
  const linha = (free, valor) => {
    const fator = '1500', k = mod11('2379' + fator + valor + free);
    const f1 = '2379' + free.slice(0, 5), f2 = free.slice(5, 15), f3 = free.slice(15, 25);
    return `${f1}${mod10(f1)}${f2}${mod10(f2)}${f3}${mod10(f3)}${k}${fator}${valor}`;
  };
  const L1 = linha('1234567890123456789012345', '0000012345'), L2 = linha('9876543210987654321098765', '0000125825');
  const mails = {
    ok1: { from: 'Kappa <cobranca@kappa.com.br>', subject: 'Kappa | Fatura', att: false,
      mime: eml(['From: Kappa <cobranca@kappa.com.br>', 'Subject: Kappa | Fatura', 'Authentication-Results: spf=pass; dkim=pass; dmarc=pass'], `<p>Boleto ${L1}</p>`) },
    bad: { from: 'Registro BR <almoxarifado@hospital.com.br>', subject: 'Fatura do seu domínio', att: false,
      mime: eml(['From: Registro BR <almoxarifado@hospital.com.br>', 'Reply-To: x@chaves.com.br', 'Subject: Fatura do seu domínio', 'Authentication-Results: spf=pass; dkim=pass; dmarc=pass'],
        `<p>A renovação do seu domínio está vencida e será desativado. Pague: ${L2}</p>`) },
    vir: { from: 'Fornecedor <nf@fornecedor.com.br>', subject: 'Nota fiscal e boleto', att: true,
      mime: Buffer.from(['From: Fornecedor <nf@fornecedor.com.br>', 'Subject: Nota fiscal e boleto', 'Authentication-Results: dmarc=pass', 'MIME-Version: 1.0',
        'Content-Type: multipart/mixed; boundary="b"', '', '--b', 'Content-Type: text/plain', '', 'Segue nota fiscal.', '--b',
        'Content-Type: text/plain; name="virus-nota.txt"', 'Content-Disposition: attachment; filename="virus-nota.txt"', '', 'conteudo', '--b--', ''].join('\r\n')) },
  };
  const b2 = { async request(method, p) {
    if (method === 'status') return { account: 'eu@orioncapital.com.br' };
    if (method === 'resolve_folders') return [{ ref: { Id: 'inbox' }, label: 'inbox' }];
    if (method === 'find_page') return { items: Object.entries(mails).map(([id, x]) => ({ id, from: x.from, subject: x.subject, preview: '', received: new Date().toISOString(), has_attachments: x.att })), last: true };
    if (method === 'get_bodies') { const x = mails[p.ids[0]]; return [{ id: p.ids[0], body: x.mime.toString().split('\r\n\r\n').slice(1).join('\n') }]; }
    if (method === 'get_mime') return { b64: mails[p.id].mime.toString('base64') };
    if (method === 'search') return { items: [], total: 0 };
    throw new Error(`inesperado ${method}`);
  } };
  // Defender simulado: acusa qualquer arquivo cujo nome tenha "virus", com o caminho completo (como o MpCmdRun real)
  const fakeMp2 = join(home, 'fake-mp2.mjs');
  writeFileSync(fakeMp2, `import { readdirSync, statSync } from 'node:fs'; import { join } from 'node:path';
const dir = process.argv[process.argv.indexOf('-File') + 1]; const hits = [];
const walk = (d) => { for (const n of readdirSync(d)) { const p = join(d, n); if (statSync(p).isDirectory()) walk(p); else if (/virus/.test(n)) hits.push(p); } }; walk(dir);
if (!hits.length) process.exit(0);
for (const h of hits) console.log('Threat                  : Trojan:Win32/Teste\\n    file                : ' + h);
process.exit(2);`);
  process.env.OUTLOOK_WEB_MCP_MPCMDRUN_ARGS = JSON.stringify([fakeMp2]);
  const r = await findBills(b2, { since: '2020-01-01', dir: join(home, 'contas') });
  const bad = r.boletos.find((b) => b.valor === 1258.25), good = r.boletos.find((b) => b.valor === 123.45);
  assert.ok(bad?.risco && bad.risco.nivel === 'alto' && bad.alerta, JSON.stringify(bad));
  assert.ok(good && !good.risco, JSON.stringify(good));
  assert.equal(r.resumo.suspeitos.n, 1);
  assert.equal(r.seguranca.defender.ameacas, 1, JSON.stringify(r.seguranca));
  const vir = r.seguranca.suspeitos.find((m) => m.id === 'vir');
  assert.ok(vir && vir.nivel === 'alto' && /Defender/.test(vir.motivos[0]), JSON.stringify(r.seguranca.suspeitos));
  assert.ok(!r.seguranca.suspeitos.some((m) => m.id === 'ok1'));
  const off = await findBills(b2, { since: '2020-01-01', dir: join(home, 'contas'), security: false });
  assert.equal(off.seguranca, undefined); assert.equal(off.boletos.length, 2);
  ok('find_bills: phishing com boleto marcado, Defender por e-mail, segurança desligável');
}

console.log(`\nTUDO OK (${n} grupos)`);
