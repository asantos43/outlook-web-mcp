// PDF: sanitização, histórico citado, assunto normalizado e (se houver Edge/Chrome) geração real de e-mail e conversa.
import assert from 'node:assert/strict';
import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { sanitizeHtml, cutQuotedHtml, normSubject, messageSection, emlToPdf, threadToPdf, findBrowser } from '../src/pdf.js';

let n = 0;
const t = async (name, fn) => { await fn(); n++; console.log('ok', name); };

const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
const eml = ({ subject, date, mid, html, text, from = 'Ana <ana@x.com>', to = 'Bia <bia@y.com>' }) => Buffer.from([
  `From: ${from}`, `To: ${to}`, `Subject: ${subject}`, `Date: ${date}`, `Message-ID: <${mid}>`, 'MIME-Version: 1.0',
  'Content-Type: multipart/related; boundary="B"', '', '--B',
  html ? 'Content-Type: text/html; charset=utf-8' : 'Content-Type: text/plain; charset=utf-8', '', html || text, '--B',
  'Content-Type: image/png', 'Content-ID: <logo1>', 'Content-Disposition: inline; filename="logo.png"', 'Content-Transfer-Encoding: base64', '', PNG, '--B',
  'Content-Type: application/pdf', 'Content-Disposition: attachment; filename="fatura.pdf"', 'Content-Transfer-Encoding: base64', '', 'JVBERi0xLjQK', '--B--', '',
].join('\r\n'));

await t('normSubject tira RE/FW/ENC/RES repetidos', () => {
  assert.equal(normSubject('RE: ENC: Res: FW: Fatura novembro'), 'Fatura novembro');
  assert.equal(normSubject('[EXTERNAL] RE: x'), 'x');
});

await t('sanitizeHtml remove script/eventos/javascript:, bloqueia imagem remota e troca cid', () => {
  const s = sanitizeHtml('<html><head><style>p{color:red}</style></head><body><script>alert(1)</script><p onclick="x()">oi</p>'
    + '<a href="javascript:evil()">l</a><img src="https://track.example/p.gif"><img src="cid:logo1"><div style="background:url(https://t.example/b.png)"></div></body></html>',
  new Map([['logo1', 'data:image/png;base64,AAA']]));
  assert.ok(!/script|onclick|javascript:/i.test(s.html));
  assert.ok(s.html.includes('data:image/png;base64,AAA'));
  assert.ok(!s.html.includes('track.example') && !s.html.includes('t.example'));
  assert.equal(s.blocked, 2);
  assert.ok(s.styles.includes('color:red'));
});

await t('cutQuotedHtml corta no divRplyFwdMsg / gmail_quote', () => {
  assert.equal(cutQuotedHtml('<p>novo</p><div id="divRplyFwdMsg">De: x</div>').html, '<p>novo</p>');
  assert.equal(cutQuotedHtml('<p>a</p><div class="gmail_quote">On x wrote</div>').cut, true);
  assert.equal(cutQuotedHtml('<p>sem citação</p>').cut, false);
});

const m1 = eml({ subject: 'Fatura novembro', date: 'Mon, 02 Nov 2026 10:00:00 -0300', mid: 'a@x', html: '<p>Segue a fatura.</p><img src="cid:logo1"><img src="http://pixel.example/o.gif">' });
const m2 = eml({ subject: 'RE: Fatura novembro', date: 'Tue, 03 Nov 2026 09:00:00 -0300', mid: 'b@y', from: 'Bia <bia@y.com>', to: 'Ana <ana@x.com>',
  html: '<p>Recebido, obrigado.</p><div id="divRplyFwdMsg"><b>De:</b> Ana</div><p>Segue a fatura.</p>' });
const m3 = eml({ subject: 'RE: Fatura novembro', date: 'Wed, 04 Nov 2026 08:00:00 -0300', mid: 'c@x', text: 'Pago hoje.\r\n\r\nEm 03/11/2026, Bia escreveu:\r\n> Recebido' });

await t('messageSection: cabeçalho, anexos (sem a imagem embutida), bloqueio e histórico', async () => {
  const s = await messageSection(m2, { stripQuoted: true });
  assert.equal(s.meta.historico_removido, true);
  assert.ok(!s.html.includes('divRplyFwdMsg'));
  assert.deepEqual(s.meta.anexos.map((a) => a.nome), ['fatura.pdf']);
  const s1 = await messageSection(m1);
  assert.equal(s1.meta.imagens_remotas_bloqueadas, 1);
  assert.ok(s1.html.includes('data:image/png;base64'));
  const s3 = await messageSection(m3, { stripQuoted: true });
  assert.ok(s3.html.includes('Pago hoje') && !s3.html.includes('Recebido'));
  const semCitacao = await messageSection(eml({ subject: 'Oi', date: 'Wed, 04 Nov 2026 09:00:00 -0300', mid: 'd@x', text: 'Sem historico.\r\n\r\n' }), { stripQuoted: true });
  assert.ok(!semCitacao.meta.historico_removido && !semCitacao.html.includes('citado removido'), 'aviso de corte sem ter cortado');
});

let browser = null;
try { browser = findBrowser(); } catch { /* sem navegador: pula a geração */ }
if (browser) {
  const dir = mkdtempSync(join(tmpdir(), 'owmcp-pdftest-'));
  try {
    await t('emlToPdf gera PDF de verdade', async () => {
      const r = await emlToPdf(m1, { output: join(dir, 'um.pdf') });
      assert.ok(readFileSync(r.pdf).subarray(0, 5).toString() === '%PDF-');
      assert.equal(r.email.imagens_remotas_bloqueadas, 1);
    });
    await t('threadToPdf ordena, tira duplicado e gera PDF', async () => {
      const r = await threadToPdf([m3, m1, m2, m1], { output: join(dir, 'conv.pdf') });
      assert.equal(r.conversa.mensagens, 3);
      assert.equal(r.conversa.duplicadas_removidas, 1);
      assert.equal(r.conversa.assunto, 'Fatura novembro');
      assert.ok(readFileSync(r.pdf).subarray(0, 5).toString() === '%PDF-');
    });
  } finally { rmSync(dir, { recursive: true, force: true }); }
} else console.log('(sem Edge/Chrome: geração de PDF não testada)');

console.log(`pdf: ${n} grupos ok`);
