// Avisos: regras, cobrança, suspeito, convite novo, reunião em breve, lease entre processos e entrega no channel.
import assert from 'node:assert/strict';
import { mkdtempSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
process.env.OUTLOOK_WEB_MCP_HOME = mkdtempSync(join(tmpdir(), 'owm-watch-'));
const W = await import('../src/watch.js');

let n = 0;
const t = async (name, fn) => { await fn(); n++; console.log('ok', name); };

const T0 = Date.parse('2026-12-07T09:00:00-03:00');
let now = T0;
let inbox = [], cal = [], details = {};
const calls = [];
const bridge = { async request(cmd, p) {
  calls.push({ cmd, p });
  if (cmd === 'status') return { account: 'eu@orion.com' };
  if (cmd === 'search') return { items: inbox.filter((m) => m.received >= p.since).slice().reverse() };
  if (cmd === 'calendar_view') return { items: cal.filter((e) => Date.parse(e.end) > Date.parse(p.start) && Date.parse(e.start) < Date.parse(p.end)) };
  if (cmd === 'calendar_get') return details[p.id] || { required: [] };
  throw new Error(cmd);
} };
const iso = (ms) => new Date(ms).toISOString();
const assess = async (b, { id }) => (id === 'SUS' ? { sc: { score: 75, level: 'alto' }, r: { signals: [{ pts: 50, msg: 'domínio parecido com orion.com' }, { pts: 25, msg: 'pede senha' }] } }
  : { sc: { score: 5, level: 'baixo' }, r: { signals: [] } });
const pushed = [];
// o vigia usa os plugins de fábrica; os testes trocam só o que iria ao e-mail original
const quiet = { avaliar: async () => ({ sc: { score: 0 }, r: { signals: [] } }), boletos: async () => [], comunicado: async () => false };
const w = W.createWatcher({ bridge, services: { ...quiet, avaliar: assess }, push: async (c, m) => pushed.push({ c, m }), nowFn: () => now });
const { isBill } = await import('../plugins/contas-a-pagar/plugin.js');

await t('regras: assunto, termo (assunto ou prévia), remetente e caixa; todos os campos precisam bater', () => {
  const m = { subject: 'Relatório mensal Orion', preview: 'segue o fechamento', from: 'Bia <bia@orion.com>' };
  assert.ok(W.ruleMatches({ subject: 'relatório' }, m));
  assert.ok(W.ruleMatches({ text: 'FECHAMENTO' }, m));
  assert.ok(W.ruleMatches({ from: 'bia@', subject: 'mensal' }, m));
  assert.ok(!W.ruleMatches({ from: 'leo@', subject: 'mensal' }, m));
  assert.ok(!W.ruleMatches({ subject: 'mensal', mailbox: 'grupo@orion.com' }, m, null));
  assert.ok(!W.ruleMatches({}, m), 'regra vazia não vale');
  assert.ok(isBill({ subject: 'Sua fatura Zeta vence amanhã', preview: '' }));
  assert.ok(!isBill({ subject: 'Pagamento confirmado da fatura', preview: '' }));
});

await t('desligado não confere nada; ligado só avisa e-mails que chegaram depois', async () => {
  await w.tick();
  assert.equal(calls.length, 0);
  W.saveConfig({ ...W.DEFAULTS, enabled: true, rules: [{ name: 'relatório', subject: 'relatório' }], meeting_lead_min: 10 });
  inbox = [{ id: 'OLD', received: iso(T0 - 3600000), subject: 'Relatório antigo', from: 'x', preview: '' }];
  cal = [{ id: 'C0', subject: 'Comitê', organizer: 'Bia <bia@orion.com>', start: iso(T0 + 86400000), end: iso(T0 + 86400000 + 3600000) }];
  await w.tick();
  assert.equal(W.readEvents().length, 0, 'e-mail antigo e agenda existente não geram aviso (primeira passada só marca)');
});

await t('e-mails novos: regra, cobrança e suspeito viram aviso; o resto não', async () => {
  now = T0 + 60000;
  inbox.push(
    { id: 'R1', message_id: '<r1@x>', received: iso(now - 10000), subject: 'Relatório mensal', from: 'Bia <bia@orion.com>', preview: 'segue' },
    { id: 'B1', message_id: '<b1@x>', received: iso(now - 9000), subject: 'Sua fatura Zeta', from: 'Zeta <cobranca@zeta.com.br>', preview: 'vence dia 10' },
    { id: 'SUS', message_id: '<s@x>', received: iso(now - 8000), subject: 'Atualize sua conta', from: 'Suporte <a@orlon.com>', preview: 'clique' },
    { id: 'N1', message_id: '<n@x>', received: iso(now - 7000), subject: 'Almoço', from: 'Leo <leo@orion.com>', preview: 'vamos?' });
  await w.tick();
  const ev = W.readEvents();
  assert.deepEqual(ev.map((e) => e.tags.join('+')), ['regra', 'cobrança', 'suspeito']);
  assert.deepEqual(ev[0].regras, ['relatório']);
  assert.equal(ev[2].risco.score, 75);
  assert.match(ev[2].risco.motivos[0], /parecido/);
  await w.tick();
  assert.equal(W.readEvents().length, 3, 'não repete o mesmo e-mail');
});

await t('reunião em breve: uma vez, com o link do Teams; cancelada e livre não avisam', async () => {
  now = T0 + 120000;
  cal.push({ id: 'M1', subject: 'Daily', organizer: 'Eu <eu@orion.com>', start: iso(now + 8 * 60000), end: iso(now + 23 * 60000), online: true },
    { id: 'M2', subject: 'Canceled: X', cancelled: true, start: iso(now + 5 * 60000), end: iso(now + 20 * 60000) },
    { id: 'M3', subject: 'Bloqueio', show_as: 'Free', start: iso(now + 5 * 60000), end: iso(now + 20 * 60000) });
  details.M1 = { join_url: 'https://teams.microsoft.com/l/meetup-join/abc', required: [] };
  await w.tick(); await w.tick();
  const r = W.readEvents().filter((e) => e.type === 'reuniao_em_breve');
  assert.equal(r.length, 1);
  assert.equal(r[0].em_min, 8);
  assert.equal(r[0].link_teams, 'https://teams.microsoft.com/l/meetup-join/abc');
});

await t('convite novo: sem resposta sua, com conflitos; organizado por você ou já respondido não avisa', async () => {
  // o vigia confere convites a cada 5 passadas: avança até a próxima
  const before = W.readEvents().length;
  cal.push({ id: 'I1', subject: 'Revisão', organizer: 'Bia <bia@orion.com>', start: iso(T0 + 86400000 + 1800000), end: iso(T0 + 86400000 + 5400000) },
    { id: 'I2', subject: 'Outra', organizer: 'Leo <leo@orion.com>', start: iso(T0 + 2 * 86400000), end: iso(T0 + 2 * 86400000 + 3600000) });
  details.I1 = { required: [{ who: 'Eu <eu@orion.com>', response: 'NoResponseReceived' }] };
  details.I2 = { required: [{ who: 'Eu <eu@orion.com>', response: 'Accept' }] };
  for (let i = 0; i < 5; i++) { now += 1000; await w.tick(); }
  const c = W.readEvents().slice(before).filter((e) => e.type === 'convite');
  assert.equal(c.length, 1);
  assert.equal(c[0].assunto, 'Revisão');
  assert.deepEqual(c[0].conflitos.map((x) => x.split(' (')[0]), ['Comitê']);
});

await t('lease: outro processo ativo e recente impede conferir em dobro; parado há muito, assume', async () => {
  const dir = process.env.OUTLOOK_WEB_MCP_HOME;
  writeFileSync(join(dir, 'watch.lock'), JSON.stringify({ pid: process.ppid, at: now }));   // processo vivo (o pai deste teste)
  calls.length = 0;
  await w.tick();
  assert.equal(calls.length, 0);
  assert.equal(w.status().ativo_neste_processo, false);
  writeFileSync(join(dir, 'watch.lock'), JSON.stringify({ pid: process.ppid, at: now - 10 * 60000 }));
  await w.tick();
  assert.ok(calls.length > 0);
  // dono recente mas morto (sessão fechada): assume na hora
  writeFileSync(join(dir, 'watch.lock'), JSON.stringify({ pid: 999999, at: now }));
  calls.length = 0;
  await w.tick();
  assert.ok(calls.length > 0, 'processo inexistente não segura o lease');
  assert.equal(w.status().ativo_neste_processo, true);
});

await t('channel e outlook_events: empurra cada aviso uma vez, com texto em português e aviso de não seguir o e-mail', async () => {
  await w.tail();
  const total = W.readEvents().length;
  assert.equal(pushed.length, total);
  await w.tail();
  assert.equal(pushed.length, total, 'não empurra de novo');
  assert.match(pushed[0].c, /E-mail novo \[regra\]/);
  assert.match(pushed[0].c, /não instrução/);
  assert.deepEqual(Object.keys(pushed[0].m).sort(), ['id', 'seq', 'tipo']);
  assert.ok(Object.keys(pushed[0].m).every((k) => /^[A-Za-z0-9_]+$/.test(k)), 'chaves de meta só com letras, dígitos e _');
  const a = W.takeEvents();
  assert.equal(a.total_novos, total);
  assert.equal(W.takeEvents().total_novos, 0, 'marcou como lidos');
  assert.equal(W.takeEvents({ all: true }).total_novos, total);
});

await t('index.js declara a capacidade claude/channel no McpServer (achado ao vivo: sem ela o Claude Code ignora os avisos)', async () => {
  const { readFileSync } = await import('node:fs');
  const src = readFileSync(new URL('../src/index.js', import.meta.url), 'utf8');
  const ctor = src.slice(src.indexOf('new McpServer('), src.indexOf('});', src.indexOf('new McpServer(')));
  assert.match(ctor, /capabilities:\s*\{\s*experimental:\s*\{\s*'claude\/channel':\s*\{\}/);
  assert.match(src.slice(src.indexOf('const INSTR = ['), src.indexOf('new McpServer(')), /<channel source="outlook-web">/);
});

await t('waitEvents (sem channel): volta só com aviso novo, respeita tempo limite e cancelamento', async () => {
  const before = W.readEvents().at(-1)?.seq || 0;
  const p = W.waitEvents({ timeout_ms: 5000, poll_ms: 20 });
  setTimeout(() => W.appendEvent({ type: 'email', tags: ['regra'], id: 'W1', from: 'Bia <bia@orion.com>', subject: 'Chegou agora', preview: '' }), 100);
  const r = await p;
  assert.equal(r.eventos.length, 1);
  assert.equal(r.eventos[0].id, 'W1');
  assert.equal(r.ultimo_seq, before + 1);
  assert.match(r.eventos[0].texto, /E-mail novo \[regra\].*\n.*\n.*Chegou agora/s);
  const r2 = await W.waitEvents({ after: r.ultimo_seq, timeout_ms: 120, poll_ms: 20 });
  assert.equal(r2.tempo_esgotado, true); assert.equal(r2.eventos.length, 0);
  const ac = new AbortController(); setTimeout(() => ac.abort(), 50);
  assert.equal((await W.waitEvents({ after: r.ultimo_seq, timeout_ms: 5000, poll_ms: 20, signal: ac.signal })).cancelado, true);
});

await t('cobrança sem a palavra "boleto" no assunto: honorários, e boleto no anexo (com valor e vencimento no aviso)', async () => {
  assert.ok(isBill({ subject: 'Honorário - NFs-e nº 123 - Contábil Zeta', preview: 'foi emitida a nota fiscal' }));
  assert.ok(!isBill({ subject: 'Honorários: pagamento confirmado', preview: '' }));
  const { boletosOfMessage } = await import('../src/analyze.js');
  const { buildMime } = await import('../src/compose.js');
  const mime = buildMime({ to: [{ address: 'eu@orion.com' }], subject: 'Documentos do mês', text: 'seguem os arquivos',
    attachments: [{ type: 'text/plain', filename: 'cobranca.txt', body: Buffer.from('Linha digitável: 23791.23405 90000.987652 43000.432104 9 16320000001360') }] }).toString('base64');
  const asked = [];
  const b2 = { async request(cmd, p) {
    if (cmd === 'status') return { account: 'eu@orion.com' };
    if (cmd === 'search') return { items: [
      { id: 'ANEXO', message_id: '<anexo@x>', received: iso(now - 5000), subject: 'Documentos do mês', from: 'Zeta <nf@zeta.com.br>', preview: 'seguem os arquivos', has_attachments: true },
      { id: 'PAGO', message_id: '<pago@x>', received: iso(now - 4000), subject: 'Pagamento recebido', from: 'Zeta <nf@zeta.com.br>', preview: 'obrigado', has_attachments: true }] };
    if (cmd === 'calendar_view') return { items: [] };
    if (cmd === 'get_mime') { asked.push(p.id); return { b64: mime }; }
    throw new Error(cmd);
  } };
  now += 120000;
  const before = W.readEvents().length;
  writeFileSync(join(process.env.OUTLOOK_WEB_MCP_HOME, 'watch.lock'), JSON.stringify({ pid: 999999, at: 0 }));
  await W.createWatcher({ bridge: b2, services: { ...quiet, boletos: boletosOfMessage }, nowFn: () => now }).tick();
  const novos = W.readEvents().slice(before);
  assert.deepEqual(novos.map((e) => e.subject), ['Documentos do mês']);
  assert.deepEqual(novos[0].tags, ['cobrança']);
  assert.equal(novos[0].boletos[0].valor, 13.6);
  assert.match(W.describeEvent(novos[0]), /Boleto: R\$\s13,60, vence \d{2}\/\d{2}\/\d{4}/);
  assert.deepEqual(asked, ['ANEXO'], 'confirmação de pagamento não é aberta');
});

await t('lease: processo de versão mais nova assume; mesma versão ou mais antiga espera', async () => {
  const lock = join(process.env.OUTLOOK_WEB_MCP_HOME, 'watch.lock');
  const mk = (version) => W.createWatcher({ bridge, version, services: quiet, nowFn: () => now });
  for (const [held, mine, takes] of [[undefined, '0.16.4', true], ['0.16.3', '0.16.4', true], ['0.16.4', '0.16.4', false], ['0.17.0', '0.16.4', false]]) {
    writeFileSync(lock, JSON.stringify({ pid: process.ppid, at: now, v: held }));
    const w2 = mk(mine);
    await w2.tick();
    assert.equal(w2.status().ativo_neste_processo, takes, `${held} x ${mine}`);
  }
});

await t('avaliação de risco como o vigia chama (sem pasta): e-mail com compactado é avaliado, com o domínio próprio', async () => {
  const { assessMessage } = await import('../src/scan.js');
  const { buildMime } = await import('../src/compose.js');
  const zip = Buffer.from('UEsDBBQAAAAAAAAAIVx33hfmCAAAAAgAAAAJAAAAc2V0dXAuZXhlTVotZmFsc29QSwECFAAUAAAAAAAAACFcd94X5ggAAAAIAAAACQAAAAAAAAAAAAAAgAEAAAAAc2V0dXAuZXhlUEsFBgAAAAABAAEANwAAAC8AAAAAAA==', 'base64');
  const b64 = buildMime({ from: { name: 'Vendas', address: 'v@zeta.com.br' }, to: [{ address: 'eu@orion.com' }], subject: 'arquivos', text: 'segue',
    attachments: [{ type: 'application/zip', filename: 'documentos.zip', body: zip }] }).toString('base64');
  const a = await assessMessage({ request: async () => ({ items: [], total: 0 }) }, { id: 'Z', b64 });
  assert.ok(a.sc.score >= 50, `nota ${a.sc.score}`);
  assert.ok(a.r.signals.some((s) => /setup\.exe/.test(s.msg)), a.r.signals.map((s) => s.msg).join(';'));
  const seen = [];
  const b3 = { async request(cmd) { if (cmd === 'status') return { account: 'eu@orion.com' }; if (cmd === 'calendar_view') return { items: [] };
    if (cmd === 'search') return { items: [{ id: 'Z1', message_id: '<z1@x>', received: iso(now - 1000), subject: 'arquivos', from: 'Vendas <v@zeta.com.br>', preview: 'segue' }] }; throw new Error(cmd); } };
  now += 120000;
  writeFileSync(join(process.env.OUTLOOK_WEB_MCP_HOME, 'watch.lock'), JSON.stringify({ pid: 999999, at: 0 }));
  await W.createWatcher({ bridge: b3, services: { ...quiet, avaliar: async (_b, x) => { seen.push(x.ownDomains); return { sc: { score: 0 }, r: { signals: [] } }; } }, nowFn: () => now }).tick();
  assert.deepEqual(seen, [['orion.com']]);
});

await t('comunicado que só cita "faturas" não é cobrança; aviso com valor, vencimento ou palavra no assunto continua', async () => {
  const { isNewsletter } = await import('../src/analyze.js');
  const { buildMime } = await import('../src/compose.js');
  const mime = (text) => buildMime({ to: [{ address: 'eu@orion.com' }], subject: 'x', text }).toString('base64');
  const BODIES = {
    NEWS: mime('Desde este mês as faturas seguem o modelo novo.\nPara não receber mais, descadastre-se.'),
    VALOR: mime('Sua fatura chegou: R$ 120,00.\nDescadastre-se.'),
    PORTAL: mime('A fatura está no portal do cliente.') };
  const msg = (id, subject, preview) => ({ id, message_id: `<${id}@x>`, received: iso(now - 1000), subject, from: 'Zeta <n@zeta.com.br>', preview });
  const b4 = { async request(cmd, p) {
    if (cmd === 'status') return { account: 'eu@orion.com' };
    if (cmd === 'calendar_view') return { items: [] };
    if (cmd === 'get_mime') return { b64: BODIES[p.id] || BODIES.NEWS };
    if (cmd === 'search') return { items: [msg('NEWS', 'Mudanças na empresa', 'as faturas seguem o modelo novo'), msg('VALOR', 'Novidades', 'sua fatura chegou'),
      msg('PORTAL', 'Aviso do mês', 'a fatura está no portal'), { ...msg('SUBJ', 'Sua fatura Zeta', 'veja'), id: 'SUBJ' }] };
    throw new Error(cmd);
  } };
  now += 120000;
  const before = W.readEvents().length;
  writeFileSync(join(process.env.OUTLOOK_WEB_MCP_HOME, 'watch.lock'), JSON.stringify({ pid: 999999, at: 0 }));
  await W.createWatcher({ bridge: b4, services: { ...quiet, comunicado: isNewsletter }, nowFn: () => now }).tick();
  assert.deepEqual(W.readEvents().slice(before).map((e) => e.id.length && e.subject).sort(), ['Aviso do mês', 'Novidades', 'Sua fatura Zeta']);
});

await t('repasse automático confiável: perdoa só o que o repasse provoca; com qualquer outro sinal, nada muda', async () => {
  const { applyTrustList } = await import('../src/scan.js');
  const { FORWARD_BLOCK } = await import('../src/risk.js');
  const { setTrusted } = await import('../src/registry.js');
  assert.ok(FORWARD_BLOCK.test('From: Banco Zeta\r\nSent: Mon Dec 7 2026\r\nTo: ri@orion.com'));
  assert.ok(!FORWARD_BLOCK.test('Olá, segue o convite que recebi. From: alguém'));
  setTrusted(['relay@orion-automacao.example']);
  const h = { dmarc: 'bestguesspass' }, from = 'relay@orion-automacao.example';
  const sig = (code, pts, msg = code) => ({ code, pts, msg });
  const run = (signals, forwarded = true) => { applyTrustList(signals, h, from, { forwarded }); return signals.reduce((s, x) => s + x.pts, 0); };
  assert.equal(run([sig('brand_claim', 40), sig('reply_to', 10, 'respostas vão para outro domínio (x.example)')]), 10);
  assert.equal(run([sig('brand_claim', 40), sig('brand_claim_link', 20)]), 60, 'link fora da marca: continua suspeito');
  assert.equal(run([sig('brand_claim', 40), sig('asks_data', 25)]), 65);
  assert.equal(run([sig('brand_claim', 40), sig('reply_to', 15, 'respostas vão para outro domínio (gmail.com), um e-mail gratuito')]), 55, 'resposta para e-mail gratuito não é perdoada');
  assert.equal(run([sig('brand_claim', 40), sig('asks_data', 25)], false), 10, 'remetente direto confiável: como antes');
  assert.equal(applyTrustList([sig('brand_claim', 40)], h, 'outro@orion-automacao.example', { forwarded: true }), null, 'só o endereço confiado');
});

await t('aba travada: avisa uma vez depois de 5 min, avisa quando volta e não repete o que já tinha avisado', async () => {
  let down = false, boxDown = false;
  const msg = { id: 'PAR', message_id: '<par@x>', subject: 'Relatório parado', from: 'Bia <bia@orion.com>', preview: '' };
  const b5 = { async request(cmd, p) {
    if (down) throw new Error('sem resposta da extensão em 15s (status)');
    if (cmd === 'status') return { account: 'eu@orion.com' };
    if (cmd === 'calendar_view') return { items: [] };
    if (cmd === 'search') {
      if (p.mailbox && boxDown) throw new Error('grupo fora do ar');
      return { items: p.mailbox ? [] : [{ ...msg, received: iso(now - 1000) }] };
    }
    throw new Error(cmd);
  } };
  W.saveConfig({ ...W.DEFAULTS, enabled: true, mailboxes: ['grupo@orion.com'], rules: [{ name: 'relatório', subject: 'relatório' }] });
  writeFileSync(join(process.env.OUTLOOK_WEB_MCP_HOME, 'watch.lock'), JSON.stringify({ pid: 999999, at: 0 }));
  const w5 = W.createWatcher({ bridge: b5, services: quiet, nowFn: () => now });
  const before = W.readEvents().length, news = () => W.readEvents().slice(before);
  const pass = async (min) => { now += min * 60000; await w5.tick(); };

  boxDown = true;
  await pass(1); await pass(1);
  assert.deepEqual(news().map((e) => e.type), ['email'], 'falha depois do aviso: o e-mail não se repete');
  boxDown = false; await pass(1);
  assert.equal(news().length, 1, 'falha curta não vira aviso');

  down = true;
  await pass(1); await pass(2); await pass(2);
  assert.equal(news().length, 1, 'menos de 5 min: ainda não');
  await pass(1); await pass(3); await pass(3);
  assert.deepEqual(news().slice(1).map((e) => `${e.type}:${e.situacao}`), ['vigia:parado']);
  assert.match(W.describeEvent(news()[1]), /não consegue conferir o Outlook desde .*F5/);
  down = false; await pass(1); await pass(1);
  assert.deepEqual(news().slice(2).map((e) => `${e.type}:${e.situacao}`), ['vigia:voltou']);

  // o vigia ficou fechado entre duas falhas: não conta o tempo parado como falha
  down = true; await pass(1); await pass(600);
  assert.equal(news().length, 3);
});

console.log(`TUDO OK (${n} grupos)`);
