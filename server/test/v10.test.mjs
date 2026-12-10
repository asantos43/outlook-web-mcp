// v0.10: conversas (listar com estado, ler), prazos citados, relatório de pendências, resultado com group_by/!~, remetentes confiáveis.
import assert from 'node:assert/strict';
import { mkdtempSync, readFileSync, rmSync, existsSync, readdirSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const HOME = mkdtempSync(join(tmpdir(), 'owmcp-v10-'));
process.env.OUTLOOK_WEB_MCP_HOME = HOME;
const { findDeadlines, mainDeadline, listThreads, readThread, excerpt } = await import('../src/threads.js');
const { prepareItems, dueInfo, parseDate, buildPendencias } = await import('../src/pendencias.js');
const { matchWhere, queryResult } = await import('../src/results.js');
const { setTrusted, trustedEntry, readTrusted } = await import('../src/registry.js');
const { applyTrustList } = await import('../src/scan.js');
const { findBrowser } = await import('../src/pdf.js');

let n = 0;
const t = async (name, fn) => { await fn(); n++; console.log('ok', name); };

// ---------------------------------------------------------------- Outlook falso
const L = (s) => s.padEnd(60, 'x');           // ids longos (viram apelidos)
const MSGS = {
  me: [
    { id: L('m1'), conversation_id: 'C1', message_id: '<m1@ext>', subject: 'Fatura Quartzo 2027', from: 'Billing <billing@quartzo.com>', to: 'Ana', received: '2026-11-20T12:00:00Z', is_read: true, has_attachments: true, preview: 'Please pay by 7 December' },
    { id: L('m2'), conversation_id: 'C1', message_id: '<m2@orion>', subject: 'RE: Fatura Quartzo 2027', from: 'Ana <ana@orion.com>', to: 'Billing', received: '2026-11-21T12:00:00Z', is_read: true, preview: 'Vamos pagar' },
    { id: L('m3'), conversation_id: 'C2', message_id: '<m3@ext>', subject: 'KYC Belmar', from: 'Val <val@belmar.com>', to: 'Ana', received: '2026-12-01T12:00:00Z', is_read: false, preview: 'Envie a ata' },
    { id: L('m4'), conversation_id: 'C3', message_id: '<m4@x>', subject: 'Alerta FIX', from: 'noreply@terminal.net', to: 'Ana', received: '2026-12-02T12:00:00Z', is_read: true, preview: 'disconnect' },
  ],
  'grupo@orion.com': [
    // mesma mensagem m3 também chegou no grupo: conta uma vez
    { id: L('g3'), conversation_id: 'C2', message_id: '<m3@ext>', subject: 'KYC Belmar', from: 'Val <val@belmar.com>', to: 'Grupo', received: '2026-12-01T12:00:00Z', is_read: true, preview: 'Envie a ata' },
    { id: L('g5'), conversation_id: 'C5', message_id: '<g5@orion>', subject: 'Interno: almoço', from: 'Bia <bia@orion.com>', to: 'Grupo', received: '2026-12-02T15:00:00Z', is_read: true, preview: 'oi' },
  ],
};
const BODIES = {
  [L('m1')]: 'Dear Ana,\nPlease pay the 2027 annual fee no later than 7 December 2026.\nKind regards\nValen Billing',
  [L('m2')]: 'Oi,\nVamos pagar até 05/12.\nAbs\nAna\n\nDe: Billing\nEnviado: 20/11\nPlease pay',
  [L('m3')]: 'Prezada,\nEnvie a ata registrada até 19/11/2026.\nAtt',
  [L('g3')]: 'Prezada,\nEnvie a ata registrada até 19/11/2026.\nAtt',
  [L('m4')]: 'Session disconnected', [L('g5')]: 'oi',
};
const all = Object.entries(MSGS).flatMap(([mb, xs]) => xs.map((x) => ({ ...x, mb })));
const eml = (x) => Buffer.from([`From: ${x.from}`, `To: x@y.com`, `Subject: ${x.subject}`, `Date: ${new Date(x.received).toUTCString()}`, `Message-ID: ${x.message_id}`,
  'MIME-Version: 1.0', 'Content-Type: text/plain; charset=utf-8', '', BODIES[x.id], ''].join('\r\n'));
const bridge = {
  calls: [],
  async request(method, p = {}) {
    this.calls.push(method);
    const mb = p.mailbox || 'me';
    switch (method) {
      case 'status': return { account: 'ana@orion.com' };
      case 'search': {
        let xs = (MSGS[mb] || []).filter((x) => (!p.subject || x.subject.toLowerCase().includes(p.subject.toLowerCase())) && (!p.since || x.received >= p.since));
        xs = [...xs].sort((a, b) => b.received.localeCompare(a.received));
        const off = p.offset || 0, lim = p.limit || 50;
        return { items: xs.slice(off, off + lim), total: xs.length, more: off + lim < xs.length };
      }
      case 'get_bodies': return p.ids.map((id) => ({ id, body: BODIES[id] }));
      case 'get_message': { const x = all.find((m) => m.id === p.id); return { ...x, body: BODIES[x.id] }; }
      case 'get_mime': { const x = all.find((m) => m.id === p.id); return { b64: eml(x).toString('base64') }; }
      default: throw new Error(`falso: ${method}`);
    }
  },
};

// ---------------------------------------------------------------- prazos
await t('findDeadlines: "até 05/12", "no later than 7 December 2026", ignora data sem palavra-chave', () => {
  const ref = '2026-11-21T12:00:00Z';
  assert.deepEqual(findDeadlines('Vamos pagar até 05/12.', ref).map((x) => x.data), ['2026-12-05']);
  assert.deepEqual(findDeadlines('Please pay no later than 7 December 2026.', ref).map((x) => x.data), ['2026-12-07']);
  assert.deepEqual(findDeadlines('Reunião em 03/12 sobre o tema.', ref), []);
  assert.deepEqual(findDeadlines('deadline: 2027-01-31', ref).map((x) => x.data), ['2027-01-31']);
  assert.deepEqual(findDeadlines('due by Jan 6, 2027', ref).map((x) => x.data), ['2027-01-06']);
  // ano omitido em dezembro apontando para janeiro: ano seguinte
  assert.deepEqual(findDeadlines('prazo até 15/01', '2026-12-10T00:00:00Z').map((x) => x.data), ['2027-01-15']);
  assert.equal(mainDeadline([{ data: '2026-11-01' }, { data: '2026-12-20' }], Date.parse('2026-12-04')).data, '2026-12-20');
});

await t('excerpt tira saudação, assinatura, mailto, imagem, classificação e cabeçalho de encaminhamento', () => {
  assert.equal(excerpt('Prezada,\nEnvie a ata registrada.\nAtt\nVal'), 'Envie a ata registrada.');
  assert.equal(excerpt('Classification: Confidential\nHi Team,\nWe noticed you have not paid.\nThanks'), 'We noticed you have not paid.');
  assert.equal(excerpt('Bom dia, @Nestor<mailto:t@b.com> Seguem.'), 'Bom dia, @Nestor Seguem.');
  assert.equal(excerpt('[https://x.com/logo.png] Atualização'), 'Atualização');
  assert.equal(excerpt('From: G Sent: Tue To: a@b.com Subject: [LEMBRETE] X\nFavor enviar até 02/12.'), 'Favor enviar até 02/12.');
});

await t('listThreads: rotina (mesmo remetente e assunto-padrão 3x) e marketing viram automatico', async () => {
  const items = [1, 2, 3].map((d) => ({ id: L(`s${d}`), conversation_id: `S${d}`, message_id: `<s${d}@x>`, subject: `RESUMO DIÁRIO - ORION 0${d}/12/2026`, from: 'Sistema <sistema@adm3.com>', received: `2026-12-0${d}T10:00:00Z`, preview: 'Seguem status' }));
  items.push({ id: L('k1'), conversation_id: 'K1', message_id: '<k1@x>', subject: 'Black Friday Lojax', from: 'Loja <loja@lojax.com>', received: '2026-12-01T10:00:00Z', preview: '35% OFF' });
  items.push({ id: L('h1'), conversation_id: 'H1', message_id: '<h1@x>', subject: 'Pedido de documento', from: 'Val <val@belmar.com>', received: '2026-12-01T10:00:00Z', preview: 'Envie a ata' });
  const b = { async request(m, p) { if (m === 'status') return { account: 'ana@orion.com' }; if (m === 'search') return { items: p.offset ? [] : items, more: false }; if (m === 'get_bodies') return p.ids.map((id) => ({ id, body: '' })); throw new Error(m); } };
  const r = await listThreads(b, { since: '2026-11-01' });
  assert.deepEqual(r.itens.map((x) => x.assunto), ['Pedido de documento']);
  assert.equal(r.por_status.automatico, 4);
});

// ---------------------------------------------------------------- conversas
let threads;
await t('listThreads: caixa principal + grupo, estado, duplicada uma vez, automático fora, prazo', async () => {
  threads = await listThreads(bridge, { mailboxes: ['me', 'grupo@orion.com'], since: '2026-11-01' });
  const by = Object.fromEntries(threads.itens.map((x) => [x.assunto, x]));
  assert.equal(by['KYC Belmar'].status, 'aguardando_nossa_resposta');
  assert.equal(by['KYC Belmar'].mensagens, 1);
  assert.deepEqual(by['KYC Belmar'].caixas.sort(), ['caixa principal', 'grupo@orion.com']);
  assert.equal(by['KYC Belmar'].prazo, '19/11/2026');
  assert.equal(by['Fatura Quartzo 2027'].status, 'aguardando_terceiros');
  assert.equal(by['Fatura Quartzo 2027'].mensagens, 2);
  assert.ok(by['Fatura Quartzo 2027'].prazo);
  assert.equal(by['Interno: almoço'].status, 'interno');
  assert.ok(!by['Alerta FIX'], 'automático fica fora');
  assert.equal(threads.itens[0].status, 'aguardando_nossa_resposta');
  assert.match(threads.itens[0].id, /^#\d+$/);
  const auto = await listThreads(bridge, { mailboxes: ['me'], since: '2026-11-01', include_automated: true, status: ['automatico'] });
  assert.equal(auto.itens.length, 1);
});

await t('readThread: ordem, sem histórico, prazos', async () => {
  const r = await readThread(bridge, { id: L('m2') });
  assert.equal(r.mensagens, 2);
  assert.equal(r.assunto, 'Fatura Quartzo 2027');
  assert.ok(r.itens[0].de.includes('quartzo'));
  assert.ok(!r.itens[1].texto.includes('Please pay'), 'histórico citado removido');
  assert.deepEqual(r.prazos_citados.map((x) => x.data), ['2026-12-05', '2026-12-07']);
});

// ---------------------------------------------------------------- relatório
await t('prepareItems: ordem por criticidade e prazo, indicadores, categorias', () => {
  const p = prepareItems([
    { titulo: 'B', criticidade: 'alta', categoria: 'Faturas', prazo: '2026-12-10', responsavel: 'Davi' },
    { titulo: 'A', criticidade: 'alta', categoria: 'Faturas', prazo: '01/11/2026' },
    { titulo: 'C', criticidade: 'alta', categoria: 'Operacional' },
    { titulo: 'D', criticidade: 'baixa', categoria: 'Operacional', prazo: '2027-03-01' },
    { titulo: 'E', criticidade: 'media', categoria: 'Faturas', andamento: 'Aguardando terceiros' },
  ], { asOf: '2026-12-04', owner: 'Davi' });
  assert.deepEqual(p.items.map((x) => `${x.n}${x.titulo}`), ['1A', '2B', '3C', '4E', '5D']);
  assert.deepEqual(p.kpi, { aberto: 5, alta: 3, vencido: 1, em14: 1, dono: 1, sem: 4 });
  assert.equal(p.porCat[0].categoria, 'Faturas');
  assert.equal(p.porCat[0].vencidas, 1);
  assert.equal(dueInfo('2026-11-01', '2026-12-04').texto, 'vencido há 33 d');
  assert.equal(dueInfo('2026-12-07', '2026-12-04').classe, 'soon');
  assert.equal(parseDate('6/1/2027'), '2027-01-06');
  assert.throws(() => prepareItems([{ titulo: 'x', criticidade: 'urgente' }], { asOf: '2026-12-04' }), /criticidade/);
});

// ---------------------------------------------------------------- resultado: !~, !?, group_by, distinct
await t('outlook_result: !~, !?, group_by com soma, distinct', () => {
  const rec = { id: 'R1', tool: 'x', at: '', data: { itens: [{ de: 'a@bka.com', v: 10, nota: 'x' }, { de: 'noreply@b.com', v: 5 }, { de: 'a@bka.com', v: 1 }] } };
  assert.equal(matchWhere(rec.data.itens[1], ['de!~noreply']), false);
  assert.equal(matchWhere(rec.data.itens[1], ['nota!?']), true);
  const g = queryResult(rec, { path: 'itens', group_by: ['de'], sum: 'v' });
  assert.equal(g.grupos, 2);
  assert.match(g.table, /a@bka\.com \| 2 \| 11/);
  const d = queryResult(rec, { path: 'itens', distinct: ['de'] });
  assert.equal(d.matched, 2);
  assert.equal(d.items[0]._repetidos, 1);
});

// ---------------------------------------------------------------- remetentes confiáveis
await t('lista de confiáveis: só com DMARC ok, sem falsificação, e não toca nos sinais graves', () => {
  setTrusted(['bka.com', 'billing@bkb.com'], { note: 'banco' });
  assert.equal(trustedEntry('Ops <ops@portal.bka.com>'.match(/<(.+)>/)[1]), 'bka.com');
  assert.equal(trustedEntry('outro@bkb.com'), null);
  const sig = () => [{ pts: 40, code: 'zip_password', msg: 'zip' }, { pts: 30, code: 'macro_ext', msg: 'xlsm' }, { pts: 70, code: 'exec', msg: 'exe' }];
  const s1 = sig(); assert.equal(applyTrustList(s1, { dmarc: 'pass' }, 'ops@portal.bka.com'), 'bka.com');
  assert.deepEqual(s1.map((x) => x.pts), [5, 5, 70]);
  const s2 = sig(); assert.equal(applyTrustList(s2, { dmarc: 'fail' }, 'ops@bka.com'), null);
  assert.deepEqual(s2.map((x) => x.pts), [40, 30, 70]);
  const s3 = [...sig(), { pts: 55, code: 'lookalike', msg: 'x' }]; assert.equal(applyTrustList(s3, { dmarc: 'pass' }, 'ops@bka.com'), null);
  setTrusted(['bka.com'], { remove: true });
  assert.ok(!readTrusted()['bka.com']);
  assert.throws(() => setTrusted(['não é domínio']), /domínio/);
});

if (findBrowser.length >= 0) {
  let browser = null;
  try { browser = findBrowser(); } catch { /* sem navegador */ }
  if (browser) {
    await t('buildPendencias: PDF do relatório + PDFs das conversas + resumo das mensagens', async () => {
      const dir = join(HOME, 'rel');
      const kyc = threads.itens.find((x) => x.assunto === 'KYC Belmar').id;
      const quartzo = threads.itens.find((x) => x.assunto === 'Fatura Quartzo 2027').id;
      const r = await buildPendencias(bridge, { title: 'Pendências Teste', as_of: '2026-12-04', owner: 'Davi', output_dir: dir, source: 'caixa principal + grupo@', notes: ['Golpes: SINDEXEMPLO-SP.'],
        items: [
          { titulo: 'Belmar: enviar ata registrada', contraparte: 'Val (Belmar)', categoria: 'Relações institucionais', criticidade: 'media', prazo: '2026-11-19', proximo_passo: 'Enviar a ata.', resumo: 'O Belmar pede a ata.', thread_id: kyc },
          { titulo: 'Quartzo: anuidade 2027', contraparte: 'Quartzo Billing', categoria: 'Faturas', criticidade: 'alta', prazo: '2026-12-07', responsavel: 'Davi', proximo_passo: 'Pagar até 07/12.', thread_id: quartzo },
          { titulo: 'Sem conversa', categoria: 'Operacional', criticidade: 'baixa' },
        ] });
      assert.equal(r.itens, 3);
      assert.equal(r.conversas_em_pdf, 2);
      assert.equal(r.indicadores.com_Davi, 1);
      assert.equal(r.indicadores.vencidos, 1);
      assert.ok(!r.erros, JSON.stringify(r.erros));
      assert.equal(readFileSync(r.relatorio).subarray(0, 5).toString(), '%PDF-');
      const convs = readdirSync(join(dir, 'conversas'));
      assert.deepEqual(convs.sort(), ['01_Quartzo_anuidade_2027.pdf', '02_Belmar_enviar_ata_registrada.pdf']);
      // links para os PDFs das conversas dentro do relatório
      const raw = readFileSync(r.relatorio).toString('latin1');
      assert.ok(/01_Quartzo_anuidade_2027\.pdf/.test(raw), 'link para a conversa');
    });
  } else console.log('(sem Edge/Chrome: relatório não gerado)');
}

rmSync(HOME, { recursive: true, force: true });
console.log(`v10: ${n} grupos ok`);
