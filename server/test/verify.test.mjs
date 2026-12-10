// outlook_verify_charge e a camada de aviso: oferta não solicitada x cobrança devida, com dados fictícios.
import assert from 'node:assert/strict';
import { mkdtempSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
process.env.OUTLOOK_WEB_MCP_HOME = mkdtempSync(join(tmpdir(), 'owm-verify-'));
const { unsolicitedSignals, verdictOf, verifyCharge, serviceOf, PLATFORM } = await import('../src/verify.js');
const { chargeRisk } = await import('../src/risk.js');
const { scanThreats } = await import('../src/scan.js');
const { upsertRows } = await import('../src/corpus.js');
const { buildMime } = await import('../src/compose.js');

let n = 0;
const t = async (name, fn) => { await fn(); n++; console.log('ok', name); };

const OFFER = 'ACME LTDA: conclua o pagamento para emitir o seu e-CNPJ. Esta cobrança corresponde a uma proposta. '
  + 'O pagamento significa a sua aceitação e a falta dele não gera protesto. É urgente: restam 3 horas. '
  + 'Conforme conversamos, segue o boleto. Valor R$ 199,90, vencimento 20/12/2026.';
const LEGIT = 'Prezados, segue a fatura de dezembro do contrato 123/2025 de suporte de TI, vencimento 20/12/2026, R$ 1.200,00. Qualquer dúvida estamos à disposição.';

await t('sinais: boleto-proposta, pedido, urgência, falsa intimidade e remetente em massa; texto normal não dispara', () => {
  const s = unsolicitedSignals(OFFER, 'Vendas <contato2064@certifica.example>').map((x) => x.code);
  for (const c of ['boleto_proposta', 'conclua_pedido', 'urgencia', 'falsa_intimidade', 'remetente_em_massa']) assert.ok(s.includes(c), c);
  assert.deepEqual(unsolicitedSignals(LEGIT, 'Financeiro <financeiro@suporte.example>'), []);
  assert.equal(serviceOf('renovação do e-CNPJ A1').nome, 'certificado digital');
  assert.ok(PLATFORM.test('asaas.com') && !PLATFORM.test('suporte.example'));
});

await t('risco: boleto-proposta vira sinal próprio (25 pontos)', () => {
  const s = chargeRisk(OFFER, 'certifica.example');
  assert.ok(s.some((x) => x.code === 'proposal_boleto' && x.pts === 25));
  assert.ok(!chargeRisk(LEGIT, 'suporte.example').some((x) => x.code === 'proposal_boleto'));
});

await t('veredito: golpe pelo risco; oferta com proposta; devida com relação; indeterminado sem sinais', () => {
  assert.equal(verdictOf({ risco: { score: 75 } }).veredito, 'golpe');
  const off = verdictOf({ sinais: [{ code: 'boleto_proposta' }], relacao: {}, historico: { so_cobrancas: true } });
  assert.equal(off.veredito, 'oferta_nao_solicitada'); assert.equal(off.certeza, 'alta');
  assert.equal(verdictOf({ sinais: [{ code: 'urgencia' }, { code: 'falsa_intimidade' }], relacao: {} }).veredito, 'oferta_nao_solicitada');
  assert.equal(verdictOf({ sinais: [], relacao: { respondemos: true } }).veredito, 'provavelmente_devida');
  assert.equal(verdictOf({ sinais: [], relacao: {} }).veredito, 'indeterminado');
});

// ---- ferramenta completa com uma ponte falsa
const mime = (from, subject, text) => buildMime({ from: { name: from.split('<')[0].trim(), address: from.match(/<(.+)>/)[1] }, to: [{ address: 'grupo@orion.com' }], subject, text }).toString('base64');
const MSGS = {
  O1: { from: 'Zentra Vendas <cobrancas+123@asaas.com>', subject: 'Conclua a emissão do seu e-CNPJ', body: OFFER, received: '2026-12-04T08:00:00Z' },
  O0: { from: 'Zentra Vendas <cobrancas+123@asaas.com>', subject: 'e-CNPJ: boleto em aberto', body: 'Boleto pendente de pagamento', received: '2026-10-01T08:00:00Z' },
  L1: { from: 'Suporte TI <financeiro@suporte.example>', subject: 'Fatura dezembro - contrato 123/2025', body: LEGIT, received: '2026-12-02T08:00:00Z' },
};
const SENT = [{ id: 'S1', from: 'Eu <eu@orion.com>', to: 'Suporte TI <financeiro@suporte.example>', subject: 'RE: Fatura dezembro - contrato 123/2025', received: '2026-12-03T10:00:00Z' }];
const row = (id) => ({ id, from: MSGS[id].from, subject: MSGS[id].subject, received: MSGS[id].received, preview: MSGS[id].body.slice(0, 80), folder: 'Inbox' });
const bridge = { async request(cmd, p) {
  if (cmd === 'status') return { account: 'eu@orion.com' };
  if (cmd === 'get_bodies') return p.ids.map((id) => ({ id, body: MSGS[id].body }));
  if (cmd === 'get_mime') return { b64: mime(MSGS[p.id].from, MSGS[p.id].subject, MSGS[p.id].body) };
  if (cmd === 'get_message') return { ...MSGS[p.id], id: p.id };
  if (cmd === 'search') {
    if (p.folder === 'sentitems') return { items: SENT.filter((s) => s.subject.toLowerCase().includes(String(p.subject || '').toLowerCase())) };
    const low = String(p.sender || '').toLowerCase();
    const items = Object.keys(MSGS).filter((id) => MSGS[id].from.toLowerCase().includes(low)).map(row);
    return { items, total: items.length };
  }
  throw new Error(cmd);
} };

await t('verify: plataforma de cobrança + boleto-proposta + só lembretes + outro fornecedor do serviço = oferta não solicitada', async () => {
  // corpus: a empresa já recebe certificado digital de outra certificadora
  upsertRows('grupo@orion.com', [
    { id: 'C1', from: 'Certificadora Oficial <atendimento@certificadora.example>', subject: 'Seu certificado digital e-CNPJ foi emitido', received: '2026-03-10T10:00:00Z', preview: 'emitido' },
    // aviso técnico que só fala do assunto (mais e-mails, mas sem emissão): vem depois
    ...[1, 2, 3].map((i) => ({ id: `B${i}`, from: 'Bolsa <avisos@bolsa.example>', subject: 'Atualização do certificado digital da plataforma', received: `2026-07-0${i}T10:00:00Z`, preview: 'aviso' })),
    // propaganda do próprio fornecedor, de outro domínio: é o mesmo fornecedor, não concorrente
    { id: 'P1', from: 'Certificação <contato77@zentracert.example>', subject: 'Renove seu e-CNPJ este mês', received: '2026-09-01T10:00:00Z', preview: 'renove' },
  ]);
  const r = await verifyCharge(bridge, { id: 'O1', mailbox: 'grupo@orion.com' });
  assert.equal(r.fornecedor.plataforma_de_cobranca, 'asaas.com');
  assert.equal(r.veredito_proposto.veredito, 'oferta_nao_solicitada');
  assert.equal(r.veredito_proposto.certeza, 'alta');
  assert.equal(r.relacao.respondemos, false);
  assert.equal(r.relacao.servico, 'certificado digital');
  assert.deepEqual(r.relacao.outros_fornecedores.map((x) => x.dominio), ['certificadora.example', 'bolsa.example']);
  assert.equal(r.relacao.outros_fornecedores[0].emissao, true);
  assert.deepEqual(r.relacao.mesmo_fornecedor_outro_dominio.map((x) => x.dominio), ['zentracert.example']);
  assert.ok(r.veredito_proposto.motivos.some((m) => /já emitiu\/renovou o serviço para a empresa: certificadora\.example/.test(m)));
  assert.equal(r.historico.do_fornecedor, 2);
  assert.ok(r.sinais_de_oferta.some((s) => s.startsWith('boleto_proposta')));
  assert.deepEqual(r.acoes_possiveis.marcar_ignorar.items.sort(), ['O0', 'O1']);
  assert.match(r.falta[0], /nunca dados da empresa do usuário/);
});

await t('verify: fornecedor com contrato e resposta nossa nos Itens Enviados = provavelmente devida', async () => {
  const r = await verifyCharge(bridge, { id: 'L1', mailbox: 'grupo@orion.com' });
  assert.equal(r.relacao.respondemos, true);
  assert.equal(r.veredito_proposto.veredito, 'provavelmente_devida');
  assert.equal(r.sinais_de_oferta, undefined);
});

await t('scan_threats aponta outlook_verify_charge quando há cobrança possivelmente não solicitada', async () => {
  const r = await scanThreats(bridge, { ids: ['O1', 'L1'], mailbox: 'grupo@orion.com', only_risky: false });
  assert.deepEqual(r.verificar_cobranca.ids, ['O1']);
  assert.match(r.verificar_cobranca.acao, /outlook_verify_charge/);
  const o1 = r.results.find((x) => x.id === 'O1');
  assert.ok(o1.reasons.some((m) => /boleto-proposta/.test(m)));
});

console.log(`TUDO OK (${n} grupos)`);
