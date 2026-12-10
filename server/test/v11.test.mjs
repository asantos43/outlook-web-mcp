// v0.11: atualização do relatório (pendencias.json + outlook_report_update), classificação de conversas (repasse sem texto,
// envio em massa, mesma conversa em várias caixas) e golpes de guia de imposto / compra não pedida.
import assert from 'node:assert/strict';
import { mkdtempSync, readFileSync, rmSync, existsSync, readdirSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const HOME = mkdtempSync(join(tmpdir(), 'owmcp-v11-'));
process.env.OUTLOOK_WEB_MCP_HOME = HOME;
const { listThreads } = await import('../src/threads.js');
const { buildPendencias, reviewPendencias, loadSpec, SPEC_FILE } = await import('../src/pendencias.js');
const { chargeRisk, headerRisk } = await import('../src/risk.js');
const { findBrowser } = await import('../src/pdf.js');

let n = 0;
const t = async (name, fn) => { await fn(); n++; console.log('ok', name); };

// ---------------------------------------------------------------- golpes
await t('chargeRisk: guia de imposto de domínio qualquer, imitação da Receita, compra não pedida; sem falso positivo', () => {
  const das = chargeRisk('Guia PGDAS do Simples Nacional\nSeu imposto está disponível; pagar até a data limite, 20/01.\nCadastro vinculado ao CNPJ da empresa.', 'contabil.exemplo.com');
  assert.deepEqual(das.map((s) => s.code), ['tax_guide', 'tax_gov_imitation']);
  assert.deepEqual(chargeRisk('Guia DARF do imposto, vencimento 20/12', 'receita.fazenda.gov.br'), []);
  // "das" minúsculo (horário de atendimento) numa fatura não é DAS
  assert.deepEqual(chargeRisk('Contratação de Serviços - seg a sex das 08h30 as 18h. Boleto com vencimento 16/11.', 'kappa.com.br'), []);
  // lista de debêntures com ticker em maiúsculas e "vencimento": não fala de imposto/guia
  assert.deepEqual(chargeRisk('RUN DEBENTURES CDI - Ativo GPS vencimento 2030 taxa 101%', 'corretorax.com.br'), []);
  const cert = chargeRisk('Recebemos o pedido de emissão da sua assinatura de software. Boleto de R$ 99,00 com vencimento em 15/01.', 'asaas.com');
  assert.deepEqual(cert.map((s) => s.code), ['unsolicited_charge']);
});

// casos que passavam com nota baixa (v0.11.1)
const { brandClaimRisk, asksDataRisk } = await import('../src/risk.js');
const { analyzeMime } = await import('../src/scan.js');
const { findBoletos } = await import('../src/boleto.js');
const mime = (headers, body, atts = []) => {
  const B = 'XyZb';
  const parts = [`--${B}\r\nContent-Type: text/plain; charset=utf-8\r\n\r\n${body}\r\n`,
    ...atts.map((a) => `--${B}\r\nContent-Type: ${a.type}; name="${a.name}"\r\nContent-Disposition: attachment; filename="${a.name}"\r\nContent-Transfer-Encoding: base64\r\n\r\n${Buffer.from(a.data).toString('base64')}\r\n`)];
  return Buffer.from([...headers, 'MIME-Version: 1.0', `Content-Type: multipart/mixed; boundary="${B}"`, '', ...parts, `--${B}--`, ''].join('\r\n'));
};
await t('golpes de marca: falsa fatura Vivo e "BB Empresas validar chave J"; operadora/banco de verdade e convite co-patrocinado não disparam', async () => {
  const vivo = brandClaimRisk({ subject: 'Há fatura em aberto na sua linha', text: '[Fatura Vivo disponível] O pagamento da fatura continua pendente',
    fromName: 'conta-vivo', fromAddress: 'conta-vivo@promo.dominiobarato.online', fromDomain: 'promo.dominiobarato.online' });
  assert.equal(vivo[0]?.code, 'brand_claim');
  const bb = brandClaimRisk({ subject: '"Banco do Brasil: valide a chave J da empresa"', text: 'É preciso confirmar os dados da sua chave-J',
    fromName: 'CENTRAL BB', fromAddress: 'secretaria@escola.com.br', fromDomain: 'escola.com.br' });
  assert.equal(bb[0]?.code, 'brand_claim');
  assert.equal(brandClaimRisk({ subject: 'Autoatendimento BB Empresas', text: 'Confirme os dados cadastrais da empresa para continuar',
    fromName: 'Autoatendimento BB Empresas', fromAddress: 'x@a.azurecomm.net', fromDomain: 'a.azurecomm.net' })[0]?.code, 'brand_claim');
  assert.equal(asksDataRisk('responda informando: CNPJ, telefone e nome do responsável pela conta').length, 1);
  // de verdade / só cita a marca
  assert.deepEqual(brandClaimRisk({ subject: 'PLANO EMPRESA ILIMITADO', text: 'Oferta 0800 da Vivo, fatura única', fromName: 'Otto', fromAddress: 'c@vivo.com.br', fromDomain: 'vivo.com.br' }), []);
  assert.deepEqual(brandClaimRisk({ subject: 'Convite | Painel de negócios com Nimbus e Santander Empresas', text: 'Nimbus e Santander Empresas convidam para o webinar',
    fromName: 'Nilo', fromAddress: 'r@nimbus.com.br', fromDomain: 'nimbus.com.br' }), []);
  assert.deepEqual(brandClaimRisk({ subject: 'Bradesco BBI | Boletim', text: 'Bradesco BBI: resultados do Banco do Brasil', fromName: 'Iris', fromAddress: 's@research.example.com.br', fromDomain: 'research.example.com.br' }), []);
  // inteiro: marca + link para fora = alto
  const r = await analyzeMime(Buffer.from(['From: conta-vivo <conta-vivo@promo.dominiobarato.online>', 'To: a@orion.com', 'Subject: Há fatura em aberto na sua linha',
    'MIME-Version: 1.0', 'Content-Type: text/html; charset=utf-8', '', '<p>A fatura Vivo está disponível. O pagamento está pendente.</p><a href="https://lnk0.org/850">Ver a fatura</a>', ''].join('\r\n')), { ownDomains: ['orion.com'] });
  assert.ok(r.signals.some((s) => s.code === 'brand_claim_link'));
  assert.ok(r.signals.reduce((s, x) => s + x.pts, 0) >= 60);
});

await t('anexos: HTML que só leva ao arquivo no Salesforce do próprio remetente não pesa; mesmo problema em 2 anexos conta 1 vez', async () => {
  const redir = (u) => `<html><head><meta http-equiv="Refresh" content="0; URL=${u}"></head><body><div>O anexo não abre? <a href="${u}">arquivo.pdf</a></div></html>`;
  const hdr = ['From: Ana <ana@kappa.com.br>', 'To: a@orion.com', 'Subject: Destaques', 'Authentication-Results: spf=pass smtp.mailfrom=kappa.com.br; dkim=pass; dmarc=pass action=none header.from=kappa.com.br'];
  const ok = await analyzeMime(mime(hdr, 'Segue.', [{ name: 'Termo_pdf.html', type: 'text/html', data: redir('https://kappasa.my.salesforce.com/sfc/p/x') }]), { ownDomains: ['orion.com'] });
  assert.deepEqual(ok.signals.filter((s) => s.att).map((s) => s.code), ['html_link_file']);
  // outro destino: continua pesando
  const bad = await analyzeMime(mime(hdr, 'Segue.', [{ name: 'Termo_pdf.html', type: 'text/html', data: redir('https://evil.example.net/login') }]), { ownDomains: ['orion.com'] });
  assert.ok(bad.signals.some((s) => s.code === 'html_redirect' && s.pts > 0));
  // dois anexos com o mesmo problema
  const two = await analyzeMime(mime(hdr, 'Segue.', [1, 2].map((i) => ({ name: `q${i}.html`, type: 'text/html', data: '<form action="x"><input name=a></form>' }))), { ownDomains: ['orion.com'] });
  const forms = two.signals.filter((s) => s.code === 'html_form');
  assert.equal(forms.length, 2);
  assert.equal(forms.reduce((s, x) => s + x.pts, 0), 30);
});

await t('boletos: dígitos de URL e extratos não viram boleto; linha digitável de verdade continua', () => {
  const url = 'https://boletimexemplo.com.br/c/1794910659' + '0'.repeat(10) + '23791234059000098765243000432104916320000001360 texto';
  assert.equal(findBoletos(url).length, 0);
  const real = 'Linha digitável: 23791.23405 90000.987652 43000.432104 9 16320000001360';
  const b = findBoletos(real);
  assert.equal(b.length, 1);
  assert.equal(b[0].valor, 13.6);
});

await t('headerRisk: "Microsoft on behalf of <sua empresa>" autenticado não conta como imitação; outro remetente com o nome conta', () => {
  const p = (name, address) => ({ headers: [{ key: 'authentication-results', value: 'spf=pass dkim=pass dmarc=pass' }], from: { name, address } });
  const ms = headerRisk(p('Microsoft on behalf of ORION CAPITAL GESTORA', 'msonlineservicesteam@microsoftonline.com'), { ownDomains: ['orioncapital.com.br'] });
  assert.ok(!ms.signals.some((s) => s.code === 'brand_name'));
  const fake = headerRisk(p('ORION CAPITAL Financeiro', 'cobranca@qualquer.com'), { ownDomains: ['orioncapital.com.br'] });
  assert.ok(fake.signals.some((s) => s.code === 'brand_name'));
});

// ---------------------------------------------------------------- Outlook falso
const L = (s) => s.padEnd(60, 'x');
const M = (id, o) => ({ id: L(id), message_id: `<${id}@t>`, to: 'Ana', is_read: true, folder: 'inbox', ...o });
const MSGS = {
  me: [
    // relatório diário repassado pelo CRM sem texto (3x, mesmo assunto-padrão): rotina
    ...['01', '02', '03'].map((d) => M(`crm${d}`, { conversation_id: `CR${d}`, subject: `FW: Rentabilidade FUNDO X - ${d}/12/2026`, from: 'CRM <crm@orion-automation.com>', received: `2026-12-${d}T10:00:00Z`, preview: `From: Corretora Advisory Sent: Tue Dec ${d} To: Corretora Subject: Rentabilidade` })),
    // lembrete repassado uma vez: continua
    M('crmL', { conversation_id: 'CRL', subject: 'FW: [LEMBRETE CORRETORA] Envio da memória de cálculo', from: 'CRM <crm@orion-automation.com>', received: '2026-12-01T09:00:00Z', preview: 'From: Dora Sent: Tue Dec 1 To: Receita Subject: [LEMBRETE CORRETORA]' }),
    // propaganda com rodapé de descadastro: some; mesmo em massa, assunto com "formulário" fica
    // cobrança automática: aviso repetido 3x (seria rotina) e fatura com rodapé de descadastro (seria marketing) ficam visíveis
    ...['1', '2', '3'].map((d) => M(`fat${d}`, { conversation_id: `FAT${d}`, subject: 'SUA FATURA TEL', from: 'TEL_INFORMA@TEL.COM.BR', received: `2026-12-0${d}T08:00:00Z`, preview: 'O pagamento da fatura abaixo ainda não consta' })),
    M('pago', { conversation_id: 'PAGO', subject: 'Your payment has been processed for the invoice IN-1', from: 'noreply@saas.com', received: '2026-11-28T08:00:00Z', preview: 'Thanks' }),
    M('conta', { conversation_id: 'CONTA', subject: 'Conta digital disponível', from: 'conta@tel.com.br', received: '2026-11-29T08:00:00Z', preview: 'Sua fatura chegou! Ver Online | Descadastre-se' }),
    M('ads', { conversation_id: 'CA', subject: 'Servidores para locação', from: 'Vendas <vendas@loja.com>', received: '2026-12-02T09:00:00Z', preview: 'Conheça' }),
    M('cond', { conversation_id: 'CC', subject: 'Condomínio - formulário para atualização cadastral', from: 'Cond. Aurora <cond@adm.com>', to: 'Cond. Aurora', received: '2026-12-03T09:00:00Z', preview: 'Preencha até 10/12' }),
    // conversa do grupo também na caixa principal (ConversationId diferente): junta numa só
    M('hs1', { conversation_id: 'ME-HS', subject: 'KYC Belmar', from: 'Val <val@belmar.com>', received: '2026-12-01T12:00:00Z', preview: 'Envie a ata' }),
    // resposta nossa pela caixa principal a uma conversa do grupo (Itens Enviados). Só conta se for depois de o relatório
    // ser gerado (gerado_em = agora): data relativa ao relógio, senão o teste quebra quando o dia fixo passa.
    M('sent1', { conversation_id: 'ME-AUD', subject: 'RE: Auditoria 2026', from: 'Ana <ana@orion.com>', to: 'QZW', folder: 'sentitems', received: new Date(Date.now() + 3600000).toISOString(), preview: 'Marcamos a reunião para 10/12' }),
  ],
  'grupo@orion.com': [
    M('hs1g', { message_id: '<hs1@t>', conversation_id: 'G-HS', subject: 'KYC Belmar', from: 'Val <val@belmar.com>', to: 'Grupo', received: '2026-12-01T12:00:00Z', preview: 'Envie a ata' }),
    M('aud1', { conversation_id: 'G-AUD', subject: 'Auditoria 2026', from: 'QZW <a@qzw.example>', to: 'Grupo', received: '2026-12-01T12:00:00Z', preview: 'Planning call' }),
  ],
};
const BODIES = {
  [L('ads')]: 'Servidores Lojax a partir de R$ 790/mês.\nPara não receber mais nossos e-mails, clique em descadastrar.',
  [L('cond')]: 'Preencha o formulário até 10/12/2026.\nSe não quiser mais receber, clique em unsubscribe.',
  [L('crmL')]: 'From: Dora\nSent: Tue Dec 1\nSubject: [LEMBRETE CORRETORA]\nEnviar até 02/12.',
  [L('hs1')]: 'Envie a ata registrada.', [L('hs1g')]: 'Envie a ata registrada.',
  [L('aud1')]: 'We would like to arrange a planning call.', [L('sent1')]: 'Marcamos a reunião para 10/12.',
};
const all = () => Object.entries(MSGS).flatMap(([mb, xs]) => xs.map((x) => ({ ...x, mb })));
const eml = (x) => Buffer.from([`From: ${x.from}`, 'To: x@y.com', `Subject: ${x.subject}`, `Date: ${new Date(x.received).toUTCString()}`, `Message-ID: ${x.message_id}`,
  'MIME-Version: 1.0', 'Content-Type: text/plain; charset=utf-8', '', BODIES[x.id] || x.preview || 'texto', ''].join('\r\n'));
const bridge = {
  async request(method, p = {}) {
    const mb = p.mailbox || 'me';
    switch (method) {
      case 'status': return { account: 'ana@orion.com' };
      case 'search': {
        let xs = (MSGS[mb] || []).filter((x) => (!p.subject || x.subject.toLowerCase().includes(p.subject.toLowerCase())) && (!p.since || x.received >= p.since)
          && (!p.folder || p.folder === 'all' || x.folder === p.folder));
        xs = [...xs].sort((a, b) => b.received.localeCompare(a.received));
        const off = p.offset || 0, lim = p.limit || 50;
        return { items: xs.slice(off, off + lim), total: xs.length, more: off + lim < xs.length };
      }
      case 'get_bodies': return p.ids.map((id) => ({ id, body: BODIES[id] || '' }));
      case 'get_message': { const x = all().find((m) => m.id === p.id); return { ...x, body: BODIES[x.id] }; }
      case 'get_mime': { const x = all().find((m) => m.id === p.id); return { b64: eml(x).toString('base64') }; }
      default: throw new Error(`falso: ${method}`);
    }
  },
};

await t('listThreads: repasse diário vira rotina, lembrete repassado fica, massa some (menos com assunto de ação), conversa em 2 caixas junta', async () => {
  const r = await listThreads(bridge, { mailboxes: ['me', 'grupo@orion.com'], since: '2026-11-01', deadlines: false, include_automated: true, limit: 100 });
  const by = (s) => r.itens.find((x) => x.assunto.includes(s));
  assert.equal(by('Rentabilidade').status, 'automatico');
  assert.equal(by('Rentabilidade').motivo, 'rotina');
  assert.equal(by('Rentabilidade').encaminhado, true);
  assert.equal(by('LEMBRETE CORRETORA').status, 'aguardando_nossa_resposta');
  assert.equal(by('Servidores').status, 'automatico');
  assert.equal(by('Servidores').motivo, 'envio em massa');
  assert.equal(by('formulário').status, 'aguardando_nossa_resposta');
  const fat = r.itens.filter((x) => x.assunto === 'SUA FATURA TEL');
  assert.equal(fat.length, 3);
  assert.ok(fat.every((x) => x.status === 'aguardando_nossa_resposta' && x.cobranca && !x.motivo), JSON.stringify(fat));
  assert.equal(by('Conta digital').status, 'aguardando_nossa_resposta');
  assert.equal(by('Conta digital').cobranca, true);
  assert.equal(by('payment has been processed').status, 'automatico');   // recibo continua escondido
  const kyc = r.itens.filter((x) => x.assunto === 'KYC Belmar');
  assert.equal(kyc.length, 1);
  assert.equal(kyc[0].mensagens, 1);
  assert.deepEqual(kyc[0].caixas.sort(), ['caixa principal', 'grupo@orion.com']);
  const r2 = await listThreads(bridge, { mailboxes: ['me'], since: '2026-11-01', deadlines: false });
  assert.equal(r2.ocultas_automaticas['envio em massa'], 1);
  assert.equal(r2.ocultas_automaticas.rotina, 3);
});

let browser = null;
try { browser = findBrowser(); } catch { /* sem navegador */ }
if (browser) {
  const dir = mkdtempSync(join(tmpdir(), 'owmcp-v11-rel-'));
  try {
    await t('relatório salva pendencias.json; update mostra mensagem nova, resposta pelos Itens Enviados e conversa nova; apply gera de novo', async () => {
      const items = [
        { titulo: 'Auditoria 2026', criticidade: 'alta', categoria: 'Regulatório', thread_id: L('aud1'), mailbox: 'grupo@orion.com', resumo: 'QZW pede reunião.' },
        { titulo: 'KYC Belmar', criticidade: 'media', thread_id: L('hs1g'), mailbox: 'grupo@orion.com' },
      ];
      const r1 = await buildPendencias(bridge, { title: 'Pend', as_of: '2026-12-04', owner: 'Ana', output_dir: dir, items });
      assert.ok(existsSync(join(dir, SPEC_FILE)));
      const { spec } = loadSpec(r1.relatorio);
      assert.equal(spec.items.length, 2);
      assert.equal(spec.items[0].refs[0].mailbox, 'grupo@orion.com');
      assert.equal(spec.estado['Auditoria 2026'].vistos.length, 1);
      // um PDF de conversa antigo e sem uso: some quando o relatório é gerado de novo
      writeFileSync(join(dir, 'conversas', '99_velho.pdf'), 'x');

      // depois do relatório: a QZW escreveu de novo no grupo, nós respondemos pela caixa principal, e chegou conversa nova
      MSGS['grupo@orion.com'].push(M('aud2', { conversation_id: 'G-AUD', subject: 'RE: Auditoria 2026', from: 'QZW <a@qzw.example>', to: 'Grupo', received: '2026-12-04T15:00:00Z', preview: 'Any update?' }));
      BODIES[L('aud2')] = 'Any update on the planning call?';
      MSGS['grupo@orion.com'].push(M('w8', { conversation_id: 'G-W8', subject: 'W-8BEN-E vencido', from: 'Corretora <ana@corretora.com>', to: 'Grupo', received: '2026-12-05T09:00:00Z', preview: 'Envie o formulário' }));
      BODIES[L('w8')] = 'Envie o W-8BEN-E atualizado.';
      // mensagem ANTIGA da conversa que o relatório não viu (corpus só tinha parte da conversa): não é novidade
      MSGS['grupo@orion.com'].push(M('aud0', { conversation_id: 'G-AUD', subject: 'Auditoria 2026', from: 'QZW <a@qzw.example>', to: 'Grupo', received: '2026-10-01T12:00:00Z', preview: 'Intro' }));
      BODIES[L('aud0')] = 'Introduction.';

      const rv = await reviewPendencias(bridge, { report: dir });
      assert.equal(rv.com_novidade, 1);
      const aud = rv.itens.find((x) => x.titulo === 'Auditoria 2026');
      assert.equal(aud.novas, 2);
      assert.equal(aud.respondemos, true);
      assert.equal(aud.ultima_resposta_nossa_por_ultimo, true);
      assert.match(aud.novidade, /1 mensagem nova \(última de QZW/);
      assert.match(aud.novidade, /respondemos em .*\(Itens Enviados\)/);
      assert.deepEqual(rv.sem_novidade, ['KYC Belmar']);
      assert.ok(rv.sugestoes.some((s) => s.assunto === 'W-8BEN-E vencido'));
      assert.ok(!rv.sugestoes.some((s) => s.assunto === 'Auditoria 2026' || s.assunto === 'KYC Belmar'));
      assert.equal(rv.regenerado, undefined);

      const ap = await reviewPendencias(bridge, { report: join(dir, SPEC_FILE), apply: true, as_of: '2026-12-05', suggest: false });
      assert.equal(ap.regenerado.itens, 2);
      assert.equal(ap.regenerado.novidades, 1);
      const files = readdirSync(join(dir, 'conversas'));
      assert.ok(!files.includes('99_velho.pdf'));
      assert.equal(files.length, 2);
      const spec2 = loadSpec(dir).spec;
      assert.equal(spec2.as_of, '2026-12-05');
      assert.equal(spec2.estado['Auditoria 2026'].vistos.length, 3);
      // sem novidade agora
      const rv2 = await reviewPendencias(bridge, { report: dir, suggest: false });
      assert.equal(rv2.com_novidade, 0);

      // items do chamador: muda o resumo, tira o KYC (resolvido) e inclui o W-8 (novo, por thread_id)
      const ap2 = await reviewPendencias(bridge, { report: dir, apply: true, suggest: false, items: [
        { titulo: 'Auditoria 2026', criticidade: 'alta', resumo: 'Reunião marcada para 10/12.' },
        { titulo: 'W-8BEN-E CORRETORA', criticidade: 'media', thread_id: L('w8'), mailbox: 'grupo@orion.com' },
      ] });
      assert.equal(ap2.regenerado.itens, 2);
      assert.equal(ap2.regenerado.conversas_em_pdf, 2);
      const spec3 = loadSpec(dir).spec;
      assert.deepEqual(spec3.items.map((x) => x.titulo), ['Auditoria 2026', 'W-8BEN-E CORRETORA']);
      assert.equal(spec3.items[0].resumo, 'Reunião marcada para 10/12.');
      assert.ok(spec3.items[0].refs?.length);

      // offline com corpus incompleto: mensagem sem MIME fica fora do PDF (aviso), o item continua com PDF e estado
      const realReq = bridge.request;
      bridge.request = async (m, p) => { if (m === 'get_mime' && p.id === L('aud0')) throw new Error('offline: este e-mail não tem o MIME no corpus'); return realReq.call(bridge, m, p); };
      const ap3 = await reviewPendencias(bridge, { report: dir, apply: true, suggest: false });
      assert.equal(ap3.regenerado.conversas_em_pdf, 2);
      assert.ok(ap3.regenerado.erros.some((e) => e.aviso && /1 mensagem/.test(e.aviso)));
      assert.equal(loadSpec(dir).spec.estado['Auditoria 2026'].vistos.length, 3);
      // conversa que não dá para ler: o estado anterior é mantido (senão tudo viraria "novo" na próxima)
      bridge.request = async (m, p) => { if (m === 'search' && (p.mailbox === 'grupo@orion.com')) throw new Error('fora do ar'); return realReq.call(bridge, m, p); };
      const ap4 = await reviewPendencias(bridge, { report: dir, apply: true, suggest: false }).finally(() => { bridge.request = realReq; });
      assert.ok(ap4.regenerado.erros.some((e) => e.erro && e.titulo === 'Auditoria 2026'));
      assert.equal(loadSpec(dir).spec.estado['Auditoria 2026']?.vistos.length, 3);
      assert.equal((await reviewPendencias(bridge, { report: dir, suggest: false })).com_novidade, 0);
    });
  } finally { rmSync(dir, { recursive: true, force: true }); }
} else console.log('(sem Edge/Chrome: relatório não testado)');

await t('loadSpec: relatório sem pendencias.json dá erro claro', () => {
  const d = mkdtempSync(join(tmpdir(), 'owmcp-v11-x-'));
  try { assert.throws(() => loadSpec(d), /pendencias\.json/); } finally { rmSync(d, { recursive: true, force: true }); }
});

rmSync(HOME, { recursive: true, force: true });
console.log(`v11: ${n} grupos ok`);
