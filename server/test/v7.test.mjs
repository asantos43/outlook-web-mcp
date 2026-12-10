// v0.7: find_bills entende cobranças sem boleto (tipo, valores, vencimentos, resumo, ação), alertas (valor repetido,
// CNPJ divergente, cobrança antiga, já pago) e gera o pacote de contas a pagar (Word, Excel com hiperlinks, zip).
import { existsSync, mkdtempSync, readdirSync, readFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { execFileSync } from 'node:child_process';
import assert from 'node:assert/strict';

const home = mkdtempSync(join(tmpdir(), 'owm7-'));
process.env.OUTLOOK_WEB_MCP_HOME = home;
const h = await import('../src/billsinfo.js');
const { findBills } = await import('../src/bills.js');
const { buildBillsPackage, supplierName } = await import('../src/billspack.js');
const { findPython } = await import('../src/report.js');
let n = 0; const ok = (name) => { n++; console.log('ok', name); };

// ---------- valores, vencimentos, tipos ----------
{
  const v = h.findAmounts('Saldo em aberto USD 640.00. Total R$ 1.234,56; mensalidade R$ 2.222,00 e de novo R$ 2.222,00. Balance 4,200.00 USD');
  // rótulo de saldo/total primeiro, depois a ordem do texto
  assert.deepEqual(v.map((x) => [x.moeda, x.valor]), [['USD', 640], ['BRL', 1234.56], ['USD', 4200], ['BRL', 2222]]);
  assert.equal(v[0].contexto, 'Saldo em aberto');
  assert.equal(v[3].contexto, 'mensalidade');
  assert.deepEqual(h.findDueDates('Data de vencimento: 20/11/2026. Due Date: 15-Feb-2025. vence em 2026-12-07'), ['2026-11-20', '2025-02-15', '2026-12-07']);
  const c = (subject, from, body, docs = '') => h.classify({ subject, from, body, docsText: docs, amounts: h.findAmounts(`${body}\n${docs}`), dues: h.findDueDates(`${body}\n${docs}`) });
  assert.equal(c('Your payment has been processed', 'no_reply@am.omega.com', 'Thank you. Your payment has been processed. Amount USD 120.00'), 'pago');
  assert.equal(c('NFS-e emitida 1111', 'nfe@prefeitura.exemplo.gov.br', 'Foi emitida a nota fiscal de serviços eletrônica nº 1111'), 'nota_fiscal');
  assert.equal(c('Contribuição associativa em aberto', 'support@assomef.zendesk.com', 'Constam em aberto as mensalidades de R$ 2.222,00'), 'cobranca');
  assert.equal(c('nf armazenagem', 'contato@deposito.com.br', 'Segue a NF.', 'NFS-e 1111 Valor R$ 400,00 Vencimento: 20/11/2026'), 'cobranca');
  assert.equal(c('Renove sua assinatura', 'lia@revista.com', 'Oferta especial: renove já com desconto exclusivo'), 'propaganda');
  assert.equal(c('Comunicado importante', 'comunicado@rdx.net.br', 'O faturamento de dezembro será antecipado para 10/12'), 'aviso');
  assert.equal(c('Seu cartão está expirando', 'comunicado@jornal.com.br', 'O cartão de crédito da assinatura está prestes a expirar'), 'aviso');
  assert.equal(c('Outstanding invoice 9000000001', 'credit@delta.com', 'The invoice below is overdue. Amount USD 4,200.00, due date 15/02/2025'), 'cobranca');
  ok('valores (R$/USD com rótulo), vencimentos e tipo do e-mail');

  const r = h.summarizeBody('Prezados, bom dia.\nSegue o aviso de cobrança https://x.y/z em anexo.\n\nDe: Fulano\nEnviado: ontem\nhistórico antigo');
  assert.equal(r, 'Segue o aviso de cobrança em anexo.');
  assert.ok(/remessa internacional/.test(h.suggestAction('cobranca', { amounts: [{ moeda: 'USD', valor: 1 }] })));
  assert.ok(/^E-MAIL SUSPEITO/.test(h.suggestAction('cobranca', { amounts: [], risco: 'alto' })));
  ok('resumo sem histórico/links/saudação e ação sugerida');
}

// ---------- formatos que já enganaram a leitura (dados fictícios) ----------
{
  const amt = (t) => h.findAmounts(t).map((x) => `${x.moeda} ${x.valor}`);
  assert.deepEqual(amt('Invoice: Nov 2026 0.42\nUSD Invoice:\nOUTSTANDING ACCOUNT BALANCE        USD $640.00'), ['USD 640']);   // Provedor X
  assert.deepEqual(amt('Faixas: Até R$ 100.000,00 | De R$ 100.000,01 até R$ 9.000.000,00 | Acima de R$ 9.000.000,01'), []);   // SINDEXEMPLO
  assert.deepEqual(amt('Prefixo No. Titulo CNPJ DT Emissao Vencimento Vlr.Titulo\nCON 10000 12.345.678/0001-95 05/11/2026 16/11/2026 2.222,00'), ['BRL 2222']);   // ASSOMEF
  assert.deepEqual(amt('Valor (R$)\n250,00\nVencimento\n20/10/2026'), ['BRL 250']);   // plataforma de cobrança
  const ftBody = 'Account Number  Account Name    Transaction  Number     Transaction Date        Due Date        Currency         Amount\n10000001        ORION CAPITAL   9000000001      17-Dec-2024     15-Feb-2025     USD                   4,200.00\n\nThank you!';
  assert.deepEqual(amt(ftBody), ['USD 4200']);   // Delta
  assert.deepEqual(h.findDueDates(ftBody), ['2025-02-15']);
  assert.deepEqual(h.findDueDates('Prefixo No. Titulo      CNPJ    DT Emissao      Vencimento      Vlr.Titulo\nCON     10000   12.345.678/0001-95      05/11/2026      16/11/2026      2222,00\nCON     55151   12.345.678/0001-95      02/10/2026      13/10/2026      2222,00'), ['2026-11-16', '2026-10-13']);   // ASSOMEF
  assert.deepEqual(amt('Vencimento      Vlr.Titulo      Historico\nCON     10000   12.345.678/0001-95      05/11/2026      16/11/2026      2222,00 CONTRIBUIÇÃO'), ['BRL 2222']);   // ASSOMEF
  assert.deepEqual(h.findDueDates('Valor (R$)\n250,00\nVencimento\n20/10/2026'), ['2026-10-20']);
  const ctx = h.findAmounts('NF 0000123 15/07/2026 R$ 1.200,45 | Total em aberto: R$ 4.100,90');
  assert.equal(ctx[0].contexto, 'Total em aberto:'); assert.equal(ctx[1].contexto, 'NF');   // números e datas saem do rótulo
  assert.equal(h.findAmounts('6 15/07/2026 R$ 654,32')[0].contexto, undefined);
  const cl = (subject, from, body) => h.classify({ subject, from, body, docsText: '', amounts: h.findAmounts(body), dues: h.findDueDates(body), ownDomains: ['orioncapital.com.br'] });
  assert.equal(cl('Re: Delta statement of account', 'nina@delta.com', 'Could you tell us the status of the overdue invoice? If it was already paid, please send the remittance advice.'), 'cobranca');
  assert.equal(cl('Re: RES: Suspensão do Contrato', 'financeiro@orioncapital.com.br', 'Obrigado'), 'interno');
  assert.equal(h.summarizeBody('________________________________\nSistema de envio automático. Em caso de dúvidas, escreva.'), 'Sistema de envio automático. Em caso de dúvidas, escreva.');
  assert.equal(h.summarizeBody('[', 320, 'OUTSTANDING ACCOUNT BALANCE USD $640.00 Payments are due within 30 days.'), 'OUTSTANDING ACCOUNT BALANCE USD $640.00 Payments are due within 30 days.');
  const prof = { token: 'orion', cnpjs: new Set(['12.345.678/0001-95']), names: {} };
  assert.equal(h.cnpjDivergences('https://nfe.cidadeexemplo.sp.gov.br/nota.aspx?CODIGO=0000&NUMDOC=\nCPF do Tomador 12.345.678/0001-95', prof).length, 0);
  assert.equal(h.cnpjDivergences('<urlQRCodePIX>x</urlQRCodePIX><autXML>< >\n12.345.678/0001-95', prof).length, 0);
  ok('formatos difíceis: USD $, faixas de tabela, valor sem moeda, Delta em aberto, resposta interna, resumo, CNPJ em URL/rótulo');
}

// ---------- golpe da contribuição sindical/assistencial (SINDEXEMPLO-SP cobrado por terceiros) ----------
{
  const { analyzeMime } = await import('../src/scan.js');
  const { entityRisk } = await import('../src/risk.js');
  const mk = (from, body) => Buffer.from([`From: ${from}`, 'Subject: Contribuição Assistencial Patronal 2031 e 2032 – SINDEXEMPLO-SP',
    'Authentication-Results: spf=pass; dkim=pass; dmarc=pass', 'Content-Type: text/plain; charset=utf-8', '', body].join('\r\n'));
  const body = 'NOTIFICAÇÃO DE COBRANÇA - CONTRIBUIÇÃO ASSISTENCIAL PATRONAL referente a 2031 e 2032 em favor do SINDEXEMPLO-SP. Entre em contato para emitir a guia.';
  const g1 = await analyzeMime(mk('Cobranças Rápidas <juridico@cobrancas.example>', body));
  assert.ok(g1.signals.some((s) => s.code === 'entity_spoof' && /SINDEXEMPLO/.test(s.msg)), JSON.stringify(g1.signals));
  const g2 = await analyzeMime(mk('Contribuição 2026 <contato@acordos.example>', body));
  assert.ok(g2.signals.some((s) => s.code === 'entity_spoof'));
  const legit = await analyzeMime(mk('SINDEXEMPLO-SP <contribuicoes@sindexemplo.org.br>', body));
  assert.ok(!legit.signals.some((s) => s.code === 'entity_spoof'), JSON.stringify(legit.signals));
  assert.equal(entityRisk('Consta em aberto a anuidade de 2026 do CRA-SP', 'craexemplo.org.br').length, 0);   // anuidade de conselho, domínio certo
  assert.equal(entityRisk('Contribuição associativa ASSOMEF em aberto', 'assomef-suporte.zendesk.com').length, 0);  // não é sindical
  ok('golpe da contribuição: SINDEXEMPLO cobrado por terceiros marcado; SINDEXEMPLO oficial, CRA e ASSOMEF sem alerta');
}

// ---------- CNPJ ----------
const GC = 'ORION CAPITAL GESTORA DE RECURSOS LTDA - CNPJ: 12.345.678/0001-95';
{
  assert.ok(h.validCnpj('12.345.678/0001-95') && !h.validCnpj('12.345.678/0001-96'));
  const prof = h.ownProfile(['orioncapital.com.br'], [{ domain: 'kappa.com.br', text: `Pagador: ${GC}` }, { domain: 'assomef.com.br', text: `Associado: ${GC}` },
    { domain: 'rapidas.com.br', text: 'À\nORION CAPITAL GESTORA DE RECURSOS LTDA.\nCNPJ: 44.555.666/0001-81' }]);
  assert.equal(prof.token, 'orion');
  assert.deepEqual([...prof.cnpjs], ['12.345.678/0001-95']);   // o CNPJ estranho só aparece num remetente: não vira "do grupo"
  const d1 = h.cnpjDivergences('À\n\nINSTITUTO BRASILEIRO DE ESTUDOS EXEMPLO - IBEX\nCNPJ: 12.345.678/0001-95\nAV EXEMPLO', prof);
  assert.ok(d1.length === 1 && /IBEX/.test(d1[0]), JSON.stringify(d1));
  const d2 = h.cnpjDivergences('À\n\nORION CAPITAL GESTORA DE RECURSOS LTDA.\nCNPJ: 44.555.666/0001-81\nR EXEMPLO', prof);
  assert.ok(d2.length === 1 && /44\.555\.666/.test(d2[0]), JSON.stringify(d2));
  assert.equal(h.cnpjDivergences(`Tomador: ${GC}\nPrestador: NIMBUS LTDA CNPJ 98.765.432/0001-98`, prof).length, 0);
  assert.equal(h.ownProfile(['orioncapital.com.br'], [], ['12345678000195']).cnpjs.has('12.345.678/0001-95'), true);
  // tabela Nimbus: o nome antes do 2º CNPJ é o da linha de cima; o certo é o que vem depois (assunto do NetSuite)
  const p2 = h.ownProfile(['orioncapital.com.br'], [
    { domain: 'nimbus.com.br', text: '12.345.678/0001-95 ORION CAPITAL GESTORA DE RECURSOS LTDA. 2.750,10\n98.765.432/0001-98 ORION PARTNERS HOLDING LTDA 1.650,20' },
    { domain: 'sent-via.netsuite.com', text: 'Emissão:  NFS-e (0000101) - 98.765.432/0001-98 ORION PARTNERS HOLDING LTDA' },
    { domain: 'x.com.br', text: 'ORION CAPITAL GESTORA DE RECURSOS LTDA. CNPJ 98.765.432/0001-98' }]);
  assert.equal(p2.names['98.765.432/0001-98'], 'ORION PARTNERS HOLDING LTDA');
  // nome cortado na janela de leitura / pedaço do nome conhecido: não é divergência
  const p3 = { token: 'orion', cnpjs: new Set(['11.222.333/0001-81']), names: { '11.222.333/0001-81': 'ORION ASSOCIADOS E PARTICIPACOES LTDA.' } };
  assert.deepEqual(h.cnpjDivergences('x'.repeat(200) + ' ORION ASSOCIADOS E PARTICIPACOES LTDA. CNPJ 11.222.333/0001-81', p3), []);
  assert.deepEqual(h.cnpjDivergences('S E PARTICIPACOES LTDA. 11.222.333/0001-81', p3), []);
  assert.deepEqual(h.cnpjDivergences('Tomador: OUTRA EMPRESA LTDA 11.222.333/0001-81', p3).length, 1);   // troca real continua sendo apontada
  ok('CNPJ: empresas do grupo aprendidas, razão social e CNPJ divergentes, nota normal sem alerta');
}

// ---------- find_bills de ponta a ponta + pacote ----------
const mod10 = (s) => { let sum = 0, w = 2; for (let i = s.length - 1; i >= 0; i--) { const p = +s[i] * w; sum += p > 9 ? Math.floor(p / 10) + (p % 10) : p; w = w === 2 ? 1 : 2; } return (10 - (sum % 10)) % 10; };
const mod11 = (s) => { let sum = 0, w = 2; for (let i = s.length - 1; i >= 0; i--) { sum += +s[i] * w; w = w === 9 ? 2 : w + 1; } const d = 11 - (sum % 11); return d === 0 || d === 10 || d === 11 ? 1 : d; };
const linha = (free, valor) => {
  const fator = '1500', k = mod11('2379' + fator + valor + free);
  const f1 = '2379' + free.slice(0, 5), f2 = free.slice(5, 15), f3 = free.slice(15, 25);
  return `${f1}${mod10(f1)}${f2}${mod10(f2)}${f3}${mod10(f3)}${k}${fator}${valor}`;
};
const L1 = linha('1234567890123456789012345', '0000275010');
const mime = (from, subject, body, atts = []) => Buffer.from([`From: ${from}`, `Subject: ${subject}`, 'MIME-Version: 1.0', 'Content-Type: multipart/mixed; boundary="b"', '',
  '--b', 'Content-Type: text/plain; charset=utf-8', '', body,
  ...atts.flatMap(([name, txt]) => ['--b', `Content-Type: text/plain; name="${name}"`, `Content-Disposition: attachment; filename="${name}"`, '', txt]), '--b--', ''].join('\r\n'));
const mails = {
  bol: { from: 'Nimbus <system@sent-via.netsuite.com>', subject: 'Emissão NFS-e 0000105', atts: [['boleto.txt', `Pagador: ${GC}\nLinha digitável ${L1}`], ['NFS-e_0000105.txt', `Tomador: ${GC}\nValor R$ 2.750,10`]],
    body: 'Prezados, segue a NFS-e e o boleto referentes aos serviços de novembro.' },
  out: { from: 'Cobrança Nimbus <cobranca@nimbus.com.br>', subject: 'RES: Suspensão do Contrato', atts: [['aviso.txt', 'Aviso de cobrança\nNF 0000099 R$ 2.750,10 vencida em 26/10/2026']],
    body: 'Prezados, as notas de outubro seguem em aberto. Vencimento: 26/10/2026. Total R$ 2.750,10.\n\nDe: Financeiro\nEnviado: ontem\nhistórico' },
  anb: { from: 'ASSOMEF <support@assomef-suporte.zendesk.com>', subject: 'Contribuição associativa em aberto', atts: [],
    body: `Associado: ${GC}\nConstam em aberto 3 mensalidades de R$ 2.222,00 com vencimento em 16/11/2026.` },
  ses: { from: 'Rápidas <juridico@cobrancas.example>', subject: 'Contribuição Assistencial Patronal 2031 e 2032', atts: [],
    body: 'São Paulo, 24 de novembro de 2026.\n\nÀ\n\nINSTITUTO BRASILEIRO DE ESTUDOS EXEMPLO - IBEX\nCNPJ: 12.345.678/0001-95\nAV EXEMPLO\n\nNOTIFICAÇÃO DE COBRANÇA da contribuição em atraso.' },
  ft: { from: 'Delta <credit@delta.com>', subject: 'Overdue invoice 9000000001', atts: [], body: 'Invoice 9000000001 is overdue: USD 4,200.00, due date 15/02/2025. Please send the remittance advice.' },
  paid: { from: 'Omega <no_reply@am.omega.com>', subject: 'Your payment has been processed', atts: [], body: 'Your payment has been processed. Amount: USD 120.00' },
  nf: { from: 'Prefeitura <nfe@prefeitura.exemplo.gov.br>', subject: 'NFS-e emitida nº 1000', atts: [], body: 'Foi emitida a nota fiscal eletrônica nº 1000 contra o tomador.' },
  ad: { from: 'A Revista <lia@revista.com>', subject: 'Renove sua assinatura: fatura especial', atts: [], body: 'Oferta especial: renove já com desconto exclusivo.' },
};
const bridge = { async request(method, p) {
  if (method === 'status') return { account: 'eu@orioncapital.com.br' };
  if (method === 'resolve_folders') return [{ ref: { Id: 'inbox' }, label: 'inbox' }];
  if (method === 'find_page') return { items: Object.entries(mails).map(([id, x], i) => ({ id, from: x.from, subject: x.subject, preview: 'fatura', received: new Date(Date.now() - i * 864e5).toISOString(), has_attachments: x.atts.length > 0 })), last: true };
  if (method === 'get_bodies') return [{ id: p.ids[0], body: mails[p.ids[0]].body }];
  if (method === 'get_mime') { const x = mails[p.id]; return { b64: mime(x.from, x.subject, x.body, x.atts).toString('base64') }; }
  if (method === 'search') return { items: [], total: 0 };
  throw new Error(`inesperado ${method}`);
} };
{
  const root = join(home, 'Contas_teste');
  const r = await findBills(bridge, { since: '2020-01-01', dir: join(root, 'anexos_por_email'), security: false });
  assert.equal(r.boletos.length, 1);
  const b = r.boletos[0];
  assert.equal(b.valor, 2750.1);
  assert.ok(b.documentos?.length === 1 && /NFS-e/.test(b.documentos[0]), JSON.stringify(b));
  assert.ok(/serviços de novembro/.test(b.resumo));
  const tipo = (id) => [...r.sem_boleto, ...r.informativos].find((g) => g.id === id)?.tipo;
  assert.deepEqual(['out', 'anb', 'ses', 'ft', 'paid', 'nf', 'ad'].map(tipo), ['cobranca', 'cobranca', 'cobranca', 'cobranca', 'pago', 'nota_fiscal', 'propaganda']);
  assert.deepEqual(r.sem_boleto.map((g) => g.id).sort(), ['anb', 'ft', 'out', 'ses']);
  const anb = r.sem_boleto.find((g) => g.id === 'anb');
  assert.equal(anb.valores[0].valor, 2222); assert.deepEqual(anb.vencimentos, ['2026-11-16']);
  assert.ok(/pedir o boleto/.test(anb.acao));
  const out = r.sem_boleto.find((g) => g.id === 'out');
  assert.ok(!/histórico/.test(out.resumo), out.resumo);
  const al = (t) => r.alertas.filter((a) => a.tipo === t);
  assert.ok(al('valor_repetido').some((a) => a.email_id === 'out' && /2\.750,10/.test(a.texto)), JSON.stringify(r.alertas));
  assert.ok(al('cnpj_divergente').some((a) => a.email_id === 'ses' && /IBEX/.test(a.texto)), JSON.stringify(r.alertas));
  assert.ok(al('cobranca_antiga').some((a) => a.email_id === 'ft'), JSON.stringify(r.alertas));
  assert.equal(r.alertas[0].gravidade, 'alta');
  // CNPJ trocado sobe o risco do e-mail mesmo com a verificação de segurança desligada
  const ses = r.sem_boleto.find((g) => g.id === 'ses');
  assert.equal(ses.risco, 'médio'); assert.ok(/^E-MAIL SUSPEITO/.test(ses.acao), ses.acao);
  assert.deepEqual(r.empresas_do_grupo.map((x) => x.cnpj), ['12.345.678/0001-95']);
  ok('find_bills: boleto com documentos e resumo, cobranças sem boleto classificadas, informativos separados, alertas');

  if (findPython()) {
    const p = await buildBillsPackage(r, root);
    assert.ok(p.zip?.path && existsSync(p.zip.path), JSON.stringify(p));
    assert.equal(p.boletos, 1);
    assert.ok(/^01_venc-.*_Nimbus_R\$2\.750,10\.txt$/.test(readdirSync(join(root, 'boletos'))[0]));
    assert.ok(existsSync(join(root, 'documentos', 'Nimbus', '01_NFS-e_0000105.txt')));
    assert.ok(readdirSync(join(root, 'documentos')).includes('Cobrança Nimbus'), readdirSync(join(root, 'documentos')).join(','));
    // Word: abre como zip, todo link aponta para um arquivo que existe
    const py = findPython();
    const chk = execFileSync(py, ['-I', '-c', `
import zipfile, re, os, sys, urllib.parse
root = sys.argv[1]
z = zipfile.ZipFile(os.path.join(root, '01_Resumo_contas_a_pagar.docx'))
rels = z.read('word/_rels/document.xml.rels').decode()
doc = z.read('word/document.xml').decode()
t = [urllib.parse.unquote(x) for x in re.findall(r'Target="([^"]+)" TargetMode="External"', rels)]
bad = [x for x in t if not os.path.exists(os.path.join(root, x))]
x = zipfile.ZipFile(os.path.join(root, '02_Contas_a_pagar_detalhado.xlsx'))
s1 = x.read('xl/worksheets/sheet1.xml').decode()
print(len(t), len(bad), 'Pontos de aten' in doc, 'IBEX' in doc, 'HYPERLINK(' in s1, len(x.namelist()))
`, root], { encoding: 'utf8' }).trim().split(' ');
    assert.ok(+chk[0] >= 3, chk.join(' ')); assert.equal(chk[1], '0'); assert.equal(chk[2], 'True'); assert.equal(chk[3], 'True'); assert.equal(chk[4], 'True');
    ok('pacote: boletos renomeados, documentos por fornecedor, Word com links válidos, Excel com HYPERLINK, zip');
  } else console.log('(sem Python: teste do pacote pulado)');
  assert.equal(supplierName('noreplycobranca <noreplycobranca@kappa.com.br>'), 'Kappa');
  assert.equal(supplierName('no-reply <no-reply@kappa.com.br>'), 'Kappa');
  assert.equal(supplierName('ZETA_AVISOS@ZETA.COM.BR'), 'Zeta');
  assert.equal(supplierName('JOAO SILVA TESTE (joaoteste@nimbus.com.br) <system@sent-via.netsuite.com>'), 'Nimbus');
  assert.equal(h.findAmounts('Interest 8.88 USD\nOUTSTANDING ACCOUNT BALANCE        USD $640.00')[0].valor, 640);   // Provedor X: saldo primeiro
  ok('nome do fornecedor a partir do remetente');
}

console.log(`\nTUDO OK (${n} grupos)`);
