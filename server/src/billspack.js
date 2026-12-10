// Pacote de contas a pagar (find_bills com package): pasta + .zip com
//   boletos\            boletos em PDF renomeados (nº, vencimento, fornecedor, valor)
//   documentos\<forn>\  notas fiscais, avisos de cobrança, invoices (anexos que não são o boleto)
//   anexos_por_email\   todos os anexos originais, uma pasta por e-mail
//   01_Resumo_contas_a_pagar.docx   resumo, pontos de atenção, cada conta (remetente, conteúdo, links para os arquivos)
//   02_Contas_a_pagar_detalhado.xlsx  boletos, cobranças sem boleto, informativos, alertas, arquivos (hiperlinks)
// Links relativos: funcionam com a pasta extraída do zip em qualquer lugar.
import { copyFileSync, existsSync, mkdirSync, rmSync, statSync } from 'node:fs';
import { basename, extname, join, relative } from 'node:path';
import { safeName } from './files.js';
import { writeDocx, writeXlsx, zipDir } from './report.js';

const brl = (v) => (v == null ? '' : Number(v).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }));
const dbr = (d) => (d ? String(d).slice(0, 10).split('-').reverse().join('/') : '—');
const money = (v) => `${v.moeda === 'USD' ? 'USD' : 'R$'} ${brl(v.valor)}`;
const GENERIC = /no-?reply|n[aã]o-?responda|^(system|sistema|financeiro|cobran[cç]a\d*|faturamento|billing|invoice|contato|atendimento|suporte|support|info|comunicado|nfe|nfse|boleto|notifica\w*|[\w.]+_informa)$/i;

export function supplierName(from) {
  const s = String(from || '');
  const name = s.replace(/<[^>]*>/, '').replace(/["']/g, '').trim();
  let addr = (s.match(/<([^>]+)>/)?.[1] || s).trim().toLowerCase();
  // plataforma de envio em nome do fornecedor: "JOAO (joaoteste@nimbus.com.br) <system@sent-via.netsuite.com>" → Nimbus
  const inner = name.match(/[\w.+-]+@[\w-]+(\.[\w-]+)+/)?.[0];
  if (inner && inner.toLowerCase() !== addr) return supplierName(inner);
  if (name && !name.includes('@') && !GENERIC.test(name.replace(/\s+/g, ''))) return safeName(name.replace(/\s*\(.*?\)\s*/g, ' '), 40);
  const dom = (addr.split('@')[1] || addr).split('.');
  const label = dom.find((p) => !/^(mail|email|e|br|com|org|net|gov|sp|cliente|billing|sent-via|am|news)$/.test(p) && p.length > 1) || dom[0] || 'Fornecedor';
  return label.charAt(0).toUpperCase() + label.slice(1);
}

export async function buildBillsPackage(r, root, { zip = true } = {}) {
  const relp = (p) => relative(root, p);                       // Windows: com "\" (Word e Excel aceitam)
  const link = (p, label) => ({ text: label || basename(p), link: relp(p).replace(/\\/g, '/'), size: 18 });
  for (const d of ['boletos', 'documentos']) rmSync(join(root, d), { recursive: true, force: true });
  // mesmo nome de arquivo vindo de e-mails diferentes (ex. FATURA.PDF): "nome (2).pdf"
  const copy = (from, to) => {
    mkdirSync(join(to, '..'), { recursive: true });
    const ext = extname(to), base = to.slice(0, to.length - ext.length);
    let p = to;
    for (let i = 2; existsSync(p); i++) { if (statSync(p).size === statSync(from).size) return p; p = `${base} (${i})${ext}`; }
    copyFileSync(from, p);
    return p;
  };

  // 1) boletos e documentos
  const bol = r.boletos.map((b, i) => {
    const n = String(i + 1).padStart(2, '0'), forn = supplierName(b.remetente || b.beneficiario_email);
    const out = { ...b, n, forn };
    if (b.arquivo && existsSync(b.arquivo)) {
      out.file = copy(b.arquivo, join(root, 'boletos', safeName(`${n}_venc-${b.vencimento || 'sem-data'}_${forn}_R$${brl(b.valor)}${extname(b.arquivo) || '.pdf'}`, 120)));
    }
    out.docs = (b.documentos || []).filter(existsSync).map((f) => copy(f, join(root, 'documentos', forn, safeName(`${n}_${basename(f)}`, 120))));
    return out;
  });
  const groups = (r._groups || []);
  const cob = groups.filter((g) => g.tipo === 'cobranca' || g.tipo === 'outro').map((g) => {
    const forn = supplierName(g.from || g.de);
    return { ...g, forn, valores: g.valores, docs: (g.arquivos || []).filter(existsSync).map((f) => copy(f, join(root, 'documentos', forn, basename(f)))) };
  });
  const info = groups.filter((g) => !(g.tipo === 'cobranca' || g.tipo === 'outro')).map((g) => ({ ...g, forn: supplierName(g.from || g.de) }));

  // 2) Word
  const TIPO = { nota_fiscal: 'Nota fiscal', aviso: 'Aviso', pago: 'Pagamento confirmado', propaganda: 'Propaganda', interno: 'Mensagem interna', cobranca: 'Cobrança', outro: 'Outro' };
  const res = r.resumo;
  // no resumo, só o valor principal (o 1º, que já vem com rótulo de saldo/total na frente) de cada cobrança em dólar
  const usd = cob.map((g) => (g.valores || []).find((v) => v.moeda === 'USD')).filter(Boolean);
  const blocks = [
    { type: 'h1', text: '1. Resumo' },
    { type: 'table', columns: [{ title: 'Grupo', width: 4200 }, { title: 'Valor', width: 1700, align: 'right' }, { title: 'Observação', width: 3738 }], rows: [
      [`Boletos com linha digitável (${res.boletos})`, `R$ ${brl(res.total)}`, 'Linha digitável lida e conferida (dígitos verificadores)'],
      [`   Vencidos (${res.vencidos.n})`, `R$ ${brl(res.vencidos.total)}`, ''],
      [`   A vencer (${res.a_vencer.n})`, `R$ ${brl(res.a_vencer.total)}`, ''],
      ...(res.suspeitos ? [[`   De e-mails suspeitos (${res.suspeitos.n})`, `R$ ${brl(res.suspeitos.total)}`, 'Confirmar com o fornecedor antes de pagar']] : []),
      [`Cobranças sem boleto (${cob.length})`, 'ver seção 3', usd.length ? `Inclui cobranças em dólar (${usd.map(money).join(', ')})` : 'Valores achados no texto, na seção 3'],
      [`Informativos (${info.length})`, '—', 'Notas fiscais, avisos, confirmações de pagamento, propaganda'],
    ] },
  ];
  if (r.seguranca) {
    const s = r.seguranca, def = typeof s.defender === 'object' ? `; ${s.defender.arquivos ?? 0} anexos passaram pelo Microsoft Defender (${s.defender.ameacas ?? 0} ameaça(s))` : '';
    blocks.push({ type: 'p', runs: [{ text: 'Segurança: ', bold: true }, { text: `${s.verificados} e-mails verificados contra phishing, spam e malware${def}. Suspeitos: ${s.alto} alto, ${s.medio} médio. Confira sempre o beneficiário no PDF antes de pagar.` }] });
  }
  blocks.push({ type: 'h2', text: 'Pontos de atenção' });
  if (r.alertas?.length) blocks.push({ type: 'numbered', items: r.alertas.map((a) => [{ text: `${{ valor_repetido: 'Valor repetido', cnpj_divergente: 'CNPJ / razão social', cobranca_antiga: 'Cobrança antiga', possivelmente_pago: 'Possivelmente já pago', possivelmente_nao_solicitada: 'Possivelmente não solicitada' }[a.tipo] || a.tipo}: `, bold: true }, { text: a.texto }]) });
  else blocks.push({ type: 'p', runs: 'Nenhum alerta automático.' });
  const vencidosForn = [...new Set(bol.filter((b) => b.situacao === 'vencido').map((b) => b.forn))];
  blocks.push({ type: 'bullets', items: [
    ...(vencidosForn.length ? [[{ text: 'Vencidos: ', bold: true }, { text: `${res.vencidos.n} boleto(s) de ${vencidosForn.join(', ')}. Boletos vencidos costumam poder ser atualizados no site do banco emissor.` }]] : []),
    ...(r.seguranca?.suspeitos?.length ? [[{ text: 'Suspeitos: ', bold: true }, { text: r.seguranca.suspeitos.map((m) => `${m.de} – "${m.assunto}" (${m.nivel})`).join('; ') }]] : []),
    [{ text: 'Antes de pagar: ', bold: true }, { text: 'os e-mails só dizem o que está sendo cobrado. Confira no banco o que já foi quitado.' }],
  ] });
  blocks.push({ type: 'p', note: true, runs: 'Pontos de atenção gerados automaticamente a partir do texto dos e-mails e anexos: servem para chamar a atenção, confira cada um.' });

  blocks.push({ type: 'h1', text: '2. Boletos (ordem de vencimento)', page_break: true });
  if (bol.length) {
    blocks.push({ type: 'table', columns: [{ title: 'Nº', width: 480 }, { title: 'Vencimento', width: 1100 }, { title: 'Fornecedor', width: 1800 }, { title: 'Valor', width: 1300, align: 'right' },
      { title: 'Situação', width: 1100 }, { title: 'Arquivo', width: 3858 }],
    rows: bol.map((b) => [b.n, dbr(b.vencimento), b.forn, `R$ ${brl(b.valor)}`, b.situacao + (b.risco ? ' – SUSPEITO' : ''), b.file ? [link(b.file)] : 'no corpo do e-mail']),
    row_fills: bol.map((b) => (b.risco ? 'FFF2CC' : b.situacao === 'vencido' ? 'FDECEA' : null)) });
    for (const b of bol) {
      blocks.push({ type: 'h2', text: `${b.n}. ${b.forn} – R$ ${brl(b.valor)} – venc. ${dbr(b.vencimento)} (${b.situacao})` });
      blocks.push({ type: 'kv', items: [
        ['Remetente', b.remetente || b.beneficiario_email], ['Assunto', b.assunto || ''],
        ['Recebido', `${dbr(b.recebido)}${b.lembretes ? ` (${b.lembretes} e-mails sobre o mesmo boleto)` : ''}`], ['Banco', b.banco || ''],
        ['Linha digitável', b.linha_digitavel || ''],
        ...(b.resumo ? [['Conteúdo', b.resumo]] : []),
        ...(b.risco ? [['RISCO', [{ text: `${b.risco.nivel.toUpperCase()}: ${b.risco.motivos.join('; ')}. ${b.alerta}`, bold: true, color: 'C00000' }]]] : []),
        ['Boleto', b.file ? [link(b.file, relp(b.file))] : 'linha digitável no corpo do e-mail'],
        ...(b.docs.length ? [['Documentos', b.docs.flatMap((f, i) => [...(i ? [{ text: '  ·  ' }] : []), link(f)])]] : []),
      ] });
    }
  } else blocks.push({ type: 'p', runs: 'Nenhum boleto encontrado no período.' });

  blocks.push({ type: 'h1', text: '3. Cobranças sem boleto no e-mail', page_break: true });
  blocks.push({ type: 'p', note: true, runs: 'Pedem uma ação antes do pagamento: pedir o boleto, pagar pelo portal ou por remessa, ou confirmar se a cobrança é devida. Valores e vencimentos foram lidos do texto do e-mail e dos anexos.' });
  if (cob.length) {
    blocks.push({ type: 'table', columns: [{ title: 'Fornecedor', width: 2000 }, { title: 'Valores no texto', width: 2000 }, { title: 'Vencimento', width: 1100 }, { title: 'O que fazer', width: 4538 }],
      rows: cob.map((g) => [g.forn, (g.valores || []).map(money).join('; ') || 'não informado', g.vencimentos?.length ? g.vencimentos.map(dbr).join(', ') : '—', g.acao]),
      row_fills: cob.map((g) => (g.risco ? 'FFF2CC' : null)) });
    for (const g of cob) {
      blocks.push({ type: 'h2', text: `${g.forn} – ${g.assunto || '(sem assunto)'}` });
      blocks.push({ type: 'kv', items: [
        ['Remetente', g.de], ['Recebido', `${dbr(g.recebido)}${g.n ? ` (${g.n} e-mails)` : ''}`],
        ...(g.valores?.length ? [['Valores', g.valores.map((v) => `${money(v)}${v.contexto ? ` (${v.contexto})` : ''}`).join('; ')]] : []),
        ...(g.vencimentos?.length ? [['Vencimentos', g.vencimentos.map(dbr).join(', ')]] : []),
        ...(g.resumo ? [['Conteúdo', g.resumo]] : []),
        ['O que fazer', g.risco ? [{ text: g.acao, bold: true, color: 'C00000' }] : g.acao],
        ...(g.docs.length ? [['Documentos', g.docs.flatMap((f, i) => [...(i ? [{ text: '  ·  ' }] : []), link(f)])]] : []),
      ] });
    }
  } else blocks.push({ type: 'p', runs: 'Nenhuma.' });

  blocks.push({ type: 'h1', text: '4. Informativos (sem pagamento agora)' });
  if (info.length) for (const g of info) {
    blocks.push({ type: 'p', runs: [{ text: `${TIPO[g.tipo] || g.tipo} – ${g.forn}`, bold: true }, { text: `  (${dbr(g.recebido)}; ${g.de}${g.n ? `; ${g.n} e-mails` : ''})`, size: 18, color: '595959' }] });
    blocks.push({ type: 'p', runs: `${g.assunto || ''}${g.resumo ? ` – ${g.resumo}` : ''}` });
  } else blocks.push({ type: 'p', runs: 'Nenhum.' });

  blocks.push({ type: 'h1', text: '5. Arquivos deste pacote' });
  blocks.push({ type: 'bullets', items: [
    [{ text: 'boletos\\', bold: true }, { text: ` – ${bol.filter((b) => b.file).length} boleto(s) em PDF, numerados como na seção 2` }],
    [{ text: 'documentos\\', bold: true }, { text: ' – notas fiscais, avisos de cobrança, invoices e extratos, por fornecedor' }],
    [{ text: 'anexos_por_email\\', bold: true }, { text: ' – todos os anexos originais, numa pasta por e-mail (data + assunto)' }],
    [{ text: '02_Contas_a_pagar_detalhado.xlsx', bold: true }, { text: ' – planilha com todas as contas, linhas digitáveis, totais, alertas e links para os arquivos' }],
  ] });
  blocks.push({ type: 'p', note: true, runs: 'Os links são relativos: funcionam com este documento dentro da pasta extraída do zip.' });

  const caixas = r.caixas.join(', ');
  const docx = await writeDocx({ title: 'Contas a pagar', subtitle: `${caixas} · e-mails de ${dbr(r.periodo.since)} a ${dbr(r.periodo.until)} · gerado em ${dbr(new Date().toISOString())}`,
    footer: `Contas a pagar – ${caixas}`, blocks }, join(root, '01_Resumo_contas_a_pagar.docx'));

  // 3) Excel (hiperlinks relativos à pasta da planilha)
  const xl = (p, label) => (p ? `${relp(p)}|${label || basename(p)}` : '');
  const folderOf = (forn, files) => (files.length ? `${relp(join(root, 'documentos', forn))}|documentos\\${forn}` : '');
  const allFiles = [...bol.filter((b) => b.file).map((b) => ['Boleto', b.forn, b.file]), ...bol.flatMap((b) => b.docs.map((f) => ['Documento do boleto', b.forn, f])),
    ...cob.flatMap((g) => g.docs.map((f) => ['Cobrança sem boleto', g.forn, f]))];
  const xlsx = await writeXlsx({ sheets: [
    { name: 'Boletos', columns: [{ title: 'Nº', type: 'int', width: 5 }, { title: 'Vencimento', type: 'date', width: 12 }, { title: 'Situação', width: 12 }, { title: 'Fornecedor', width: 22 },
      { title: 'Valor', type: 'money', width: 14 }, { title: 'Banco', width: 16 }, { title: 'Remetente', width: 40 }, { title: 'Assunto', width: 45 }, { title: 'Recebido', type: 'date', width: 12 },
      { title: 'E-mails', type: 'int', width: 8 }, { title: 'Linha digitável', width: 56 }, { title: 'Boleto', type: 'link', width: 45 }, { title: 'Documentos', type: 'link', width: 30 },
      { title: 'Conteúdo', width: 90 }, { title: 'Risco', width: 60 }],
    rows: bol.map((b) => [Number(b.n), b.vencimento, b.situacao, b.forn, b.valor, b.banco, b.remetente || b.beneficiario_email, b.assunto, b.recebido, b.lembretes || 1, b.linha_digitavel,
      xl(b.file), folderOf(b.forn, b.docs), b.resumo || '', b.risco ? `${b.risco.nivel.toUpperCase()}: ${b.risco.motivos.join('; ')}` : '']),
    totals: { Valor: 'sum' } },
    { name: 'Sem boleto', columns: [{ title: 'Fornecedor', width: 22 }, { title: 'Remetente', width: 40 }, { title: 'Assunto', width: 50 }, { title: 'Recebido', type: 'date', width: 12 },
      { title: 'E-mails', type: 'int', width: 8 }, { title: 'Moeda', width: 7 }, { title: 'Valor (1º no texto)', type: 'number', width: 14 }, { title: 'Valores no texto', width: 45 },
      { title: 'Vencimento', type: 'date', width: 12 }, { title: 'O que fazer', width: 70 }, { title: 'Conteúdo', width: 90 }, { title: 'Documentos', type: 'link', width: 30 }, { title: 'Risco', width: 10 }],
    rows: cob.map((g) => [g.forn, g.de, g.assunto, g.recebido, g.n || 1, g.valores?.[0]?.moeda || '', g.valores?.[0]?.valor ?? null, (g.valores || []).map((v) => `${money(v)}${v.contexto ? ` (${v.contexto})` : ''}`).join('; '),
      g.vencimentos?.[0] || null, g.acao, g.resumo || '', folderOf(g.forn, g.docs), g.risco || '']) },
    { name: 'Informativos', columns: [{ title: 'Tipo', width: 20 }, { title: 'Fornecedor', width: 22 }, { title: 'Remetente', width: 40 }, { title: 'Assunto', width: 50 },
      { title: 'Recebido', type: 'date', width: 12 }, { title: 'E-mails', type: 'int', width: 8 }, { title: 'Conteúdo', width: 100 }],
    rows: info.map((g) => [TIPO[g.tipo] || g.tipo, g.forn, g.de, g.assunto, g.recebido, g.n || 1, g.resumo || '']) },
    { name: 'Alertas', columns: [{ title: 'Gravidade', width: 10 }, { title: 'Tipo', width: 20 }, { title: 'Alerta', width: 140 }],
      rows: (r.alertas || []).map((a) => [a.gravidade, a.tipo, a.texto]) },
    { name: 'Arquivos', columns: [{ title: 'Categoria', width: 22 }, { title: 'Fornecedor', width: 22 }, { title: 'Arquivo', type: 'link', width: 90 }],
      rows: allFiles.map(([c, f, p]) => [c, f, xl(p, relp(p))]) },
  ] }, join(root, '02_Contas_a_pagar_detalhado.xlsx'));

  let z;
  if (zip) { const o = await zipDir(root, `${root}.zip`); z = o.path ? { path: o.path, bytes: statSync(o.path).size } : { error: o.error }; }
  return { pasta: root, zip: z, word: docx.path || docx.error, excel: xlsx.path || xlsx.error,
    boletos: bol.filter((b) => b.file).length, documentos: allFiles.length - bol.filter((b) => b.file).length };
}
