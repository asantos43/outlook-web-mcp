// Contas a pagar: entende as cobranças SEM boleto e cruza os dados do levantamento.
// - tipo do e-mail (cobrança, nota fiscal, aviso, já pago, propaganda), resumo do conteúdo, valores (R$/USD) e vencimentos
//   achados no corpo e nos anexos, ação sugerida;
// - alertas: mesmo valor em boleto e em outra cobrança (duplicidade ou mês anterior em aberto), CNPJ/razão social que não
//   batem com as empresas do grupo, cobrança antiga, confirmação de pagamento de um valor ainda cobrado.
// Tudo é heurística sobre texto NÃO confiável: serve para chamar a atenção, não para decidir pagamento.
import { stripQuotes } from './quotes.js';

const norm = (s) => String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '');

// ---------------------------------------------------------------- valores e vencimentos
const parseNum = (s) => {
  const t = String(s).replace(/\s/g, '');
  const m = t.match(/^(.*?)([.,])(\d{2})$/);
  if (!m) return Number(t.replace(/[.,]/g, ''));
  return Number(`${m[1].replace(/[.,]/g, '')}.${m[3]}`);
};

// [{ moeda, valor, contexto }] distintos, na ordem em que aparecem
export function findAmounts(text, max = 8) {
  const src = String(text || '');
  const out = [];
  const add = (moeda, raw, idx) => {
    const valor = parseNum(raw);
    if (!Number.isFinite(valor) || valor <= 0 || valor > 1e8) return;
    if (out.some((x) => x.moeda === moeda && Math.abs(x.valor - valor) < 0.005)) return;
    // rótulo do valor: o trecho da mesma frase/linha logo antes dele ("Saldo em aberto", "Total da fatura"), sem números/datas
    let contexto = src.slice(Math.max(0, idx - 60), idx).replace(/\s+$/, '').split(/[\n;|]|\.\s|\d[.,]\d{2}\b|\s{3,}/).pop()
      .replace(/\b\d[\d/.:-]*\b/g, ' ').replace(/[^\p{L}\s()/:=-]/gu, ' ').replace(/\s+/g, ' ').trim().slice(-45);
    if (!/\p{L}{2}/u.test(contexto)) contexto = '';
    // faixas de tabela ("Até R$ 100.000,00", "Acima de R$ ...") não são valor cobrado
    // ("no valor de R$ 1.234,56" continua valendo: "de" só é faixa quando é o rótulo inteiro)
    if (/(^|\s)(at[eé]|acima de|a partir de|entre|faixa|m[ií]nimo|m[aá]ximo)$/i.test(contexto) || /^(de|e|ou)$/i.test(contexto)) return;
    out.push({ moeda, valor, contexto, _i: idx });
  };
  const N = '(\\d{1,3}(?:[.,]\\d{3})*[.,]\\d{2}|\\d+[.,]\\d{2})';
  for (const m of src.matchAll(new RegExp(`R\\$ ?${N}(?!\\d)`, 'g'))) add('BRL', m[1], m.index);
  // "USD                   5,150.00" (coluna de tabela): espaços/tabs na mesma linha
  for (const m of src.matchAll(new RegExp(`(?:US\\$|U\\$|USD)[ \\t]{0,30}\\$? ?${N}(?!\\d)`, 'gi'))) add('USD', m[1], m.index);
  for (const m of src.matchAll(new RegExp(`(?<![\\w$.,])${N} ?(?:USD|US\\$)`, 'gi'))) add('USD', m[1], m.index);
  // sem moeda escrita: "Valor (R$) 250,00", tabela "Vlr.Titulo ... 1.234,56" (formato brasileiro), só se nada acima achou
  if (!out.length && /valor|vlr|total|saldo/i.test(src)) {
    for (const m of src.matchAll(/(?<![\w.,/])(\d{1,3}(?:\.\d{3})+,\d{2}|\d+,\d{2})(?![\d/%])/g)) { add('BRL', m[1], m.index); if (out.length >= 4) break; }
  }
  // valores com rótulo de total/saldo primeiro; depois, ordem do texto
  const key = (x) => (/total|saldo|balance|outstanding|em aberto|a pagar|amount due|valor/i.test(x.contexto) ? 0 : 1);
  return out.sort((a, b) => key(a) - key(b) || a._i - b._i).slice(0, max).map(({ _i, ...x }) => (x.contexto ? x : { moeda: x.moeda, valor: x.valor }));
}

const iso = (d, m, y) => {
  const yy = y.length === 2 ? `20${y}` : y;
  const v = `${yy}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
  return +m >= 1 && +m <= 12 && +d >= 1 && +d <= 31 ? v : null;
};
const MESES = { jan: 1, feb: 2, fev: 2, mar: 3, apr: 4, abr: 4, may: 5, mai: 5, jun: 6, jul: 7, aug: 8, ago: 8, sep: 9, set: 9, oct: 10, out: 10, nov: 11, dec: 12, dez: 12 };

// vencimentos citados perto de "vencimento / vence / due date / pagável até"
export function findDueDates(text, max = 6) {
  const src = norm(text);
  const out = [];
  const re = /(venc\w*|vence(?:u|ra)?\b|data limite|pagavel ate|pagar ate|due(?: date| on| by)?|payment terms?)[^\d]{0,40}((\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})|(\d{4})-(\d{2})-(\d{2})|(\d{1,2})[ -]([a-z]{3})\w*[\s,-]+(\d{4}))/gi;
  for (const m of src.matchAll(re)) {
    const v = m[3] ? iso(m[3], m[4], m[5]) : m[6] ? iso(m[8], m[7], m[6]) : MESES[m[10]?.toLowerCase()] ? iso(m[9], MESES[m[10].toLowerCase()], m[11]) : null;
    if (v && !out.includes(v)) out.push(v);
    if (out.length >= max) break;
  }
  // tabela: cabeçalho com colunas de data ("DT Emissao  Vencimento", "Transaction Date  Due Date") e as datas nas linhas
  // de baixo; a data de vencimento é a que está na mesma posição, entre as datas da linha, que o cabeçalho "Vencimento"
  const HDR = /(due date|vencimentos?\b|dt\.?\s*venc\w*|(?:transaction|invoice|issue) date|dt\.?\s*emiss\w*|data(?:\s+d[ae])?\s+(?:emiss\w*|nota|documento)|emissao)/gi;
  const DATE = /(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})|(\d{4})-(\d{2})-(\d{2})|(\d{1,2})-([a-z]{3})-(\d{4})/gi;
  const lines = src.split('\n');
  lines.forEach((line, i) => {
    const hs = [...line.matchAll(HDR)].map((m) => m[1].toLowerCase());
    const k = hs.findIndex((h) => /due|venc/.test(h));
    if (k < 0 || hs.length < 1) return;
    for (const row of lines.slice(i + 1, i + 8)) {
      const ds = [...row.matchAll(DATE)].map((m) => (m[1] ? iso(m[1], m[2], m[3]) : m[4] ? iso(m[6], m[5], m[4]) : MESES[m[8].toLowerCase()] ? iso(m[7], MESES[m[8].toLowerCase()], m[9]) : null));
      if (ds.length < hs.length) continue;
      const v = ds[k];
      if (v && !out.includes(v) && out.length < max) out.push(v);
    }
  });
  return out;
}

// ---------------------------------------------------------------- tipo, resumo, ação
const PAGO = /payment (has been |was )?(processed|received|confirmed|successful)|thank you for your payment|pagamento (foi )?(confirmado|recebido|processado|aprovado|efetuado com sucesso|realizado com sucesso)|recebemos (o )?seu pagamento|obrigad[oa] pelo pagamento|baixa (do|de) pagamento/i;
const COBRA = /em aberto|vencid[oa]s?\b|pendente|em atraso|atrasad|inadimpl|debito|nao (acusamos|identificamos|consta(mos)?|localizamos) (o )?pagamento|overdue|past due|outstanding|balance due|amount due|remittance|lembrete de (fatura|pagamento|cobranca)|aviso de cobranca|cobranca|anuidade|contribuicao|invoice|fatura/i;
const NF_SENDER = /nfe|nfse|nota|prefeitura|\.gov\.br|sefaz/i;
const NF = /\bnfs-?e\b|nota fiscal|nf-?e\b|documento fiscal/i;
const PROPAGANDA = /oferta|promoc|desconto exclusivo|renove (ja|agora|sua assinatura)|special offer|ultimos dias|black friday|aproveite|assine (ja|agora)|condicao especial/i;
const AVISO = /cart[aã]o.{0,40}(expir|venc)|faturamento.{0,60}antecipad|antecipa\w*.{0,30}(do|de|da) (faturamento|fatura|cobranca)|comunicado|videoconfer|codigo de (acesso|verificacao|seguranca)|atualiz.{0,25}(dados|cadastro|cartao)|mudanca de endereco|manutencao programada/i;

const OPEN = /overdue|past due|outstanding|em aberto|vencid[oa]|pendente|em atraso|nao (acusamos|identificamos|localizamos) o pagamento|update on the payment/i;

// why (opcional): recebe as regras que decidiram, com o trecho que casou (para outlook_explain)
export function classify({ subject, from, body, docsText, amounts, dues, ownDomains = [] }, why) {
  // endereços e links não contam como palavras ("faturamento@corp.com", ".../cobranca/portal")
  const noAddr = (t) => t.replace(/<?(?:mailto:)?[\w.+-]+@[\w-]+(?:\.[\w-]+)+>?/gi, ' ').replace(/<?(?:https?:\/\/|www\.)\S+/gi, ' ');
  const s = noAddr(norm(subject)), b = noAddr(norm(body)).slice(0, 4000), all = `${s}\n${b}`;
  docsText = noAddr(norm(docsText));
  const addr = norm(from).toLowerCase();
  const hit = (re, t) => { const m = re.exec(t); return m ? `"${t.slice(Math.max(0, m.index - 25), m.index + m[0].length + 25).replace(/\s+/g, ' ').trim()}"` : ''; };
  const say = (tipo, ...r) => { why?.push(...r.filter(Boolean)); return tipo; };
  // resposta/encaminhamento do próprio grupo (ex. "Obrigado" do financeiro): não é conta
  const dom = (addr.match(/<([^>]+)>/)?.[1] || addr).split('@')[1]?.trim();
  if (dom && ownDomains.some((d) => dom === d || dom.endsWith(`.${d}`))) return say('interno', `remetente do próprio domínio (${dom})`);
  // "if payment has already been processed, send the remittance" é cobrança, não confirmação
  if (PAGO.test(all) && !OPEN.test(all)) return say('pago', `PAGO casou ${hit(PAGO, all)}`, 'nenhum sinal de cobrança em aberto (OPEN)');
  if (PAGO.test(all)) why?.push(`PAGO casou ${hit(PAGO, all)}, mas OPEN também ${hit(OPEN, all)}: não é confirmação`);
  if (NF.test(s) && NF_SENDER.test(addr)) return say('nota_fiscal', `assunto de nota fiscal ${hit(NF, s)} e remetente de prefeitura/emissor`);
  const strong = COBRA.test(all) && !/^\W*(fatura|invoice)\W*$/.test(s);
  const open = /em aberto|vencid|atraso|overdue|past due|outstanding|anuidade|contribuicao/i;
  if (strong && (amounts.length || dues.length || open.test(all))) {
    return say('cobranca', `COBRA casou ${hit(COBRA, all)}`, amounts.length ? `${amounts.length} valor(es)` : '', dues.length ? `${dues.length} vencimento(s)` : '', open.test(all) ? `em aberto ${hit(open, all)}` : '');
  }
  if (PROPAGANDA.test(all)) return say('propaganda', `PROPAGANDA casou ${hit(PROPAGANDA, all)}`);
  if (AVISO.test(all)) return say('aviso', `AVISO casou ${hit(AVISO, all)}`);
  if (NF.test(s)) return dues.length ? say('cobranca', `nota fiscal no assunto com vencimento`) : say('nota_fiscal', `nota fiscal no assunto ${hit(NF, s)}`);
  if (strong || dues.length || (amounts.length && /fatura|invoice|boleto|pagamento|cobranca/i.test(`${all}\n${norm(docsText).slice(0, 3000)}`))) {
    return say('cobranca', strong ? `COBRA casou ${hit(COBRA, all)}` : '', dues.length ? `vencimento(s): ${dues.join(', ')}` : '', amounts.length ? 'valor + palavra de cobrança no texto/anexo' : '');
  }
  return say('outro', 'nenhuma regra de cobrança, nota, aviso, propaganda ou pagamento casou');
}

// resumo do conteúdo: sem histórico citado, links, saudações e espaços; ~max caracteres cortados em palavra
export function summarizeBody(body, max = 320, fallback = '') {
  // separador no início (ex. NetSuite começa com "_____") faria o stripQuotes não cortar nada útil: tira antes
  const clean = String(body || '').replace(/^\s*(?:[_\-=*]{5,}\s*)+/, '');
  let t = stripQuotes(clean).text
    .replace(/\[cid:[^\]]*\]/gi, ' ').replace(/<(https?|mailto):[^>]*>/gi, ' ').replace(/https?:\/\/\S+/g, ' ')
    .replace(/^[ \t]*(prezad[oa]s?|ol[aá]|bom dia|boa tarde|boa noite|car[oa]s?|dear|hello|hi|good (morning|afternoon))\b[^\n]{0,80}\n/gim, '')
    .replace(/[ \t]*\n[ \t]*/g, ' \n').replace(/[ \t ]+/g, ' ').replace(/\s*\n\s*/g, ' ').trim()
    .replace(/^(prezad[oa]s?|ol[aá]|car[oa]s?|dear \w+|hello|hi)\b[^.,!:\n]{0,30}[,!:.]\s*((bom dia|boa tarde|boa noite)[,!.]?\s*)?/i, '');
  // corpo vazio/só imagem (ex. "[" da Provedor X): usa o começo do texto dos anexos
  if ((t.match(/\p{L}/gu) || []).length < 15 && fallback) return summarizeBody(fallback, max);
  if ((t.match(/\p{L}/gu) || []).length < 3) return undefined;
  if (t.length > max) t = `${t.slice(0, max).replace(/\s+\S*$/, '')}…`;
  return t || undefined;
}

export function suggestAction(tipo, { amounts = [], risco } = {}) {
  const usd = amounts.some((x) => x.moeda === 'USD') && !amounts.some((x) => x.moeda === 'BRL');
  const a = {
    cobranca: usd ? 'Cobrança em moeda estrangeira: pagar por remessa internacional com os dados da fatura, ou enviar o comprovante se já foi pago.'
      : amounts.length ? 'Sem boleto no e-mail: conferir se já foi pago; se não, pedir o boleto ou os dados de pagamento ao remetente (ou pagar pelo portal oficial).'
        : 'Valor não informado: confirmar com o remetente se a cobrança é devida e qual o valor.',
    nota_fiscal: 'Nota fiscal: conferir se há boleto ou cobrança correspondente.',
    pago: 'Confirmação de pagamento: nada a pagar (confira o valor com o banco).',
    interno: 'Mensagem do próprio grupo (resposta/encaminhamento): não é conta.',
    aviso: 'Aviso: nada a pagar agora; ler e agir se necessário.',
    propaganda: 'Oferta/propaganda: não é conta.',
    outro: 'Não parece cobrança: confira se precisa de ação.',
  }[tipo];
  return risco && risco !== 'baixo' ? `E-MAIL SUSPEITO (${risco}): não pague nem clique em links sem confirmar com o fornecedor por outro canal. ${a}` : a;
}

// ---------------------------------------------------------------- CNPJ e razão social
const CNPJ_RE = /(\d{2})\.?(\d{3})\.?(\d{3})\s?\/?\s?(\d{4})-?(\d{2})/g;
const fmtCnpj = (m) => `${m[1]}.${m[2]}.${m[3]}/${m[4]}-${m[5]}`;
export function validCnpj(c) {
  const d = String(c).replace(/\D/g, '');
  if (d.length !== 14 || /^(\d)\1+$/.test(d)) return false;
  const dv = (n) => { let s = 0, w = n - 7; for (let i = 0; i < n; i++) { s += +d[i] * w--; if (w < 2) w = 9; } const r = s % 11; return r < 2 ? 0 : 11 - r; };
  return dv(12) === +d[12] && dv(13) === +d[13];
}
// nome que antecede o CNPJ na mesma linha (ou na linha anterior quando a linha começa com "CNPJ")
const LABELS = /^(.*?)(raz[aã]o social|empresa|contribuinte|tomador(?: do servi[cç]o)?|pagador|sacado|cliente|destinat[aá]rio|associad[oa]|a\/c|à|ao|prezad[oa]s?)\s*[:\-]?\s*/i;
function nameBefore(src, idx) {
  const start = Math.max(0, idx - 160);
  let pre = src.slice(start, idx);
  // a janela pode começar no meio de uma palavra ("ORION ASSOCIADO|S E PARTICIPACOES"): descarta o pedaço
  if (start > 0 && /\S/.test(src[start - 1] || '')) pre = pre.replace(/^\S*/, '');
  let lines = pre.split('\n');
  let line = lines.pop();
  if (/^\W*(cnpj|cpf\/cnpj|inscri)/i.test(line.trim()) || !/[A-Za-zÀ-ú]{3}/.test(line.replace(/cnpj|n[ºo°]|mf|:/gi, ''))) line = lines.pop() || '';
  line = line.replace(/\b(cnpj|cpf\/cnpj|c\.n\.p\.j\.?|inscri[cç][aã]o|n[ºo°]\.?|mf)\b[\s:.\-]*/gi, ' ').replace(/[\s,;:(\-–—]+$/g, '').trim();
  let m;
  // rótulo no meio da linha só conta com ":"/"-" depois ("XYZ EMPRESA LTDA" não é rótulo)
  while ((m = line.match(LABELS)) && m[0].length < line.length && m[2] && (!m[1].trim() || /[:\-]\s*$/.test(m[0]))) line = line.slice(m[0].length);
  return cleanName(line.split(/\s{3,}|\||\t/).pop());
}
// nome logo depois do CNPJ na mesma linha ("98.765.432/0001-98 ORION PARTNERS HOLDING LTDA")
function nameAfter(src, end) {
  const line = src.slice(end, end + 120).split('\n')[0].replace(/^[\s:\-–—,]+/, '');
  if (!/^[A-Za-zÀ-ú]/.test(line)) return '';
  // corta onde começam valores/datas da mesma linha da tabela
  return cleanName(line.split(/\s{3,}|\||\t/)[0].replace(/\s+(R\$\s*)?\d[\d.,/\-]*(\s.*)?$/, ''));
}
function cleanName(raw) {
  const name = String(raw || '').replace(/^[\s:.\-–—,]+/, '').trim();
  // só nome de empresa/pessoa: nada de URL, XML, código ou rótulo de campo ("CPF do Tomador")
  if (name.length < 3 || !/[A-Za-zÀ-ú]{3}/.test(name) || /[/<>=@\\{}[\]]|https?|www\.|\.(aspx?|php|html?)/i.test(name)) return '';
  if (/^(cpf|cnpj|n[uú]mero|c[oó]digo|data|inscri|tomador|prestador|pagador|benefici[aá]rio|cliente|sacado|cedente)\b/i.test(name)
    || /\b(do|da|de) (tomador|prestador|pagador|benefici[aá]rio|cliente)$/i.test(name)) return '';
  if ((name.match(/\d/g) || []).length > name.length / 3) return '';
  return name.slice(-80);
}
export function cnpjMentions(text) {
  const src = String(text || '');
  const out = [];
  for (const m of src.matchAll(CNPJ_RE)) {
    const c = fmtCnpj(m);
    if (!validCnpj(c)) continue;
    out.push({ cnpj: c, nome: nameBefore(src, m.index), depois: nameAfter(src, m.index + m[0].length) });
  }
  return out;
}

// marca do grupo: palavra (≥4 letras) que inicia o rótulo do domínio próprio (orioncapital → ORION) e aparece nos textos
export function ownProfile(ownDomains, texts, given = []) {
  const labels = (ownDomains || []).map((d) => d.split('.')[0].toLowerCase()).filter(Boolean);
  const words = new Map();
  for (const t of texts) for (const w of norm(t.text).match(/\b[A-Za-z]{4,}\b/g) || []) {
    const lw = w.toLowerCase();
    if (labels.some((l) => l.startsWith(lw) && l !== lw ? lw.length >= 4 : l === lw)) words.set(lw, (words.get(lw) || 0) + 1);
  }
  const token = [...words.entries()].sort((a, b) => b[1] - a[1] || b[0].length - a[0].length)[0]?.[0];
  const cnpjs = new Set(given.map((c) => c.replace(/\D/g, '')).filter((c) => c.length === 14).map((d) => `${d.slice(0, 2)}.${d.slice(2, 5)}.${d.slice(5, 8)}/${d.slice(8, 12)}-${d.slice(12)}`));
  const names = new Map();
  if (token) {
    // CNPJ do grupo: aparece ao lado de um nome com a marca em textos de pelo menos 2 remetentes (domínios) diferentes
    const seen = new Map();
    for (const t of texts) for (const x of cnpjMentions(t.text)) {
      // o nome colado depois do CNPJ é mais confiável (o de antes pode ser a coluna de outra empresa na tabela)
      const after = norm(x.depois).toLowerCase().includes(token);
      if (!after && !norm(x.nome).toLowerCase().includes(token)) continue;
      const nome = after ? x.depois : x.nome;
      const s = seen.get(x.cnpj) || new Set(); s.add(t.domain); seen.set(x.cnpj, s);
      const nm = names.get(x.cnpj) || new Map(); nm.set(nome, (nm.get(nome) || 0) + (after ? 3 : 1)); names.set(x.cnpj, nm);
    }
    for (const [c, s] of seen) if (s.size >= 2) cnpjs.add(c);
  }
  // nome mais frequente ao lado do CNPJ (empate: o mais longo, para não ficar com versão cortada do assunto)
  const best = (c) => [...(names.get(c) || new Map()).entries()].sort((a, b) => b[1] - a[1] || b[0].length - a[0].length)[0]?.[0];
  return { token, cnpjs, names: Object.fromEntries([...cnpjs].map((c) => [c, best(c)])) };
}

export function cnpjDivergences(text, prof) {
  if (!prof.token || !prof.cnpjs.size) return [];
  const out = [];
  for (const x of cnpjMentions(text)) {
    const own = prof.cnpjs.has(x.cnpj), nm = norm(x.nome).toLowerCase(), hasTok = nm.includes(prof.token);
    if (!own && hasTok) out.push(`"${x.nome}" aparece com o CNPJ ${x.cnpj}, que não é de nenhuma empresa do grupo identificada (${[...prof.cnpjs].join(', ')})`);
    else if (own && x.nome && !hasTok && /[A-Z]{3}/.test(x.nome)
      && !norm(x.depois).toLowerCase().includes(prof.token)   // nome certo colado depois do CNPJ
      // pedaço do nome conhecido (texto cortado) não é divergência
      && !norm(prof.names[x.cnpj] || '').toLowerCase().includes(nm)) out.push(`o CNPJ ${x.cnpj} (${prof.names[x.cnpj] || 'empresa do grupo'}) aparece em nome de "${x.nome}"`);
  }
  return [...new Set(out)].slice(0, 4);
}

// ---------------------------------------------------------------- alertas do levantamento
const brl = (v) => v.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const dbr = (d) => (d ? d.split('-').reverse().join('/') : '');

// boletos: saída de findBills; cobrancas/pagos: grupos de sem_boleto/informativos com _valores (todos) e _msgs
export function buildAlerts({ boletos, groups, today }) {
  const alerts = [];
  const cob = groups.filter((g) => g.tipo === 'cobranca');
  // 1) mesmo valor num boleto e numa cobrança sem boleto (de outro e-mail): duplicidade ou mês anterior em aberto
  for (const g of cob) {
    const hits = boletos.filter((b) => b.valor >= 50 && (g._valores || []).some((v) => v.moeda === 'BRL' && Math.abs(v.valor - b.valor) < 0.005)
      && !(g._ids || []).includes(b.email_id));
    if (hits.length) alerts.push({ tipo: 'valor_repetido', gravidade: 'alta',
      texto: `${hits.length > 1 ? `${hits.length} valores dos boletos` : 'O valor do boleto'} (${hits.map((b) => `R$ ${brl(b.valor)}`).join(', ')}, venc. ${[...new Set(hits.map((b) => dbr(b.vencimento)))].join(', ')}) também ${hits.length > 1 ? 'aparecem' : 'aparece'} na cobrança "${g.assunto}" de ${dbr(g.recebido)} (${g.de}). Pode ser a mesma conta cobrada duas vezes ou um mês anterior ainda em aberto: confira antes de pagar.`,
      boletos: hits.map((b) => b.linha_digitavel), email_id: g.id });
  }
  // 2) confirmação de pagamento de um valor ainda cobrado
  for (const g of groups.filter((x) => x.tipo === 'pago')) {
    const vals = (g._valores || []).filter((v) => v.valor >= 1);
    const hitsB = boletos.filter((b) => vals.some((v) => Math.abs(v.valor - b.valor) < 0.005));
    const hitsC = cob.filter((c) => (c._valores || []).some((cv) => vals.some((v) => v.moeda === cv.moeda && Math.abs(v.valor - cv.valor) < 0.005)));
    if (hitsB.length || hitsC.length) alerts.push({ tipo: 'possivelmente_pago', gravidade: 'média',
      texto: `"${g.assunto}" (${g.de}, ${dbr(g.recebido)}) confirma pagamento de ${vals.map((v) => `${v.moeda === 'USD' ? 'USD' : 'R$'} ${brl(v.valor)}`).join(', ')}, valor que ainda aparece em ${[...hitsB.map((b) => `boleto venc. ${dbr(b.vencimento)}`), ...hitsC.map((c) => `"${c.assunto}"`)].join('; ')}. Pode já estar pago.`,
      email_id: g.id });
  }
  // 3) cobranças antigas (vencimento há mais de 90 dias)
  const old = new Date(new Date(`${today}T00:00:00Z`).getTime() - 90 * 864e5).toISOString().slice(0, 10);
  for (const g of cob) {
    const v = (g.vencimentos || []).filter((d) => d < old).sort()[0];
    if (v) alerts.push({ tipo: 'cobranca_antiga', gravidade: 'média',
      texto: `"${g.assunto}" (${g.de}) cobra um vencimento de ${dbr(v)}, há mais de 90 dias. Verifique se foi pago (e peça/envie o comprovante) ou negocie.`, email_id: g.id });
  }
  for (const b of boletos.filter((x) => x.vencimento && x.vencimento < old)) alerts.push({ tipo: 'cobranca_antiga', gravidade: 'média',
    texto: `Boleto de R$ ${brl(b.valor)} venceu em ${dbr(b.vencimento)}, há mais de 90 dias.`, email_id: b.email_id });
  // 4) CNPJ / razão social divergentes
  for (const g of groups) for (const d of g._cnpj || []) alerts.push({ tipo: 'cnpj_divergente', gravidade: 'alta',
    texto: `"${g.assunto}" (${g.de}, ${dbr(g.recebido)}): ${d}. Não pague antes de confirmar os dados cadastrais.`, email_id: g.id });
  for (const b of boletos) for (const d of b._cnpj || []) alerts.push({ tipo: 'cnpj_divergente', gravidade: 'alta',
    texto: `Boleto de R$ ${brl(b.valor)} (${b.beneficiario_email}): ${d}. Não pague antes de confirmar os dados cadastrais.`, email_id: b.email_id });
  const ord = { alta: 0, 'média': 1, baixa: 2 };
  return alerts.sort((a, b) => ord[a.gravidade] - ord[b.gravidade]);
}
