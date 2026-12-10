// Conversas (threads): listar com o estado de cada uma (quem falou por último, se estamos devendo resposta, prazos citados)
// e ler uma conversa inteira em texto compacto. Funciona em várias caixas de uma vez (a do usuário e grupos) e offline.
import { stripQuotes } from './quotes.js';
import { normSubject } from './pdf.js';
import { ownDomainsOf } from './scan.js';
import { toHandle } from './handles.js';

const TZ = 'America/Sao_Paulo';
const DAY = 86400000;
const addrOf = (s) => (/<([^>]+)>/.exec(String(s || ''))?.[1] || String(s || '')).trim().toLowerCase();
const nameOf = (s) => String(s || '').replace(/\s*<[^>]+>\s*$/, '').trim() || addrOf(s);
const dbr = (d) => { const t = d ? new Date(d) : null; return t && !isNaN(t) ? t.toLocaleDateString('pt-BR', { timeZone: TZ }) : ''; };
const iso = (t) => new Date(t).toLocaleDateString('sv-SE', { timeZone: TZ });
export const AUTO = /(^|[._-])(no-?reply|do-?not-?reply|donotreply|noreply|quarantine|robot|mailbot|notifications?|notificac\w*|alerts?|mailer(-daemon)?|bounces?|postmaster|automated|system|reports?|newsletter|news|marketing|info)([._-]|@)/i;

// ---------------------------------------------------------------- prazos citados no texto
const MONTHS = { jan: 1, fev: 2, feb: 2, mar: 3, abr: 4, apr: 4, mai: 5, may: 5, jun: 6, jul: 7, ago: 8, aug: 8, set: 9, sep: 9, out: 10, oct: 10, nov: 11, dez: 12, dec: 12 };
// sem \b: em JS o \b não vê "é" como letra ("até" nunca casaria)
const KEY = /(?:^|[^a-zà-ú])(at[ée]|prazo|deadline|vencimento|vence|vencer|vencid[a-z]*|expira[a-z]*|expir[a-z]*|due|by|before|no later than|until|data limite|limite|antes de|cutoff|cut-off)(?![a-zà-ú])[^.\n]{0,40}$/i;
const MON = '(jan|fev|feb|mar|abr|apr|mai|may|jun|jul|ago|aug|set|sep|out|oct|nov|dez|dec)[a-zç]*\\.?';
const PATTERNS = [
  [/\b(\d{4})-(\d{2})-(\d{2})\b/g, (m) => [+m[1], +m[2], +m[3]]],
  [/\b(\d{1,2})[/-](\d{1,2})(?:[/-](\d{2,4}))?\b/g, (m) => { let d = +m[1], mo = +m[2]; if (mo > 12 && d <= 12) [d, mo] = [mo, d]; return [m[3] ? (m[3].length === 2 ? 2000 + +m[3] : +m[3]) : null, mo, d]; }],
  [new RegExp(`\\b(\\d{1,2})(?!\\d)(?:st|nd|rd|th|º)?\\s+(?:de\\s+)?${MON}(?:\\s+(?:de\\s+)?(\\d{4}))?`, 'gi'), (m) => [m[3] ? +m[3] : null, MONTHS[m[2].toLowerCase().slice(0, 3)], +m[1]]],
  [new RegExp(`\\b${MON}\\s+(\\d{1,2})(?!\\d)(?:st|nd|rd|th)?,?(?:\\s+(\\d{4}))?`, 'gi'), (m) => [m[3] ? +m[3] : null, MONTHS[m[1].toLowerCase().slice(0, 3)], +m[2]]],
];

// Datas que aparecem logo depois de "até / prazo / deadline / vence / by / before…". ref = data da mensagem (para o ano).
export function findDeadlines(text, ref = Date.now()) {
  const src = String(text || '').replace(/\r/g, '');
  const refT = new Date(ref).getTime() || Date.now();
  const out = new Map();
  for (const [re, get] of PATTERNS) {
    for (const m of src.matchAll(re)) {
      const before = src.slice(Math.max(0, m.index - 60), m.index);
      if (!KEY.test(before)) continue;
      let [y, mo, d] = get(m);
      if (!mo || mo > 12 || !d || d > 31) continue;
      if (!y) { y = new Date(refT).getFullYear(); if (Date.UTC(y, mo - 1, d) < refT - 60 * DAY) y++; }
      if (y < 2000 || y > 2100) continue;
      const t = Date.UTC(y, mo - 1, d);
      if (t < refT - 400 * DAY || t > refT + 3 * 365 * DAY) continue;
      const k = new Date(t).toISOString().slice(0, 10);
      if (!out.has(k)) out.set(k, { data: k, trecho: src.slice(Math.max(0, m.index - 50), m.index + m[0].length + 20).replace(/\s+/g, ' ').trim() });
    }
  }
  return [...out.values()].sort((a, b) => a.data.localeCompare(b.data));
}

// prazo "principal": o próximo a partir de hoje; se todos passaram, o mais recente
export function mainDeadline(list, now = Date.now()) {
  if (!list.length) return null;
  const today = iso(now);
  return list.find((x) => x.data >= today) || list[list.length - 1];
}

// ---------------------------------------------------------------- listar conversas
// prévia que começa no cabeçalho de um e-mail encaminhado (nenhum texto antes)
const FWD_ONLY = /^\W*(from|de):\s[\s\S]{0,300}?\b(sent|enviad[oa]|date|data):/i;
// rodapé de lista/descadastro (newsletter, propaganda, comunicado em massa)
export const BULK = /(unsubscribe|descadastr|cancelar (a |sua )?inscri|n[aã]o (deseja|quer) mais receber|deixar de receber|remover (seu e-?mail )?da (nossa )?lista|opt[- ]?out|gerenciar (suas )?prefer[eê]ncias|manage (your )?(email )?preferences|update your (email )?preferences|view (this email )?in (your )?browser|visualizar (este e-?mail )?no navegador)/i;
// conta a pagar: assunto ou prévia falam de fatura/boleto/cobrança/atraso (não basta "vencimento": vira cabeçalho de tabela)
export const BILL = /(\bfaturas?\b|\bboletos?\b|cobran[çc]a|segunda via|2[ªa] via|\binvoices?\b|past due|overdue|em atraso|n[ãa]o identificamos o pagamento|pagamento (pendente|em aberto)|t[íi]tulos? vencidos?)/i;
// recibo, não cobrança (visto ao vivo: "Your payment has been processed for the invoice ...")
const PAID = /(payment (has been )?(processed|received)|pagamento (confirmado|recebido|efetuado|realizado|aprovado)|recibo de pagamento|payment receipt|\bpaid\b)/i;
const ACTION_SUBJECT = /(required|action|urgent|reminder|deadline|overdue|past due|invoice|certifica|a[çc][ãa]o necess|urgente|lembrete|prazo|venc|fatura|boleto|cobran|pend[êe]n|cadastr|formul[áa]rio|assinatura|renova)/i;
const STATUS_ORDER = { aguardando_nossa_resposta: 0, aguardando_terceiros: 1, interno: 2, automatico: 3 };

export async function listThreads(bridge, a = {}, report = () => {}) {
  const mbs = (a.mailboxes?.length ? a.mailboxes : [a.mailbox ?? null]).map((m) => (!m || /^(me|eu|principal|inbox)$/i.test(m) ? null : m));
  const since = a.since || iso(Date.now() - 30 * DAY);
  const maxItems = Math.min(a.max_items || 3000, 20000);
  const own = await ownDomainsOf(bridge);
  let me = '';
  try { me = String((await bridge.request('status', {}, 15000)).account || '').toLowerCase(); } catch { /* offline */ }
  const isOwn = (s) => { const ad = addrOf(s); return (me && ad === me) || own.includes(ad.split('@')[1] || '#'); };
  const convs = new Map();
  // a mesma conversa tem ConversationId diferente em cada caixa (grupo × caixa principal): junta pelas mensagens em comum (Message-ID)
  const alias = new Map(), byMid = new Map();
  let scanned = 0;
  for (const mb of mbs) {
    let here = 0;
    for (let off = 0; here < maxItems; off += 500) {
      const r = await bridge.request('search', { mailbox: mb, folder: a.folder || 'all', since, until: a.until, sender: a.sender, subject: a.subject,
        body: a.text, has_attachments: a.has_attachments, limit: Math.min(500, maxItems - here), offset: off }, 300000);
      for (const it of r.items || []) {
        const local = `${mb || ''}|${it.conversation_id || it.id}`;
        let k = alias.get(local);
        if (!k) { k = (it.message_id && byMid.get(it.message_id)) || local; alias.set(local, k); }
        if (!convs.has(k)) convs.set(k, { key: k, msgs: [], mbs: new Set() });
        const c = convs.get(k);
        c.mbs.add(mb || 'caixa principal');
        if (it.message_id && !byMid.has(it.message_id)) byMid.set(it.message_id, k);
        // a mesma mensagem no grupo e na caixa do usuário conta uma vez
        if (!c.msgs.some((x) => (x.message_id && x.message_id === it.message_id))) c.msgs.push({ ...it, mailbox: mb });
      }
      here += r.items?.length || 0;
      scanned += r.items?.length || 0;
      report(scanned, maxItems * mbs.length, `${mb || 'caixa principal'}: ${here} e-mails`);
      if (!r.more || !r.items?.length) break;
    }
  }
  const now = Date.now();
  let rows = [...convs.values()].map((c) => {
    const msgs = c.msgs.sort((x, y) => String(x.received).localeCompare(String(y.received)));
    const last = msgs[msgs.length - 1], first = msgs[0];
    const human = msgs.filter((m) => !AUTO.test(addrOf(m.from)));
    const external = human.filter((m) => !isOwn(m.from));
    const status = !human.length ? 'automatico' : !isOwn(last.from) && !AUTO.test(addrOf(last.from)) ? 'aguardando_nossa_resposta'
      : external.length ? 'aguardando_terceiros' : 'interno';
    return {
      id: toHandle(last.id, last.mailbox), assunto: normSubject(first.subject) || first.subject || '(sem assunto)', status,
      mensagens: msgs.length, nao_lidas: msgs.filter((m) => m.is_read === false).length || undefined,
      ultima: dbr(last.received), dias: Math.floor((now - new Date(last.received).getTime()) / DAY), ultimo_de: nameOf(last.from),
      primeira: msgs.length > 1 ? dbr(first.received) : undefined,
      participantes: [...new Set(msgs.map((m) => nameOf(m.from)))].slice(0, 8),
      externos: [...new Set(external.map((m) => addrOf(m.from).split('@')[1]))].slice(0, 5),
      caixas: [...c.mbs], anexos: msgs.some((m) => m.has_attachments) || undefined,
      previa: String(last.preview || '').slice(0, 220),
      _msgs: msgs, _last: last.received,
    };
  });
  // Rotina: relatórios e avisos que chegam sempre iguais e ninguém responde (resumos diários, cotações com a data no
  // assunto, quarentena da Microsoft). Mesmo remetente com o
  // mesmo assunto-padrão (sem números/datas) 3+ vezes, ou 5+ conversas e nenhuma respondida → automatico.
  // Encaminhamento sem texto (ex.: um sistema da empresa repassando e-mails de fora, às vezes na conversa do original)
  // conta pelo remetente ORIGINAL: o relatório diário repassado vira rotina, mas um lembrete repassado uma vez continua.
  const skel = (s) => normSubject(s).toLowerCase().replace(/\d+|\b(jan|fev|feb|mar|abr|apr|mai|may|jun|jul|ago|aug|set|sep|out|oct|nov|dez|dec)[a-z]*\b/g, '#').replace(/[^a-z#]+/g, ' ').trim();
  const fwd = (m) => FWD_ONLY.test(String(m.preview || ''));
  for (const r of rows) {
    const last = r._msgs[r._msgs.length - 1];
    if (r.status !== 'aguardando_nossa_resposta' || !fwd(last)) continue;
    const rest = r._msgs.filter((m) => !fwd(m));
    if (new Set(rest.map((m) => addrOf(m.from))).size <= 1 && new Set(r._msgs.filter(fwd).map((m) => addrOf(m.from))).size === 1) {
      r._relay = (/^[\W_]*(?:from|de):\s*(.+?)\s+(?:sent|enviad[oa]|date|data):/i.exec(String(last.preview || ''))?.[1] || '').toLowerCase().trim() || addrOf(last.from);
      r.encaminhado = true;
    }
  }
  const bySender = new Map();
  for (const r of rows) {
    if ((r.mensagens > 1 && !r._relay) || r.status !== 'aguardando_nossa_resposta') continue;
    const k = r._relay ? `fwd:${r._relay}` : addrOf(r._msgs[0].from);
    if (!bySender.has(k)) bySender.set(k, []);
    bySender.get(k).push(r);
  }
  const replied = new Set(rows.filter((r) => r.mensagens > 1 && !r._relay).flatMap((r) => r._msgs.map((m) => addrOf(m.from))));
  for (const [k, rs] of bySender) {
    const sk = new Map();
    for (const r of rs) { const s = skel(r._msgs[0].subject); sk.set(s, (sk.get(s) || 0) + 1); }
    const noReply = !replied.has(k);
    for (const r of rs) if ((sk.get(skel(r._msgs[0].subject)) >= 3) || (noReply && rs.length >= 5)) { r.status = 'automatico'; r.rotina = true; }
  }
  // marketing / pesquisas de satisfação (só conversas de 1 mensagem ou repasses, para não esconder resposta real)
  const MKT = /(unsubscribe|descadastr|cancelar (a )?inscri|webinar|black friday|\d{1,2}\s?% ?off|ofertas?\b|promo[çc][ãa]o|newsletter|pesquisa nps|queremos ouvir voc|condi[çc][ãa]o especial|last chance|não perca|aproveite)/i;
  for (const r of rows) if (r.status === 'aguardando_nossa_resposta' && (r.mensagens === 1 || r._relay) && MKT.test(`${r._msgs[0].subject} ${r._msgs[r._msgs.length - 1].preview || ''}`)) { r.status = 'automatico'; r.marketing = true; }
  // envio em massa (comum em comunicados): enviado "para" o próprio remetente
  // (destinatários ocultos) ou com rodapé de descadastro no corpo. Só conversas de 1 mensagem: resposta real não some.
  const bodyCache = new Map();
  const fetchBodies = async (list) => {
    const byMb = new Map();
    for (const m of list) if (!bodyCache.has(m.id)) { const key = m.mailbox || ''; if (!byMb.has(key)) byMb.set(key, []); byMb.get(key).push(m); }
    for (const [key, ms] of byMb) for (let i = 0; i < ms.length; i += 50) {
      const part = ms.slice(i, i + 50);
      const bodies = await bridge.request('get_bodies', { mailbox: key || null, ids: part.map((m) => m.id), max_chars: 20000 }, 180000).catch(() => []);
      part.forEach((m, j) => bodyCache.set(m.id, bodies[j]?.body || ''));
    }
  };
  if (a.bulk !== false) {
    // assunto que pede ação fica visível mesmo vindo em massa (ex.: certificação obrigatória, formulário de cadastro)
    const one = rows.filter((r) => r.status === 'aguardando_nossa_resposta' && (r.mensagens === 1 || r._relay) && !ACTION_SUBJECT.test(r._msgs[0].subject || ''));
    for (const r of one) {
      const m = r._msgs[r._msgs.length - 1], to = String(m.to || '').trim().toLowerCase();
      if (to && (to === nameOf(m.from).toLowerCase() || to === addrOf(m.from) || /undisclosed|destinat[aá]rios (n[aã]o revelados|ocultos)/.test(to))) { r.status = 'automatico'; r.motivo = 'envio em massa'; }
    }
    const rest = one.filter((r) => r.status === 'aguardando_nossa_resposta');
    await fetchBodies(rest.map((r) => r._msgs[r._msgs.length - 1]));
    for (const r of rest) if (BULK.test(bodyCache.get(r._msgs[r._msgs.length - 1].id) || '')) { r.status = 'automatico'; r.motivo = 'envio em massa'; }
  }
  // Cobrança nunca some como automática: um aviso repetido de fatura não paga viraria rotina, e uma fatura com rodapé de
  // descadastro viraria marketing; em ambos ela ficaria fora do relatório.
  for (const r of rows) {
    if (r.status !== 'automatico') continue;
    const m = r._msgs[r._msgs.length - 1];
    const s = `${m.subject || ''} ${m.preview || ''}`;
    if (BILL.test(s) && !PAID.test(s)) {
      r.status = 'aguardando_nossa_resposta'; r.cobranca = true; delete r.motivo; delete r.rotina; delete r.marketing;
    }
  }
  for (const r of rows) if (!r.motivo && r.rotina) r.motivo = 'rotina'; else if (!r.motivo && r.marketing) r.motivo = 'marketing';
  const ocultas = {};
  for (const r of rows) if (r.status === 'automatico') { const m = r.motivo || 'remetente automático'; ocultas[m] = (ocultas[m] || 0) + 1; }
  const counts = {};
  for (const r of rows) counts[r.status] = (counts[r.status] || 0) + 1;   // antes de filtrar: mostra quantas automáticas ficaram de fora
  if (!a.include_automated) rows = rows.filter((r) => r.status !== 'automatico');
  if (a.status?.length) rows = rows.filter((r) => a.status.includes(r.status));
  if (a.min_messages) rows = rows.filter((r) => r.mensagens >= a.min_messages);
  if (a.domain) rows = rows.filter((r) => r._msgs.some((m) => addrOf(m.from).endsWith(String(a.domain).toLowerCase())));
  const limit = a.limit || 60;
  rows.sort((x, y) => STATUS_ORDER[x.status] - STATUS_ORDER[y.status] || String(y._last).localeCompare(String(x._last)));
  // prazos: lê o corpo das últimas mensagens das conversas mostradas (cache do corpus)
  if (a.deadlines !== false) {
    const top = rows.slice(0, limit);
    const want = top.flatMap((r) => r._msgs.slice(-3).map((m) => ({ r, m })));
    const byMb = new Map();
    for (const w of want) { const k = w.m.mailbox || ''; if (!byMb.has(k)) byMb.set(k, []); byMb.get(k).push(w); }
    for (const [k, ws] of byMb) {
      for (let i = 0; i < ws.length; i += 50) {
        const part = ws.slice(i, i + 50);
        await fetchBodies(part.map((w) => w.m));
        part.forEach((w) => { const b = bodyCache.get(w.m.id); if (b) (w.r._dl ||= []).push(...findDeadlines(stripQuotes(b).text, w.m.received)); });
      }
    }
    for (const r of top) {
      const dl = [...new Map((r._dl || []).map((x) => [x.data, x])).values()].sort((x, y) => x.data.localeCompare(y.data));
      const m = mainDeadline(dl, now);
      if (m) { r.prazo = m.data.split('-').reverse().join('/'); r.prazo_trecho = m.trecho; r.prazo_vencido = m.data < iso(now) || undefined; }
    }
  }
  const out = rows.slice(0, limit).map(({ _msgs, _last, _dl, _relay, ...r }) => r);
  return { caixas: mbs.map((m) => m || 'caixa principal'), desde: since, emails_lidos: scanned, conversas: rows.length, por_status: counts,
    ocultas_automaticas: a.include_automated ? undefined : ocultas,
    mostradas: out.length, mais: rows.length > out.length || undefined, itens: out,
    _dica: 'id = última mensagem da conversa: outlook_thread {id} lê a conversa; outlook_thread_to_pdf {id} gera o PDF; outlook_report usa esses ids.' };
}

// ---------------------------------------------------------------- ler uma conversa
// Mensagens da conversa (ConversationId), em todas as pastas; devolve as linhas da busca (de, para, data, anexos).
export async function threadRows(bridge, { mailbox, id, conversation_id, max = 200 }) {
  let conv = conversation_id, subject, self;
  if (id) {
    self = await bridge.request('get_message', { mailbox, id, max_chars: 200 });
    conv = conv || self.conversation_id; subject = self.subject;
  }
  if (!conv) throw new Error('não achei o ConversationId deste e-mail');
  const q = normSubject(subject || '').slice(0, 200);
  const r = await bridge.request('search', { mailbox, folder: 'all', subject: q || undefined, limit: 500 }, 180000);
  const seen = new Set();
  let rows = (r.items || []).filter((x) => x.conversation_id === conv && !(x.message_id && seen.has(x.message_id)) && (seen.add(x.message_id), true));
  if (id && !rows.some((x) => x.id === id)) rows.push({ id, from: self.from, to: Array.isArray(self.to) ? self.to.join('; ') : self.to, received: self.received || self.sent, subject: self.subject, has_attachments: !!self.attachments?.length });
  rows.sort((x, y) => String(x.received).localeCompare(String(y.received)));
  return { rows: rows.slice(-max), truncated: rows.length > max || undefined };
}

export async function readThread(bridge, a) {
  const { rows, truncated } = await threadRows(bridge, a);
  const per = Math.min(a.max_chars_per_message || 3000, 20000);
  const bodies = [];
  for (let i = 0; i < rows.length; i += 50) bodies.push(...await bridge.request('get_bodies', { mailbox: a.mailbox, ids: rows.slice(i, i + 50).map((x) => x.id), max_chars: 50000 }, 180000));
  const dl = [];
  const msgs = rows.map((x, i) => {
    const raw = bodies[i]?.body || '';
    const s = a.strip_quotes === false ? { text: raw } : stripQuotes(raw);
    dl.push(...findDeadlines(s.text, x.received));
    const t = s.text.replace(/\n{3,}/g, '\n\n').trim();
    return { n: i + 1, id: toHandle(x.id, a.mailbox), data: x.received ? new Date(x.received).toLocaleString('pt-BR', { timeZone: TZ, dateStyle: 'short', timeStyle: 'short' }) : '',
      de: x.from, para: x.to || undefined, cc: x.cc || undefined, anexos: x.has_attachments || undefined,
      texto: t.length > per ? `${t.slice(0, per)}… [+${t.length - per} caracteres]` : t, _received: x.received, _text: t };
  });
  const uniq = [...new Map(dl.map((x) => [x.data, x])).values()].sort((x, y) => x.data.localeCompare(y.data));
  return { assunto: normSubject(rows[0]?.subject) || rows[0]?.subject, mensagens: msgs.length, truncada: truncated,
    periodo: msgs.length ? `${msgs[0].data} a ${msgs[msgs.length - 1].data}` : '',
    participantes: [...new Set(rows.map((x) => nameOf(x.from)))], prazos_citados: uniq.length ? uniq : undefined, itens: msgs, _rows: rows };
}

// resumo curto de uma mensagem (para relatórios): tira saudação e assinatura comuns, junta linhas
export function excerpt(text, n = 320) {
  const base = String(text || '')
    .replace(/<mailto:[^>]*>/gi, '').replace(/<https?:\/\/[^>]*>/gi, '').replace(/\[(cid:|https?:\/\/)[^\]]*\]/gi, '')
    .replace(/^\s*(classifica(tion|ção)|classificação da informação|sensitivity)\s*:.*$/gim, '')
    // aviso do próprio Outlook (remetente parecido com outro) não é texto da mensagem
    .replace(/\S+@\S+ appears similar to someone who previously sent you email,? but may not be that person\.?( Learn why this could be a risk\.?)?/gi, '')
    .replace(/^\s*(internal use only|uso interno)\s*$/gim, '');
  const fold = (src) => {
    const lines = src.split('\n').map((l) => l.trim()).filter(Boolean)
      .filter((l) => !/^(ol[áa]|oi|bom dia|boa tarde|boa noite|prezad[oa]s?|caro|cara|hi|hello|dear|good (morning|afternoon))\b[^.]{0,40}[,!]?$/i.test(l));
    const cut = lines.findIndex((l) => /^(att|atenciosamente|abs|abraços?|obrigad[oa]|regards|best( regards)?|kind regards|thanks|thank you|cheers|sds|saudações)\b/i.test(l));
    return (cut > 0 ? lines.slice(0, cut) : lines).join(' ').replace(/\s+/g, ' ').trim();
  };
  // encaminhamento automático (ex. CRM): bloco "From: … Sent: … To: … Subject: …" no começo; se não sobrar nada, fica o original
  const t = fold(base.replace(/^\s*(from|de):[\s\S]{0,600}?\b(subject|assunto):[^\n]*\n?/i, '')) || fold(base);
  return t.length > n ? `${t.slice(0, n).replace(/\s+\S*$/, '')}…` : t;
}
