// Contas a pagar: procura e-mails de cobrança num período, baixa os anexos, lê os boletos (linha digitável validada)
// e consolida por boleto (lembretes repetidos do mesmo boleto viram uma linha só).
// Segurança (padrão ligado): cada e-mail passa pela mesma análise do outlook_scan_threats (veredito da Microsoft,
// autenticação, marca imitada, links, anexos perigosos) e os anexos passam pelo Microsoft Defender numa varredura só.
// Boleto de e-mail suspeito sai marcado: boleto falso é o golpe mais comum contra o financeiro.
import PostalMime from 'postal-mime';
import { existsSync, mkdirSync, rmSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { findBoletos } from './boleto.js';
import { stripQuotes } from './quotes.js';
import { DIR } from './config.js';
import { saveAttachment, safeName, defaultDownloadDir, stamp } from './files.js';
import { assessMessage, defenderScan, ownDomainsOf, UNSOLICITED } from './scan.js';
import { supplierName } from './billspack.js';
import { checkSuppliers, learnSuppliers, markOf, readMarks } from './registry.js';
import { buildAlerts, classify, cnpjDivergences, findAmounts, findDueDates, ownProfile, suggestAction, summarizeBody } from './billsinfo.js';

const LEVEL = { baixo: 0, 'médio': 1, alto: 2 };

export const BILL_WORDS = /boleto|fatura|cobran|vencimento|vence |pagamento|duplicata|segunda via|2ª via|invoice|nota fiscal|nfs-?e|nf-?e/i;

const day = (d) => d.toISOString().slice(0, 10);

export async function findBills(bridge, a, report = () => {}) {
  const today = new Date();
  const since = a.since || day(new Date(today.getTime() - 30 * 864e5));
  const mailboxes = a.mailboxes?.length ? a.mailboxes : [null];
  const words = a.keywords ? new RegExp(a.keywords, 'i') : BILL_WORDS;
  const dirBase = a.dir || join(defaultDownloadDir(), 'contas');
  const max = a.max_messages || 150;

  // 1) candidatos: e-mails do período cujo assunto/prévia/remetente parece cobrança
  const cands = [];
  for (const mb of mailboxes) {
    const folders = await bridge.request('resolve_folders', { mailbox: mb, folder: a.folder || 'inbox' });
    for (const f of folders) {
      for (let off = 0; ;) {
        const page = await bridge.request('find_page', { mailbox: mb, ref: f.ref, label: f.label, filters: { since, until: a.until }, offset: off, max: 500 }, 180000);
        for (const it of page.items) {
          if (words.test(`${it.subject} ${it.preview} ${it.from}`)) cands.push({ ...it, mailbox: mb });
        }
        off += page.items.length;
        if (!page.items.length || page.last) break;
      }
    }
  }
  cands.sort((x, y) => String(y.received).localeCompare(String(x.received)));
  const capped = cands.length > max;
  const work = cands.slice(0, max);

  // 2) para cada candidato: segurança + boletos no corpo e nos anexos (PDF/HTML/texto/imagem/compactado)
  const sec = a.security !== false, useDef = sec && a.defender !== false;
  const ownDomains = sec ? await ownDomainsOf(bridge) : [];
  const qroot = join(DIR, 'quarentena', `contas_${stamp()}`);
  const messages = [];
  let n = 0;
  for (const m of work) {
    report(++n, work.length, m.subject);
    const entry = { mailbox: m.mailbox, received: m.received, from: m.from, subject: m.subject, id: m.id, boletos: [], arquivos: [], _body: '', _docs: [] };
    try {
      const [b] = await bridge.request('get_bodies', { mailbox: m.mailbox, ids: [m.id], max_chars: 50000 });
      entry._body = b?.body || '';
      for (const bo of findBoletos(entry._body)) entry.boletos.push({ ...bo, fonte: 'corpo do e-mail' });
      let b64;
      if (sec || m.has_attachments) ({ b64 } = await bridge.request('get_mime', { mailbox: m.mailbox, id: m.id }, 180000));
      if (sec) {
        const qdir = join(qroot, String(m.id).slice(-12).replace(/[^A-Za-z0-9]/g, '') || String(n));
        try {
          const { r, sc } = await assessMessage(bridge, { mailbox: m.mailbox, id: m.id, received: m.received, b64, ownDomains, defender: false, qdir });
          entry.risco = { score: sc.score, nivel: sc.level, motivos: r.signals.sort((x, y) => y.pts - x.pts).slice(0, 4).map((s) => s.msg) };
          entry._unsolicited = r.signals.filter((s) => UNSOLICITED.has(s.code)).map((s) => s.code);
          if (useDef && r.attachments.length) {
            mkdirSync(qdir, { recursive: true });
            entry._written = r.attachments.map((att) => { const f = join(qdir, safeName(att.name, 100)); if (!existsSync(f)) writeFileSync(f, att.buf); return f; });
            entry._qdir = qdir;
          }
        } catch (e) { entry.risco = { erro: e.message }; }
      }
      if (m.has_attachments) {
        const parsed = await PostalMime.parse(Buffer.from(b64, 'base64'), { attachmentEncoding: 'base64' });
        // PDF (com OCR se digitalizado), HTML, texto, fotos de boleto (OCR; imagens < 15 KB costumam ser logos) e compactados
        const docs = parsed.attachments.filter((x) => x.disposition !== 'inline' && (
          /pdf|html|text|zip|x-7z|x-rar|\.(zip|7z|rar)$/i.test(`${x.mimeType} ${x.filename}`)
          || (/^image\/(jpe?g|png|tiff?|bmp)/i.test(x.mimeType) && x.content.length * 0.75 >= 15 * 1024)));
        if (docs.length) {
          const dir = join(dirBase, `${String(m.received).slice(0, 10)}_${safeName(m.subject, 40)}_${String(m.id).slice(-8).replace(/[^A-Za-z0-9]/g, '')}`);
          for (const x of docs) {
            const s = await saveAttachment(dir, { name: x.filename || 'anexo', content_type: x.mimeType, b64: x.content }, { maxChars: 0, previews: false, keepText: true });
            entry.arquivos.push(s.path);
            if (s.full_text) entry._docs.push(s.full_text);
            for (const bo of s.boletos || []) entry.boletos.push({ ...bo, fonte: s.path });
            if (s.text_error || s.text_note) entry.aviso = s.text_error || s.text_note;
          }
        }
      }
    } catch (e) { entry.erro = e.message; }
    messages.push(entry);
  }

  // 2b) Microsoft Defender: uma varredura só, sobre todos os anexos gravados na quarentena (só relata; nada é aberto)
  let defender;
  const withFiles = messages.filter((m) => m._written?.length);
  if (useDef && withFiles.length) {
    report(work.length, work.length, 'Microsoft Defender…');
    await new Promise((ok) => setTimeout(ok, 1500));    // a proteção em tempo real age ao gravar
    const d = await defenderScan(qroot);
    defender = d.error ? { erro: d.error } : { arquivos: withFiles.reduce((s, m) => s + m._written.length, 0), ameacas: 0 };
    for (const m of withFiles) {
      const gone = m._written.filter((f) => !existsSync(f)).map((f) => f.split(/[\\/]/).pop());
      const dir = resolve(m._qdir).toLowerCase();
      const hits = (d.threats || []).filter((t) => (t.paths || []).some((p) => resolve(p).toLowerCase().startsWith(dir)));
      if (gone.length || hits.length) {
        defender.ameacas++;
        m.risco = { score: 100, nivel: 'alto', motivos: [`Microsoft Defender detectou ameaça${hits[0] ? `: ${hits[0].threat}` : ` (removido pela proteção em tempo real: ${gone.join(', ')})`}`, ...(m.risco?.motivos || [])].slice(0, 4) };
      }
    }
    if (!defender.erro && !defender.ameacas) rmSync(qroot, { recursive: true, force: true });   // limpo: não guarda cópia
    else defender.quarentena = qroot;
  } else if (sec) rmSync(qroot, { recursive: true, force: true });
  for (const m of messages) { delete m._written; delete m._qdir; }

  // 2c) conteúdo: tipo, valores, vencimentos e CNPJs (corpo sem histórico citado + texto dos anexos)
  const domainOf = (from) => addrOf(from).split('@')[1]?.toLowerCase() || '';
  const myDomains = ownDomains.length ? ownDomains : await ownDomainsOf(bridge).catch(() => []);
  const prof = ownProfile(myDomains, messages.map((m) => ({ domain: domainOf(m.from), text: [m._body, ...m._docs].join('\n') })), a.own_cnpjs || []);
  for (const m of messages) {
    const own = stripQuotes(m._body).text, docs = m._docs.join('\n'), all = `${own}\n${docs}`;
    m._valores = findAmounts(all, 40);
    m._venc = findDueDates(all);
    m._cnpj = cnpjDivergences(all, prof);
    // cobrança com CNPJ/razão social trocados é marca de disparo em massa (golpe): soma ao risco do e-mail
    if (m._cnpj.length && !m.risco?.erro) {
      const score = Math.min(100, (m.risco?.score || 0) + 30);
      m.risco = { score, nivel: score >= 60 ? 'alto' : score >= 30 ? 'médio' : 'baixo',
        motivos: [`dados cadastrais trocados: ${m._cnpj[0]}`, ...(m.risco?.motivos || [])].slice(0, 4) };
    }
    if (!m.boletos.length) {
      m.tipo = classify({ subject: m.subject, from: m.from, body: own, docsText: docs, amounts: m._valores, dues: m._venc, ownDomains: myDomains });
      m.resumo = summarizeBody(m._body, 320, docs);
    }
  }
  // arquivos que são boleto (de qualquer e-mail) não entram como "documentos" de outro boleto
  const boletoFiles = new Set(messages.flatMap((m) => m.boletos.map((b) => b.fonte)));

  // 3) consolida por linha digitável
  const worst = (a, b) => (!a ? b : !b ? a : (LEVEL[b.nivel] ?? -1) > (LEVEL[a.nivel] ?? -1) ? b : a);
  const byLinha = new Map();
  for (const m of messages) {
    for (const b of m.boletos) {
      const cur = byLinha.get(b.linha) || { ...b, emails: [] };
      if (m.risco?.nivel && m.risco.nivel !== 'baixo') cur.risco = worst(cur.risco, m.risco);
      if (!cur.emails.some((e) => e.id === m.id)) cur.emails.push({ received: m.received, from: m.from, subject: m.subject, mailbox: m.mailbox || 'minha caixa', id: m.id });
      if (!cur.arquivo && b.fonte !== 'corpo do e-mail') cur.arquivo = b.fonte;
      cur._docs = [...new Set([...(cur._docs || []), ...m.arquivos])];
      cur._cnpj = [...new Set([...(cur._cnpj || []), ...m._cnpj])];
      if (!cur._resumo) cur._resumo = summarizeBody(m._body, 320, m._docs.join('\n'));
      byLinha.set(b.linha, cur);
    }
  }
  const t = day(today);
  const boletos = [...byLinha.values()].map(({ fonte, linha, codigo_barras, valido, vencimento_texto, _docs, _cnpj, _resumo, ...b }) => hide({
    situacao: !b.vencimento ? 'sem vencimento' : b.vencimento < t ? 'vencido' : b.vencimento === t ? 'vence hoje' : 'a vencer',
    vencimento: b.vencimento, valor: b.valor, banco: b.banco_nome || b.banco || (b.tipo === 'arrecadacao' ? 'Arrecadação (conta de consumo/convênio)' : b.tipo), beneficiario_email: b.emails[0].from,
    assunto: b.emails[0].subject, linha_digitavel: b.linha_formatada, codigo_barras, arquivo: b.arquivo,
    // resposta enxuta: o e-mail mais recente + quantos lembretes repetem o mesmo boleto
    email_id: b.emails[0].id, mailbox: mailboxes.length > 1 ? b.emails[0].mailbox : undefined,
    recebido: String(b.emails[0].received || '').slice(0, 10), lembretes: b.emails.length > 1 ? b.emails.length : undefined,
    risco: b.risco ? { nivel: b.risco.nivel, motivos: b.risco.motivos } : undefined,
    alerta: b.risco ? 'E-MAIL SUSPEITO: não pague sem confirmar o boleto com o fornecedor por outro canal (telefone conhecido, portal oficial).' : undefined,
    remetente: b.emails[0].from, resumo: _resumo,
    documentos: (_docs || []).filter((f) => !boletoFiles.has(f)).length ? _docs.filter((f) => !boletoFiles.has(f)) : undefined,
  }, { _cnpj, _fornecedor: supplierName(b.emails[0].from), _ids: b.emails.map((e) => e.id), _last: b.emails.map((e) => String(e.received || '')).sort().at(-1) })).sort((x, y) => String(x.vencimento || '9999').localeCompare(String(y.vencimento || '9999')));

  // marcas do usuário (outlook_mark): pago/ignorar saem das contas em aberto; lembrete depois de "pago" vira alerta
  const marks = readMarks(), CLOSED = /^(pago|paga|ignorar|ignorado|cancelado|quitado)$/i;
  const marcados = [], extraAlerts = [];
  const openBoletos = [];
  for (const b of boletos) {
    const mk = markOf(marks, { linha: b.linha_digitavel, codigo_barras: b.codigo_barras, ids: b._ids });
    if (mk && CLOSED.test(mk.status)) {
      marcados.push({ marca: mk.status, em: mk.at.slice(0, 10), nota: mk.note, fornecedor: b._fornecedor, valor: b.valor, vencimento: b.vencimento, email_id: b.email_id });
      if (/^pag|quit/i.test(mk.status) && b._last > mk.at) extraAlerts.push({ tipo: 'lembrete_apos_pago', gravidade: 'média', email_id: b.email_id,
        texto: `Chegou lembrete do boleto de R$ ${b.valor} (${b._fornecedor}, venc. ${b.vencimento}) depois de marcado como pago em ${mk.at.slice(0, 10)}: confira se o pagamento foi compensado e envie o comprovante.` });
      continue;
    }
    if (mk) b.marca = mk.status;
    openBoletos.push(b);
  }
  boletos.length = 0; boletos.push(...openBoletos);
  // fornecedores (registry): conta do beneficiário diferente da habitual / valor fora do padrão; depois aprende os novos
  extraAlerts.push(...checkSuppliers(boletos));
  learnSuppliers(boletos);

  const sum = (arr) => Math.round(arr.reduce((s, b) => s + (b.valor || 0), 0) * 100) / 100;
  const groups = semBoleto(messages.filter((m) => !m.boletos.length), mailboxes.length > 1).filter((g) => {
    const mk = markOf(marks, { ids: g._ids });
    if (mk && CLOSED.test(mk.status)) { marcados.push({ marca: mk.status, em: mk.at.slice(0, 10), nota: mk.note, assunto: g.assunto, de: g.de, id: g.id }); return false; }
    if (mk) g.marca = mk.status;
    return true;
  });
  const cobr = groups.filter((g) => g.tipo === 'cobranca' || g.tipo === 'outro'), info = groups.filter((g) => !cobr.includes(g));
  // cobrança possivelmente não solicitada (só das que seguem em aberto): um alerta por remetente + verificação indicada
  const closedMsg = (m) => { const mk = markOf(marks, { ids: [m.id] }); return !!(mk && CLOSED.test(mk.status)); };
  const unsol = messages.filter((m) => m._unsolicited?.length && !closedMsg(m)
    && !(m.boletos.length && m.boletos.every((bo) => !boletos.some((b) => b.linha_digitavel === bo.linha_formatada))));
  const bySender = new Map();
  for (const m of unsol) { const k = addrOf(m.from); if (!bySender.has(k)) bySender.set(k, []); bySender.get(k).push(m); }
  for (const [de, ms] of bySender) {
    const why = [...new Set(ms.flatMap((m) => m._unsolicited))].map((c) => ({ proposal_boleto: 'boleto-proposta (pagar = aceitar a oferta)', unsolicited_charge: 'cobra a conclusão de um pedido', first_contact: 'primeiro e-mail do remetente já cobrando' }[c])).join('; ');
    extraAlerts.push({ tipo: 'possivelmente_nao_solicitada', gravidade: 'alta', ids: ms.map((m) => m.id), mailbox: ms[0].mailbox || undefined,
      texto: `${ms.length} cobrança(s) de ${de} ("${ms[0].subject}") parecem não solicitadas (${why}). Antes de recomendar pagamento, rode outlook_verify_charge {id: ${ms[0].id}${ms[0].mailbox ? `, mailbox: ${ms[0].mailbox}` : ''}} e siga a skill verificar-cobranca.` });
  }
  const alertas = [...extraAlerts.filter((x) => x.gravidade === 'alta'), ...buildAlerts({ boletos, groups, today: t }).map(({ boletos: _b, ...x }) => x), ...extraAlerts.filter((x) => x.gravidade !== 'alta')];
  const out = {
    periodo: { since, until: a.until || t }, caixas: mailboxes.map((x) => x || 'minha caixa'),
    emails_analisados: work.length, candidatos: cands.length, capped: capped || undefined,
    resumo: {
      boletos: boletos.length, total: sum(boletos),
      vencidos: { n: boletos.filter((b) => b.situacao === 'vencido').length, total: sum(boletos.filter((b) => b.situacao === 'vencido')) },
      a_vencer: { n: boletos.filter((b) => b.situacao !== 'vencido').length, total: sum(boletos.filter((b) => b.situacao !== 'vencido')) },
      suspeitos: boletos.some((b) => b.risco) ? { n: boletos.filter((b) => b.risco).length, total: sum(boletos.filter((b) => b.risco)) } : undefined,
    },
    // e-mails de cobrança suspeitos (com ou sem boleto), do mais grave para o menos
    seguranca: sec ? {
      verificados: messages.filter((m) => m.risco && !m.risco.erro).length,
      alto: messages.filter((m) => m.risco?.nivel === 'alto').length, medio: messages.filter((m) => m.risco?.nivel === 'médio').length,
      defender: useDef ? (defender || { arquivos: 0, ameacas: 0 }) : 'desligado',
      suspeitos: messages.filter((m) => m.risco?.nivel && m.risco.nivel !== 'baixo').sort((x, y) => y.risco.score - x.risco.score).map((m) => ({
        nivel: m.risco.nivel, score: m.risco.score, recebido: String(m.received || '').slice(0, 10), de: addrOf(m.from), assunto: m.subject, id: m.id,
        mailbox: mailboxes.length > 1 ? m.mailbox || 'minha caixa' : undefined, motivos: m.risco.motivos, boletos: m.boletos.length || undefined })),
      next: messages.some((m) => m.risco?.nivel === 'alto') ? 'Mostre os suspeitos ao usuário. Com o OK dele, mova-os para o lixo eletrônico com outlook_update_messages {ids, action:{move_to:"junkemail"}} (reversível).' : undefined,
    } : undefined,
    boletos,
    // cobranças sem boleto legível (ex. PDF escaneado, link para portal, nota fiscal sem boleto)
    // agrupado por remetente + assunto (lembretes repetidos viram uma linha com "n")
    sem_boleto: cobr.map(pub),
    // nada a pagar agora: notas fiscais avulsas, avisos, confirmações de pagamento, propaganda
    informativos: info.map((g) => ({ tipo: g.tipo, recebido: g.recebido, de: g.de, assunto: g.assunto, id: g.id, n: g.n, resumo: g.resumo,
      anexos: g.arquivos?.length || undefined, mailbox: g.mailbox })),
    alertas: alertas.length ? alertas : undefined,
    // já resolvidos pelo usuário (outlook_mark): fora das contas em aberto e dos totais
    ja_marcados: marcados.length ? marcados : undefined,
    empresas_do_grupo: prof.cnpjs.size ? Object.entries(prof.names).map(([cnpj, nome]) => ({ cnpj, nome })) : undefined,
    pasta_arquivos: dirBase,
  };
  Object.defineProperty(out, '_groups', { value: groups, enumerable: false });
  return out;
}

const hide = (obj, priv) => { for (const [k, v] of Object.entries(priv)) Object.defineProperty(obj, k, { value: v, enumerable: false }); return obj; };
const pub = (g) => ({ tipo: g.tipo, recebido: g.recebido, de: g.de, assunto: g.assunto, id: g.id, n: g.n, mailbox: g.mailbox,
  valores: g.valores, vencimentos: g.vencimentos?.length ? g.vencimentos : undefined, resumo: g.resumo, acao: g.acao,
  anexos: g.arquivos?.length || undefined, aviso: g.aviso, risco: g.risco, marca: g.marca });

const addrOf = (from) => (String(from || '').match(/<([^>]+)>/)?.[1] || String(from || '')).trim();
// num grupo de e-mails do mesmo assunto, uma cobrança vale mais que uma confirmação de pagamento (ex.: lembrete + resposta)
const RANK = { cobranca: 0, pago: 1, nota_fiscal: 2, aviso: 3, propaganda: 4, interno: 5, outro: 6 };
function semBoleto(list, multi) {
  const groups = new Map();
  for (const m of list) {
    const k = `${addrOf(m.from).toLowerCase()}|${String(m.subject || '').replace(/^((re|res|enc|fw|fwd|tr)\s*:\s*)+/i, '').trim().toLowerCase()}`;
    const g = groups.get(k);
    const merge = (a, b) => [...a, ...b.filter((v) => !a.some((x) => x.moeda === v.moeda && Math.abs(x.valor - v.valor) < 0.005))];
    if (g) {
      g.n = (g.n || 1) + 1; g._ids.push(m.id);
      g._valores = merge(g._valores, m._valores);
      g.vencimentos = [...new Set([...g.vencimentos, ...m._venc])].sort();
      g.arquivos = [...new Set([...g.arquivos, ...m.arquivos])];
      g._cnpj = [...new Set([...g._cnpj, ...m._cnpj])];
      if (!g.resumo && m.resumo) g.resumo = m.resumo;
      // o tipo mais "forte" do grupo vale (um lembrete de cobrança pesa mais que um aviso)
      if (RANK[m.tipo] < RANK[g.tipo]) g.tipo = m.tipo;
      continue;
    }
    groups.set(k, { tipo: m.tipo, recebido: String(m.received || '').slice(0, 10), from: m.from, de: addrOf(m.from), assunto: m.subject, id: m.id,
      mailbox: multi ? m.mailbox || 'minha caixa' : undefined, arquivos: [...m.arquivos], aviso: m.aviso || m.erro, resumo: m.resumo,
      risco: m.risco?.nivel && m.risco.nivel !== 'baixo' ? m.risco.nivel : undefined,
      _ids: [m.id], _valores: m._valores, vencimentos: [...m._venc].sort(), _cnpj: [...m._cnpj] });
  }
  return [...groups.values()].map((g) => {
    g.valores = g._valores.length ? g._valores.slice(0, 5).map((v) => ({ moeda: v.moeda, valor: v.valor, contexto: v.contexto || undefined })) : undefined;
    g.acao = suggestAction(g.tipo, { amounts: g._valores, risco: g.risco });
    for (const k of ['_ids', '_valores', '_cnpj', 'from']) Object.defineProperty(g, k, { value: g[k], enumerable: false });
    return g;
  });
}
