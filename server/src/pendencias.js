// Relatório de pendências (PDF, A4 retrato) no formato do painel "Pendências": indicadores, tabela por categoria × criticidade,
// "Como ler", uma tabela por criticidade (ordenada por prazo) e o detalhe de cada pendência com o resumo das mensagens e o link
// para o PDF da conversa. O conteúdo (título, criticidade, próximo passo, resumo) vem de quem chama (o agente, depois de ler as
// conversas com outlook_threads/outlook_thread); aqui se calcula o resto: prazos, contagens, mensagens e PDFs das conversas.
import { join, dirname } from 'node:path';
import { homedir } from 'node:os';
import { existsSync, mkdirSync, readFileSync, readdirSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { pathToFileURL } from 'node:url';
import { htmlToPdf, threadToPdf, normSubject } from './pdf.js';
import { readThread, excerpt, listThreads } from './threads.js';
import { ownDomainsOf } from './scan.js';
import { fromHandle } from './handles.js';
import { safeName } from './files.js';

const TZ = 'America/Sao_Paulo';
const DAY = 86400000;
const esc = (s) => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const todayIso = () => new Date().toLocaleDateString('sv-SE', { timeZone: TZ });
const br = (isoD) => isoD.split('-').reverse().join('/');

export const CRIT = { alta: 'Alta', media: 'Média', baixa: 'Baixa' };
export const ANDAMENTO = ['A verificar', 'A fazer', 'Em andamento', 'Aguardando terceiros', 'Bloqueado'];
const CAT_COLORS = { faturas: '#2F6FDE', 'relações institucionais': '#7B4FD6', 'relacoes institucionais': '#7B4FD6', 'regulatório e fiscal': '#C8501E',
  'regulatorio e fiscal': '#C8501E', operacional: '#148A5B' };
const PALETTE = ['#2F6FDE', '#7B4FD6', '#C8501E', '#148A5B', '#B8860B', '#0E8C9A', '#C2185B', '#5D6B7A'];

export function parseDate(s) {
  if (!s) return null;
  const t = String(s).trim();
  let m = /^(\d{4})-(\d{2})-(\d{2})/.exec(t);
  if (m) return `${m[1]}-${m[2]}-${m[3]}`;
  m = /^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/.exec(t);
  if (m) return `${m[3].length === 2 ? `20${m[3]}` : m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`;
  throw new Error(`prazo inválido: "${s}" (use AAAA-MM-DD ou DD/MM/AAAA)`);
}
const critKey = (c) => { const k = String(c || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, ''); if (!CRIT[k]) throw new Error(`criticidade inválida: "${c}" (alta, media, baixa)`); return k; };

// prazo → { dias, classe, texto }
export function dueInfo(prazo, asOf) {
  if (!prazo) return { dias: null, classe: 'none', texto: 'Sem prazo' };
  const d = Math.round((Date.parse(`${prazo}T00:00:00Z`) - Date.parse(`${asOf}T00:00:00Z`)) / DAY);
  if (d < 0) return { dias: d, classe: 'late', texto: `vencido há ${-d} d` };
  if (d === 0) return { dias: 0, classe: 'soon', texto: 'vence hoje' };
  return { dias: d, classe: d <= 14 ? 'soon' : 'ok', texto: `em ${d} d` };
}

// ordena: vencidos primeiro (mais antigos antes), depois por prazo, sem prazo ao fim
const byDue = (a, b) => (a.prazo ? 0 : 1) - (b.prazo ? 0 : 1) || String(a.prazo || '').localeCompare(String(b.prazo || ''));

export function prepareItems(items, { asOf, owner }) {
  const cats = [];
  const norm = items.map((it, i) => {
    if (!it.titulo) throw new Error(`item ${i + 1}: falta "titulo"`);
    const cat = String(it.categoria || 'Outros').trim();
    if (!cats.includes(cat)) cats.push(cat);
    const prazo = parseDate(it.prazo);
    return { ...it, _i: i, categoria: cat, crit: critKey(it.criticidade || 'media'), prazo, andamento: it.andamento || 'A fazer',
      responsavel: String(it.responsavel || '').trim() || null, due: dueInfo(prazo, asOf) };
  });
  const order = ['alta', 'media', 'baixa'];
  const sorted = order.flatMap((c) => norm.filter((x) => x.crit === c).sort(byDue));
  sorted.forEach((x, k) => { x.n = k + 1; });
  const colors = Object.fromEntries(cats.map((c, i) => [c, CAT_COLORS[c.toLowerCase()] || PALETTE[i % PALETTE.length]]));
  const ownerLow = String(owner || '').toLowerCase();
  const kpi = {
    aberto: sorted.length, alta: sorted.filter((x) => x.crit === 'alta').length, vencido: sorted.filter((x) => x.due.classe === 'late').length,
    em14: sorted.filter((x) => x.due.dias != null && x.due.dias >= 0 && x.due.dias <= 14).length,
    dono: owner ? sorted.filter((x) => x.responsavel && x.responsavel.toLowerCase().includes(ownerLow)).length : null,
    sem: sorted.filter((x) => !x.responsavel).length,
  };
  const porCat = cats.map((c) => {
    const xs = sorted.filter((x) => x.categoria === c);
    return { categoria: c, alta: xs.filter((x) => x.crit === 'alta').length, media: xs.filter((x) => x.crit === 'media').length,
      baixa: xs.filter((x) => x.crit === 'baixa').length, total: xs.length, vencidas: xs.filter((x) => x.due.classe === 'late').length };
  }).sort((a, b) => b.total - a.total);
  return { items: sorted, colors, kpi, porCat };
}

// ---------------------------------------------------------------- HTML
const CSS = `
@page { size: A4 portrait; margin: 12mm 10mm 14mm; }
* { box-sizing: border-box; }
body { font-family: "Segoe UI", Arial, sans-serif; color: #1b1f24; font-size: 8.4pt; margin: 0; }
.top { display: flex; justify-content: space-between; align-items: flex-end; border-bottom: 2.5px solid #1b1f24; padding-bottom: 6px; }
.top h1 { font-size: 19pt; margin: 0; font-weight: 700; }
.top .sub { color: #555; font-size: 9pt; margin-top: 2px; }
.top .right { text-align: right; color: #555; font-size: 8.4pt; }
.kpis { display: grid; grid-template-columns: repeat(6, 1fr); gap: 6px; margin: 10px 0 12px; }
.kpi { border: 1px solid #d7dbe0; border-radius: 6px; padding: 6px 8px; }
.kpi b { display: block; font-size: 17pt; line-height: 1.1; }
.kpi span { color: #555; font-size: 7.6pt; }
.kpi.red b { color: #C62828; } .kpi.orange b { color: #B26A00; }
.two { display: grid; grid-template-columns: 1.15fr 1fr; gap: 16px; margin-bottom: 10px; }
h3 { font-size: 9.6pt; margin: 0 0 4px; }
table { border-collapse: collapse; width: 100%; }
.cat td, .cat th { padding: 3px 4px; border-bottom: 1px solid #e3e6ea; text-align: right; }
.cat th { color: #555; font-weight: 600; font-size: 7.8pt; }
.cat td:first-child, .cat th:first-child { text-align: left; }
.cat tr.tot td { font-weight: 700; border-bottom: none; }
.dot { display: inline-block; width: 7px; height: 7px; border-radius: 50%; margin-right: 5px; vertical-align: 1px; }
.howto p { margin: 0 0 4px; color: #333; font-size: 7.9pt; }
.sec { display: flex; align-items: center; gap: 8px; margin: 14px 0 4px; break-after: avoid; }
.sec h2 { font-size: 12pt; margin: 0; }
.sec .cnt { color: #666; font-size: 8pt; }
.badge { border-radius: 9px; padding: 1px 8px; font-size: 7.6pt; font-weight: 600; }
.b-alta { background: #FDE2E2; color: #B71C1C; } .b-media { background: #FFF0D6; color: #8A5A00; } .b-baixa { background: #E8EBEF; color: #444; }
.items th { background: #EEF1F5; color: #444; font-size: 7.6pt; text-align: left; padding: 4px 5px; }
.items td { vertical-align: top; padding: 5px 5px; border-bottom: 1px solid #e3e6ea; }
.items tr { break-inside: avoid; }
.items .n { color: #888; width: 22px; }
.items .t b { font-size: 8.6pt; }
.items .cp { color: #666; font-size: 7.3pt; margin-top: 1px; }
.items .rs { color: #444; font-size: 7.5pt; margin-top: 3px; }
.items .lk { font-size: 7.3pt; margin-top: 3px; }
a { color: #1F5BBF; text-decoration: none; }
.resp b { font-weight: 700; } .resp .none { color: #888; }
.pill { display: inline-block; margin-top: 2px; border-radius: 8px; padding: 0 6px; font-size: 7pt; background: #EEF0F3; color: #555; }
.p-em-andamento { background: #E3EEFF; color: #1F5BBF; } .p-aguardando-terceiros { background: #FFF0D6; color: #8A5A00; }
.p-bloqueado { background: #FDE2E2; color: #B71C1C; } .p-a-verificar { background: #FFF6E5; color: #A86400; border: 1px dashed #E0A040; }
.due b { display: block; } .due small { font-size: 7.2pt; white-space: nowrap; }
.late b, .late small { color: #C62828; } .soon b, .soon small { color: #B26A00; } .none { color: #999; } .ok small { color: #666; }
.foot { color: #888; font-size: 7.3pt; border-top: 1px solid #ddd; margin-top: 12px; padding-top: 5px; }
.det { margin-top: 6px; }
.dit { border-top: 1.5px solid #1F3864; padding-top: 5px; margin-top: 12px; }
.dit h4 { margin: 0 0 2px; font-size: 9.6pt; color: #1F3864; break-after: avoid; }
.dit .meta { color: #555; font-size: 7.6pt; margin-bottom: 4px; }
.dit .res { margin: 3px 0 5px; font-size: 8.2pt; }
.msgs td, .msgs th { padding: 3px 4px; border-bottom: 1px solid #eceff2; vertical-align: top; font-size: 7.6pt; }
.msgs th { text-align: left; color: #555; background: #F5F7FA; }
.msgs tr { break-inside: avoid; }
.msgs td.d { white-space: nowrap; width: 78px; color: #555; } .msgs td.f { width: 120px; }
.pb { break-before: page; }
.nv { margin-top: 3px; font-size: 7.4pt; color: #0B5E3B; background: #E6F4EC; border-left: 3px solid #1E8E5A; padding: 2px 5px; }
.new { display: inline-block; margin-left: 4px; border-radius: 6px; padding: 0 4px; font-size: 6.8pt; background: #1E8E5A; color: #fff; }
`;

// na tabela, só o começo do resumo (o texto inteiro fica no detalhe)
const short = (t, n) => { const s = String(t); if (s.length <= n) return s; const c = s.slice(0, n); const p = c.lastIndexOf('. '); return p > n * 0.5 ? c.slice(0, p + 1) : `${c.replace(/\s+\S*$/, '')}…`; };
const andamentoClass = (s) => `p-${String(s).toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, '-')}`;

export function renderHtml({ title, subtitle, asOf, source, notes = [], owner, prep, details = true }) {
  const { items, colors, kpi, porCat } = prep;
  const card = (n, label, cls = '') => `<div class="kpi ${cls}"><b>${n}</b><span>${esc(label)}</span></div>`;
  const tot = porCat.reduce((t, c) => ({ alta: t.alta + c.alta, media: t.media + c.media, baixa: t.baixa + c.baixa, total: t.total + c.total, vencidas: t.vencidas + c.vencidas }),
    { alta: 0, media: 0, baixa: 0, total: 0, vencidas: 0 });
  const catRows = porCat.map((c) => `<tr><td><span class="dot" style="background:${colors[c.categoria]}"></span>${esc(c.categoria)}</td><td>${c.alta}</td><td>${c.media}</td><td>${c.baixa}</td><td><b>${c.total}</b></td><td>${c.vencidas}</td></tr>`).join('');
  const row = (x) => `<tr>
<td class="n">${x.n}</td>
<td class="t"><b>${esc(x.titulo)}</b>${x.contraparte ? `<div class="cp">${esc(x.contraparte)}</div>` : ''}${x.resumo ? `<div class="rs">${esc(short(x.resumo, 210))}</div>` : ''}${x.novidade ? `<div class="nv"><b>Novo:</b> ${esc(x.novidade)}</div>` : ''}
${x._pdf ? `<div class="lk"><a href="${x._pdfUrl}">Conversa (PDF) · ${x._nmsgs} msg${x._nmsgs === 1 ? '' : 's'}</a>${details ? ` · <a href="#d${x.n}">detalhe</a>` : ''}</div>` : ''}</td>
<td><span class="dot" style="background:${colors[x.categoria]}"></span>${esc(x.categoria)}</td>
<td class="resp">${x.responsavel ? `<b>${esc(x.responsavel)}</b>` : '<span class="none">Sem responsável</span>'}<br><span class="pill ${andamentoClass(x.andamento)}">${esc(x.andamento)}</span></td>
<td class="due ${x.due.classe}">${x.prazo ? `<b>${br(x.prazo)}</b><small>${x.due.texto}</small>` : '<span class="none">Sem prazo</span>'}</td>
<td>${esc(x.proximo_passo || '')}</td></tr>`;
  const sections = ['alta', 'media', 'baixa'].map((c) => {
    const xs = items.filter((x) => x.crit === c);
    if (!xs.length) return '';
    return `<div class="sec"><span class="badge b-${c}">${CRIT[c]}</span><h2>Criticidade ${CRIT[c].toLowerCase()}</h2><span class="cnt">${xs.length} ${xs.length === 1 ? 'item' : 'itens'}</span></div>
<table class="items"><colgroup><col style="width:4%"><col style="width:32%"><col style="width:13%"><col style="width:13%"><col style="width:13%"><col style="width:25%"></colgroup>
<thead><tr><th>#</th><th>Pendência</th><th>Categoria</th><th>Responsável</th><th>Prazo</th><th>Próximo passo</th></tr></thead><tbody>${xs.map(row).join('')}</tbody></table>`;
  }).join('');
  const detail = details && items.some((x) => x._msgs?.length || x.resumo) ? `<div class="pb"></div><div class="sec"><h2>Detalhe das pendências</h2><span class="cnt">resumo e mensagens de cada conversa</span></div>
${items.map((x) => `<div class="dit" id="d${x.n}"><h4>${x.n}. ${esc(x.titulo)}</h4>
<div class="meta">${esc(CRIT[x.crit])} · ${esc(x.categoria)} · ${x.prazo ? `prazo ${br(x.prazo)} (${x.due.texto})` : 'sem prazo'} · ${esc(x.responsavel || 'sem responsável')} · ${esc(x.andamento)}${x.contraparte ? ` · ${esc(x.contraparte)}` : ''}</div>
${x.novidade ? `<div class="nv"><b>Novo:</b> ${esc(x.novidade)}</div>` : ''}${x.resumo ? `<div class="res"><b>Resumo:</b> ${esc(x.resumo)}</div>` : ''}${x.proximo_passo ? `<div class="res"><b>Próximo passo:</b> ${esc(x.proximo_passo)}</div>` : ''}
${x._msgs?.length ? `<table class="msgs"><thead><tr><th>Data</th><th>De</th><th>Mensagem (resumo)</th></tr></thead><tbody>${x._msgs.map((m) => `<tr><td class="d">${esc(m.data)}${m.novo ? '<span class="new">novo</span>' : ''}</td><td class="f">${esc(m.de)}</td><td>${esc(m.resumo)}</td></tr>`).join('')}</tbody></table>` : ''}
${x._pdf ? `<div class="lk" style="margin-top:3px;font-size:7.6pt"><a href="${x._pdfUrl}">Abrir a conversa completa (PDF): ${esc(x._pdfRel)}</a></div>` : ''}
${x._erro ? `<div class="meta" style="color:#B71C1C">${esc(x._erro)}</div>` : ''}</div>`).join('')}` : '';
  return `<!DOCTYPE html><html lang="pt-BR"><head><meta charset="utf-8">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src data:; style-src 'unsafe-inline'">
<title>${esc(title)}</title><style>${CSS}</style></head><body>
<div class="top"><div><h1>${esc(title)}</h1><div class="sub">${esc(subtitle)}</div></div>
<div class="right">Posição em ${br(asOf)}${source ? `<br>Fonte: ${esc(source)}` : ''}</div></div>
<div class="kpis">${card(kpi.aberto, 'Em aberto')}${card(kpi.alta, 'Criticidade alta', 'red')}${card(kpi.vencido, 'Prazo vencido', 'red')}${card(kpi.em14, 'Vence em até 14 dias', 'orange')}
${owner ? card(kpi.dono, `Com ${owner}`) : card(items.length - kpi.sem, 'Com responsável')}${card(kpi.sem, 'Sem responsável')}</div>
<div class="two"><div><h3>Por categoria e criticidade</h3><table class="cat"><thead><tr><th>Categoria</th><th>Alta</th><th>Média</th><th>Baixa</th><th>Total</th><th>Vencidas</th></tr></thead>
<tbody>${catRows}<tr class="tot"><td>Total</td><td>${tot.alta}</td><td>${tot.media}</td><td>${tot.baixa}</td><td>${tot.total}</td><td>${tot.vencidas}</td></tr></tbody></table></div>
<div class="howto"><h3>Como ler</h3><p>Itens agrupados por criticidade e, dentro de cada grupo, ordenados por prazo (vencidos primeiro; sem prazo ao fim).</p>
<p><b>Andamento:</b> ${ANDAMENTO.join(' · ')}. Itens sem andamento definido aparecem como “A fazer”.</p>
<p><b>Prazo:</b> <span style="color:#C62828;font-weight:600">vermelho</span> = vencido; <span style="color:#B26A00;font-weight:600">laranja</span> = vence em até 14 dias.</p>
<p><b>Conversa (PDF):</b> a troca de e-mails completa de cada pendência, em arquivo separado na pasta <i>conversas</i>.</p>
${notes.map((n) => `<p>${esc(n)}</p>`).join('')}</div></div>
${sections}
${detail}
<div class="foot">Gerado em ${br(todayIso())} a partir de e-mails do Microsoft 365${source ? ` (${esc(source)})` : ''}. Itens resolvidos não constam deste relatório.</div>
</body></html>`;
}

// ---------------------------------------------------------------- montagem
export const SPEC_FILE = 'pendencias.json';

// referências de conversa de um item: apelidos (#12), ids longos ou refs [{id, mailbox}] (vindas do pendencias.json)
function itemRefs(x) {
  if (Array.isArray(x.refs) && x.refs.length) return x.refs.map((r) => ({ id: r.id, mailbox: r.mailbox ?? null }));
  return [...(x.thread_ids || []), ...(x.thread_id ? [x.thread_id] : [])].map((v) => {
    const h = fromHandle(v); if (!h) throw new Error(`id inválido: ${v}`);
    return { id: h.id, mailbox: x.mailbox ?? h.mailbox ?? null };
  });
}

export async function buildPendencias(bridge, a, report = () => {}) {
  if (!a.items?.length) throw new Error('informe items (as pendências)');
  const asOf = a.as_of ? parseDate(a.as_of) : todayIso();
  let owner = a.owner;
  if (owner === undefined) {
    try { const acc = String((await bridge.request('status', {}, 15000)).account || ''); const f = acc.split('@')[0].split(/[._-]/)[0]; owner = f ? f[0].toUpperCase() + f.slice(1) : null; }
    catch { owner = null; }
  }
  const title = a.title || 'Pendências';
  const dir = a.output_dir || join(homedir(), 'Downloads', safeName(`${title}_${asOf}`, 80).replace(/\s+/g, '_'));
  const convDir = join(dir, 'conversas');
  const prep = prepareItems(a.items, { asOf, owner });
  const withThread = prep.items.filter((x) => x.refs?.length || x.thread_ids?.length || x.thread_id);
  // gerar de novo na mesma pasta: tira os PDFs de conversa antigos (os nomes mudam com a numeração)
  if (existsSync(convDir)) for (const f of readdirSync(convDir)) if (/\.pdf$/i.test(f)) rmSync(join(convDir, f), { force: true });
  if (withThread.length) mkdirSync(convDir, { recursive: true });
  const vistosAntes = a._vistos || {};   // titulo → [message_id] (atualização: marca as mensagens novas)
  const estado = {};
  const erros = [];
  let k = 0;
  for (const x of prep.items) {
    try { x._refs = (x.refs?.length || x.thread_ids?.length || x.thread_id) ? itemRefs(x) : []; } catch (e) { x._refs = []; x._erro = e.message; }
  }
  for (const x of withThread) {
    report(k++, withThread.length, `conversa ${x.n}: ${x.titulo.slice(0, 40)}`);
    try {
      if (x._erro) throw new Error(x._erro);
      const antes = new Set(vistosAntes[x.titulo] || []);
      const msgs = [], bufs = [], ids = [];
      let ultima = '', faltam = 0;
      for (const r of x._refs) {
        const t = await readThread(bridge, { mailbox: r.mailbox, id: r.id, max_chars_per_message: 4000 });
        t.itens.forEach((m, i) => {
          const mid = t._rows[i]?.message_id || t._rows[i]?.id;
          ids.push(mid);
          if (String(m._received) > ultima) ultima = String(m._received);
          msgs.push({ data: m.data, de: String(m.de || '').replace(/\s*<[^>]+>$/, ''), resumo: excerpt(m._text, a.excerpt_chars || 320), _r: m._received,
            novo: antes.size > 0 && !antes.has(mid) || undefined });
        });
        // mensagem sem MIME (offline, corpus incompleto): fica fora do PDF, mas o item e o estado continuam
        for (const row of t._rows) {
          try { bufs.push(Buffer.from((await bridge.request('get_mime', { mailbox: r.mailbox, id: row.id }, 180000)).b64, 'base64')); }
          catch (e) { if (!/MIME|offline/i.test(e.message)) throw e; faltam++; }
        }
      }
      estado[x.titulo] = { vistos: [...new Set(ids)], ultima, enviados: a._enviados?.[x.titulo]?.length ? a._enviados[x.titulo] : undefined };
      if (faltam) erros.push({ item: x.n, titulo: x.titulo, aviso: `${faltam} mensagem(ns) da conversa sem o e-mail completo no corpus ficaram fora do PDF (rode outlook_sync com content "mime" no período ou gere online)` });
      const seen = new Set();
      x._msgs = msgs.sort((p, q) => String(p._r).localeCompare(String(q._r))).filter((m) => { const key = `${m._r}|${m.de}`; if (seen.has(key)) return false; seen.add(key); return true; });
      x._nmsgs = x._msgs.length;
      if (a.thread_pdfs !== false && bufs.length) {
        const name = `${String(x.n).padStart(2, '0')}_${safeName(normSubject(x.titulo), 60).replace(/[\s_]+/g, '_')}.pdf`;
        const r = await threadToPdf(bufs, { output: join(convDir, name) });
        x._pdf = r.pdf; x._pdfUrl = pathToFileURL(r.pdf).href; x._pdfRel = `conversas/${name}`; x._nmsgs = r.conversa.mensagens;
      }
    } catch (e) {
      x._erro = `Não foi possível ler a conversa: ${e.message}`; erros.push({ item: x.n, titulo: x.titulo, erro: e.message });
      // não perder o que já se tinha visto dessa conversa (senão a próxima atualização trata tudo como novo)
      if (a._estado?.[x.titulo]) estado[x.titulo] = a._estado[x.titulo];
    }
  }
  const html = renderHtml({ title, subtitle: a.subtitle || 'Cenário atual · itens em aberto', asOf, source: a.source, notes: a.notes || [], owner, prep, details: a.details !== false });
  const file = a.output || join(dir, `${safeName(title, 60).replace(/\s+/g, '-')}-${asOf}.pdf`);
  // PDF anterior aberto no leitor (o Windows trava o arquivo, visto ao vivo): grava ao lado com a hora no nome
  let pdf, travado;
  try { pdf = await htmlToPdf(html, file, { pageNumbers: true }); }
  catch (e) {
    if (!/EPERM|EBUSY|EACCES/.test(`${e.code} ${e.message}`)) throw e;
    const hm = new Date().toLocaleTimeString('pt-BR', { timeZone: TZ, hour: '2-digit', minute: '2-digit' }).replace(':', 'h');
    travado = file;
    pdf = await htmlToPdf(html, file.replace(/\.pdf$/i, `_${hm}.pdf`), { pageNumbers: true });
  }
  // pendencias.json: o que foi pedido (itens com as conversas já resolvidas) + o que se viu de cada conversa,
  // para outlook_report_update mostrar só o que mudou depois
  const spec = {
    versao: 1, gerado_em: new Date().toISOString(), as_of: asOf, title, subtitle: a.subtitle, source: a.source, owner, notes: a.notes || [],
    excerpt_chars: a.excerpt_chars, thread_pdfs: a.thread_pdfs, details: a.details, relatorio: pdf.pdf,
    mailboxes: [...new Set(prep.items.flatMap((x) => x._refs.map((r) => r.mailbox || 'me')))],
    items: [...prep.items].sort((p, q) => p._i - q._i).map((x) => {
      const o = {};
      for (const key of ['titulo', 'contraparte', 'categoria', 'criticidade', 'responsavel', 'andamento', 'prazo', 'proximo_passo', 'resumo']) if (a.items[x._i][key] != null) o[key] = a.items[x._i][key];
      if (x._refs.length) o.refs = x._refs;
      return o;
    }),
    estado,
  };
  const specFile = join(dirname(pdf.pdf), SPEC_FILE);
  try { writeFileSync(specFile, JSON.stringify(spec, null, 1)); } catch { /* sem permissão: o relatório vale mesmo assim */ }
  return { relatorio: pdf.pdf, kb: pdf.kb, pasta: dir, itens: prep.items.length, conversas_em_pdf: withThread.filter((x) => x._pdf).length,
    indicadores: { em_aberto: prep.kpi.aberto, alta: prep.kpi.alta, vencidos: prep.kpi.vencido, vence_14d: prep.kpi.em14, [`com_${owner || 'responsavel'}`]: prep.kpi.dono ?? undefined, sem_responsavel: prep.kpi.sem },
    novidades: prep.items.filter((x) => x.novidade).length || undefined,
    erros: erros.length ? erros : undefined, estado_salvo: specFile,
    arquivo_aberto: travado ? `${travado} está aberto em outro programa: o relatório novo foi gravado com outro nome (feche o PDF antigo e apague-o, se quiser)` : undefined,
    aviso: withThread.length ? 'os links do relatório apontam para os PDFs na pasta "conversas": mova a pasta inteira junto (os links usam o caminho completo)' : undefined };
}

// ---------------------------------------------------------------- atualização
export function loadSpec(path) {
  if (!path) throw new Error('informe report: a pasta do relatório, o PDF ou o pendencias.json');
  let f = path;
  if (existsSync(f) && statSync(f).isDirectory()) f = join(f, SPEC_FILE);
  else if (!/\.json$/i.test(f)) f = join(dirname(f), SPEC_FILE);
  if (!existsSync(f)) throw new Error(`não achei ${SPEC_FILE} em ${dirname(f)} (relatórios gerados antes da v0.11 não têm: gere de novo com outlook_report)`);
  const spec = JSON.parse(readFileSync(f, 'utf8'));
  if (!Array.isArray(spec.items)) throw new Error(`${f}: formato inesperado`);
  return { spec, file: f, dir: dirname(f) };
}

const addrOf = (s) => (/<([^>]+)>/.exec(String(s || ''))?.[1] || String(s || '')).trim().toLowerCase();
const nameOf = (s) => String(s || '').replace(/\s*<[^>]+>\s*$/, '').trim() || addrOf(s);
const dtBr = (d) => new Date(d).toLocaleString('pt-BR', { timeZone: TZ, day: '2-digit', month: '2-digit', hour: '2-digit', minute: '2-digit' }).replace(',', '');

// O que mudou em cada pendência desde o relatório salvo: mensagens novas nas conversas, se nós respondemos (na própria
// conversa ou pelos Itens Enviados da caixa principal, que o grupo não mostra) e conversas novas que parecem pendência.
export async function reviewPendencias(bridge, a, report = () => {}) {
  const { spec, dir } = loadSpec(a.report);
  const own = await ownDomainsOf(bridge);
  let me = '';
  try { me = String((await bridge.request('status', {}, 15000)).account || '').toLowerCase(); } catch { /* offline */ }
  const isOwn = (s) => { const ad = addrOf(s); return (me && ad === me) || own.includes(ad.split('@')[1] || '#'); };
  const subjects = new Set();
  const out = [];
  let k = 0;
  const withRefs = spec.items.filter((x) => x.refs?.length);
  for (const it of spec.items) {
    if (!it.refs?.length) { out.push({ titulo: it.titulo, sem_conversa: true }); continue; }
    report(k++, withRefs.length, `${it.titulo.slice(0, 40)}`);
    const st = spec.estado?.[it.titulo] || { vistos: [], ultima: '' };
    const vistos = new Set(st.vistos || []);
    const sentSeen = new Set(st.enviados || []);
    const cut = st.ultima ? Date.parse(st.ultima) : 0;
    const sentAll = new Set(st.enviados || []);
    const novas = [];
    let erro;
    for (const r of it.refs) {
      try {
        const t = await readThread(bridge, { mailbox: r.mailbox, id: r.id, max_chars_per_message: 3000 });
        if (t.assunto) subjects.add(String(t.assunto).toLowerCase());
        t.itens.forEach((m, i) => {
          const mid = t._rows[i]?.message_id || t._rows[i]?.id;
          // nova = não vista E posterior à última vista (o relatório pode ter sido montado com só parte da conversa, ex. corpus desde 01/11)
          if (!vistos.has(mid) && (!cut || Date.parse(m._received) > cut)) novas.push({ data: m.data, de: nameOf(m.de), nosso: isOwn(m.de) || undefined, resumo: excerpt(m._text, 240), _r: m._received });
        });
        // grupo: a resposta enviada pela caixa principal fica nos Itens Enviados do usuário, não na conversa do grupo
        if (r.mailbox && t.assunto) {
          const s = await bridge.request('search', { mailbox: null, folder: 'sentitems', subject: String(t.assunto).slice(0, 120), since: (st.ultima || spec.as_of || '').slice(0, 10) || undefined, limit: 20 }, 120000).catch(() => ({ items: [] }));
          for (const x of s.items || []) {
            const sid = x.message_id || x.id;
            if (sentSeen.has(sid)) continue;
            sentAll.add(sid);
            if (Date.parse(x.received) > Math.max(cut || 0, st.enviados ? 0 : Date.parse(spec.gerado_em || 0) || 0)) novas.push({ data: dtBr(x.received), de: nameOf(x.from) || 'você', nosso: true, enviado: true, resumo: String(x.preview || '').slice(0, 240), _r: x.received });
          }
        }
      } catch (e) { erro = e.message; }
    }
    novas.sort((p, q) => String(p._r).localeCompare(String(q._r)));
    const nossas = novas.filter((m) => m.nosso);
    const deles = novas.filter((m) => !m.nosso);
    let novidade;
    if (novas.length) {
      const parts = [];
      if (deles.length) parts.push(`${deles.length} mensage${deles.length === 1 ? 'm nova' : 'ns novas'} (última de ${deles[deles.length - 1].de}, ${deles[deles.length - 1].data})`);
      if (nossas.length) parts.push(`respondemos ${nossas.length === 1 ? 'em' : `${nossas.length} vezes, a última em`} ${nossas[nossas.length - 1].data}${nossas.some((m) => m.enviado) ? ' (Itens Enviados)' : ''}`);
      novidade = parts.join('; ');
    }
    out.push({ titulo: it.titulo, novas: novas.length || undefined, respondemos: nossas.length ? true : undefined,
      ultima_resposta_nossa_por_ultimo: novas.length ? !!novas[novas.length - 1].nosso : undefined,
      novidade, mensagens: novas.length ? novas.map(({ _r, ...m }) => m) : undefined, erro, _enviados: [...sentAll] });
  }
  // conversas novas que parecem pendência (aguardando nossa resposta), fora das que o relatório já cobre
  let sugestoes;
  if (a.suggest !== false) {
    const mbs = a.mailboxes?.length ? a.mailboxes : spec.mailboxes?.length ? [...new Set(['me', ...spec.mailboxes])] : ['me'];
    try {
      // classifica com 30 dias de histórico (a regra de rotina precisa ver o relatório diário repetido) e mostra só o que
      // teve mensagem depois do relatório
      const desde = parseDate(a.since || spec.as_of);
      const hist = new Date(Date.parse(`${desde}T12:00:00Z`) - 30 * DAY).toISOString().slice(0, 10);
      const lt = await listThreads(bridge, { mailboxes: mbs, since: hist, status: ['aguardando_nossa_resposta'], limit: 500, deadlines: false });
      const isoBr = (d) => String(d || '').split('/').reverse().join('-');
      const novas = lt.itens.filter((x) => isoBr(x.ultima) >= desde && !subjects.has(String(x.assunto).toLowerCase()));
      sugestoes = novas.slice(0, a.suggest_limit || 30)
        .map((x) => ({ id: x.id, assunto: x.assunto, ultimo_de: x.ultimo_de, ultima: x.ultima, mensagens: x.mensagens, prazo: x.prazo, caixas: x.caixas, previa: String(x.previa || '').slice(0, 160) }));
    } catch (e) { sugestoes = [{ erro: `não consegui listar conversas novas: ${e.message}` }]; }
  }
  const res = {
    relatorio_anterior: { posicao: spec.as_of, pdf: spec.relatorio, itens: spec.items.length },
    com_novidade: out.filter((x) => x.novas).length, sem_novidade: out.filter((x) => !x.novas && !x.sem_conversa && !x.erro).map((x) => x.titulo),
    itens: out.filter((x) => x.novas || x.erro || x.sem_conversa).map(({ _enviados, ...x }) => x),
    sugestoes,
  };
  if (!a.apply) {
    res.proximo = 'Revise as novidades e as sugestões. Para gerar o relatório atualizado chame de novo com apply=true; para mudar itens (resumo, prazo, andamento, itens novos ou resolvidos), passe items com a lista completa.';
    return res;
  }
  // gerar de novo: itens do pedido (ou os salvos), com a novidade de cada um
  const byTitle = new Map(out.map((x) => [x.titulo, x]));
  const items = (a.items?.length ? a.items : spec.items).map((x) => {
    const saved = spec.items.find((s) => s.titulo === x.titulo);
    const nv = byTitle.get(x.titulo)?.novidade;
    return { ...(saved && !x.refs && !x.thread_id && !x.thread_ids ? { refs: saved.refs } : {}), ...x, novidade: x.novidade ?? nv };
  });
  const vistos = Object.fromEntries(Object.entries(spec.estado || {}).map(([t, s]) => [t, s.vistos || []]));
  const enviados = Object.fromEntries(out.filter((x) => x._enviados?.length).map((x) => [x.titulo, x._enviados]));
  res.regenerado = await buildPendencias(bridge, {
    title: a.title ?? spec.title, subtitle: a.subtitle ?? spec.subtitle, source: a.source ?? spec.source, owner: a.owner !== undefined ? a.owner : spec.owner,
    notes: a.notes ?? spec.notes, excerpt_chars: spec.excerpt_chars, thread_pdfs: spec.thread_pdfs, details: spec.details,
    as_of: a.as_of, output_dir: a.output_dir || dir, items, _vistos: vistos, _enviados: enviados, _estado: spec.estado,
  }, report);
  return res;
}
