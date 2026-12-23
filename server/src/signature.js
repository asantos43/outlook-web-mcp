// Assinaturas por remetente (o próprio usuário e cada grupo), guardadas só neste computador.
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { homedir } from 'node:os';
import PostalMime from 'postal-mime';
import { accountDir } from './accounts.js';
import { htmlToText, textToHtml } from './compose.js';
import { extractSignature, replaceInHtml, splitDraft, textLines } from './html.js';
import { safeName } from './files.js';

const FILE = () => join(accountDir(), 'signatures.json');   // assinaturas: uma coleção por conta
const HISTORY = () => join(accountDir(), 'signatures-history.json');   // versões anteriores, para desfazer
const KEEP = 5;
const MAX = 2 * 1024 * 1024;
const readAll = () => { try { return JSON.parse(readFileSync(FILE(), 'utf8')); } catch { return {}; } };
const writeAll = (all) => { mkdirSync(dirname(FILE()), { recursive: true }); writeFileSync(FILE(), JSON.stringify(all)); };
const readHistory = () => { try { return JSON.parse(readFileSync(HISTORY(), 'utf8')); } catch { return {}; } };
const writeHistory = (h) => { mkdirSync(dirname(HISTORY()), { recursive: true }); writeFileSync(HISTORY(), JSON.stringify(h)); };
function remember(address, entry) {
  const h = readHistory();
  h[address] = [entry, ...(h[address] || [])].slice(0, KEEP);
  writeHistory(h);
}
// o texto do e-mail foi escrito por este MCP (já leva a assinatura daqui: não diz nada sobre o Outlook)
const byMcp = (body) => /\bid=["']?owm-body\b/i.test(splitDraft(body).own);
const smtp = (s) => { const x = String(/<([^>]+)>/.exec(s || '')?.[1] || s || '').trim(); return x.includes('@') && !x.startsWith('/') ? x.toLowerCase() : ''; };
export const cidsOf = (html) => [...String(html || '').matchAll(/\bsrc=["']cid:([^"']+)["']/gi)].map((x) => x[1]);
const show = (address, s) => ({ endereco: address, texto: htmlToText(s.html).slice(0, 600), imagens: s.inline?.length || 0, origem: s.origem, salva_em: s.em });

export const getSignature = (address) => readAll()[String(address || '').toLowerCase()] || null;

function save(address, entry) {
  if (entry.html.length + (entry.inline || []).reduce((n, i) => n + i.b64.length, 0) > MAX) throw new Error('assinatura grande demais (mais de 2 MB com as imagens)');
  const all = readAll(), before = all[address];
  if (before && (before.html !== entry.html || (before.inline?.length || 0) !== (entry.inline?.length || 0))) remember(address, before);
  all[address] = { ...entry, em: new Date().toISOString() };
  writeAll(all);
  return show(address, all[address]);
}

// Troca trechos (telefone, endereço, cargo) mantendo formatação e imagens. Tudo ou nada.
function change(address, swaps) {
  const sig = readAll()[address];
  if (!sig) throw new Error(`nenhuma assinatura salva para ${address}: use acao="importar" ou "definir"`);
  if (!swaps?.length) throw new Error('trocar precisa de "trocas": [{ "old": "...", "new": "..." }]');
  let html = sig.html;
  const links = new Set();
  for (const s of swaps) {
    const r = replaceInHtml(html, s.old, s.new);
    if (!r.count) throw new Error(`não achei "${s.old}" na assinatura (veja o texto com acao="ver"); nada foi mudado`);
    html = r.html; r.stale.forEach((l) => links.add(l));
  }
  const cids = cidsOf(html);
  const salva = save(address, { html, inline: (sig.inline || []).filter((i) => cids.includes(i.cid)), origem: sig.origem });
  return { salva, atencao: links.size ? `há link na assinatura ainda com o valor antigo: ${[...links].join(' , ')} (ajuste com acao="definir" e html)` : undefined,
    next: 'Mostre o texto ao usuário. Rascunhos já criados: outlook_update_draft com signature=true.' };
}

// Copia a assinatura de um e-mail DO PRÓPRIO remetente (rascunho ou enviado).
async function importFrom(bridge, address, account, messageId) {
  const self = address === account.toLowerCase();
  const isMine = (from) => { const f = smtp(from); return f === address || (self && !f); };   // nos enviados, o próprio usuário pode vir sem SMTP
  let ids = messageId ? [messageId] : [];
  if (!messageId) {
    for (const folder of ['drafts', 'sentitems']) {
      const r = await bridge.request('search', { folder, limit: 40 }, 60000);
      ids.push(...(r.items || []).filter((x) => isMine(x.from)).map((x) => x.id));
    }
  }
  for (const id of ids.slice(0, 25)) {
    const m = await bridge.request('get_message', { id, html: true, max_chars: 200000 });
    if (!isMine(m.from)) {
      if (messageId) throw new Error(`esse e-mail é de ${m.from}, não de ${address}: a assinatura só é copiada de um e-mail do próprio remetente`);
      continue;
    }
    if (!messageId && byMcp(m.body)) continue;   // sozinho, copia do que foi escrito no Outlook
    const html = extractSignature(m.body);
    if (!html) continue;
    let inline = [];
    const cids = cidsOf(html);
    if (cids.length) {
      const parsed = await PostalMime.parse(Buffer.from((await bridge.request('get_mime', { id }, 180000)).b64, 'base64'), { attachmentEncoding: 'base64' });
      inline = parsed.attachments.filter((a) => cids.includes(String(a.contentId || '').replace(/^<|>$/g, '')))
        .map((a) => ({ cid: a.contentId.replace(/^<|>$/g, ''), type: a.mimeType, filename: a.filename || 'imagem', b64: a.content }));
    }
    return save(address, { html, inline, origem: `copiada do e-mail "${m.subject || '(sem assunto)'}"` });
  }
  throw new Error(`não achei um bloco de assinatura em ${messageId ? 'nesse e-mail' : `rascunhos ou enviados de ${address}`}. `
    + 'No Outlook, crie um e-mail novo com a assinatura, salve como rascunho e peça para importar de novo; ou use acao="definir" com o texto.');
}

// Compara a assinatura daqui com a do último e-mail que o remetente escreveu no Outlook (só leitura dos enviados).
async function compareOutlook(bridge, address, account, sig) {
  const self = address === account;
  const isMine = (from) => { const f = smtp(from); return f === address || (self && !f); };
  const r = await bridge.request('search', { folder: 'sentitems', limit: 40 }, 60000);
  for (const x of (r.items || []).filter((i) => isMine(i.from)).slice(0, 15)) {
    const m = await bridge.request('get_message', { id: x.id, html: true, max_chars: 200000 });
    if (!isMine(m.from) || byMcp(m.body)) continue;
    const block = extractSignature(m.body);
    if (!block || !/^<div[^>]*\bid=["']?signature\b/i.test(block)) continue;   // a do celular e a do Outlook clássico não comparam
    const here = textLines(sig.html), there = textLines(block);
    const flat = (l) => l.join('').replace(/\s+/g, '');
    const imgs = (h) => (h.match(/<img\b/gi) || []).length;
    const sameImages = imgs(sig.html) === imgs(block);
    const when = m.sent || m.received || x.received;
    const ref = { assunto: m.subject, enviado_em: when, message_id: x.id };
    if (flat(here) === flat(there) && sameImages) return { situacao: 'igual', email: ref };
    const only = (l, other) => { const set = new Set(other.map((s) => s.replace(/\s+/g, ''))); const out = l.filter((s) => !set.has(s.replace(/\s+/g, ''))); return out.length ? out : undefined; };
    return {
      situacao: 'diferente', email: ref, so_no_mcp: only(here, there), so_no_outlook: only(there, here),
      imagens: sameImages ? undefined : { no_mcp: imgs(sig.html), no_outlook: imgs(block) },
      nota: when && sig.em && new Date(when) < new Date(sig.em) ? 'esse e-mail é anterior à última mudança aqui: se a nova já foi colada no Outlook, isso se confirma no próximo envio' : undefined,
      como_resolver: 'Levar a daqui para o Outlook: acao="exportar". Trazer a do Outlook para cá: acao="importar" com este message_id.',
    };
  }
  return { situacao: 'não conferido', motivo: 'não achei, nos últimos enviados, um e-mail escrito no Outlook (web ou novo) com assinatura' };
}

// Arquivo para copiar e colar nas configurações do Outlook, com as imagens dentro dele.
function exportFile(address, sig, folder) {
  let html = sig.html.replace(/<script\b[\s\S]*?<\/script\s*>/gi, '');
  for (const i of sig.inline || []) html = html.split(`cid:${i.cid}`).join(`data:${i.type};base64,${i.b64}`);
  const missing = cidsOf(html).length;
  const dir = folder || join(homedir(), 'Downloads');
  mkdirSync(dir, { recursive: true });
  const file = join(dir, `assinatura-${safeName(address)}.html`);
  writeFileSync(file, '<!doctype html><meta charset="utf-8">'
    + '<meta http-equiv="Content-Security-Policy" content="default-src \'none\'; img-src data: https:; style-src \'unsafe-inline\'">'
    + `<title>Assinatura</title><body>${html}</body>`);
  return {
    arquivo: file, atencao: missing ? `${missing} imagem(ns) da assinatura não estão guardadas aqui: confira antes de colar` : undefined,
    como_colar: 'Abra o arquivo no navegador, Ctrl+A, Ctrl+C e cole em Outlook → Configurações → Email → Redigir e responder, na assinatura; salve.',
  };
}

function undo(address, version = 1) {
  const h = readHistory(), list = h[address] || [], back = list[version - 1];
  if (!back) throw new Error(`não há versão ${version} anterior da assinatura de ${address} (${list.length} guardada(s))`);
  const all = readAll(), current = all[address];
  h[address] = [...(current ? [current] : []), ...list.filter((_, i) => i !== version - 1)].slice(0, KEEP);   // desfazer de novo volta
  writeHistory(h);
  all[address] = { ...back, em: new Date().toISOString() };
  writeAll(all);
  return { restaurada: show(address, all[address]), next: 'Mostre o texto ao usuário. acao="desfazer" de novo volta ao que estava.' };
}

export async function signatureAction(bridge, a) {
  const acao = a.acao || 'ver';
  if (acao === 'ver') {
    const entries = Object.entries(readAll()).filter(([k]) => !a.endereco || k === a.endereco.toLowerCase());
    let account, why;
    if (entries.length) try { account = String((await bridge.request('status', {}, 15000)).account).toLowerCase(); } catch (e) { why = e.message; }
    const list = [];
    for (const [k, s] of entries) {
      let outlook = { situacao: 'não conferido', motivo: why };
      if (account) try { outlook = await compareOutlook(bridge, k, account, s); } catch (e) { outlook.motivo = e.message; }
      const old = (readHistory()[k] || []).map((v, i) => ({ versao: i + 1, texto: htmlToText(v.html).slice(0, 200), salva_em: v.em }));
      list.push({ ...show(k, s), outlook, versoes_anteriores: old.length ? old : undefined });
    }
    return { assinaturas: list, dica: list.length ? undefined : 'Nenhuma assinatura salva: acao="importar" (copia de um e-mail seu) ou "definir".' };
  }
  const account = (await bridge.request('status', {}, 15000)).account;
  const address = String(a.endereco || account).toLowerCase();
  if (acao === 'remover') {
    const all = readAll();
    const had = !!all[address];
    if (had) remember(address, all[address]);
    delete all[address]; writeAll(all);
    return { removida: had, endereco: address };
  }
  if (acao === 'definir') {
    if (!a.texto && !a.html) throw new Error('definir precisa de "texto" ou "html"');
    const html = a.html || textToHtml(a.texto);
    const cids = cidsOf(html);   // html refeito sobre a assinatura salva: as imagens dela continuam
    return { salva: save(address, { html, inline: (readAll()[address]?.inline || []).filter((i) => cids.includes(i.cid)), origem: 'digitada' }) };
  }
  if (acao === 'trocar') return change(address, a.trocas);
  if (acao === 'desfazer') return undo(address, a.versao);
  if (acao === 'exportar') {
    const sig = readAll()[address];
    if (!sig) throw new Error(`nenhuma assinatura salva para ${address}: use acao="importar" ou "definir"`);
    return exportFile(address, sig, a.pasta);
  }
  return { salva: await importFrom(bridge, address, account, a.message_id), next: 'Mostre o texto ao usuário. Se não for a assinatura certa, use acao="remover" ou importe de outro e-mail.' };
}
