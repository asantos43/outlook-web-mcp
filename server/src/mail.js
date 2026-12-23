// Fase 4: rascunhos, envio (prévia + token) e exclusão.
import { randomBytes } from 'node:crypto';
import { appendFileSync, mkdirSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { accountDir } from './accounts.js';
import { buildMime, fileAttachments, parseAddr, quoteOriginal, textToHtml } from './compose.js';
import { applyAction } from './ops.js';
import { cidsOf, getSignature } from './signature.js';
import { signatureBlock, splitDraft, swapSignature } from './html.js';
import { reportHtml, reportRecipients, conversationsAttachment } from './selfmail.js';
const TZ = 'America/Sao_Paulo';

const SENT_LOG = () => join(accountDir(), 'sent.jsonl');   // registro de envios: um por conta
const audit = (file, obj) => { mkdirSync(dirname(file), { recursive: true }); appendFileSync(file, JSON.stringify(obj) + '\n'); };
const domainOf = (s) => { const m = /@([^>\s]+)>?\s*$/.exec(s || ''); return m ? m[1].toLowerCase() : ''; };

async function me(bridge) { return (await bridge.request('status', {}, 15000)).account; }

// endereço SMTP de "Nome <a@b>"; o Exchange às vezes devolve um caminho interno (/o=...), que não é um endereço
const smtp = (s) => { const x = String(/<([^>]+)>/.exec(s || '')?.[1] || s || '').trim(); return x.includes('@') && !x.startsWith('/') ? x.toLowerCase() : ''; };
// o rascunho sai em nome de outro endereço (um grupo)? devolve o endereço
const sendsAs = (m, account) => { const a = smtp(m.from); return a && a !== String(account).toLowerCase() ? a : null; };

async function groupOf(bridge, address) {
  const { groups = [] } = await bridge.request('list_mailboxes', {}, 60000);
  const g = groups.find((x) => x.address.toLowerCase() === address.toLowerCase());
  if (!g) throw new Error(`"${address}" não é um dos seus grupos (veja outlook_list_mailboxes)`);
  return g;
}

function preview(m, myDomain, maxBody = 1500) {
  const all = [...(m.to || []), ...(m.cc || []), ...(m.bcc || [])];
  const external = all.filter((x) => domainOf(x) && domainOf(x) !== myDomain);
  const body = String(m.body || '');
  return {
    to: m.to, cc: m.cc?.length ? m.cc : undefined, bcc: m.bcc?.length ? m.bcc : undefined, subject: m.subject,
    body: body.length > maxBody ? body.slice(0, maxBody) + ' […]' : body,
    attachments: (m.attachments || []).filter((x) => !x.inline).map((x) => `${x.name} (${Math.round((x.size || 0) / 1024)} KB)`),
    external_recipients: external.length ? external : undefined,
  };
}

export async function createDraft(bridge, a) {
  const mode = a.forward_id ? 'forward' : a.reply_to_id ? (a.reply_all ? 'reply_all' : 'reply') : 'new';
  const account = await me(bridge);
  const list = (x) => (x || []).map(parseAddr);
  let to = list(a.to), cc = list(a.cc);
  const bcc = list(a.bcc);
  const group = a.from && a.from.toLowerCase() !== account.toLowerCase() ? await groupOf(bridge, a.from) : null;
  let subject = a.subject || '', inReplyTo, references, inline = [], extra = [], quote = '';
  if (mode !== 'new') {
    const id = a.forward_id || a.reply_to_id;
    const orig = await bridge.request('get_message', { mailbox: a.source_mailbox, id, html: true, max_chars: 200000 });
    const needMime = mode === 'forward' || /cid:/i.test(orig.body || '');
    const mime = needMime ? (await bridge.request('get_mime', { mailbox: a.source_mailbox, id }, 180000)).b64 : null;
    const q = await quoteOriginal({ orig, mimeB64: mime, mode, me: account });
    if (!a.to?.length) to = q.to;
    if (!a.cc?.length) cc = q.cc; else cc = [...q.cc, ...cc];
    if (group) {   // respondendo como o grupo, ele não precisa ser destinatário de si mesmo (a não ser que peçam)
      const other = (x) => x.address.toLowerCase() !== group.address.toLowerCase();
      if (!a.to?.length) to = to.filter(other);
      if (!a.cc?.length) cc = cc.filter(other);
    }
    subject = a.subject || q.subject;
    ({ inReplyTo, references, inline } = q);
    extra = q.attachments;
    quote = q.quoteHtml;
  }
  const sender = group ? group.address : account;
  const sig = a.signature === false ? null : getSignature(sender);
  const sigHtml = sig ? `<br>${signatureBlock(sig.html)}` : '';
  if (sig) inline = [...inline, ...sig.inline.map((i) => ({ type: i.type, filename: i.filename, cid: i.cid, body: Buffer.from(i.b64, 'base64') }))];
  const own = `<div id="owm-body">${a.body_html || textToHtml(a.body || '')}</div>`;
  const html = own + sigHtml + (quote ? `<div id="appendonsend"></div><br>${quote}` : '');
  const mime = buildMime({ from: group ? { name: group.name, address: group.address } : undefined, to, cc, bcc, subject, html, inReplyTo, references, inline, attachments: [...extra, ...fileAttachments(a.attachments)] });
  const d = await bridge.request('create_draft_mime', { b64: mime.toString('base64'), from: group?.address, from_name: group?.name }, 180000);
  const m = await bridge.request('get_message', { id: d.id, max_chars: 4000 });
  if (group && sendsAs(m, account) !== group.address.toLowerCase()) {
    throw new Error(`o rascunho foi salvo em Rascunhos, mas o remetente NÃO ficou como ${group.address}: não envie esse rascunho. Recarregue a extensão no navegador e crie de novo.`);
  }
  return {
    draft_id: d.id, mode, saved_in: 'Rascunhos (Drafts) da sua caixa', preview: { from: group ? m.from : account, ...preview(m, domainOf(account)) },
    assinatura: sig ? 'incluída' : a.signature === false ? 'não incluída' : `nenhuma salva para ${sender.toLowerCase()} (outlook_signature)`,
    next: 'Mostre a prévia ao usuário. O rascunho pode ser revisado/editado no Outlook. Para enviar: outlook_send_draft(draft_id).',
  };
}

const htmlEsc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\r?\n/g, '<br>');

// Muda um rascunho que já existe, sem criar outro. O texto novo substitui só o que foi escrito: assinatura e histórico ficam
// (signature: true troca a assinatura pela salva; false a retira).
export async function updateDraft(bridge, a) {
  const account = await me(bridge);
  const m = await bridge.request('get_message', { id: a.draft_id, html: true, max_chars: 200000 });
  if (m.is_draft !== true) throw new Error('este item não é um rascunho: só rascunhos podem ser editados');
  const changes = {}, changed = [];
  if (a.subject !== undefined) { changes.subject = a.subject; changed.push('assunto'); }
  for (const [k, label] of [['to', 'para'], ['cc', 'cc'], ['bcc', 'cco']]) {
    if (a[k] !== undefined) { changes[k] = a[k].map(parseAddr); changed.push(label); }
  }
  const newText = a.body_html ?? (a.body !== undefined ? textToHtml(a.body) : undefined);
  let sigDone, addInline = [], dropInline = [];
  const reSign = a.signature !== undefined;
  if (newText !== undefined || a.replace?.length || reSign) {
    if (m.body_truncated) throw new Error('o corpo deste rascunho é grande demais para editar por aqui: edite no Outlook');
    const parts = splitDraft(m.body);
    let own = newText !== undefined ? `<div id="owm-body">${newText}</div>${/^<(?!\/)/.test(parts.tail) ? '<br>' : ''}` : parts.own;
    for (const r of a.replace || []) {
      const old = htmlEsc(r.old);
      if (!own.includes(old)) throw new Error(`não achei "${r.old}" no texto do rascunho (a formatação pode dividir o trecho): reescreva com "body"`);
      own = own.split(old).join(htmlEsc(r.new));
    }
    changes.html = parts.head + own + parts.tail;
    if (newText !== undefined || a.replace?.length) changed.push('texto');
    if (reSign) {
      const sender = sendsAs(m, account) || account;
      const sig = a.signature ? getSignature(sender) : null;
      if (a.signature && !sig) throw new Error(`nenhuma assinatura salva para ${sender.toLowerCase()} (outlook_signature)`);
      const swap = swapSignature(changes.html, sig && signatureBlock(sig.html));
      if (!swap) throw new Error('não consigo delimitar a assinatura deste rascunho (formato do Outlook clássico): troque no Outlook');
      if (!sig && !swap.old) throw new Error('este rascunho não tem assinatura para retirar');
      changes.html = swap.html;
      sigDone = !sig ? 'retirada' : swap.old ? 'trocada' : 'incluída';
      changed.push('assinatura');
      const bare = (c) => String(c || '').replace(/^<|>$/g, '');
      const have = new Set((m.attachments || []).map((x) => bare(x.content_id)).filter(Boolean));
      addInline = (sig?.inline || []).filter((i) => !have.has(i.cid));
      const before = cidsOf(swap.old);
      dropInline = (m.attachments || []).filter((x) => x.inline && before.includes(bare(x.content_id)) && !cidsOf(swap.html).includes(bare(x.content_id)));
    }
  }
  const files = fileAttachments(a.add_attachments);
  const remove = (a.remove_attachments || []).flatMap((name) => {
    const hit = (m.attachments || []).filter((x) => !x.inline && x.name.toLowerCase() === name.toLowerCase());
    if (!hit.length) throw new Error(`o rascunho não tem o anexo "${name}"`);
    return hit;
  });
  if (!changed.length && !files.length && !remove.length) throw new Error('nada para mudar');
  const send = (cmd, params, ms) => bridge.request(cmd, params, ms).catch((e) => {
    throw /comando desconhecido/.test(e.message) ? new Error('o Outlook aberto ainda roda a versão anterior: reinicie o MCP (no Claude Code, /mcp) ou, no modo extensão, recarregue a extensão no navegador, e tente de novo') : e;
  });
  let changeKey = m.change_key;
  if (addInline.length) {   // antes do texto: se a página não souber incluir imagens, o rascunho fica como estava
    await send('add_inline_attachments', { id: a.draft_id, files: addInline.map((i) => ({ name: i.filename, type: i.type, cid: i.cid, b64: i.b64 })) }, 180000);
    changeKey = (await bridge.request('get_message', { id: a.draft_id, max_chars: 200 })).change_key;
  }
  if (changed.length) await send('update_draft', { id: a.draft_id, change_key: changeKey, ...changes }, 120000);
  if (dropInline.length) await send('delete_attachments', { ids: dropInline.map((x) => x.id) }, 120000);
  if (remove.length) { await send('delete_attachments', { ids: remove.map((x) => x.id) }, 120000); changed.push('anexos removidos'); }
  if (files.length) {
    await send('add_attachments', { id: a.draft_id, files: files.map((f) => ({ name: f.filename, type: f.type, b64: f.body.toString('base64') })) }, 180000);
    changed.push('anexos incluídos');
  }
  const now = await bridge.request('get_message', { id: a.draft_id, max_chars: 4000 });
  return {
    draft_id: a.draft_id, changed, assinatura: sigDone, preview: { from: sendsAs(now, account) ? now.from : account, ...preview(now, domainOf(account)) },
    next: 'Mostre a prévia ao usuário. Para enviar: outlook_send_draft(draft_id).',
  };
}

const pendingSend = new Map();   // token -> { id, change_key, expires }
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const CONFIRM_WAIT_MS = Number(process.env.OUTLOOK_WEB_MCP_SEND_CONFIRM_MS || 5000);

async function confirmSent(bridge, draftId, m, tries = 9) {
  for (let i = 0; i < tries; i++) {
    await sleep(CONFIRM_WAIT_MS);
    let stillDraft = true;
    try { const d = await bridge.request('get_message', { id: draftId, max_chars: 200 }); stillDraft = d.is_draft !== false; }
    catch { stillDraft = false; }   // sumiu de Rascunhos
    if (stillDraft) continue;
    const since = new Date(Date.now() - 30 * 60000).toISOString();
    const r = await bridge.request('search', { folder: 'sentitems', subject: (m.subject || '').slice(0, 80), since, limit: 20 }).catch(() => null);
    if (r?.items?.some((x) => (m.message_id && x.message_id === m.message_id) || x.subject === m.subject)) return true;
  }
  return false;
}

export async function sendDraft(bridge, a) {
  const account = await me(bridge);
  const m = await bridge.request('get_message', { id: a.draft_id, max_chars: 4000 });
  if (m.is_draft === false) throw new Error('este item não é um rascunho (já foi enviado?)');
  if (!(m.to?.length || m.cc?.length || m.bcc?.length)) throw new Error('o rascunho não tem destinatários');
  const pv = preview(m, domainOf(account));
  const as = sendsAs(m, account), from = as ? m.from : account;
  if (!a.confirm_token) {
    for (const [t, v] of pendingSend) if (v.expires < Date.now()) pendingSend.delete(t);
    const token = `s_${randomBytes(6).toString('hex')}`;
    pendingSend.set(token, { id: a.draft_id, change_key: m.change_key, expires: Date.now() + 10 * 60000 });
    return { confirm_needed: true, from, sai_como: as ? `o e-mail sai como ${as}, não como você` : undefined, ...pv, confirm_token: token, token_expires_in_min: 10,
      next: 'MOSTRE esta prévia ao usuário (remetente, destinatários, externos, assunto, corpo, anexos) e só envie com o OK explícito dele: chame de novo com confirm_token.' };
  }
  const p = pendingSend.get(a.confirm_token);
  if (!p || p.expires < Date.now() || p.id !== a.draft_id) throw new Error('confirm_token inválido ou expirado: peça a prévia de novo');
  if (p.change_key && m.change_key && p.change_key !== m.change_key) {
    pendingSend.delete(a.confirm_token);
    throw new Error('o rascunho foi alterado depois da prévia: peça a prévia de novo');
  }
  pendingSend.delete(a.confirm_token);
  try {
    if (as) await bridge.request('send_item_as', { id: a.draft_id, change_key: m.change_key, send_as: as, from_name: /^([^<]+)</.exec(m.from)?.[1].trim() }, 120000);
    else await bridge.request('send_item', { id: a.draft_id, change_key: m.change_key }, 120000);
  } catch (e) {
    const hint = /comando desconhecido/.test(e.message) ? ' Recarregue a extensão no navegador.'
      : /SendAs|send as|SendOnBehalf/i.test(e.message) ? ` Sua conta não tem permissão para enviar como ${as}.` : '';
    throw new Error(`${e.message}.${hint} NÃO tente de novo automaticamente: confira em Itens Enviados se saiu; se não saiu, peça a prévia de novo.`);
  }
  // O OWA pode responder "sucesso" sem enviar: confirma de fato (saiu de Rascunhos e apareceu em Itens Enviados).
  const confirmed = await confirmSent(bridge, a.draft_id, m);
  audit(SENT_LOG(), { at: new Date().toISOString(), from, by: as ? account : undefined, to: m.to, cc: m.cc, bcc: m.bcc, subject: m.subject, attachments: pv.attachments, confirmed });
  if (!confirmed) {
    return { sent: false, status: 'não confirmado', from, subject: m.subject,
      warning: 'O Outlook aceitou o pedido, mas em ~45 s o e-mail não saiu de Rascunhos nem apareceu em Itens Enviados. NÃO tente de novo automaticamente: confira no Outlook.' };
  }
  return { sent: true, confirmed: true, from, to: m.to, cc: m.cc?.length ? m.cc : undefined, subject: m.subject, saved_in: 'Itens Enviados' };
}

// Envio só aos destinos do próprio usuário, sem confirmação (relatórios e rotinas). O destinatário não é um parâmetro: é a
// conta em uso ou os endereços que ele fixou na configuração, e é conferido no rascunho salvo antes de enviar. Nunca é
// repetido sozinho.
export async function sendToMe(bridge, a) {
  const account = await me(bridge);
  const subject = String(a.subject || '').replace(/\s+/g, ' ').trim().slice(0, 200);
  const to = reportRecipients(account);
  const html = reportHtml(a.text);
  const today = new Date().toLocaleDateString('sv-SE', { timeZone: TZ });
  const pdf = a.conversations?.length ? await conversationsAttachment(bridge, a.conversations, `Conversas do resumo de ${today.split('-').reverse().join('/')}`) : null;
  const attachments = pdf ? [{ type: 'application/pdf', body: pdf.body, filename: `conversas-${today}.pdf` }] : [];
  const mime = buildMime({ to: to.map(parseAddr), subject, html, inline: [], attachments });
  const d = await bridge.request('create_draft_mime', { b64: mime.toString('base64') }, 180000);
  const m = await bridge.request('get_message', { id: d.id, max_chars: 200 });
  const rcpt = [...(m.to || []), ...(m.cc || []), ...(m.bcc || [])].map(smtp);
  if (rcpt.length !== to.length || [...rcpt].sort().join(',') !== [...to].sort().join(',') || sendsAs(m, account)) {
    throw new Error('o rascunho não ficou endereçado só aos destinos do relatório: não foi enviado (está em Rascunhos)');
  }
  try { await bridge.request('send_item', { id: d.id, change_key: m.change_key }, 120000); }
  catch (e) { throw new Error(`${e.message}. NÃO tente de novo automaticamente: confira em Itens Enviados se saiu.`); }
  const confirmed = await confirmSent(bridge, d.id, m);
  audit(SENT_LOG(), { at: new Date().toISOString(), from: account, to: m.to, subject: m.subject, to_self: true, recipients: to.length, pdf: pdf?.info.conversas, confirmed });
  return confirmed ? { sent: true, to: to.length === 1 ? to[0] : to, subject: m.subject, pdf: pdf?.info }
    : { sent: false, status: 'não confirmado', subject: m.subject, warning: 'NÃO tente de novo automaticamente: confira no Outlook.' };
}

const pendingDelete = new Map();   // token -> { mailbox, ids, expires }

export async function deleteMessages(bridge, a) {
  const ids = [...new Set(a.ids)];
  if (!a.permanent) {
    const r = await applyAction(bridge, a.mailbox || null, ids, { move_to: 'deleteditems' }, { tool: 'delete_messages' });
    return { ...r, where: 'Itens Excluídos', undo: r.action_id ? `outlook_undo("${r.action_id}") devolve às pastas de origem` : undefined };
  }
  if (!a.confirm_token) {
    const st = await bridge.request('get_state', { mailbox: a.mailbox, ids }, 300000);
    const okIds = st.filter((s) => !s.error).map((s) => s.id);
    for (const [t, v] of pendingDelete) if (v.expires < Date.now()) pendingDelete.delete(t);
    const token = `d_${randomBytes(6).toString('hex')}`;
    pendingDelete.set(token, { mailbox: a.mailbox || null, ids: okIds, requested: JSON.stringify([...ids].sort()), expires: Date.now() + 10 * 60000 });
    return { confirm_needed: true, permanent: true, count: okIds.length, not_found: ids.length - okIds.length || undefined,
      sample: st.filter((s) => !s.error).slice(0, 10).map((s) => s.subject), confirm_token: token,
      warning: 'Exclusão DEFINITIVA: sai também dos Itens Excluídos e NÃO pode ser desfeita por aqui (só um administrador recupera, por tempo limitado). Mostre ao usuário e peça confirmação explícita.' };
  }
  const p = pendingDelete.get(a.confirm_token);
  if (!p || p.expires < Date.now()) throw new Error('confirm_token inválido ou expirado');
  if ((a.mailbox || null) !== p.mailbox || JSON.stringify([...ids].sort()) !== p.requested) throw new Error('os ids ou a caixa mudaram desde a prévia: peça a prévia de novo');
  pendingDelete.delete(a.confirm_token);
  const r = await bridge.request('soft_delete', { mailbox: p.mailbox, ids: p.ids }, 300000);
  const errors = r.filter((x) => x.error);
  audit(join(accountDir(), 'deleted.jsonl'), { at: new Date().toISOString(), mailbox: p.mailbox, permanent: true, count: r.length - errors.length });
  return { deleted_permanently: r.length - errors.length, errors: errors.length ? errors.slice(0, 20) : undefined };
}
