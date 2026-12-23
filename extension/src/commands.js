// Comandos expostos ao servidor MCP. Executados na aba do Outlook Web (world MAIN) pelo service worker:
//   window.__owm.handle(method, params) → { ok: true, result } | { ok: false, error, code }
(() => {
  const O = (window.__owm = window.__owm || {});
  const { call, ok, rawAction, P, XP, auths, currentAccount, err } = O.core;

  // ---------- pastas ----------
  const SYSTEM = ['deleteditems', 'junkemail', 'drafts', 'outbox', 'conversationhistory', 'syncissues', 'conflicts', 'localfailures', 'serverfailures'];
  const DISTINGUISHED = new Set(['inbox', 'sentitems', 'deleteditems', 'junkemail', 'drafts', 'outbox', 'archive', 'msgfolderroot', 'conversationhistory', 'scheduled', 'calendar']);
  const folderCache = new Map();   // mailbox -> { at, list }

  async function listFolders(mailbox) {
    const key = mailbox || '';
    const c = folderCache.get(key);
    if (c && Date.now() - c.at < 60000) return c.list;
    const all = [];
    for (let off = 0; ;) {
      const r = await call('FindFolder', {
        __type: 'FindFolderRequest:#Exchange', Traversal: 'Deep',
        FolderShape: { __type: 'FolderResponseShape:#Exchange', BaseShape: 'Default', AdditionalProperties: ['FolderClass', 'ParentFolderId'].map(P) },
        ParentFolderIds: [{ __type: 'DistinguishedFolderId:#Exchange', Id: 'msgfolderroot' }],
        Paging: { __type: 'IndexedPageView:#Exchange', BasePoint: 'Beginning', Offset: off, MaxEntriesReturned: 1000 },
      }, mailbox);
      const rf = ok(r[0], 'FindFolder').RootFolder;
      const fs = rf.Folders || [];
      all.push(...fs); off += fs.length;
      if (!fs.length || rf.IncludesLastItemInRange) break;
    }
    const byId = new Map(all.map((f) => [f.FolderId.Id, f]));
    const pathOf = (f) => {
      const parts = []; let cur = f, guard = 0;
      while (cur && guard++ < 64) { parts.unshift(String(cur.DisplayName || '?').replace(/\//g, '∕')); cur = cur.ParentFolderId && byId.get(cur.ParentFolderId.Id); }
      return parts.join('/');
    };
    const sysIds = new Map();   // id -> distinguished name
    try {
      const names = [...new Set([...SYSTEM, 'inbox', 'sentitems', 'archive'])];
      const r = await call('GetFolder', { __type: 'GetFolderRequest:#Exchange',
        FolderShape: { __type: 'FolderResponseShape:#Exchange', BaseShape: 'IdOnly' },
        FolderIds: names.map((Id) => ({ __type: 'DistinguishedFolderId:#Exchange', Id })) }, mailbox);
      r.forEach((m, i) => { const f = m?.Folders?.[0]; if (m?.ResponseClass === 'Success' && f) sysIds.set(f.FolderId.Id, names[i]); });
    } catch (e) { /* sem a marcação de sistema; segue */ }
    const isSystem = (f) => {
      let cur = f, guard = 0;
      while (cur && guard++ < 64) { if (SYSTEM.includes(sysIds.get(cur.FolderId.Id))) return true; cur = cur.ParentFolderId && byId.get(cur.ParentFolderId.Id); }
      return false;
    };
    const list = all
      .filter((f) => !f.FolderClass || /^IPF\.Note/i.test(f.FolderClass))
      .map((f) => ({ id: f.FolderId.Id, path: pathOf(f), well_known: sysIds.get(f.FolderId.Id) || undefined,
        total: f.TotalCount || 0, unread: f.UnreadCount || 0, system: isSystem(f) }))
      .sort((a, b) => a.path.localeCompare(b.path));
    folderCache.set(key, { at: Date.now(), list });
    return list;
  }

  // "inbox" | "sentitems" | "Inbox/Clientes" | id | "all" → [{ ref (FolderId p/ a API), label }]
  async function resolveFolders(mailbox, folder) {
    const f = (folder || 'inbox').trim();
    const low = f.toLowerCase();
    if (DISTINGUISHED.has(low)) return [{ ref: { __type: 'DistinguishedFolderId:#Exchange', Id: low }, label: low }];
    const list = await listFolders(mailbox);
    if (low === 'all') return list.filter((x) => !x.system).map((x) => ({ ref: { __type: 'FolderId:#Exchange', Id: x.id }, label: x.path }));
    const hit = list.find((x) => x.id === f) || list.find((x) => x.path.toLowerCase() === low)
      || (() => { const m = list.filter((x) => x.path.split('/').pop().toLowerCase() === low); return m.length === 1 ? m[0] : null; })();
    if (!hit) throw err('NOTFOUND', `pasta não encontrada: "${f}". Use outlook_list_folders para ver os caminhos.`);
    return [{ ref: { __type: 'FolderId:#Exchange', Id: hit.id }, label: hit.path }];
  }

  // ---------- busca ----------
  const constant = (v) => ({ __type: 'FieldURIOrConstantType:#Exchange', Item: { __type: 'Constant:#Exchange', Value: v } });
  const cmp = (type, path, value) => ({ __type: `${type}:#Exchange`, Item: path, FieldURIOrConstant: constant(value) });
  const contains = (path, value) => ({
    __type: 'Contains:#Exchange', Item: path, Constant: { __type: 'Constant:#Exchange', Value: value },
    ContainmentMode: 'Substring', ContainmentComparison: 'IgnoreCase',
  });
  const any = (items) => (items.length === 1 ? items[0] : { __type: 'Or:#Exchange', Items: items });
  const all = (items) => (items.length === 1 ? items[0] : { __type: 'And:#Exchange', Items: items });

  // Remetente: nome/endereço "em nome de" e do remetente real (o SMTP fica em 0x5D01/0x5D02; 0x0065 pode ser X500 interno).
  const SENDER_PROPS = [['0x0042', 'String'], ['0x0065', 'String'], ['0x5D02', 'String'], ['0x0C1A', 'String'], ['0x5D01', 'String']];

  function parseDate(s, endOfDay) {
    if (!s) return null;
    const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s.trim());
    const d = m ? new Date(+m[1], +m[2] - 1, +m[3] + (endOfDay ? 1 : 0)) : new Date(s);
    if (isNaN(d)) throw err('BADARG', `data inválida: ${s}`);
    return d;
  }

  const SEARCH_PROPS = ['Subject', 'From', 'DisplayTo', 'DisplayCc', 'DateTimeReceived', 'DateTimeSent', 'Preview', 'HasAttachments',
    'IsRead', 'Importance', 'Categories', 'Flag', 'ConversationId', 'InternetMessageId', 'Size'];

  const addr = (m) => (m?.Mailbox ? (m.Mailbox.Name && m.Mailbox.EmailAddress && m.Mailbox.Name !== m.Mailbox.EmailAddress
    ? `${m.Mailbox.Name} <${m.Mailbox.EmailAddress}>` : m.Mailbox.EmailAddress || m.Mailbox.Name || null) : null);

  const slim = (it, folder) => ({
    id: it.ItemId?.Id, folder, received: it.DateTimeReceived, from: addr(it.From), to: it.DisplayTo || undefined,
    cc: it.DisplayCc || undefined, subject: it.Subject || '', preview: (it.Preview || '').replace(/\s+/g, ' ').trim().slice(0, 300),
    has_attachments: !!it.HasAttachments, is_read: !!it.IsRead, importance: it.Importance && it.Importance !== 'Normal' ? it.Importance : undefined,
    categories: it.Categories?.length ? it.Categories : undefined,
    flag: it.Flag?.FlagStatus && it.Flag.FlagStatus !== 'NotFlagged' ? it.Flag.FlagStatus : undefined,
    conversation_id: it.ConversationId?.Id, message_id: it.InternetMessageId || undefined, size: it.Size,
  });

  async function findPage(mailbox, ref, restriction, offset, max) {
    const req = {
      __type: 'FindItemRequest:#Exchange', Traversal: 'Shallow',
      ItemShape: { __type: 'ItemResponseShape:#Exchange', BaseShape: 'IdOnly', AdditionalProperties: SEARCH_PROPS.map(P) },
      ParentFolderIds: [ref],
      SortOrder: [{ __type: 'SortResults:#Exchange', Order: 'Descending', Path: P('DateTimeReceived') }],
      Paging: { __type: 'IndexedPageView:#Exchange', BasePoint: 'Beginning', Offset: offset, MaxEntriesReturned: max },
    };
    if (restriction) req.Restriction = { __type: 'RestrictionType:#Exchange', Item: restriction };
    const root = ok((await call('FindItem', req, mailbox))[0], 'FindItem').RootFolder;
    return { items: root.Items || [], total: root.TotalItemsInView, last: !!root.IncludesLastItemInRange };
  }

  // Filtros → restrição (servidor). basic = data/anexo/lido; text = assunto/corpo/remetente.
  function buildRestriction(p) {
    const basic = [];
    const since = parseDate(p.since, false), until = parseDate(p.until, true);
    if (since) basic.push(cmp('IsGreaterThanOrEqualTo', P('DateTimeReceived'), since.toISOString()));
    if (until) basic.push(cmp('IsLessThan', P('DateTimeReceived'), until.toISOString()));
    if (p.has_attachments != null) basic.push(cmp('IsEqualTo', P('HasAttachments'), String(!!p.has_attachments)));
    if (p.is_read != null) basic.push(cmp('IsEqualTo', P('IsRead'), String(!!p.is_read)));
    const text = [];
    if (p.subject) text.push(contains(P('Subject'), p.subject));
    if (p.body) text.push(contains(P('Body'), p.body));
    if (p.sender) text.push(any(SENDER_PROPS.map(([t, ty]) => contains(XP(t, ty), p.sender))));
    const r = [...basic, ...text];
    return r.length ? all(r) : null;
  }

  // Uma página de uma pasta (para exportação): o servidor MCP pagina e grava em disco.
  async function findPageCmd(p) {
    const page = await findPage(p.mailbox || null, p.ref, buildRestriction(p.filters || {}), p.offset || 0, Math.min(p.max || 500, 1000));
    return { items: page.items.map((it) => slim(it, p.label)), total: page.total, last: page.last };
  }

  // Corpos em texto de vários itens (GetItem em lote).
  async function getBodies(p) {
    const max = Math.min(Math.max(p.max_chars || 2000, 100), 50000);
    const r = await call('GetItem', {
      __type: 'GetItemRequest:#Exchange',
      ItemShape: { __type: 'ItemResponseShape:#Exchange', BaseShape: 'IdOnly', BodyType: 'Text', AdditionalProperties: [P('Body')] },
      ItemIds: p.ids.map((id) => ({ __type: 'ItemId:#Exchange', Id: id })),
    }, p.mailbox || null);
    return p.ids.map((id, i) => {
      const m = r[i];
      if (m?.ResponseClass !== 'Success') return { id, error: `${m?.ResponseCode || '?'}` };
      let b = m.Items[0].Body?.Value || '';
      if (m.Items[0].Body?.BodyType === 'HTML') b = stripHtml(b);
      return { id, body: b.replace(/\r/g, '').replace(/\n{3,}/g, '\n\n').trim().slice(0, max) };
    });
  }

  // Conteúdo de um anexo (base64). Arquivo: Content. E-mail anexado: MIME (.eml).
  async function getAttachment(p) {
    if (!p.id) throw err('BADARG', 'id do anexo é obrigatório');
    const r = await call('GetAttachment', {
      __type: 'GetAttachmentRequest:#Exchange',
      AttachmentShape: { __type: 'AttachmentResponseShape:#Exchange', IncludeMimeContent: true },
      AttachmentIds: [{ __type: 'AttachmentId:#Exchange', Id: p.id }],
    }, p.mailbox || null);
    const a = ok(r[0], 'GetAttachment').Attachments?.[0];
    if (!a) throw new Error('GetAttachment: resposta sem anexo');
    if (a.Content) return { name: a.Name, content_type: a.ContentType, size: a.Size, b64: a.Content };
    const mime = a.Item?.MimeContent?.Value;
    if (mime) return { name: (a.Name || 'anexo') + '.eml', content_type: 'message/rfc822', size: a.Size, b64: mime };
    throw new Error(`GetAttachment: o servidor não devolveu o conteúdo (tipo ${a.__type || '?'})`);
  }

  async function search(p) {
    const mailbox = p.mailbox || null;
    const limit = Math.min(Math.max(p.limit || 50, 1), 500);
    const offset = Math.max(p.offset || 0, 0);
    const folders = await resolveFolders(mailbox, p.folder);

    const basic = [];
    const since = parseDate(p.since, false), until = parseDate(p.until, true);
    if (since) basic.push(cmp('IsGreaterThanOrEqualTo', P('DateTimeReceived'), since.toISOString()));
    if (until) basic.push(cmp('IsLessThan', P('DateTimeReceived'), until.toISOString()));
    if (p.has_attachments != null) basic.push(cmp('IsEqualTo', P('HasAttachments'), String(!!p.has_attachments)));
    if (p.is_read != null) basic.push(cmp('IsEqualTo', P('IsRead'), String(!!p.is_read)));
    const text = [];
    if (p.subject) text.push(contains(P('Subject'), p.subject));
    if (p.body) text.push(contains(P('Body'), p.body));
    if (p.sender) text.push(any(SENDER_PROPS.map(([t, ty]) => contains(XP(t, ty), p.sender))));

    // 1º: tudo no servidor. Se o servidor recusar os filtros de texto, filtra no navegador (limitado).
    let mode = 'server', note;
    const need = offset + limit;
    const run = async (restriction, filter) => {
      const out = []; let total = 0, complete = true;
      for (const f of folders) {
        let off = 0, got = 0, scanned = 0;
        for (;;) {
          const page = await findPage(mailbox, f.ref, restriction, off, filter ? 500 : Math.min(need, 1000));
          if (!filter) total += page.total || 0;
          for (const it of page.items) { if (!filter || filter(it)) { out.push(slim(it, f.label)); got++; } }
          off += page.items.length; scanned += page.items.length;
          if (!page.items.length || page.last || got >= need) break;
          if (filter && scanned >= 5000) { complete = false; break; }
        }
        if (filter) total += got;
      }
      return { out, total, complete };
    };
    let res;
    const restr = [...basic, ...text];
    try { res = await run(restr.length ? all(restr) : null, null); }
    catch (e) {
      if (!text.length || e.code) throw e;
      mode = 'client';
      note = `o servidor recusou o filtro de texto (${e.message.slice(0, 160)}); filtrado no navegador sobre o assunto, remetente e prévia (até 5000 itens por pasta).`;
      const has = (s, q) => String(s || '').toLowerCase().includes(String(q).toLowerCase());
      const filter = (it) => (!p.subject || has(it.Subject, p.subject))
        && (!p.sender || has(addr(it.From), p.sender))
        && (!p.body || has(it.Preview, p.body));
      res = await run(basic.length ? all(basic) : null, filter);
      if (!res.complete) note += ' Atenção: a varredura parou no limite; restrinja o período.';
    }
    res.out.sort((a, b) => String(b.received).localeCompare(String(a.received)));
    const items = res.out.slice(offset, offset + limit);
    return { mailbox: mailbox || currentAccount(), folders: folders.length === 1 ? folders[0].label : `${folders.length} pastas`,
      total: res.total, offset, returned: items.length, more: offset + items.length < res.total, filter_mode: mode, note, items };
  }

  // ---------- leitura ----------
  const stripHtml = (h) => String(h || '')
    .replace(/<(style|script|head)[\s\S]*?<\/\1>/gi, ' ')
    .replace(/<br\s*\/?>|<\/(p|div|tr|li|h\d)>/gi, '\n')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#39;/g, "'")
    .replace(/[ \t]+/g, ' ').replace(/\n\s*\n\s*\n+/g, '\n\n').trim();

  const recips = (arr) => (arr || []).map((m) => (m.Name && m.EmailAddress && m.Name !== m.EmailAddress ? `${m.Name} <${m.EmailAddress}>` : m.EmailAddress || m.Name));

  async function getMessage(p) {
    if (!p.id) throw err('BADARG', 'id é obrigatório');
    const mailbox = p.mailbox || null;
    const max = Math.min(Math.max(p.max_chars || 20000, 200), 200000);
    const props = ['Subject', 'From', 'Sender', 'ToRecipients', 'CcRecipients', 'BccRecipients', 'ReplyTo', 'DateTimeReceived', 'DateTimeSent',
      'InternetMessageId', 'Body', 'Attachments', 'Categories', 'Flag', 'Importance', 'IsRead', 'ConversationId', 'HasAttachments', 'ParentFolderId', 'Size', 'IsDraft'];
    const r = await call('GetItem', {
      __type: 'GetItemRequest:#Exchange',
      ItemShape: { __type: 'ItemResponseShape:#Exchange', BaseShape: 'IdOnly', BodyType: p.html ? 'HTML' : 'Text', AdditionalProperties: props.map(P) },
      ItemIds: [{ __type: 'ItemId:#Exchange', Id: p.id }],
    }, mailbox);
    const m = ok(r[0], 'GetItem').Items[0];
    let body = m.Body?.Value || '';
    if (!p.html && (m.Body?.BodyType === 'HTML' || /^\s*<(!doctype|html|div|table|p)\b/i.test(body))) body = stripHtml(body);
    const truncated = body.length > max;
    return {
      id: m.ItemId?.Id, change_key: m.ItemId?.ChangeKey, is_draft: m.IsDraft, body_type: m.Body?.BodyType, subject: m.Subject || '', from: addr(m.From), sender: addr(m.Sender) !== addr(m.From) ? addr(m.Sender) : undefined,
      to: recips(m.ToRecipients), cc: recips(m.CcRecipients), bcc: m.BccRecipients ? recips(m.BccRecipients) : undefined,
      reply_to: m.ReplyTo ? recips(m.ReplyTo) : undefined,
      received: m.DateTimeReceived, sent: m.DateTimeSent, message_id: m.InternetMessageId, conversation_id: m.ConversationId?.Id,
      is_read: !!m.IsRead, importance: m.Importance, categories: m.Categories || [],
      flag: m.Flag?.FlagStatus && m.Flag.FlagStatus !== 'NotFlagged' ? { status: m.Flag.FlagStatus, start: m.Flag.StartDate, due: m.Flag.DueDate, completed: m.Flag.CompleteDate } : null,
      size: m.Size,
      attachments: (m.Attachments || []).map((a) => ({
        id: a.AttachmentId?.Id, name: a.Name, content_type: a.ContentType, size: a.Size, inline: !!a.IsInline,
        kind: /ItemAttachment/.test(a.__type || '') ? 'item' : 'file', content_id: a.ContentId || undefined,
      })),
      body: truncated ? body.slice(0, max) : body, body_truncated: truncated || undefined, body_chars: body.length,
    };
  }

  // ---------- organização (fase 3) ----------
  const ItemIds = (ids) => ids.map((id) => ({ __type: 'ItemId:#Exchange', Id: id }));
  const chunks = (arr, n) => { const out = []; for (let i = 0; i < arr.length; i += n) out.push(arr.slice(i, i + n)); return out; };

  // Pasta de destino: "inbox"/"archive"/…, caminho "Inbox/Clientes", id; create=true cria o caminho que faltar.
  async function targetFolder(mailbox, to, create) {
    const low = String(to || '').trim().toLowerCase();
    if (DISTINGUISHED.has(low)) return { __type: 'DistinguishedFolderId:#Exchange', Id: low };
    try { return (await resolveFolders(mailbox, to))[0].ref; }
    catch (e) {
      if (e.code !== 'NOTFOUND' || !create) throw e;
      const id = await ensureFolderPath(to, mailbox);
      folderCache.delete(mailbox || '');
      return { __type: 'FolderId:#Exchange', Id: id };
    }
  }

  async function ensureFolderPath(path, mailbox) {
    let parent = { __type: 'DistinguishedFolderId:#Exchange', Id: 'msgfolderroot' };
    let id = null;
    for (const name of path.split('/').filter(Boolean)) {
      const r = await call('FindFolder', {
        __type: 'FindFolderRequest:#Exchange', Traversal: 'Shallow',
        FolderShape: { __type: 'FolderResponseShape:#Exchange', BaseShape: 'Default' }, ParentFolderIds: [parent],
        Paging: { __type: 'IndexedPageView:#Exchange', BasePoint: 'Beginning', Offset: 0, MaxEntriesReturned: 1000 },
      }, mailbox);
      const found = (ok(r[0], 'FindFolder').RootFolder.Folders || []).find((f) => String(f.DisplayName).toLowerCase() === name.toLowerCase());
      if (found) id = found.FolderId.Id;
      else {
        const c = await call('CreateFolder', {
          __type: 'CreateFolderRequest:#Exchange', ParentFolderId: { __type: 'TargetFolderId:#Exchange', BaseFolderId: parent },
          Folders: [{ __type: 'Folder:#Exchange', DisplayName: name }],
        }, mailbox);
        id = ok(c[0], 'CreateFolder').Folders[0].FolderId.Id;
      }
      parent = { __type: 'FolderId:#Exchange', Id: id };
    }
    return id;
  }

  // Estado atual (para o diário de desfazer).
  async function getState(p) {
    const out = [];
    for (const part of chunks(p.ids, 100)) {
      const r = await call('GetItem', {
        __type: 'GetItemRequest:#Exchange',
        // ParentFolderId de item só vem com BaseShape AllProperties (com IdOnly + AdditionalProperties o OWA omite).
        ItemShape: { __type: 'ItemResponseShape:#Exchange', BaseShape: 'AllProperties',
          AdditionalProperties: ['IsRead', 'Categories', 'Flag', 'Importance', 'Subject'].map(P) },
        ItemIds: ItemIds(part),
      }, p.mailbox || null);
      part.forEach((id, i) => {
        const m = r[i];
        if (m?.ResponseClass !== 'Success') { out.push({ id, error: m?.ResponseCode || '?' }); return; }
        const it = m.Items[0];
        out.push({ id, folder_id: it.ParentFolderId?.Id, is_read: !!it.IsRead, categories: it.Categories || [], importance: it.Importance,
          subject: it.Subject, flag: it.Flag?.FlagStatus ? { status: it.Flag.FlagStatus, start: it.Flag.StartDate, due: it.Flag.DueDate, completed: it.Flag.CompleteDate } : { status: 'NotFlagged' } });
      });
    }
    return out;
  }

  async function moveItems(p) {
    const to = p.to_ref || await targetFolder(p.mailbox || null, p.to, p.create);
    const out = [];
    for (const part of chunks(p.ids, 100)) {
      const r = await call('MoveItem', { __type: 'MoveItemRequest:#Exchange',
        ToFolderId: { __type: 'TargetFolderId:#Exchange', BaseFolderId: to }, ItemIds: ItemIds(part), ReturnNewItemIds: true }, p.mailbox || null);
      part.forEach((id, i) => {
        const m = r[i];
        out.push(m?.ResponseClass === 'Success' ? { id, new_id: m.Items?.[0]?.ItemId?.Id || null } : { id, error: `${m?.ResponseCode || '?'} ${m?.MessageText || ''}`.trim() });
      });
    }
    return { to: to.Id, results: out };
  }

  // changes: [{ id, is_read?, categories? (lista completa), flag? {status, start?, due?, completed?}, importance? }]
  const msgField = (field, value) => ({ __type: 'SetItemField:#Exchange', Path: P(field), Item: { __type: 'Message:#Exchange', [field]: value } });
  function updatesFor(c) {
    const u = [];
    if (c.is_read != null) u.push(msgField('IsRead', !!c.is_read));
    if (c.importance) u.push(msgField('Importance', c.importance));
    if (c.categories) u.push(c.categories.length ? msgField('Categories', c.categories) : { __type: 'DeleteItemField:#Exchange', Path: P('Categories') });
    if (c.flag) {
      const f = { __type: 'FlagType:#Exchange', FlagStatus: c.flag.status };
      if (c.flag.status === 'Flagged') { if (c.flag.start) f.StartDate = c.flag.start; if (c.flag.due) f.DueDate = c.flag.due; }
      if (c.flag.status === 'Complete') f.CompleteDate = c.flag.completed || new Date().toISOString();
      u.push(msgField('Flag', f));
    }
    return u;
  }
  async function updateItems(p) {
    const out = [];
    for (const part of chunks(p.changes, 100)) {
      const r = await call('UpdateItem', {
        __type: 'UpdateItemRequest:#Exchange', ConflictResolution: 'AlwaysOverwrite', MessageDisposition: 'SaveOnly', SuppressReadReceipts: true,
        ItemChanges: part.map((c) => ({ __type: 'ItemChange:#Exchange', ItemId: { __type: 'ItemId:#Exchange', Id: c.id }, Updates: updatesFor(c) })),
      }, p.mailbox || null);
      part.forEach((c, i) => {
        const m = r[i];
        out.push(m?.ResponseClass === 'Success' ? { id: c.id } : { id: c.id, error: `${m?.ResponseCode || '?'} ${m?.MessageText || ''}`.trim() });
      });
    }
    return out;
  }

  // ---------- escrever / enviar / excluir (fase 4) ----------
  const sender = (address, name) => ({ Mailbox: { __type: 'EmailAddress:#Exchange', MailboxType: 'Mailbox', RoutingType: 'SMTP', EmailAddress: address, Name: name || address } });

  // Rascunho a partir de MIME montado no servidor (CreateItem + MimeContent, validado no Archiver).
  // PR_MESSAGE_FLAGS = 9 (lido + não enviado) → fica como rascunho de verdade, editável no Outlook.
  async function createDraftMime(p) {
    const r = await call('CreateItem', {
      __type: 'CreateItemRequest:#Exchange', MessageDisposition: 'SaveOnly',
      SavedItemFolderId: { __type: 'TargetFolderId:#Exchange', BaseFolderId: { __type: 'DistinguishedFolderId:#Exchange', Id: 'drafts' } },
      Items: [{ __type: 'Message:#Exchange', MimeContent: { CharacterSet: 'UTF-8', Value: p.b64 },
        ExtendedProperty: [{ __type: 'ExtendedPropertyType:#Exchange', ExtendedFieldURI: XP('0x0E07', 'Integer'), Value: '9' }] }],
    }, null);
    const it = ok(r[0], 'CreateItem').Items[0];
    if (!p.from) return { id: it.ItemId.Id, change_key: it.ItemId.ChangeKey };
    // remetente diferente (um grupo): grava o campo From no rascunho
    const u = await call('UpdateItem', {
      __type: 'UpdateItemRequest:#Exchange', ConflictResolution: 'AlwaysOverwrite', MessageDisposition: 'SaveOnly',
      ItemChanges: [{ __type: 'ItemChange:#Exchange', ItemId: { __type: 'ItemId:#Exchange', Id: it.ItemId.Id, ChangeKey: it.ItemId.ChangeKey },
        Updates: [{ __type: 'SetItemField:#Exchange', Path: P('From'), Item: { __type: 'Message:#Exchange', From: sender(p.from, p.from_name) } }] }],
    }, null);
    const now = ok(u[0], 'Gravar remetente').Items?.[0]?.ItemId;
    return { id: it.ItemId.Id, change_key: now?.ChangeKey };
  }

  // O OWA não expõe SendItem: envia o rascunho com UpdateItem + SendAndSaveCopy (cópia em Itens Enviados).
  // A ChangeKey garante que vai exatamente a versão conferida na prévia. Sem nova tentativa automática.
  async function sendItem(p) {
    // Campos copiados do envio do próprio OWA (capturado): ComposeOperation, OutboundCharset e o remetente explícito.
    const from = sender(p.send_as || (await identify()) || currentAccount(), p.from_name);
    const r = await call('UpdateItem', {
      __type: 'UpdateItemRequest:#Exchange', ConflictResolution: 'AutoResolve', MessageDisposition: 'SendAndSaveCopy',
      ComposeOperation: 'newMail', SendCalendarInvitationsOrCancellations: 'SendToNone', SuppressReadReceipts: true,
      OutboundCharset: 'AutoDetect', UseGB18030: false, UseISO885915: false, SendOnNotFoundError: true,
      SavedItemFolderId: { __type: 'TargetFolderId:#Exchange', BaseFolderId: { __type: 'DistinguishedFolderId:#Exchange', Id: 'sentitems' } },
      ItemChanges: [{ __type: 'ItemChange:#Exchange', ItemId: { __type: 'ItemId:#Exchange', Id: p.id, ChangeKey: p.change_key },
        Updates: [{ __type: 'SetItemField:#Exchange', Path: P('From'), Item: { __type: 'Message:#Exchange', From: from } }] }],
    }, null, { once: true });
    ok(r[0], 'Enviar');
    return { sent: true };
  }

  // Editar rascunho: só os campos pedidos.
  async function updateDraft(p) {
    const field = (uri, value) => ({ __type: 'SetItemField:#Exchange', Path: P(uri), Item: { __type: 'Message:#Exchange', [uri]: value } });
    const recipient = (a) => ({ __type: 'EmailAddress:#Exchange', MailboxType: 'Mailbox', RoutingType: 'SMTP', EmailAddress: a.address, Name: a.name || a.address });
    const Updates = [];
    if (p.subject !== undefined) Updates.push(field('Subject', p.subject));
    if (p.html !== undefined) Updates.push(field('Body', { __type: 'BodyContentType:#Exchange', BodyType: 'HTML', Value: p.html }));
    for (const [k, uri] of [['to', 'ToRecipients'], ['cc', 'CcRecipients'], ['bcc', 'BccRecipients']]) {
      if (p[k] !== undefined) Updates.push(p[k].length ? field(uri, p[k].map(recipient)) : { __type: 'DeleteItemField:#Exchange', Path: P(uri) });
    }
    const r = await call('UpdateItem', {
      __type: 'UpdateItemRequest:#Exchange', ConflictResolution: 'AutoResolve', MessageDisposition: 'SaveOnly',
      ItemChanges: [{ __type: 'ItemChange:#Exchange', ItemId: { __type: 'ItemId:#Exchange', Id: p.id, ChangeKey: p.change_key }, Updates }],
    }, null);
    ok(r[0], 'Editar rascunho');
    return { updated: true };
  }
  async function addAttachments(p) {
    const r = await call('CreateAttachment', {
      __type: 'CreateAttachmentRequest:#Exchange', ParentItemId: { __type: 'ItemId:#Exchange', Id: p.id },
      Attachments: p.files.map((f) => ({ __type: 'FileAttachment:#Exchange', Name: f.name, ContentType: f.type, Content: f.b64 })),
    }, null, { once: true });
    r.forEach((m) => ok(m, 'Anexar'));
    return { added: p.files.length };
  }
  // Imagens do corpo (ex.: o logo da assinatura), ligadas pelo "cid:".
  async function addInlineAttachments(p) {
    const r = await call('CreateAttachment', {
      __type: 'CreateAttachmentRequest:#Exchange', ParentItemId: { __type: 'ItemId:#Exchange', Id: p.id },
      Attachments: p.files.map((f) => ({ __type: 'FileAttachment:#Exchange', Name: f.name, ContentType: f.type, ContentId: f.cid, IsInline: true, Content: f.b64 })),
    }, null, { once: true });
    r.forEach((m) => ok(m, 'Incluir imagem'));
    return { added: p.files.length };
  }
  async function deleteAttachments(p) {
    const r = await call('DeleteAttachment', {
      __type: 'DeleteAttachmentRequest:#Exchange', AttachmentIds: p.ids.map((Id) => ({ __type: 'AttachmentId:#Exchange', Id })),
    }, null);
    r.forEach((m) => ok(m, 'Tirar anexo'));
    return { removed: p.ids.length };
  }

  // Pessoas pelo nome: primeiro contatos + diretório (como a sugestão de destinatários do OWA), depois só o diretório.
  async function findPeople(p) {
    const base = {
      __type: 'FindPeopleRequest:#Exchange', QueryString: p.query, ShouldResolveOneOffEmailAddress: false,
      IndexedPageItemView: { __type: 'IndexedPageView:#Exchange', BasePoint: 'Beginning', Offset: 0, MaxEntriesReturned: p.limit || 10 },
      PersonaShape: { __type: 'PersonaResponseShape:#Exchange', BaseShape: 'Default' },
    };
    const tries = [
      { QuerySources: ['Mailbox', 'Directory'] },
      { ParentFolderId: { __type: 'TargetFolderId:#Exchange', BaseFolderId: { __type: 'DistinguishedFolderId:#Exchange', Id: 'directory' } } },
    ];
    let failure = null;
    for (const t of tries) {
      try {
        const b = await call('FindPeople', { ...base, ...t }, null, { raw: true, probe: true });
        if (b.ResponseClass && b.ResponseClass !== 'Success') throw new Error(`FindPeople: ${b.ResponseCode} ${b.MessageText || ''}`);
        const people = (b.ResultSet || b.ResponseMessages?.Items?.[0]?.People || []).map((x) => ({
          name: x.DisplayName, email: x.EmailAddress?.EmailAddress || x.EmailAddresses?.[0]?.EmailAddress,
          title: x.Title || undefined, company: x.CompanyName || undefined, department: x.Department || undefined,
        })).filter((x) => String(x.email || '').includes('@'));
        if (people.length) return { people };
        failure = null;
      } catch (e) { failure = e; }
    }
    if (failure) throw failure;
    return { people: [] };
  }

  // Restauração: cria um e-mail RECEBIDO (não rascunho) a partir do .eml, na pasta pedida (payload validado no Archiver).
  // PR_MESSAGE_FLAGS (0x0E07) sem o bit "não enviado": 1 = lido, 0 = não lido. 0x0E06/0x0039 = datas de recebimento/envio.
  async function importMime(p) {
    const to = p.to_ref || await targetFolder(p.mailbox || null, p.folder || 'inbox', !!p.create);
    const ext = [{ __type: 'ExtendedPropertyType:#Exchange', ExtendedFieldURI: XP('0x0E07', 'Integer'), Value: p.is_read === false ? '0' : '1' }];
    if (p.received) ext.push({ __type: 'ExtendedPropertyType:#Exchange', ExtendedFieldURI: XP('0x0E06', 'SystemTime'), Value: p.received });
    if (p.sent || p.received) ext.push({ __type: 'ExtendedPropertyType:#Exchange', ExtendedFieldURI: XP('0x0039', 'SystemTime'), Value: p.sent || p.received });
    const msg = { __type: 'Message:#Exchange', MimeContent: { CharacterSet: 'UTF-8', Value: p.b64 }, ExtendedProperty: ext };
    if (p.categories?.length) msg.Categories = p.categories;
    const r = await call('CreateItem', {
      __type: 'CreateItemRequest:#Exchange', MessageDisposition: 'SaveOnly',
      SavedItemFolderId: { __type: 'TargetFolderId:#Exchange', BaseFolderId: to }, Items: [msg],
    }, p.mailbox || null, { once: true });
    return { id: ok(r[0], 'CreateItem').Items[0].ItemId.Id, to: to.Id };
  }

  // Exclusão definitiva (SoftDelete → Itens Recuperáveis). A ida para Itens Excluídos é um MoveItem (com desfazer) no servidor.
  async function softDelete(p) {
    const out = [];
    for (const part of chunks(p.ids, 100)) {
      const r = await call('DeleteItem', {
        __type: 'DeleteItemRequest:#Exchange', DeleteType: 'SoftDelete', SendMeetingCancellations: 'SendToNone',
        AffectedTaskOccurrences: 'AllOccurrences', SuppressReadReceipts: true, ItemIds: ItemIds(part),
      }, p.mailbox || null);
      part.forEach((id, i) => out.push(r[i]?.ResponseClass === 'Success' ? { id } : { id, error: `${r[i]?.ResponseCode || '?'} ${r[i]?.MessageText || ''}`.trim() }));
    }
    return out;
  }

  // Só exclui pasta vazia (sem itens e sem subpastas); vai para Itens Excluídos.
  async function deleteFolder(p) {
    // contagem sempre atual: o cache (60 s) ainda mostraria itens que acabaram de ser movidos (visto ao vivo após desfazer)
    folderCache.delete(p.mailbox || '');
    const list = await listFolders(p.mailbox || null);
    const low = String(p.path || '').toLowerCase();
    const f = list.find((x) => x.path.toLowerCase() === low || x.id === p.path);
    if (!f) throw err('NOTFOUND', `pasta não encontrada: ${p.path}`);
    if (f.well_known) throw err('BADARG', 'pasta padrão do Outlook não pode ser excluída');
    if (f.total > 0) throw err('BADARG', `a pasta tem ${f.total} itens: mova ou exclua os e-mails antes`);
    if (list.some((x) => x.path.toLowerCase().startsWith(f.path.toLowerCase() + '/'))) throw err('BADARG', 'a pasta tem subpastas');
    const r = await call('DeleteFolder', { __type: 'DeleteFolderRequest:#Exchange', DeleteType: 'MoveToDeletedItems',
      FolderIds: [{ __type: 'FolderId:#Exchange', Id: f.id }] }, p.mailbox || null);
    ok(r[0], 'DeleteFolder');
    folderCache.delete(p.mailbox || '');
    return { deleted: f.path };
  }

  // ---------- grupos ----------
  async function listMyGroups() {
    const attempts = [
      ['GetModernGroups', { __type: 'GetModernGroupsRequest:#Exchange' }],
      ['GetUserUnifiedGroups', { __type: 'GetUserUnifiedGroupsRequest:#Exchange', RequestedGroupsSets: ['Favorites', 'Recent', 'Joined'] }],
      ['GetUserUnifiedGroups', { __type: 'GetUserUnifiedGroupsRequest:#Exchange' }],
    ];
    const errors = [];
    for (const [action, body] of attempts) {
      try {
        const found = new Map();
        const walk = (o) => {
          if (!o || typeof o !== 'object') return;
          if (Array.isArray(o)) { o.forEach(walk); return; }
          const a = o.SmtpAddress || o.PrimarySmtpAddress || o.EmailAddress?.EmailAddress || (typeof o.EmailAddress === 'string' ? o.EmailAddress : null);
          if (typeof a === 'string' && a.includes('@')) found.set(a.toLowerCase(), o.DisplayName || o.Name || a);
          Object.values(o).forEach(walk);
        };
        walk(await rawAction(action, body));
        if (found.size) return [...found].map(([address, name]) => ({ address, name })).sort((a, b) => a.name.localeCompare(b.name));
        errors.push(`${action}: resposta sem grupos`);
      } catch (e) { errors.push(`${action}: ${e.message}`); }
    }
    throw new Error('não foi possível listar os grupos: ' + errors.join(' | '));
  }

  // ---------- despacho ----------
  // endereço da conta pessoal (token sem JWT): configuração do Outlook, ou o remetente dos últimos itens enviados se forem todos o mesmo
  const sentFallback = async () => {
    const r = await search({ folder: 'sentitems', limit: 5 });
    const set = new Set((r.items || []).map((i) => /<([^>]+)>/.exec(i.from || '')?.[1] || i.from || '').map((a) => String(a).trim().toLowerCase()).filter((a) => a.includes('@')));
    return set.size === 1 ? [...set][0] : null;
  };
  const identify = () => O.core.resolveIdentity(sentFallback);
  const handlers = {
    status: async () => (await identify(), {
      account: currentAccount(), accounts: auths().map((a) => ({ account: a.account, session_age_s: Math.round((Date.now() - a.at) / 1000) })),
      host: location.host,
    }),
    list_mailboxes: async () => {
      const me = currentAccount();
      try { return { me, groups: await listMyGroups() }; }
      catch (e) { return { me, groups: [], groups_error: e.message }; }
    },
    list_folders: async (p) => ({ mailbox: p.mailbox || currentAccount(), folders: await listFolders(p.mailbox || null) }),
    search,
    get_message: getMessage,
    resolve_folders: async (p) => (await resolveFolders(p.mailbox || null, p.folder)),
    find_page: findPageCmd,
    get_state: getState,
    debug_trace: async (p) => (p.clear ? (window.__owmTrace = [], []) : (window.__owmTrace || []).slice(-(p.last || 15))),
    create_draft_mime: createDraftMime,
    update_draft: updateDraft,
    add_attachments: addAttachments,
    add_inline_attachments: addInlineAttachments,
    delete_attachments: deleteAttachments,
    find_people: findPeople,
    send_item: (p) => sendItem({ ...p, send_as: undefined }),
    // comando à parte: uma extensão antiga o recusa, em vez de enviar como o usuário o que deveria sair como o grupo
    send_item_as: (p) => { if (!p.send_as) throw err('BADARG', 'send_as é obrigatório'); return sendItem(p); },
    import_mime: importMime,
    soft_delete: softDelete,
    delete_folder: deleteFolder,
    move_items: moveItems,
    update_items: updateItems,
    create_folder: async (p) => { const id = await ensureFolderPath(p.path, p.mailbox || null); folderCache.delete(p.mailbox || ''); return { id, path: p.path }; },
    folder_id: async (p) => ({ ref: await targetFolder(p.mailbox || null, p.folder, false) }),
    get_bodies: getBodies,
    get_attachment: getAttachment,
    // MIME original do e-mail (GetItem + IncludeMimeContent, validado no Archiver): os anexos são extraídos no servidor.
    get_mime: async (p) => {
      const r = await call('GetItem', {
        __type: 'GetItemRequest:#Exchange',
        ItemShape: { __type: 'ItemResponseShape:#Exchange', BaseShape: 'IdOnly', IncludeMimeContent: true, AdditionalProperties: [P('Subject')] },
        ItemIds: [{ __type: 'ItemId:#Exchange', Id: p.id }],
      }, p.mailbox || null);
      const m = ok(r[0], 'GetItem').Items[0];
      if (!m.MimeContent?.Value) throw new Error('GetItem: o servidor não devolveu o MIME');
      return { b64: m.MimeContent.Value };
    },
  };

  O.handle = async (method, params) => {
    const h = handlers[method] || O.extraHandlers?.[method];   // calendar.js registra os comandos da agenda
    if (!h) return { ok: false, error: `comando desconhecido: ${method}`, code: 'UNKNOWN' };
    try { return { ok: true, result: await h(params || {}) }; }
    catch (e) { return { ok: false, error: e.message || String(e), code: e.code }; }
  };
  O.ready = true;
})();
