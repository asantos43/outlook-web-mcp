// Agenda (calendário) da caixa do usuário ou de um grupo: leitura de eventos e disponibilidade.
// Mesma API interna (/owa/service.svc) do e-mail: FindItem com CalendarPageView (expande recorrências), GetItem e
// GetUserAvailability. As propriedades aceitas pelo servidor são descobertas na primeira chamada (as recusadas saem e
// aparecem em "dropped"), porque a API do OWA não é documentada.
(() => {
  const O = (window.__owm = window.__owm || {});
  const { call, ok, P, err } = O.core;

  const addr = (m) => {
    const x = m?.Mailbox || m;
    if (!x) return null;
    const em = x.EmailAddress && !/^\/o=/i.test(x.EmailAddress) ? x.EmailAddress : null;   // endereço X500 interno: só o nome
    return x.Name && em && x.Name !== em ? `${x.Name} <${em}>` : em || x.Name || null;
  };
  const stripHtml = (h) => String(h || '')
    .replace(/<(style|script|head)[\s\S]*?<\/\1>/gi, ' ')
    .replace(/<br\s*\/?>|<\/(p|div|tr|li|h\d)>/gi, '\n')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#39;/g, "'")
    .replace(/[ \t]+/g, ' ').replace(/\n\s*\n\s*\n+/g, '\n\n').trim();
  // o local pode vir em Location (texto ou objeto), EnhancedLocation ou Locations[], conforme o servidor
  const loc = (it) => (typeof it.Location === 'string' ? it.Location : it.Location?.DisplayName) || it.EnhancedLocation?.DisplayName
    || (it.Locations || []).map((l) => l?.DisplayName).filter(Boolean).join('; ') || undefined;

  const LIST_PROPS = ['Subject', 'Start', 'End', 'IsAllDayEvent', 'Location', 'EnhancedLocation', 'Organizer', 'MyResponseType', 'IsMeeting', 'IsCancelled',
    'IsRecurring', 'CalendarItemType', 'LegacyFreeBusyStatus', 'Sensitivity', 'Categories', 'HasAttachments', 'Importance',
    'DisplayTo', 'DisplayCc', 'IsOnlineMeeting', 'Preview'];
  const GET_PROPS = [...LIST_PROPS, 'Body', 'RequiredAttendees', 'OptionalAttendees', 'Resources', 'Recurrence', 'JoinOnlineMeetingUrl',
    'ReminderIsSet', 'ReminderMinutesBeforeStart', 'Attachments', 'AppointmentReplyTime', 'UID', 'ParentFolderId', 'Duration',
    'AllowNewTimeProposal', 'ResponseRequested', 'DateTimeCreated', 'LastModifiedTime', 'IsOrganizer'];

  // Descobre (uma vez por sessão) quais propriedades o servidor aceita: tenta todas; se recusar, testa uma a uma.
  const accepted = new Map();
  async function withProps(key, props, run) {
    if (accepted.has(key)) return { res: await run(accepted.get(key), false), dropped: props.filter((p) => !accepted.get(key).includes(p)) };
    try { const res = await run(props, true); accepted.set(key, props); return { res, dropped: [] }; }
    catch (e) {
      if (e.code) throw e;
      const good = [];
      for (const p of props) { try { await run([p], true, true); good.push(p); } catch (e2) { if (e2.code) throw e2; } }
      if (!good.length) throw e;
      accepted.set(key, good);
      return { res: await run(good, false), dropped: props.filter((p) => !good.includes(p)) };
    }
  }

  // O Outlook nem sempre devolve IsCancelled na lista; o assunto do convite cancelado começa com "Canceled:"/"Cancelado:".
  const CANCELED = /^\s*(canceled|cancelled|cancelad[oa]|abgesagt|annul[ée]e?)\s*:/i;
  const calFolder = (mailbox) => ({ __type: 'DistinguishedFolderId:#Exchange', Id: 'calendar' });

  const slimEvent = (it) => ({
    id: it.ItemId?.Id, subject: it.Subject || '(sem assunto)', start: it.Start, end: it.End,
    all_day: it.IsAllDayEvent || undefined, location: loc(it), organizer: addr(it.Organizer) || undefined,
    my_response: it.MyResponseType || undefined, meeting: it.IsMeeting || undefined, cancelled: it.IsCancelled || CANCELED.test(it.Subject || '') || undefined,
    recurring: it.IsRecurring || undefined, type: it.CalendarItemType || undefined, show_as: it.LegacyFreeBusyStatus || undefined,
    private: it.Sensitivity && it.Sensitivity !== 'Normal' ? it.Sensitivity : undefined,
    categories: it.Categories?.length ? it.Categories : undefined, has_attachments: it.HasAttachments || undefined,
    importance: it.Importance && it.Importance !== 'Normal' ? it.Importance : undefined,
    attendees: it.DisplayTo || undefined, optional: it.DisplayCc || undefined, online: it.IsOnlineMeeting || undefined,
    preview: it.Preview ? String(it.Preview).replace(/\s+/g, ' ').trim().slice(0, 200) : undefined,
  });

  // Eventos entre start e end (ISO com fuso). Recorrências vêm expandidas (uma ocorrência por linha).
  async function calendarView(p) {
    const mailbox = p.mailbox || null;
    if (!p.start || !p.end) throw err('BADARG', 'start e end são obrigatórios');
    const max = Math.min(Math.max(p.max || 300, 1), 1000);
    const run = async (props, probe, one) => {
      const r = await call('FindItem', {
        __type: 'FindItemRequest:#Exchange', Traversal: 'Shallow',
        ItemShape: { __type: 'ItemResponseShape:#Exchange', BaseShape: 'IdOnly', AdditionalProperties: props.map(P) },
        ParentFolderIds: [calFolder(mailbox)],
        Paging: { __type: 'CalendarPageView:#Exchange', StartDate: p.start, EndDate: p.end, MaxEntriesReturned: one ? 1 : max },
      }, mailbox, probe ? { probe: true } : {});
      return ok(r[0], 'FindItem (agenda)').RootFolder;
    };
    const { res, dropped } = await withProps('list', LIST_PROPS, run);
    const items = (res.Items || []).map(slimEvent).sort((a, b) => String(a.start).localeCompare(String(b.start)));
    return { mailbox, start: p.start, end: p.end, total: res.TotalItemsInView ?? items.length, complete: res.IncludesLastItemInRange !== false,
      dropped: dropped.length ? dropped : undefined, items };
  }

  const attendee = (a) => ({ who: addr(a), response: a.ResponseType || undefined, at: a.LastResponseTime || undefined });

  async function calendarGet(p) {
    if (!p.id) throw err('BADARG', 'id é obrigatório');
    const mailbox = p.mailbox || null;
    const max = Math.min(Math.max(p.max_chars || 8000, 200), 100000);
    const run = async (props, probe) => {
      const r = await call('GetItem', {
        __type: 'GetItemRequest:#Exchange',
        ItemShape: { __type: 'ItemResponseShape:#Exchange', BaseShape: 'IdOnly', BodyType: 'Text', AdditionalProperties: props.map(P) },
        ItemIds: [{ __type: 'ItemId:#Exchange', Id: p.id }],
      }, mailbox, probe ? { probe: true } : {});
      return ok(r[0], 'GetItem (evento)').Items[0];
    };
    const { res: m, dropped } = await withProps('get', GET_PROPS, run);
    let body = m.Body?.Value || '';
    if (m.Body?.BodyType === 'HTML' || /^\s*<(!doctype|html|div|table|p)\b/i.test(body)) body = stripHtml(body);
    const join = m.JoinOnlineMeetingUrl || (/https:\/\/teams\.microsoft\.com\/(?:l\/meetup-join|meet)\/[^\s<>"')]+/i.exec(body) || [])[0] || undefined;
    return {
      ...slimEvent(m), change_key: m.ItemId?.ChangeKey, preview: undefined,
      required: (m.RequiredAttendees || []).map(attendee), optional_attendees: (m.OptionalAttendees || []).map(attendee),
      resources: m.Resources?.length ? m.Resources.map(attendee) : undefined,
      join_url: join, reminder_min: m.ReminderIsSet ? m.ReminderMinutesBeforeStart : undefined,
      recurrence: m.Recurrence || undefined, uid: m.UID || undefined, my_reply_at: m.AppointmentReplyTime || undefined,
      is_organizer: m.IsOrganizer, response_requested: m.ResponseRequested, allow_new_time: m.AllowNewTimeProposal,
      created: m.DateTimeCreated, modified: m.LastModifiedTime,
      attachments: (m.Attachments || []).map((a) => ({ id: a.AttachmentId?.Id, name: a.Name, size: a.Size, content_type: a.ContentType })),
      body: body.replace(/\r/g, '').replace(/\n{3,}/g, '\n\n').trim().slice(0, max), body_truncated: body.length > max || undefined,
      dropped: dropped.length ? dropped : undefined,
    };
  }

  // Disponibilidade (livre/ocupado) de várias pessoas. Tenta a ação padrão e a interna do OWA; devolve o que deu certo.
  const FB = { 0: 'Free', 1: 'Tentative', 2: 'Busy', 3: 'OOF', 4: 'WorkingElsewhere', N: 'NoData' };
  async function freeBusy(p) {
    const emails = (p.emails || []).filter(Boolean);
    if (!emails.length || !p.start || !p.end) throw err('BADARG', 'emails, start e end são obrigatórios');
    const interval = p.interval || 30;
    const body = {
      __type: 'GetUserAvailabilityRequest:#Exchange',
      MailboxDataArray: emails.map((a) => ({ __type: 'MailboxData:#Exchange', Email: { __type: 'EmailAddress:#Exchange', Address: a }, AttendeeType: 'Required', ExcludeConflicts: false })),
      FreeBusyViewOptions: { __type: 'FreeBusyViewOptions:#Exchange', TimeWindow: { __type: 'Duration:#Exchange', StartTime: p.start, EndTime: p.end },
        MergedFreeBusyIntervalInMinutes: interval, RequestedView: 'DetailedMerged' },
    };
    const errors = [];
    for (const action of ['GetUserAvailability', 'GetUserAvailabilityInternal']) {
      let b;
      try { b = await call(action, body, null, { raw: true, probe: true }); }
      catch (e) { if (e.code) throw e; errors.push(`${action}: ${e.message.slice(0, 200)}`); continue; }
      const arr = b?.FreeBusyResponseArray || b?.Responses || b?.ResponseMessages?.Items || [];
      if (!Array.isArray(arr) || !arr.length) { errors.push(`${action}: resposta sem FreeBusyResponseArray (${Object.keys(b || {}).join(',').slice(0, 120)})`); continue; }
      return {
        action, start: p.start, end: p.end, interval,
        people: emails.map((email, i) => {
          const r = arr[i] || {}, v = r.FreeBusyView || {};
          const rm = r.ResponseMessage || r;
          return {
            email, error: rm.ResponseClass && rm.ResponseClass !== 'Success' ? `${rm.ResponseCode || ''} ${rm.MessageText || ''}`.trim() : undefined,
            merged: v.MergedFreeBusy || undefined,
            events: (v.CalendarEventArray || []).map((e) => ({ start: e.StartTime, end: e.EndTime, status: e.BusyType,
              subject: e.CalendarEventDetails?.Subject || undefined, location: e.CalendarEventDetails?.Location || undefined })),
            working_hours: v.WorkingHours ? { start_min: v.WorkingHours.WorkingPeriodArray?.[0]?.StartTimeInMinutes,
              end_min: v.WorkingHours.WorkingPeriodArray?.[0]?.EndTimeInMinutes, days: v.WorkingHours.WorkingPeriodArray?.[0]?.DayOfWeek } : undefined,
          };
        }),
        legend: FB,
      };
    }
    throw new Error(`disponibilidade não disponível por esta API: ${errors.join(' | ')}`);
  }

  O.extraHandlers = Object.assign(O.extraHandlers || {}, {
    calendar_view: calendarView,
    calendar_get: calendarGet,
    free_busy: freeBusy,
  });
  // ---------------- escrita (fase 2) ----------------
  // Mesmas chamadas EWS que o Outlook usa por baixo (CreateItem/UpdateItem/DeleteItem e respostas a convite).
  // Datas chegam como hora local "AAAA-MM-DDTHH:MM:SS" no fuso do cabeçalho (E. South America Standard Time).
  const att = (list) => (list || []).map((e) => ({ __type: 'AttendeeType:#Exchange', Mailbox: { __type: 'EmailAddress:#Exchange', EmailAddress: e } }));
  const html = (t) => `<div>${String(t || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\r?\n/g, '<br>')}</div>`;
  const SHOWAS = { free: 'Free', tentative: 'Tentative', busy: 'Busy', oof: 'OOF', away: 'OOF', elsewhere: 'WorkingElsewhere' };

  // Campos do evento no formato do Outlook (só os informados).
  function fields(p) {
    const f = {};
    if (p.subject != null) f.Subject = p.subject;
    if (p.body != null) f.Body = { __type: 'BodyContentType:#Exchange', BodyType: 'HTML', Value: html(p.body) };
    // hora local sem fuso: o Exchange interpreta no fuso do cabeçalho (TimeZoneContext); StartTimeZoneId não é aceito aqui
    if (p.start) f.Start = p.start;
    if (p.end) f.End = p.end;
    if (p.all_day != null) f.IsAllDayEvent = !!p.all_day;
    if (p.location != null) f.Location = p.location;
    if (p.show_as) f.LegacyFreeBusyStatus = SHOWAS[p.show_as] || p.show_as;
    if (p.reminder_min != null) { f.ReminderIsSet = p.reminder_min >= 0; if (p.reminder_min >= 0) f.ReminderMinutesBeforeStart = p.reminder_min; }
    if (p.private != null) f.Sensitivity = p.private ? 'Private' : 'Normal';
    if (p.attendees) f.RequiredAttendees = att(p.attendees);
    if (p.optional_attendees) f.OptionalAttendees = att(p.optional_attendees);
    if (p.categories) f.Categories = p.categories;
    if (p.teams) { f.IsOnlineMeeting = true; f.OnlineMeetingProvider = 'TeamsForBusiness'; }
    return f;
  }
  // Local: o servidor aceita texto em Location ou o objeto EnhancedLocation, conforme a versão; tentamos um e depois o outro.
  const enhanced = (t) => ({ __type: 'EnhancedLocation:#Exchange', DisplayName: t, PostalAddress: { __type: 'PersonaPostalAddress:#Exchange', Type: 'Business', LocationSource: 'None' } });
  const mismatch = (e) => /ErrorUpdatePropertyMismatch|ErrorInvalidPropertySet|InvalidPropertySet|ErrorInvalidPropertyRequest|ErrorSchemaValidation|ErrorIncorrectUpdatePropertyCount|deserializ|OwaMethodArgumentException|HTTP 400/i.test(String(e?.message || e));
  // cada variante: [campo do caminho (FieldURI), conteúdo do item]
  const LOC_VARIANTS = [
    (t) => ['Location', { Location: { __type: 'EnhancedLocation:#Exchange', DisplayName: t } }],
    (t) => ['EnhancedLocation', { EnhancedLocation: { __type: 'EnhancedLocation:#Exchange', DisplayName: t } }],
    (t) => ['Location', { Location: { __type: 'EnhancedLocation:#Exchange', DisplayName: t, PostalAddress: { __type: 'PersonaPostalAddress:#Exchange', Type: 'Business', LocationSource: 'None' } } }],
    (t) => ['EnhancedLocation', { Location: { __type: 'EnhancedLocation:#Exchange', DisplayName: t } }],
    (t) => ['Location', { Location: t }],
  ];
  let locVariant = null;
  const sendMode = (notify) => (notify ? 'SendToAllAndSaveCopy' : 'SendToNone');

  // Campos que o servidor pode recusar ("Set action is invalid for property"): tentamos sem eles, um de cada vez.
  const OPTIONAL = ['OnlineMeetingProvider', 'IsOnlineMeeting', 'Location', 'LegacyFreeBusyStatus', 'Sensitivity', 'Categories', 'ReminderIsSet', 'IsAllDayEvent'];
  const invalidSet = (e) => /ErrorInvalidPropertySet|InvalidPropertySet|ErrorInvalidPropertyRequest/i.test(String(e?.message || e));

  async function calendarCreate(p) {
    if (!p.subject || !p.start || !p.end) throw err('BADARG', 'subject, start e end são obrigatórios');
    const mailbox = p.mailbox || null;
    const f = fields(p);
    if (!p.all_day) delete f.IsAllDayEvent;
    const dropped = [];
    const create = async (item) => {
      const r = await call('CreateItem', {
        // reunião com local: cria sem enviar, grava o local e só então envia (o local não vai na criação)
        __type: 'CreateItemRequest:#Exchange', SendMeetingInvitations: sendMode(p.notify && !p.location),
        SavedItemFolderId: { __type: 'TargetFolderId:#Exchange', BaseFolderId: calFolder(mailbox) },
        Items: [{ __type: 'CalendarItem:#Exchange', ...item }],
      }, mailbox, { once: !!p.notify && !p.location });
      return ok(r[0], 'CreateItem (evento)').Items[0].ItemId.Id;
    };
    const where = f.Location; delete f.Location;
    let id;
    for (;;) {
      try { id = await create(f); break; }
      catch (e) {
        if (!invalidSet(e) && !mismatch(e)) throw e;
        const k = OPTIONAL.find((x) => x in f);
        if (!k) throw e;
        delete f[k]; if (k === 'ReminderIsSet') delete f.ReminderMinutesBeforeStart;
        dropped.push(k);
      }
    }
    // local: gravado logo depois, pela alteração (que descobre o formato aceito), sem avisar ninguém
    let locNote;
    if (where) {
      try { await calendarUpdate({ id, mailbox, set: { location: where }, notify: !!p.notify }); }
      catch (e) {
        if (p.notify) throw err('UNCERTAIN', `reunião criada (id ${id}) mas o envio dos convites com o local falhou: ${String(e.message).slice(0, 200)}. Confira no Outlook antes de tentar de novo.`);
        dropped.push('Location'); locNote = String(e.message).slice(0, 160);
      }
    }
    const e = await calendarGet({ id, mailbox, max_chars: 200 }).catch(() => ({}));
    return { ...e, id, id_created: id, dropped: dropped.length ? dropped : undefined, location_error: locNote };
  }

  async function calendarUpdate(p) {
    if (!p.id) throw err('BADARG', 'id é obrigatório');
    const mailbox = p.mailbox || null;
    const f = fields(p.set || {});
    const build = (ff, loc) => {
      const u = Object.entries(ff).map(([k, v]) => ({ __type: 'SetItemField:#Exchange', Path: P(k), Item: { __type: 'CalendarItem:#Exchange', [k]: v } }));
      if (loc) u.push({ __type: 'SetItemField:#Exchange', Path: P(loc[0]), Item: { __type: 'CalendarItem:#Exchange', ...loc[1] } });
      for (const k of p.clear || []) u.push({ __type: 'DeleteItemField:#Exchange', Path: P(k) });
      return u;
    };
    if (!Object.keys(f).length && !(p.clear || []).length) throw err('BADARG', 'nada para alterar');
    const send = (ff, loc) => call('UpdateItem', {
      // no JSON do OWA o atributo se chama SendCalendarInvitationsOrCancellations (o nome do EWS, SendMeetingInvitationsOrCancellations, é ignorado)
      __type: 'UpdateItemRequest:#Exchange', ConflictResolution: 'AlwaysOverwrite',
      SendCalendarInvitationsOrCancellations: p.notify ? 'SendToAllAndSaveCopy' : 'SendToNone',
      SendMeetingInvitationsOrCancellations: p.notify ? 'SendToAllAndSaveCopy' : 'SendToNone',
      ItemChanges: [{ __type: 'ItemChange:#Exchange', ItemId: { __type: 'ItemId:#Exchange', Id: p.id }, Updates: build(ff, loc) }],
    }, mailbox, { once: !!p.notify }).then((r) => ok(r[0], 'UpdateItem (evento)'));
    // Local: o formato aceito varia; tentamos as variantes em ordem e guardamos a que funcionou.
    let m;
    if (!('Location' in f)) m = await send(f);
    else {
      const t = f.Location, rest = { ...f }; delete rest.Location;
      const order = locVariant != null ? [locVariant, ...LOC_VARIANTS.keys()].filter((v, i, a) => a.indexOf(v) === i) : [...LOC_VARIANTS.keys()];
      let last;
      for (const v of order) {
        try { m = await send(rest, LOC_VARIANTS[v](t)); locVariant = v; last = null; break; }
        catch (e) { if (e.code || !mismatch(e)) throw e; last = e; }
      }
      if (last) throw last;
    }
    return { id: m.Items?.[0]?.ItemId?.Id || p.id, changed: Object.keys(f).concat(p.clear || []) };
  }

  // notify=true com organizador: cancela a reunião para todos (com message opcional). Sem notify: só remove da agenda.
  async function calendarDelete(p) {
    if (!p.id) throw err('BADARG', 'id é obrigatório');
    const mailbox = p.mailbox || null;
    if (p.notify && p.message) {
      const r = await call('CreateItem', { __type: 'CreateItemRequest:#Exchange', MessageDisposition: 'SendAndSaveCopy',
        Items: [{ __type: 'CancelCalendarItem:#Exchange', ReferenceItemId: await refOf(p.id, mailbox),
          NewBodyContent: { __type: 'BodyContentType:#Exchange', BodyType: 'Text', Value: p.message } }] }, mailbox, { once: true });
      ok(r[0], 'Cancelar reunião');
      return { id: p.id, cancelled: true, sent: true };
    }
    const r = await call('DeleteItem', { __type: 'DeleteItemRequest:#Exchange', DeleteType: 'MoveToDeletedItems',
      SendMeetingCancellations: sendMode(p.notify), ItemIds: [{ __type: 'ItemId:#Exchange', Id: p.id }] }, mailbox, { once: !!p.notify });
    ok(r[0], 'DeleteItem (evento)');
    return { id: p.id, deleted: true, sent: !!p.notify };
  }

  // Cancelar com mensagem e responder convite exigem o ChangeKey (versão atual do item) junto com o id.
  async function refOf(id, mailbox) {
    const r = await call('GetItem', { __type: 'GetItemRequest:#Exchange', ItemShape: { __type: 'ItemResponseShape:#Exchange', BaseShape: 'IdOnly' },
      ItemIds: [{ __type: 'ItemId:#Exchange', Id: id }] }, mailbox);
    const it = ok(r[0], 'GetItem (versão do evento)').Items[0].ItemId;
    return { __type: 'ItemId:#Exchange', Id: it.Id || id, ChangeKey: it.ChangeKey };
  }

  const RESPONSE = { accept: 'AcceptItem', tentative: 'TentativelyAcceptItem', decline: 'DeclineItem' };
  async function calendarRespond(p) {
    const type = RESPONSE[p.response];
    if (!p.id || !type) throw err('BADARG', 'id e response (accept|tentative|decline) são obrigatórios');
    const mailbox = p.mailbox || null;
    const item = { __type: `${type}:#Exchange`, ReferenceItemId: await refOf(p.id, mailbox) };
    if (p.message) item.Body = { __type: 'BodyContentType:#Exchange', BodyType: 'Text', Value: p.message };
    const r = await call('CreateItem', { __type: 'CreateItemRequest:#Exchange', MessageDisposition: p.send === false ? 'SaveOnly' : 'SendAndSaveCopy', Items: [item] },
      mailbox, { once: p.send !== false });
    ok(r[0], `Responder convite (${p.response})`);
    return { id: p.id, response: p.response, sent: p.send !== false };
  }

  O.extraHandlers = Object.assign(O.extraHandlers || {}, {
    calendar_create: calendarCreate,
    calendar_update: calendarUpdate,
    calendar_delete: calendarDelete,
    calendar_respond: calendarRespond,
  });
})();
