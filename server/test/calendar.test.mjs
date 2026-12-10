// Agenda (leitura e escrita): datas, horários livres, lista/detalhe com ponte falsa, e a descoberta de propriedades na extensão.
import assert from 'node:assert/strict';
import { mkdtempSync, readFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';
import vm from 'node:vm';
process.env.OUTLOOK_WEB_MCP_HOME = mkdtempSync(join(tmpdir(), 'owm-cal-'));
const C = await import('../src/calendar.js');

let n = 0;
const t = async (name, fn) => { await fn(); n++; console.log('ok', name); };
const L = (h, m = 0, d = 3) => new Date(2026, 11, d, h, m);   // dez/2026, dia 3 = quinta

await t('period e parseWhen: data sem hora inclui o dia; padrão hoje + 7', () => {
  const p = C.period({ start: '2026-12-03', end: '2026-12-04' });
  assert.equal(p.start.getTime(), new Date(2026, 11, 3).getTime());
  assert.equal(p.end.getTime(), new Date(2026, 11, 5).getTime());
  const d = C.period({}, new Date(2026, 11, 3, 15, 30));
  assert.equal(d.start.getTime(), new Date(2026, 11, 3).getTime());
  assert.equal((d.end - d.start) / 86400000, 7);
  assert.throws(() => C.period({ start: '2026-12-05', end: '2026-12-01' }), /depois do início/);
  assert.match(C.isoLocal(L(9)), /^2026-12-03T09:00:00[+-]\d\d:\d\d$/);
});

await t('fmtWhen: mesmo dia, dia todo e vários dias', () => {
  assert.equal(C.fmtWhen(L(9), L(10, 30)), 'qui 03/12 09:00–10:30');
  assert.equal(C.fmtWhen(new Date(2026, 11, 3), new Date(2026, 11, 4), true), 'qui 03/12 (dia todo)');
  assert.equal(C.fmtWhen(new Date(2026, 11, 3), new Date(2026, 11, 5), true), 'qui 03/12 a sex 04/12 (dia todo)');
  assert.equal(C.span(new Date(2026, 11, 3), new Date(2026, 11, 10)), 'qui 03/12 a qua 09/12');
});

await t('freeWindows: tira os ocupados, respeita horário de trabalho, duração mínima e fim de semana', () => {
  const busy = [{ start: L(10), end: L(11) }, { start: L(14), end: L(15, 30) }, { start: L(10, 30), end: L(11, 15) }, { start: L(17, 45), end: L(19) }];
  const w = C.freeWindows(busy, { start: new Date(2026, 11, 3), end: new Date(2026, 11, 6), duration: 30 });
  const s = w.map((x) => C.fmtWhen(x.start, x.end));
  assert.deepEqual(s, ['qui 03/12 09:00–10:00', 'qui 03/12 11:15–14:00', 'qui 03/12 15:30–17:45', 'sex 04/12 09:00–18:00']);   // sáb 05 fora
  const w2 = C.freeWindows(busy, { start: L(9), end: new Date(2026, 11, 4), duration: 150 });
  assert.deepEqual(w2.map((x) => x.minutes), [165]);
  const w3 = C.freeWindows([], { start: new Date(2026, 11, 5), end: new Date(2026, 11, 6), weekends: true, workStart: '08:00', workEnd: '12:00' });
  assert.deepEqual(w3.map((x) => x.minutes), [240]);
  assert.throws(() => C.freeWindows([], { start: L(0), end: L(23), workStart: '18:00', workEnd: '09:00' }), /inválido/);
});

// ---------------- ponte falsa ----------------
const EV = [
  { id: 'E'.repeat(60), subject: 'Comitê de investimentos', start: L(10).toISOString(), end: L(11).toISOString(), location: 'Microsoft Teams Meeting',
    organizer: 'Ana <ana@orion.com>', my_response: 'Accept', meeting: true, show_as: 'Busy', attendees: 'Ana; Davi', online: true, recurring: true },
  { id: 'F'.repeat(60), subject: 'Almoço', start: L(12).toISOString(), end: L(13).toISOString(), show_as: 'Free', my_response: 'Organizer' },
  { id: 'G'.repeat(60), subject: 'Reunião cancelada', start: L(15).toISOString(), end: L(16).toISOString(), cancelled: true, show_as: 'Free' },
  { id: 'H'.repeat(60), subject: 'Call com fornecedor', start: L(16).toISOString(), end: L(17).toISOString(), show_as: 'Tentative', my_response: 'Tentative', organizer: 'x@zeta.com.br' },
];
let fbFails = false;
const calls = [];
const bridge = {
  async request(m, p) {
    calls.push([m, p]);
    if (m === 'status') return { account: 'eu@orion.com' };
    if (m === 'calendar_view') return { items: EV, complete: true, dropped: ['Preview'] };
    if (m === 'calendar_get') return { ...EV[0], required: [{ who: 'Ana <ana@orion.com>', response: 'Organizer' }, { who: 'Davi <b@orion.com>', response: 'Decline' }],
      optional_attendees: [], join_url: 'https://teams.microsoft.com/l/meetup-join/abc', reminder_min: 15, body: 'Pauta: carteira', attachments: [] };
    if (m === 'free_busy') {
      if (fbFails) throw new Error('GetUserAvailability HTTP 500');
      return { people: p.emails.map((e) => ({ email: e, events: e === 'eu@orion.com'
        ? [{ start: L(10).toISOString(), end: L(11).toISOString(), status: 'Busy' }]
        : [{ start: L(13).toISOString(), end: L(16).toISOString(), status: 'Busy', subject: 'Viagem' }, { start: L(9).toISOString(), end: L(9, 30).toISOString(), status: 'Free' }] })) };
    }
    throw new Error('falso: ' + m);
  },
};

await t('listEvents: ordem, apelidos, cancelados fora, resposta e Teams em português, filtro por texto', async () => {
  const r = await C.listEvents(bridge, { start: '2026-12-03', end: '2026-12-03' });
  assert.equal(r.eventos_no_periodo, 3);
  assert.equal(r.periodo, 'qui 03/12');
  assert.deepEqual(r.propriedades_recusadas, ['Preview']);
  const [a, b, c] = r.eventos;
  assert.match(a.id, /^#\d+$/);
  assert.equal(a.quando, 'qui 03/12 10:00–11:00');
  assert.equal(a.minha_resposta, 'aceito');
  assert.equal(a.teams, true);
  assert.equal(a.recorrente, true);
  assert.equal(b.mostrar_como, 'livre');
  assert.equal(c.mostrar_como, 'provisório');
  const p = calls.find(([m]) => m === 'calendar_view')[1];
  assert.match(p.start, /^2026-12-03T00:00:00/); assert.match(p.end, /^2026-12-04T00:00:00/);
  assert.equal((await C.listEvents(bridge, { start: '2026-12-03', include_cancelled: true })).eventos_no_periodo, 4);
  assert.deepEqual((await C.listEvents(bridge, { start: '2026-12-03', query: 'zeta' })).eventos.map((e) => e.assunto), ['Call com fornecedor']);
});

await t('getEvent: participantes com resposta, link do Teams e lembrete', async () => {
  const e = await C.getEvent(bridge, { id: 'E'.repeat(60) });
  assert.deepEqual(e.obrigatorios, ['Ana <ana@orion.com>', 'Davi <b@orion.com> (recusado)']);
  assert.equal(e.link_teams, 'https://teams.microsoft.com/l/meetup-join/abc');
  assert.equal(e.lembrete_min, 15);
  assert.equal(e.descricao, 'Pauta: carteira');
});

await t('findFree: junta os ocupados de todos; sem a API de disponibilidade usa a própria agenda e avisa', async () => {
  const r = await C.findFree(bridge, { start: '2026-12-03', end: '2026-12-03', attendees: ['Davi@orion.com'], duration_min: 60 });
  assert.deepEqual(r.pessoas.map((p) => p.email), ['eu@orion.com', 'davi@orion.com']);
  assert.deepEqual(r.horarios_livres, ['qui 03/12 09:00–10:00 (60 min)', 'qui 03/12 11:00–13:00 (120 min)', 'qui 03/12 16:00–18:00 (120 min)']);
  fbFails = true;
  const f = await C.findFree(bridge, { start: '2026-12-03', end: '2026-12-03', attendees: ['davi@orion.com'] });
  assert.match(f.aviso, /indisponível/);
  assert.equal(f.pessoas[0].fonte, 'agenda');
  assert.equal(f.pessoas[1].erro, 'sem dados de disponibilidade');
  // própria agenda: comitê ocupado, provisório conta como ocupado, livre e cancelado não
  assert.deepEqual(f.horarios_livres, ['qui 03/12 09:00–10:00 (60 min)', 'qui 03/12 11:00–16:00 (300 min)', 'qui 03/12 17:00–18:00 (60 min)']);
  const g = await C.findFree(bridge, { start: '2026-12-03', end: '2026-12-03', tentative_as_busy: false });
  assert.deepEqual(g.horarios_livres, ['qui 03/12 09:00–10:00 (60 min)', 'qui 03/12 11:00–18:00 (420 min)']);
  fbFails = false;
});

// ---------------- extensão: calendar.js num contexto falso ----------------
await t('extensão: propriedade recusada pelo servidor sai sozinha (uma a uma) e fica em cache; disponibilidade tenta a ação interna', async () => {
  const here = dirname(fileURLToPath(import.meta.url));
  const src = readFileSync(join(here, '../../extension/src/calendar.js'), 'utf8');
  const sent = [];
  const okf = (m, what) => { if (m?.ResponseClass !== 'Success') throw new Error(`${what}: ${m?.ResponseCode}`); return m; };
  const call = async (action, body, mailbox, opts = {}) => {
    sent.push({ action, body, mailbox, opts });
    const props = body.ItemShape?.AdditionalProperties?.map((x) => x.FieldURI) || [];
    if (props.includes('Preview')) throw new Error(`${action} HTTP 500: ErrorInvalidPropertyRequest`);
    if (action === 'FindItem') return [{ ResponseClass: 'Success', RootFolder: { TotalItemsInView: 1, IncludesLastItemInRange: true, Items: [
      { ItemId: { Id: 'X' }, Subject: 'Comitê', Start: '2026-12-03T10:00:00-03:00', End: '2026-12-03T11:00:00-03:00', Organizer: { Mailbox: { Name: 'Ana', EmailAddress: 'ana@orion.com' } },
        Location: { DisplayName: 'Sala 1' }, MyResponseType: 'Accept', LegacyFreeBusyStatus: 'Busy' }] } }];
    if (action === 'GetItem') return [{ ResponseClass: 'Success', Items: [{ ItemId: { Id: 'X', ChangeKey: 'ck' }, Subject: 'Comitê', Body: { BodyType: 'HTML', Value: '<p>Entrar: https://teams.microsoft.com/l/meetup-join/xyz</p>' },
      RequiredAttendees: [{ Mailbox: { Name: 'Davi', EmailAddress: 'b@orion.com' }, ResponseType: 'Tentative' }] }] }];
    if (action === 'GetUserAvailability') throw new Error('GetUserAvailability HTTP 400: bad');
    if (action === 'GetUserAvailabilityInternal') return { FreeBusyResponseArray: [{ ResponseMessage: { ResponseClass: 'Success' }, FreeBusyView: { MergedFreeBusy: '0022', CalendarEventArray: [{ StartTime: 'a', EndTime: 'b', BusyType: 'Busy' }] } }] };
    throw new Error('?');
  };
  const win = { __owm: { core: { call, ok: okf, P: (f) => ({ __type: 'PropertyUri:#Exchange', FieldURI: f }), err: (c, m) => Object.assign(new Error(m), { code: c }) } } };
  vm.runInNewContext(src, { window: win });
  const H0 = win.__owm.extraHandlers;
  const plain = (x) => JSON.parse(JSON.stringify(x));   // objetos de outro contexto (vm) → comuns
  const H = Object.fromEntries(Object.entries(H0).map(([k, f]) => [k, async (...a) => plain(await f(...a))]));
  const v = await H.calendar_view({ start: '2026-12-03T00:00:00-03:00', end: '2026-12-04T00:00:00-03:00' });
  assert.deepEqual(v.dropped, ['Preview']);
  assert.equal(v.items[0].location, 'Sala 1');
  assert.equal(v.items[0].organizer, 'Ana <ana@orion.com>');
  const probes = sent.filter((s) => s.opts.probe).length;
  assert.ok(probes > 15, `testou as propriedades uma a uma (${probes})`);
  sent.length = 0;
  await H.calendar_view({ start: 'a', end: 'b' });
  assert.equal(sent.length, 1, 'segunda vez usa o cache, sem testar de novo');
  assert.equal(sent[0].body.Paging.__type, 'CalendarPageView:#Exchange');
  const g = await H.calendar_get({ id: 'X' });
  assert.equal(g.join_url, 'https://teams.microsoft.com/l/meetup-join/xyz');
  assert.deepEqual(g.required, [{ who: 'Davi <b@orion.com>', response: 'Tentative' }]);
  const fb = await H.free_busy({ emails: ['b@orion.com'], start: 'a', end: 'b' });
  assert.equal(fb.action, 'GetUserAvailabilityInternal');
  assert.equal(fb.people[0].merged, '0022');
  await assert.rejects(H.calendar_view({}), /obrigatórios/);
});

// ---------------- fase 2: escrita ----------------
const { journalRead, undoAction } = await import('../src/ops.js');
function writeBridge(ev) {
  const calls = [];
  return { calls, async request(cmd, p) {
    calls.push({ cmd, p });
    if (cmd === 'status') return { account: 'eu@orion.com' };
    if (cmd === 'calendar_get') return structuredClone(ev);
    if (cmd === 'calendar_create') return { id_created: 'NEW1', id: 'NEW1', subject: p.subject, start: p.start, end: p.end };
    if (cmd === 'calendar_update') return { id: p.id, changed: Object.keys(p.set) };
    if (cmd === 'move_items') return { results: p.ids.map((id) => ({ id, new_id: `${id}-moved` })) };
    if (cmd === 'calendar_delete' || cmd === 'calendar_respond') return { ok: true };
    throw new Error(cmd);
  } };
}
const mine = { id: 'E1', subject: 'Foco', start: '2026-12-07T10:00:00-03:00', end: '2026-12-07T11:00:00-03:00', type: 'Single', is_organizer: true,
  organizer: 'Eu <eu@orion.com>', required: [], optional_attendees: [] };
const meeting = { ...mine, id: 'M1', subject: 'Comitê', required: [{ who: 'Eu <eu@orion.com>' }, { who: 'Bia <bia@orion.com>' }, { who: 'Leo <leo@zeta.com.br>' }] };
const invite = { ...meeting, id: 'I1', is_organizer: false, organizer: 'Bia <bia@orion.com>', my_response: 'NoResponseReceived' };

await t('eventTimes: duração padrão 30 min, duration_min, dia todo e mudar só o início mantém a duração', () => {
  const a = C.eventTimes({ start: '2026-12-07T10:00' });
  assert.equal((a.end - a.start) / 60000, 30);
  assert.equal(C.localStr(a.start), '2026-12-07T10:00:00');
  assert.equal((C.eventTimes({ start: '2026-12-07T10:00', duration_min: 90 }).end - a.start) / 60000, 90);
  const d = C.eventTimes({ start: '2026-12-07', all_day: true });
  assert.equal(C.localStr(d.end), '2026-12-08T00:00:00');
  assert.equal(C.localStr(C.eventTimes({ start: '2026-12-07', end: '2026-12-08', all_day: true }).end), '2026-12-09T00:00:00');
  const m = C.eventTimes({ start: '2026-12-08T15:00' }, mine);
  assert.equal(C.localStr(m.end), '2026-12-08T16:00:00');
  assert.throws(() => C.eventTimes({ start: '2026-12-07T10:00', end: '2026-12-07T09:00' }), /depois do início/);
});

await t('criar sem participantes: direto, no diário, e outlook_undo manda para Itens Excluídos', async () => {
  const b = writeBridge(mine);
  const r = await C.createEvent(b, { subject: 'TESTE', start: '2026-12-07T10:00' });
  assert.equal(r.criado, true);
  assert.ok(!r.confirm_needed);
  const c = b.calls.find((x) => x.cmd === 'calendar_create');
  assert.equal(c.p.notify, false);
  assert.equal(c.p.end, '2026-12-07T10:30:00');
  const j = journalRead().find((e) => e.action_id === r.action_id);
  assert.deepEqual(j.created, [{ id: 'NEW1', subject: 'TESTE' }]);
  await undoAction(b, r.action_id);
  assert.deepEqual(b.calls.at(-1), { cmd: 'move_items', p: { mailbox: null, ids: ['NEW1'], to: 'deleteditems' } });
});

await t('criar com participantes: prévia + token; token só vale para o mesmo pedido; envia convites', async () => {
  const b = writeBridge(mine);
  const a = { subject: 'Reunião', start: '2026-12-07T10:00', attendees: ['Bia@orion.com', 'leo@zeta.com.br'], teams: true };
  const pv = await C.createEvent(b, a);
  assert.equal(pv.confirm_needed, true);
  assert.deepEqual(pv.externos, ['leo@zeta.com.br']);
  assert.ok(!b.calls.some((x) => x.cmd === 'calendar_create'), 'prévia não cria nada');
  await assert.rejects(C.createEvent(b, { ...a, subject: 'Outra', confirm_token: pv.confirm_token }), /confirm_token/);
  const pv2 = await C.createEvent(b, a);
  const r = await C.createEvent(b, { ...a, confirm_token: pv2.confirm_token });
  assert.equal(r.convites_enviados, true);
  assert.equal(b.calls.find((x) => x.cmd === 'calendar_create').p.notify, true);
  assert.match(r.aviso, /Teams/);
  await assert.rejects(C.createEvent(b, { ...a, confirm_token: pv2.confirm_token }), /confirm_token/, 'token é de uso único');
});

await t('alterar evento só seu: direto e o undo devolve os valores anteriores', async () => {
  const b = writeBridge(mine);
  const r = await C.updateEvent(b, { id: 'E1', start: '2026-12-07T14:00', subject: 'Foco 2' });
  assert.equal(r.alterado, true);
  const u = b.calls.find((x) => x.cmd === 'calendar_update');
  assert.equal(u.p.notify, false);
  assert.equal(u.p.set.end, '2026-12-07T15:00:00');
  await undoAction(b, r.action_id);
  const back = b.calls.at(-1);
  assert.equal(back.p.set.subject, 'Foco');
  assert.equal(back.p.set.start, C.localStr(new Date(mine.start)));
  await assert.rejects(C.updateEvent(b, { id: 'E1', subject: 'Foco' }), /nada para alterar/);
});

await t('alterar reunião: organizador precisa de token e avisa; convidado só muda lembrete', async () => {
  const b = writeBridge(meeting);
  const pv = await C.updateEvent(b, { id: 'M1', start: '2026-12-08T09:00' });
  assert.equal(pv.confirm_needed, true);
  assert.deepEqual(pv.participantes, ['bia@orion.com', 'leo@zeta.com.br']);
  const r = await C.updateEvent(b, { id: 'M1', start: '2026-12-08T09:00', confirm_token: pv.confirm_token });
  assert.equal(r.atualizacao_enviada, true);
  const bi = writeBridge(invite);
  await assert.rejects(C.updateEvent(bi, { id: 'I1', subject: 'x' }), /não é o organizador/);
  const ok = await C.updateEvent(bi, { id: 'I1', reminder_min: 5 });
  assert.equal(ok.alterado, true);
  assert.equal(bi.calls.find((x) => x.cmd === 'calendar_update').p.notify, false);
});

await t('excluir: evento só seu vai para Itens Excluídos e volta; reunião pede token e cancela; convite recusa', async () => {
  const b = writeBridge(mine);
  const r = await C.deleteEvent(b, { id: 'E1' });
  assert.equal(r.excluido, true);
  await undoAction(b, r.action_id);
  assert.deepEqual(b.calls.at(-1).p, { mailbox: null, ids: ['E1-moved'], to: 'calendar' });
  const bm = writeBridge(meeting);
  const pv = await C.deleteEvent(bm, { id: 'M1', message: 'Remarcaremos' });
  assert.equal(pv.confirm_needed, true);
  const r2 = await C.deleteEvent(bm, { id: 'M1', message: 'Remarcaremos', confirm_token: pv.confirm_token });
  assert.equal(r2.cancelamento_enviado, true);
  assert.equal(bm.calls.find((x) => x.cmd === 'calendar_delete').p.notify, true);
  await assert.rejects(C.deleteEvent(writeBridge(invite), { id: 'I1' }), /decline/);
  const occ = writeBridge({ ...mine, type: 'Occurrence' });
  assert.equal((await C.deleteEvent(occ, { id: 'E1' })).confirm_needed, true, 'ocorrência não tem desfazer: pede confirmação');
});

await t('responder convite: sempre prévia + token; organizador não responde', async () => {
  const b = writeBridge(invite);
  const pv = await C.respondEvent(b, { id: 'I1', response: 'tentative', message: 'Chego 10 min atrasado' });
  assert.equal(pv.confirm_needed, true);
  assert.equal(pv.resposta_atual, 'sem resposta');
  const r = await C.respondEvent(b, { id: 'I1', response: 'tentative', message: 'Chego 10 min atrasado', confirm_token: pv.confirm_token });
  assert.equal(r.respondido, true);
  assert.equal(b.calls.find((x) => x.cmd === 'calendar_respond').p.response, 'tentative');
  await assert.rejects(C.respondEvent(writeBridge(mine), { id: 'E1', response: 'accept' }), /organizador/);
});

await t('extensão (escrita): CreateItem/UpdateItem/DeleteItem/respostas no formato do Outlook', async () => {
  const here = dirname(fileURLToPath(import.meta.url));
  const src = readFileSync(join(here, '../../extension/src/calendar.js'), 'utf8');
  const sent = [];
  const call = async (action, body, mailbox, opts = {}) => {
    sent.push(JSON.parse(JSON.stringify({ action, body, opts })));
    if (action === 'CreateItem') return [{ ResponseClass: 'Success', Items: [{ ItemId: { Id: 'NEW' } }] }];
    if (action === 'GetItem') return [{ ResponseClass: 'Success', Items: [{ ItemId: { Id: body.ItemIds[0].Id, ChangeKey: 'ck' }, Subject: 'S', Organizer: { Mailbox: { Name: 'Eu', EmailAddress: '/O=EXCHANGELABS/OU=X/CN=RECIPIENTS/CN=ABC' } } }] }];
    return [{ ResponseClass: 'Success', Items: [{ ItemId: { Id: 'X2' } }] }];
  };
  const win = { __owm: { core: { call, ok: (m) => m, P: (f) => ({ __type: 'PropertyUri:#Exchange', FieldURI: f }), err: (c, m) => Object.assign(new Error(m), { code: c }) } } };
  vm.runInNewContext(src, { window: win });
  const H = win.__owm.extraHandlers;
  const c = JSON.parse(JSON.stringify(await H.calendar_create({ subject: 'S', start: '2026-12-07T10:00:00', end: '2026-12-07T10:30:00', attendees: ['bia@orion.com'], teams: true, notify: true, location: 'Sala 1' })));
  const ci = sent[0].body.Items[0];
  assert.equal(sent[0].body.SendMeetingInvitations, 'SendToNone', 'com local: cria sem enviar');
  assert.equal(ci.StartTimeZoneId, undefined, 'fuso vai no cabeçalho, não no item');
  assert.equal(ci.RequiredAttendees[0].Mailbox.EmailAddress, 'bia@orion.com');
  assert.equal(ci.OnlineMeetingProvider, 'TeamsForBusiness');
  assert.equal(ci.Location, undefined, 'local vai numa alteração logo depois da criação');
  const lu = sent.find((x) => x.action === 'UpdateItem');
  assert.equal(lu.body.SendCalendarInvitationsOrCancellations, 'SendToAllAndSaveCopy', 'o convite sai na gravação do local');
  assert.equal(lu.opts.once, true, 'envio de convite nunca é repetido');
  assert.deepEqual(lu.body.ItemChanges[0].Updates[0].Item.Location, { __type: 'EnhancedLocation:#Exchange', DisplayName: 'Sala 1' });
  assert.equal(c.organizer, 'Eu', 'endereço X500 interno não aparece');
  sent.length = 0;
  await H.calendar_create({ subject: 'S', start: '2026-12-07T10:00:00', end: '2026-12-07T10:30:00', attendees: ['bia@orion.com'], notify: true });
  assert.equal(sent[0].body.SendMeetingInvitations, 'SendToAllAndSaveCopy', 'sem local: envia na criação');
  assert.equal(sent[0].opts.once, true);
  assert.ok(!sent.some((x) => x.action === 'UpdateItem'));
  sent.length = 0;
  await H.calendar_update({ id: 'X', set: { start: '2026-12-07T11:00:00', reminder_min: -1 }, notify: false });
  assert.equal(sent[0].body.SendCalendarInvitationsOrCancellations, 'SendToNone');
  assert.deepEqual(sent[0].body.ItemChanges[0].Updates.map((u) => u.Path.FieldURI), ['Start', 'ReminderIsSet']);
  // local recusado como texto na alteração: tenta de novo como EnhancedLocation
  sent.length = 0;
  let first = true;
  const calls0 = win.__owm.core.call;
  win.__owm.core.call = async (action, body, mb, opts) => {
    if (action === 'UpdateItem' && first) { first = false; sent.push({ action }); throw new Error('UpdateItem (evento): ErrorUpdatePropertyMismatch'); }
    return calls0(action, body, mb, opts);
  };
  vm.runInNewContext(src, { window: win });
  const H2 = win.__owm.extraHandlers;
  await H2.calendar_update({ id: 'X', set: { location: 'Sala 2' } });
  assert.equal(sent.length, 2);
  assert.equal(sent[1].body.ItemChanges[0].Updates[0].Path.FieldURI, 'EnhancedLocation');
  assert.equal(Object.keys(sent[1].body.ItemChanges[0].Updates[0].Item).length, 2, '__type + um campo');
  assert.equal(sent[1].body.ItemChanges[0].Updates[0].Item.EnhancedLocation.DisplayName, 'Sala 2');
  sent.length = 0;
  await H.calendar_delete({ id: 'X', notify: true, message: 'Cancelado' });
  const cc = sent.find((x) => x.action === 'CreateItem');
  assert.equal(cc.body.Items[0].__type, 'CancelCalendarItem:#Exchange');
  assert.equal(cc.body.Items[0].ReferenceItemId.ChangeKey, 'ck', 'leva o ChangeKey');
  sent.length = 0;
  await H.calendar_respond({ id: 'X', response: 'decline', send: false });
  const rr = sent.find((x) => x.action === 'CreateItem');
  assert.equal(rr.body.Items[0].__type, 'DeclineItem:#Exchange');
  assert.equal(rr.body.Items[0].ReferenceItemId.ChangeKey, 'ck');
  assert.equal(rr.body.MessageDisposition, 'SaveOnly');
});

console.log(`TUDO OK (${n} grupos)`);
