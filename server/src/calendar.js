// Agenda: leitura de eventos, detalhe, horários livres (fase 1) e criar/alterar/excluir/responder (fase 2).
// A extensão faz as chamadas ao Outlook (extension/src/calendar.js); aqui ficam datas, formatação e o cálculo de horários livres.
import { createHash, randomBytes } from 'node:crypto';
import { toHandle } from './handles.js';
import { journalAppend } from './ops.js';

const DAY = 86400000;
const WD = ['dom', 'seg', 'ter', 'qua', 'qui', 'sex', 'sáb'];
const p2 = (n) => String(n).padStart(2, '0');

// "2026-12-04" → meia-noite local (end=true: meia-noite do dia seguinte); com hora → como veio.
export function parseWhen(s, end = false) {
  if (s == null || s === '') return null;
  const t = String(s).trim();
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(t);
  const d = m ? new Date(+m[1], +m[2] - 1, +m[3] + (end ? 1 : 0)) : new Date(t);
  if (isNaN(d)) throw new Error(`data inválida: ${s} (use AAAA-MM-DD ou AAAA-MM-DDTHH:MM)`);
  return d;
}

// ISO local com fuso (ex. 2026-12-04T09:00:00-03:00): o Outlook interpreta no fuso certo.
export function isoLocal(d) {
  const off = -d.getTimezoneOffset(), sign = off >= 0 ? '+' : '-', a = Math.abs(off);
  return `${d.getFullYear()}-${p2(d.getMonth() + 1)}-${p2(d.getDate())}T${p2(d.getHours())}:${p2(d.getMinutes())}:${p2(d.getSeconds())}${sign}${p2(Math.floor(a / 60))}:${p2(a % 60)}`;
}

// Período: start (padrão hoje 00:00) até end/until (data sem hora inclui o dia) ou start + days (padrão 7).
export function period(a = {}, now = new Date()) {
  const start = parseWhen(a.start) || new Date(now.getFullYear(), now.getMonth(), now.getDate());
  const end = parseWhen(a.end, true) || new Date(start.getTime() + (a.days || 7) * DAY);
  if (end <= start) throw new Error('o fim do período precisa ser depois do início');
  if (end - start > 400 * DAY) throw new Error('período longo demais (máx. 400 dias)');
  return { start, end };
}

const dm = (d) => `${WD[d.getDay()]} ${p2(d.getDate())}/${p2(d.getMonth() + 1)}`;
export const span = (start, end) => { const l = new Date(end - 1); return l.toDateString() === start.toDateString() ? dm(start) : `${dm(start)} a ${dm(l)}`; };
const hm = (d) => `${p2(d.getHours())}:${p2(d.getMinutes())}`;
export function fmtWhen(start, end, allDay) {
  const s = new Date(start), e = new Date(end);
  if (isNaN(s)) return String(start || '');
  if (allDay) {
    const last = new Date(e.getTime() - 1);
    return last.toDateString() === s.toDateString() ? `${dm(s)} (dia todo)` : `${dm(s)} a ${dm(last)} (dia todo)`;
  }
  if (isNaN(e)) return `${dm(s)} ${hm(s)}`;
  return s.toDateString() === e.toDateString() ? `${dm(s)} ${hm(s)}–${hm(e)}` : `${dm(s)} ${hm(s)} a ${dm(e)} ${hm(e)}`;
}

const RESP = { Organizer: 'organizador', Accept: 'aceito', Tentative: 'provisório', Decline: 'recusado', NoResponseReceived: 'sem resposta', Unknown: undefined };
const SHOW = { Free: 'livre', Tentative: 'provisório', Busy: 'ocupado', OOF: 'ausente', WorkingElsewhere: 'trabalhando em outro lugar', NoData: 'sem dados' };
const teamsy = (e) => e.online || /teams|reuni[aã]o do microsoft teams/i.test(e.location || '');

export async function listEvents(bridge, a = {}) {
  const { start, end } = period(a);
  const r = await bridge.request('calendar_view', { mailbox: a.mailbox || null, start: isoLocal(start), end: isoLocal(end), max: 1000 }, 120000);
  const q = a.query ? String(a.query).toLowerCase() : null;
  let items = r.items.filter((e) => a.include_cancelled || !e.cancelled);
  if (q) items = items.filter((e) => [e.subject, e.location, e.organizer, e.attendees, e.optional].some((v) => String(v || '').toLowerCase().includes(q)));
  const total = items.length, limit = a.limit || 100;
  return {
    caixa: a.mailbox || 'minha agenda', periodo: span(start, end),
    eventos_no_periodo: total, mostrados: Math.min(total, limit), incompleto: r.complete ? undefined : true,
    propriedades_recusadas: r.dropped,
    eventos: items.slice(0, limit).map((e) => ({
      id: toHandle(e.id, a.mailbox || null), quando: fmtWhen(e.start, e.end, e.all_day), assunto: e.subject,
      local: e.location, organizador: e.organizer, minha_resposta: RESP[e.my_response],
      mostrar_como: e.show_as && e.show_as !== 'Busy' ? SHOW[e.show_as] || e.show_as : undefined,
      participantes: e.attendees, opcionais: e.optional, teams: teamsy(e) || undefined,
      recorrente: e.recurring || undefined, cancelado: e.cancelled || undefined, particular: e.private ? true : undefined,
      categorias: e.categories, anexos: e.has_attachments, inicio: e.start, fim: e.end,
    })),
  };
}

const emailOf = (s) => { const m = /<([^>]+)>/.exec(String(s || '')); return (m ? m[1] : String(s || '')).trim().toLowerCase(); };
async function myAccount(bridge) { const st = await bridge.request('status', {}, 15000).catch(() => ({})); return String(st.account || '').toLowerCase() || null; }
// Lista de e-mails dos participantes (sem o organizador e sem o próprio usuário).
const othersOf = (e, me) => [...(e.required || []), ...(e.optional_attendees || [])].map((x) => emailOf(x.who))
  .filter((x) => x && x !== me && x !== emailOf(e.organizer));

export async function getEvent(bridge, a) {
  const e = await bridge.request('calendar_get', { mailbox: a.mailbox || null, id: a.id, max_chars: a.max_chars }, 60000);
  if (!e.my_response) {
    const me = await myAccount(bridge);
    const mine = [...(e.required || []), ...(e.optional_attendees || [])].find((x) => emailOf(x.who) === me);
    if (emailOf(e.organizer) === me || e.is_organizer) e.my_response = 'Organizer';
    else if (mine?.response) e.my_response = mine.response;
  }
  const who = (x) => `${x.who}${RESP[x.response] && x.response !== 'Organizer' ? ` (${RESP[x.response]})` : ''}`;
  return {
    id: toHandle(e.id, a.mailbox || null), assunto: e.subject, quando: fmtWhen(e.start, e.end, e.all_day), inicio: e.start, fim: e.end,
    local: e.location, organizador: e.organizer, minha_resposta: RESP[e.my_response], mostrar_como: SHOW[e.show_as] || e.show_as,
    obrigatorios: e.required?.map(who), opcionais: e.optional_attendees?.length ? e.optional_attendees.map(who) : undefined,
    recursos: e.resources?.map(who), link_teams: e.join_url, lembrete_min: e.reminder_min,
    recorrente: e.recurring || undefined, recorrencia: e.recurrence, tipo: e.type, cancelado: e.cancelled || undefined,
    particular: e.private ? true : undefined, categorias: e.categories, importancia: e.importance,
    resposta_solicitada: e.response_requested, aceita_novo_horario: e.allow_new_time, respondido_em: e.my_reply_at,
    criado: e.created, alterado: e.modified,
    anexos: e.attachments?.length ? e.attachments.map((x) => ({ nome: x.name, tamanho: x.size })) : undefined,
    descricao: e.body || undefined, descricao_cortada: e.body_truncated, propriedades_recusadas: e.dropped,
  };
}

// ---------------- horários livres ----------------
const BUSY = new Set(['Busy', 'OOF', 'Tentative']);
const hhmm = (s, def) => { const m = /^(\d{1,2}):?(\d{2})?$/.exec(String(s || def)); return m ? (+m[1]) * 60 + (+(m[2] || 0)) : null; };

// busy: [{start, end}] (de todas as pessoas, já juntos). Devolve janelas livres ≥ duração, só no horário de trabalho.
export function freeWindows(busy, { start, end, duration = 30, workStart = '09:00', workEnd = '18:00', weekends = false } = {}) {
  const ws = hhmm(workStart, '09:00'), we = hhmm(workEnd, '18:00');
  if (ws == null || we == null || we <= ws) throw new Error('horário de trabalho inválido (ex. work_start "09:00", work_end "18:00")');
  const iv = busy.map((b) => [new Date(b.start).getTime(), new Date(b.end).getTime()]).filter(([s, e]) => e > s).sort((x, y) => x[0] - y[0]);
  const out = [];
  for (let d = new Date(start.getFullYear(), start.getMonth(), start.getDate()); d < end; d = new Date(d.getFullYear(), d.getMonth(), d.getDate() + 1)) {
    if (!weekends && (d.getDay() === 0 || d.getDay() === 6)) continue;
    let cur = Math.max(new Date(d.getFullYear(), d.getMonth(), d.getDate(), 0, ws).getTime(), start.getTime());
    const stop = Math.min(new Date(d.getFullYear(), d.getMonth(), d.getDate(), 0, we).getTime(), end.getTime());
    for (const [s, e] of iv) {
      if (e <= cur || s >= stop) continue;
      if (s > cur && (s - cur) / 60000 >= duration) out.push([cur, s]);
      cur = Math.max(cur, e);
      if (cur >= stop) break;
    }
    if (stop > cur && (stop - cur) / 60000 >= duration) out.push([cur, stop]);
  }
  return out.map(([s, e]) => ({ start: new Date(s), end: new Date(e), minutes: Math.round((e - s) / 60000) }));
}

export async function findFree(bridge, a = {}) {
  const { start, end } = period({ days: 5, ...a });
  const st = await bridge.request('status', {}, 15000).catch(() => ({}));
  const me = st.account || null;
  const others = [...new Set((a.attendees || []).map((x) => String(x).trim().toLowerCase()).filter(Boolean))].filter((x) => x !== me);
  const emails = [...(a.include_me === false || !me ? [] : [me]), ...others];
  const tentativeBusy = a.tentative_as_busy !== false;
  const isBusy = (s) => BUSY.has(s) && (tentativeBusy || s !== 'Tentative');
  const pessoas = [], busy = [];
  let aviso;
  let fb = null;
  if (emails.length) {
    try { fb = await bridge.request('free_busy', { emails, start: isoLocal(start), end: isoLocal(end), interval: 30 }, 60000); }
    catch (e) { aviso = `disponibilidade pelo Outlook indisponível (${String(e.message).slice(0, 220)})`; }
  }
  if (fb) {
    for (const p of fb.people) {
      const ev = p.events.filter((x) => isBusy(x.status));
      busy.push(...ev);
      pessoas.push({ email: p.email, erro: p.error, ocupado: ev.map((x) => `${fmtWhen(x.start, x.end)} ${SHOW[x.status] || x.status}${x.subject ? ` – ${x.subject}` : ''}`) });
    }
  } else if (a.include_me !== false) {
    // sem a API de disponibilidade: pelo menos a própria agenda
    const r = await bridge.request('calendar_view', { start: isoLocal(start), end: isoLocal(end), max: 1000 }, 120000);
    const ev = r.items.filter((x) => !x.cancelled && isBusy(x.show_as || 'Busy') && !(x.all_day && x.show_as === 'Free'));
    busy.push(...ev);
    pessoas.push({ email: me || 'minha agenda', fonte: 'agenda', ocupado: ev.map((x) => `${fmtWhen(x.start, x.end, x.all_day)} ${SHOW[x.show_as] || 'ocupado'} – ${x.subject}`) });
    if (others.length) pessoas.push(...others.map((o) => ({ email: o, erro: 'sem dados de disponibilidade' })));
  }
  const windows = freeWindows(busy, { start, end, duration: a.duration_min || 30, workStart: a.work_start, workEnd: a.work_end, weekends: a.weekends });
  return {
    periodo: span(start, end),
    duracao_min: a.duration_min || 30, horario: `${a.work_start || '09:00'}–${a.work_end || '18:00'}${a.weekends ? ' (com fim de semana)' : ''}`,
    aviso, pessoas,
    horarios_livres: windows.slice(0, a.limit || 30).map((w) => `${fmtWhen(w.start, w.end)} (${w.minutes} min)`),
    total_janelas: windows.length,
  };
}

// ---------------- escrita (fase 2) ----------------
// Regra: o que avisa outras pessoas (convite, alteração de reunião, cancelamento, resposta a convite) só acontece em duas
// etapas — prévia com confirm_token, e execução com o OK explícito do usuário. O resto (eventos só seus) é feito direto
// e registrado no diário: outlook_undo desfaz.
export const localStr = (d) => `${d.getFullYear()}-${p2(d.getMonth() + 1)}-${p2(d.getDate())}T${p2(d.getHours())}:${p2(d.getMinutes())}:00`;

// start/end/duration_min/all_day → { start, end } (Date). Dia todo: meia-noite a meia-noite (end AAAA-MM-DD inclui o dia).
export function eventTimes(a, cur = null) {
  const allDay = a.all_day ?? cur?.all_day ?? false;
  let start = a.start ? parseWhen(a.start) : cur ? new Date(cur.start) : null;
  if (!start) throw new Error('start é obrigatório (AAAA-MM-DDTHH:MM, ou AAAA-MM-DD com all_day=true)');
  if (allDay) start = new Date(start.getFullYear(), start.getMonth(), start.getDate());
  let end;
  if (a.end) end = parseWhen(a.end, allDay && /^\d{4}-\d{2}-\d{2}$/.test(String(a.end).trim()));
  else if (a.duration_min) end = new Date(start.getTime() + a.duration_min * 60000);
  else if (cur && !a.start) end = new Date(cur.end);
  else if (cur) end = new Date(start.getTime() + (new Date(cur.end) - new Date(cur.start)));
  else end = allDay ? new Date(start.getFullYear(), start.getMonth(), start.getDate() + 1) : new Date(start.getTime() + 30 * 60000);
  if (allDay && (end.getHours() || end.getMinutes())) end = new Date(end.getFullYear(), end.getMonth(), end.getDate() + 1);
  if (end <= start) throw new Error('o fim precisa ser depois do início');
  return { start, end, allDay };
}

const pending = new Map();   // token -> { kind, key, expires }
const keyOf = (o) => createHash('sha256').update(JSON.stringify(o)).digest('hex');
function gate(kind, args, preview, a) {
  for (const [t, v] of pending) if (v.expires < Date.now()) pending.delete(t);
  const key = keyOf({ kind, ...args });
  if (!a.confirm_token) {
    const token = `c_${randomBytes(6).toString('hex')}`;
    pending.set(token, { kind, key, expires: Date.now() + 10 * 60000 });
    return { confirm_needed: true, ...preview, confirm_token: token, token_expires_in_min: 10,
      next: 'MOSTRE esta prévia ao usuário e só continue com o OK explícito dele: chame de novo com os MESMOS parâmetros e o confirm_token.' };
  }
  const p = pending.get(a.confirm_token);
  if (!p || p.expires < Date.now() || p.kind !== kind || p.key !== key) throw new Error('confirm_token inválido, expirado ou de outros parâmetros: peça a prévia de novo');
  pending.delete(a.confirm_token);
  return null;
}
const newId = () => `a_${Date.now().toString(36)}_${randomBytes(3).toString('hex')}`;
const lower = (l) => [...new Set((l || []).map((x) => String(x).trim().toLowerCase()).filter(Boolean))];
const domainOf = (e) => String(e).split('@')[1] || '';
const externals = (list, me) => (me ? list.filter((x) => domainOf(x) !== domainOf(me)) : []);
const clip = (t, n = 400) => (t && String(t).length > n ? String(t).slice(0, n) + '…' : t || undefined);

export async function createEvent(bridge, a) {
  const mailbox = a.mailbox || null;
  if (!a.subject) throw new Error('subject é obrigatório');
  const { start, end, allDay } = eventTimes(a);
  const attendees = lower(a.attendees), optional = lower(a.optional_attendees);
  const me = await myAccount(bridge);
  const notify = attendees.length + optional.length > 0;
  const preview = {
    acao: notify ? 'criar reunião e ENVIAR convites' : 'criar evento só na sua agenda (ninguém é avisado)',
    caixa: mailbox || 'minha agenda', assunto: a.subject, quando: fmtWhen(start, end, allDay), local: a.location,
    participantes: attendees.length ? attendees : undefined, opcionais: optional.length ? optional : undefined,
    externos: externals([...attendees, ...optional], me).length ? externals([...attendees, ...optional], me) : undefined,
    teams: a.teams || undefined, lembrete_min: a.reminder_min, mostrar_como: a.show_as, particular: a.private || undefined,
    descricao: clip(a.body),
  };
  if (notify) { const g = gate('create', { mailbox, subject: a.subject, start: +start, end: +end, attendees, optional, location: a.location, body: a.body, teams: a.teams }, preview, a); if (g) return g; }
  const e = await bridge.request('calendar_create', {
    mailbox, subject: a.subject, body: a.body, location: a.location, start: localStr(start), end: localStr(end), all_day: allDay,
    attendees: attendees.length ? attendees : undefined, optional_attendees: optional.length ? optional : undefined,
    teams: a.teams, reminder_min: a.reminder_min, show_as: a.show_as, private: a.private, categories: a.categories, notify,
  }, 120000);
  const id = e.id_created || e.id;
  let action_id;
  if (!notify) {
    action_id = newId();
    journalAppend({ action_id, at: new Date().toISOString(), mailbox, description: `criar evento "${a.subject}"`, items: [], created: [{ id, subject: a.subject }] });
  }
  return {
    criado: true, convites_enviados: notify || undefined, id: toHandle(id, mailbox), assunto: e.subject || a.subject,
    quando: e.start ? fmtWhen(e.start, e.end, e.all_day) : preview.quando, local: e.location, link_teams: e.join_url,
    campos_recusados: e.dropped,
    aviso: a.teams && !e.join_url ? 'o Outlook não gerou o link do Teams por esta via; abra o evento no Outlook e ligue "Reunião do Teams"' : undefined,
    action_id, desfazer: action_id ? `outlook_undo {action_id:"${action_id}"} remove o evento` : undefined,
  };
}

const LOCAL_ONLY = new Set(['reminder_min', 'show_as', 'private', 'categories']);   // não avisam ninguém
export async function updateEvent(bridge, a) {
  const mailbox = a.mailbox || null;
  const e = await bridge.request('calendar_get', { mailbox, id: a.id, max_chars: 20000 }, 60000);
  const me = await myAccount(bridge);
  const organizer = !!e.is_organizer || emailOf(e.organizer) === me;
  const others = othersOf(e, me);
  const set = {}, before = {};
  if (a.subject != null && a.subject !== e.subject) { set.subject = a.subject; before.subject = e.subject; }
  if (a.location != null && a.location !== (e.location || '')) { set.location = a.location; before.location = e.location || ''; }
  if (a.body != null) { set.body = a.body; before.body = e.body || ''; }
  if (a.start || a.end || a.duration_min || a.all_day != null) {
    const t = eventTimes(a, e);
    set.start = localStr(t.start); set.end = localStr(t.end); set.all_day = t.allDay;
    before.start = localStr(new Date(e.start)); before.end = localStr(new Date(e.end)); before.all_day = !!e.all_day;
  }
  if (a.reminder_min != null) { set.reminder_min = a.reminder_min; before.reminder_min = e.reminder_min ?? -1; }
  if (a.show_as) { set.show_as = a.show_as; before.show_as = e.show_as || 'Busy'; }
  if (a.private != null) { set.private = a.private; before.private = !!e.private; }
  if (a.categories) { set.categories = a.categories; before.categories = e.categories || []; }
  const req = e.required.map((x) => emailOf(x.who)).filter((x) => x && x !== emailOf(e.organizer));
  if (a.add_attendees?.length || a.remove_attendees?.length) {
    const rm = new Set(lower(a.remove_attendees));
    set.attendees = [...new Set([...req.filter((x) => !rm.has(x)), ...lower(a.add_attendees)])];
  }
  const keys = Object.keys(set).filter((k) => k !== 'all_day');
  if (!keys.length) throw new Error('nada para alterar (os valores pedidos já são os atuais)');
  const meetingChange = keys.some((k) => !LOCAL_ONLY.has(k));
  if (others.length && !organizer && meetingChange) throw new Error('você não é o organizador desta reunião: só dá para mudar lembrete, mostrar_como, particular e categorias. Para recusar ou sugerir outro horário use outlook_calendar_respond.');
  const notify = others.length > 0 && organizer && meetingChange && a.notify !== false;
  const preview = {
    acao: notify ? 'alterar reunião e ENVIAR atualização aos participantes' : 'alterar evento (ninguém é avisado)',
    evento: e.subject, quando_atual: fmtWhen(e.start, e.end, e.all_day),
    mudancas: Object.fromEntries(keys.map((k) => [k, k === 'body' ? clip(set[k]) : set[k]])),
    novo_horario: set.start ? fmtWhen(set.start, set.end, set.all_day) : undefined,
    participantes: notify ? others : undefined, externos: notify && externals(others, me).length ? externals(others, me) : undefined,
    recorrente: e.type === 'Occurrence' ? 'altera só esta ocorrência' : e.type === 'RecurringMaster' ? 'altera a série inteira' : undefined,
  };
  if (notify || (others.length && organizer && a.notify === false && meetingChange)) {
    const g = gate('update', { mailbox, id: a.id, set, notify }, preview, a); if (g) return g;
  }
  const r = await bridge.request('calendar_update', { mailbox, id: a.id, set, notify }, 120000);
  let action_id;
  if (!notify) {
    action_id = newId();
    journalAppend({ action_id, at: new Date().toISOString(), mailbox, description: `alterar evento "${e.subject}"`, items: [],
      calendar_update: { id: r.id || a.id, before } });
  }
  return { alterado: true, atualizacao_enviada: notify || undefined, id: toHandle(r.id || a.id, mailbox), evento: set.subject || e.subject,
    quando: set.start ? fmtWhen(set.start, set.end, set.all_day) : fmtWhen(e.start, e.end, e.all_day), mudancas: keys,
    action_id, desfazer: action_id ? `outlook_undo {action_id:"${action_id}"} volta ao que era` : undefined };
}

export async function deleteEvent(bridge, a) {
  const mailbox = a.mailbox || null;
  const e = await bridge.request('calendar_get', { mailbox, id: a.id, max_chars: 300 }, 60000);
  const me = await myAccount(bridge);
  const organizer = !!e.is_organizer || emailOf(e.organizer) === me;
  const others = othersOf(e, me);
  if (others.length && !organizer && !e.cancelled) throw new Error('você não é o organizador: para tirar da agenda, recuse com outlook_calendar_respond (response "decline"). Convites já cancelados podem ser removidos.');
  const notify = others.length > 0 && organizer && !e.cancelled && a.notify !== false;
  const single = !e.type || e.type === 'Single';
  const preview = {
    acao: notify ? 'CANCELAR a reunião e avisar todos os participantes' : single ? 'excluir evento (vai para Itens Excluídos; ninguém é avisado)'
      : e.type === 'RecurringMaster' ? 'excluir a SÉRIE inteira (não dá para desfazer por aqui)' : 'excluir só esta ocorrência (não dá para desfazer por aqui)',
    evento: e.subject, quando: fmtWhen(e.start, e.end, e.all_day), organizador: e.organizer,
    participantes: notify ? others : undefined, mensagem: notify ? a.message : undefined,
  };
  if (notify || !single || (others.length && organizer && a.notify === false)) {
    const g = gate('delete', { mailbox, id: a.id, notify, message: a.message }, preview, a); if (g) return g;
  }
  if (!notify && single) {
    // evento só seu: mover para Itens Excluídos (dá para desfazer, devolvendo à agenda)
    const r = await bridge.request('move_items', { mailbox, ids: [a.id], to: 'deleteditems' }, 60000);
    const x = r.results[0];
    if (x.error) throw new Error(x.error);
    const action_id = newId();
    journalAppend({ action_id, at: new Date().toISOString(), mailbox, description: `excluir evento "${e.subject}"`, items: [], calendar_deleted: { id: x.new_id, subject: e.subject } });
    return { excluido: true, evento: e.subject, quando: preview.quando, action_id, desfazer: `outlook_undo {action_id:"${action_id}"} devolve à agenda` };
  }
  await bridge.request('calendar_delete', { mailbox, id: a.id, notify, message: notify ? a.message : undefined }, 120000);
  return { excluido: true, cancelamento_enviado: notify || undefined, evento: e.subject, quando: preview.quando };
}

const RESP_PT = { accept: 'aceitar', tentative: 'aceitar como provisório', decline: 'recusar' };
export async function respondEvent(bridge, a) {
  const mailbox = a.mailbox || null;
  if (!RESP_PT[a.response]) throw new Error('response: accept, tentative ou decline');
  const e = await bridge.request('calendar_get', { mailbox, id: a.id, max_chars: 300 }, 60000);
  const me = await myAccount(bridge);
  if (e.is_organizer || emailOf(e.organizer) === me) throw new Error('você é o organizador deste evento: não há convite para responder');
  const send = a.send_response !== false;
  const preview = {
    acao: `${RESP_PT[a.response]} o convite${send ? ' e AVISAR o organizador' : ' sem avisar o organizador'}`,
    evento: e.subject, quando: fmtWhen(e.start, e.end, e.all_day), organizador: e.organizer, mensagem: send ? a.message : undefined,
    recorrente: e.type === 'Occurrence' ? 'responde só esta ocorrência' : e.type === 'RecurringMaster' ? 'responde a série inteira' : undefined,
    resposta_atual: RESP[e.my_response],
  };
  const g = gate('respond', { mailbox, id: a.id, response: a.response, send, message: a.message }, preview, a); if (g) return g;
  await bridge.request('calendar_respond', { mailbox, id: a.id, response: a.response, send, message: send ? a.message : undefined }, 120000);
  return { respondido: true, resposta: RESP_PT[a.response], organizador_avisado: send, evento: e.subject, quando: preview.quando };
}
