// Gatilhos por tempo: "horario" (chegou a hora), "ausencia" (não chegou o esperado até a hora) e "demora" (e-mail sem
// resposta nossa há N horas). Não nascem de um item que chegou. É parte do NÚCLEO: não conhece assunto nenhum.
import { matches, rulesFor, valueOf } from './engine.js';
import { toHandle } from './handles.js';
import { atClock, clock, dayMatches, nextTime } from './clock.js';
import { isoLocal } from './calendar.js';

const HOUR = 3600000, MAX_BACK = 3 * 24 * HOUR, LATE_MIN = 15, PAGE = 500, MAX_ITEMS = 5000;
const low = (s) => String(s ?? '').toLowerCase();
const stamp = (ms) => { const s = isoLocal(new Date(ms)); return `${s.slice(8, 10)}/${s.slice(5, 7)} ${s.slice(11, 16)}`; };
const dayOf = (ms) => isoLocal(new Date(ms)).slice(0, 10);
const address = (s) => low(/<([^>]+)>/.exec(s || '')?.[1] || s).trim();
const personName = (s) => low(/^([^<]+)</.exec(s || '')?.[1]).trim();
const bare = (s) => low(s).replace(/^(\s*(re|res|fw|fwd|enc)\s*:)+/i, '').trim();
// respostas automáticas e de reunião não esperam resposta
const AUTOMATIC = /^\s*(accepted|declined|tentative|aceito|aceita|recusado|recusada|provisório|automatic reply|resposta automática|undeliverable|não é possível entregar)\s*:/i;
const tagsOf = (v) => v.map((x) => x.etiqueta || x.plugin);
const failure = (x, e) => ({ plugin: x.plugin.nome, regra: x.rule.id, erro: String(e.message || e).slice(0, 300) });
const boxesOf = (x, cfg) => [...new Set(x.rule.gatilho.caixas ? x.rule.gatilho.caixas.map((c) => (c === 'eu' ? null : c)) : [null, ...(cfg.mailboxes || [])])];
const hoursOf = (x) => {
  const n = Number(valueOf(x.rule.gatilho.horas, x.params));
  if (!(n > 0)) throw new Error('"horas" precisa ser um número maior que zero');
  return n;
};

export function createTimed({ bridge, nowFn, judge, factsOf, emailFacts, commonFacts, retry, unseen, merged, report, emit }) {
  // pagina andando a data para trás (paginar por posição relê tudo a cada página)
  async function search(mailbox, folder, since, until) {
    const found = new Map();
    for (let end = until; ;) {
      const r = await bridge.request('search', { mailbox, folder, since: new Date(since).toISOString(),
        until: end ? new Date(end).toISOString() : undefined, limit: PAGE }, 180000);
      const before = found.size;
      for (const m of r.items || []) found.set(m.id, m);
      if (!r.more || found.size === before) return [...found.values()];
      if (found.size >= MAX_ITEMS) throw new Error(`e-mails demais para conferir em ${mailbox || 'sua caixa'} (${folder}): reduza o período ou as caixas`);
      end = Math.min(...r.items.map((m) => Date.parse(m.received))) + 1000;
    }
  }
  // e-mails das caixas e pastas da regra desde "since", do mais antigo para o mais novo
  async function arrivals(x, cfg, since, { boxes = boxesOf(x, cfg), until } = {}) {
    const out = [];
    for (const mb of boxes) {
      for (const folder of x.rule.gatilho.pastas || ['inbox']) out.push(...(await search(mb, folder, since, until)).map((m) => ({ m, mb, folder })));
    }
    return out.sort((a, b) => Date.parse(a.m.received) - Date.parse(b.m.received));
  }

  // ---- ausencia ----
  function windowStart(x, due) {
    const from = clock(valueOf(x.rule.gatilho.desde, x.params) || '00:00');
    const start = atClock(due, from);
    return start < due ? start : atClock(due, from, -1);        // "desde" depois de "ate": começa na véspera
  }
  // null = chegou a tempo; senão { depois } (o que chegou atrasado, se chegou)
  async function missing(run, x, due, items) {
    const start = windowStart(x, due);
    let depois = null;
    for (const it of items) {
      const t = Date.parse(it.m.received);
      if (t < start || (t > due && (depois || dayOf(t) !== dayOf(due)))) continue;
      const fact = factsOf({ ...run, base: emailFacts(it.m, it.mb, it.folder, run.account), item: it.m, mailbox: it.mb });
      if (!(await matches(x.rule.gatilho.esperado, fact, x.params))) continue;
      if (t <= due) return null;
      depois = stamp(t);
    }
    return { depois };
  }
  const absenceFacts = (run, x, hora, depois) => ({ ...commonFacts(run.account),
    ausencia: { ate: hora, desde: valueOf(x.rule.gatilho.desde, x.params) || '00:00', chegou_depois: depois || undefined } });

  // ---- demora ----
  // Por conversa, as mensagens recebidas desde "since" que ninguém do nosso lado respondeu depois
  async function waiting(x, cfg, account, since) {
    const domain = `@${account.split('@')[1] || '?'}`;
    const sent = await search(null, 'sentitems', since);
    const out = [];
    for (const mb of boxesOf(x, cfg)) {
      const self = (a) => a === account || (!!mb && a === low(mb));
      const talks = new Map();
      for (const it of await arrivals(x, cfg, since, { boxes: [mb] })) {
        const key = it.m.conversation_id || bare(it.m.subject);
        if (!talks.has(key)) talks.set(key, []);
        talks.get(key).push(it);
      }
      for (const [key, list] of talks) {
        const pending = list.filter((it, i) => {
          const from = address(it.m.from), at = Date.parse(it.m.received), inside = from.endsWith(domain);
          if (self(from) || AUTOMATIC.test(it.m.subject || '')) return false;
          // colega escrevendo numa conversa que veio de fora: é resposta nossa, não pergunta
          if (inside && list.slice(0, i).some((o) => !address(o.m.from).endsWith(domain))) return false;
          if (list.slice(i + 1).some((o) => { const a = address(o.m.from); return self(a) || (!inside && a.endsWith(domain)); })) return false;
          return !sent.some((s) => Date.parse(s.received) > at && (s.conversation_id === key
            // num grupo, o que enviei da minha caixa pode ter outra conversa: vale o assunto, para a mesma pessoa
            || (!!mb && bare(s.subject) === bare(it.m.subject) && [personName(it.m.from), from].some((w) => w && low(`${s.to} ${s.cc}`).includes(w)))));
        });
        if (pending.length) out.push(pending);
      }
    }
    return out;
  }
  const delayFacts = (it, account, age, count) => ({ ...emailFacts(it.m, it.mb, it.folder, account), demora: { horas: Math.floor(age / HOUR), mensagens: count } });

  // ---- o vigia ----
  // A hora marcada de hoje ainda precisa ser conferida? Só vale se a hora chegou depois de a regra estar ligada.
  function dueToday(run, x, hora) {
    const now = nowFn(), key = `${x.plugin.nome}/${x.rule.id}@${hora}`;
    const state = (run.st.timed[key] ||= { desde: now });
    const when = atClock(now, hora), today = dayOf(now);
    const since = run.cfg.plugins?.[x.plugin.nome]?.ligado_em ?? state.desde;
    if (!dayMatches(valueOf(x.rule.gatilho.dias, x.params), now) || now < when || state.dia === today || when < since) return null;
    return { state, key: `${key}|${today}`, today, when, late: (now - when) / 60000 > LATE_MIN };
  }

  async function atTime(run, x) {
    const absence = x.rule.gatilho.tipo === 'ausencia';
    const hora = clock(valueOf(absence ? x.rule.gatilho.ate : x.rule.gatilho.hora, x.params));
    const d = dueToday(run, x, hora);
    if (!d) return;
    let base = { ...commonFacts(run.account), horario: { hora } }, depois;
    try {
      if (absence) {
        const r = await missing(run, x, d.when, await arrivals(x, run.cfg, windowStart(x, d.when)));
        if (!r) { d.state.dia = d.today; return; }
        depois = r.depois || undefined;
        base = absenceFacts(run, x, hora, depois);
      }
    } catch (e) {                                             // sem conseguir conferir, não afirma que faltou
      if (retry(run.st, d.key, [e])) return;
      d.state.dia = d.today;
      throw e;
    }
    const res = await judge({ ...run, rules: [x], base, item: {}, mailbox: null });
    if (retry(run.st, d.key, res.erros)) return;
    d.state.dia = d.today;
    const v = unseen(run.st, res.vereditos);
    if (v.length) emit({ type: x.rule.gatilho.tipo, tags: tagsOf(v), hora, chegou_depois: depois, atrasado: d.late || undefined, ...merged(v) });
    report(run.st, [...res.erros, ...res.soft]);
  }

  async function delayed(run, x) {
    const horas = hoursOf(x), now = nowFn();
    const state = (run.st.timed[`${x.plugin.nome}/${x.rule.id}`] ||= { desde: now });
    // só o que passar do prazo com a regra ligada (o atraso antigo aparece na simulação, não vira uma enxurrada)
    const since = Math.max(run.cfg.plugins?.[x.plugin.nome]?.ligado_em ?? state.desde, now - MAX_BACK) - horas * HOUR;
    for (const pending of await waiting(x, run.cfg, run.account, since)) {
      for (const it of pending) {
        const age = now - Date.parse(it.m.received);
        if (age < horas * HOUR) break;
        const key = `${x.plugin.nome}/${x.rule.id}:${it.m.message_id || it.m.id}`;
        if (run.st.keys.includes(key)) break;                 // esta conversa já foi avisada
        const res = await judge({ ...run, rules: [x], base: delayFacts(it, run.account, age, pending.length), item: it.m, mailbox: it.mb });
        if (retry(run.st, key, res.erros)) break;
        report(run.st, [...res.erros, ...res.soft]);
        const v = unseen(run.st, res.vereditos);
        if (!v.length) continue;
        run.st.keys.push(key);
        emit({ type: 'demora', tags: tagsOf(v), mailbox: it.mb || undefined, id: toHandle(it.m.id, it.mb), from: it.m.from, subject: it.m.subject,
          preview: String(it.m.preview || '').slice(0, 300), received: it.m.received, horas: Math.floor(age / HOUR), ...merged(v) });
        break;
      }
    }
  }

  async function check({ cfg, st, account, plugins }, { delay }) {
    const run = { cfg, st, account, plugins };
    const clocks = [...rulesFor(plugins, cfg, 'horario'), ...rulesFor(plugins, cfg, 'ausencia')];
    const delays = rulesFor(plugins, cfg, 'demora');
    const on = new Set([...clocks, ...delays].map((x) => `${x.plugin.nome}/${x.rule.id}`));
    for (const key of Object.keys(st.timed)) if (!on.has(key.split('@')[0])) delete st.timed[key];   // regra desligada: esquece
    const guard = async (x, fn) => { try { await fn(run, x); } catch (e) { report(st, [failure(x, e)]); } };
    for (const x of clocks) await guard(x, atTime);
    for (const x of delays) if (delay || !st.timed[`${x.plugin.nome}/${x.rule.id}`]) await guard(x, delayed);
  }

  // Simulação: o que a regra teria avisado nos últimos "dias" (ou, no horário, quando vai avisar). Só lê.
  async function preview({ cfg, account, plugins, memory }, x, dias) {
    const run = { cfg, account, plugins, memory }, now = nowFn(), g = x.rule.gatilho, avisos = [], erros = [];
    let avaliados = 0;
    const say = async (base, item, mailbox, extra) => {
      avaliados++;
      const res = await judge({ ...run, rules: [x], base, item, mailbox });
      erros.push(...res.erros, ...res.soft);
      if (res.vereditos.length) avisos.push({ gatilho: g.tipo, ...extra, ...merged(res.vereditos) });
      return res.vereditos.length > 0;
    };
    if (g.tipo === 'horario') {
      const hora = clock(valueOf(g.hora, x.params));
      let t = now;
      const next = [];
      while (next.length < 3 && (t = nextTime(hora, valueOf(g.dias, x.params), t))) next.push(stamp(t));
      return { avisos, erros, avaliados, proximas: next };
    }
    if (g.tipo === 'ausencia') {
      const hora = clock(valueOf(g.ate, x.params));
      let checked = 0;
      for (let d = dias; d >= 0; d--) {
        const due = atClock(now, hora, -d);
        if (due > now || !dayMatches(valueOf(g.dias, x.params), due)) continue;
        const items = await arrivals(x, cfg, windowStart(x, due), { until: Math.min(atClock(due, '00:00', 1), now) });   // um dia por vez
        const r = await missing(run, x, due, items);
        checked++;
        if (r) await say(absenceFacts(run, x, hora, r.depois), {}, null, { quando: stamp(due), chegou_depois: r.depois || undefined });
      }
      const next = nextTime(hora, valueOf(g.dias, x.params), now);
      return { avisos, erros, avaliados: checked, proximas: next ? [stamp(next)] : [] };
    }
    const horas = hoursOf(x);
    for (const pending of await waiting(x, cfg, account, now - dias * 24 * HOUR)) {
      for (const it of pending) {
        const age = now - Date.parse(it.m.received);
        if (age < horas * HOUR) break;
        if (await say(delayFacts(it, account, age, pending.length), it.m, it.mb, { id: toHandle(it.m.id, it.mb), quando: it.m.received,
          caixa: it.mb || undefined, de: it.m.from, assunto: it.m.subject, horas_sem_resposta: Math.floor(age / HOUR) })) break;
      }
    }
    return { avisos, erros, avaliados };
  }

  return { check, preview };
}
