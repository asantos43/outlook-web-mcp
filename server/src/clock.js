// Hora marcada e dias da semana dos gatilhos por tempo (horário local do computador).
export const WEEK = ['domingo', 'segunda', 'terça', 'quarta', 'quinta', 'sexta', 'sábado'];
const plain = (s) => String(s).normalize('NFD').replace(/\p{Diacritic}/gu, '').toLowerCase().replace(/-feira$/, '');

export const isClock = (v) => /^([01]?\d|2[0-3]):[0-5]\d$/.test(String(v ?? ''));
export function clock(v) {
  if (!isClock(v)) throw new Error(`hora inválida: "${v}" (use "HH:MM")`);
  const [h, m] = String(v).split(':');
  return `${h.padStart(2, '0')}:${m}`;
}
// o instante "HH:MM" no dia de ms (mais "dias" dias)
export function atClock(ms, hhmm, dias = 0) {
  const d = new Date(ms), [h, m] = clock(hhmm).split(':').map(Number);
  return new Date(d.getFullYear(), d.getMonth(), d.getDate() + dias, h, m).getTime();
}
// dias: "todos" (padrão), "uteis" (segunda a sexta; feriados não são conhecidos) ou lista de nomes
export const validDays = (dias) => dias === undefined || ['todos', 'uteis'].includes(plain(dias))
  || (Array.isArray(dias) && dias.length > 0 && dias.every((x) => WEEK.some((w) => plain(w) === plain(x))));
export function dayMatches(dias, ms) {
  const day = new Date(ms).getDay();
  if (dias === undefined || plain(dias) === 'todos') return true;
  if (Array.isArray(dias)) return dias.some((x) => plain(x) === plain(WEEK[day]));
  return day > 0 && day < 6;
}
// próxima vez que a hora marcada chega, depois de agora
export function nextTime(hhmm, dias, now) {
  for (let d = 0; d <= 7; d++) {
    const t = atClock(now, hhmm, d);
    if (t > now && dayMatches(dias, t)) return t;
  }
  return null;
}
