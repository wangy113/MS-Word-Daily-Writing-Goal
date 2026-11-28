// Days and dates. Pure.
// A "writing day" key is YYYY-MM-DD in local time, where the day starts at `dayStart`
// o'clock (so 1 a.m. still belongs to the evening before). It is worked out from wall-clock
// parts, never by subtracting hours, so daylight-saving changes cannot shift it.
const pad = (n) => String(n).padStart(2, '0');

/** @param {number} ms @param {number} [dayStart] hour 0-23 */
export function dayKey(ms, dayStart = 0) {
  const d = new Date(ms);
  let y = d.getFullYear(), m = d.getMonth(), day = d.getDate();
  if (d.getHours() < dayStart) {
    const p = new Date(Date.UTC(y, m, day) - 86400000);
    y = p.getUTCFullYear(); m = p.getUTCMonth(); day = p.getUTCDate();
  }
  return y + '-' + pad(m + 1) + '-' + pad(day);
}
export const hourOf = (ms) => new Date(ms).getHours();
const toUTC = (key) => { const [y, m, d] = key.split('-').map(Number); return Date.UTC(y, m - 1, d); };
const fromUTC = (t) => { const d = new Date(t); return d.getUTCFullYear() + '-' + pad(d.getUTCMonth() + 1) + '-' + pad(d.getUTCDate()); };
export const isDayKey = (s) => typeof s === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(s) && fromUTC(toUTC(s)) === s;
export const addDays = (key, n) => fromUTC(toUTC(key) + n * 86400000);
/** Whole days from a to b (positive when b is later). */
export const diffDays = (a, b) => Math.round((toUTC(b) - toUTC(a)) / 86400000);
/** 0 = Sunday ... 6 = Saturday */
export const weekday = (key) => new Date(toUTC(key)).getUTCDay();
/** Inclusive list of day keys. */
export function daysBetween(a, b) {
  const out = [];
  for (let k = a; diffDays(k, b) >= 0 && out.length < 4000; k = addDays(k, 1)) out.push(k);
  return out;
}
const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const DAYS = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
export const DAY_NAMES = DAYS;
/** "Thu 26 Nov" (adds the year when it differs from `nearKey`'s). */
export function niceDay(key, nearKey) {
  const [y, m, d] = key.split('-').map(Number);
  const base = DAYS[weekday(key)] + ' ' + d + ' ' + MONTHS[m - 1];
  return nearKey && nearKey.slice(0, 4) !== key.slice(0, 4) ? base + ' ' + y : base;
}
export const monthName = (key) => MONTHS[Number(key.slice(5, 7)) - 1];
/** Monday of the week containing `key`. */
export const weekStart = (key) => addDays(key, -((weekday(key) + 6) % 7));
