// Summaries for the panel and the dashboard. Pure.
import { addDays, daysBetween, weekStart } from './time.js';
import { dayTotal, dayNet, bucketTotal, recordedDays, isCounted } from './model.js';
import { targetFor, isWritingDay } from './pacing.js';

export function rangeTotal(snap, from, to) {
  let t = 0;
  for (const d of recordedDays(snap)) if (d >= from && d <= to) t += dayTotal(snap, d);
  return t;
}

/** The target that applied on a day: the remembered one for past days, live for today. */
export function targetOn(snap, day, today) {
  if (day !== today && snap.targets[day] !== undefined) {
    const s = snap.targets[day];
    return s === null ? null : s.rest ? 0 : s.t;
  }
  return targetFor(snap, day);
}

/** One row per day in [from, to]. */
export function daySeries(snap, from, to, today) {
  return daysBetween(from, to).map((day) => ({ day, total: dayTotal(snap, day), net: dayNet(snap, day), target: day > today ? null : targetOn(snap, day, today),
    writing: snap.goal.mode === 'none' ? true : isWritingDay(snap.goal, day) }));
}

export function summary(snap, today) {
  const days = recordedDays(snap);
  const monthFrom = today.slice(0, 8) + '01';
  let all = 0, best = { day: null, total: 0 }, active = 0;
  for (const d of days) {
    const t = dayTotal(snap, d);
    all += t;
    if (t > 0) active++;
    if (t > best.total) best = { day: d, total: t };
  }
  return { today: dayTotal(snap, today), week: rangeTotal(snap, weekStart(today), today), month: rangeTotal(snap, monthFrom, today), all,
    best, activeDays: active, average: active ? Math.round(all / active) : 0, firstDay: days[0] || null };
}

/** Words per document over a range, largest first. */
export function perDocument(snap, from, to) {
  const out = new Map();
  for (const [day, buckets] of Object.entries(snap.days)) {
    if (day < from || day > to) continue;
    for (const [id, b] of Object.entries(buckets)) out.set(id, (out.get(id) || 0) + bucketTotal(b, id, snap.extra[day]));
  }
  let manual = 0;
  for (const [day, x] of Object.entries(snap.extra)) if (day >= from && day <= to) for (const m of x.m || []) manual += m.w;
  const rows = [...out.entries()].map(([id, words]) => ({ id, name: snap.docs[id] ? snap.docs[id].nm : 'A document', words }));
  if (manual) rows.push({ id: '(manual)', name: 'Added by hand', words: manual });
  return rows.filter((r) => r.words !== 0).sort((a, b) => b.words - a.words);
}

/** Everything recorded on a day, as lines the user can read and flip. */
export function dayEntries(snap, day) {
  const lines = [];
  const extra = snap.extra[day];
  for (const [id, b] of Object.entries(snap.days[day] || {})) {
    const name = snap.docs[id] ? snap.docs[id].nm : 'A document';
    if (b.n) lines.push({ type: 'typed', docId: id, name, words: b.n, counted: true, t: b.u });
    for (const ev of b.ev || []) lines.push({ type: ev.k, docId: id, evId: ev.i, name, words: ev.w, counted: isCounted(ev, id, extra), t: ev.t });
  }
  for (const m of (extra && extra.m) || []) lines.push({ type: 'manual', manualId: m.i, name: m.note || 'Added by hand', words: m.w, counted: true, t: m.t });
  return lines.sort((a, b) => a.t - b.t);
}

/** Running total against the plan, for the dashboard chart. */
export function cumulativeSeries(snap, from, to, today) {
  let run = 0;
  return daysBetween(from, to).map((day) => { if (day <= today) run += dayTotal(snap, day); return { day, total: day <= today ? run : null }; });
}
export { addDays };
