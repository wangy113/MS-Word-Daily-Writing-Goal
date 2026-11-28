// Shapes, defaults and the rules for adding a day up. Pure.
//
// A snapshot is a plain object holding everything the tracker knows:
//   set      settings
//   goal     the current goal
//   docs     { id: document record }
//   days     { day: { id: bucket } }     one bucket per document per day
//   extra    { day: { m: [manual entries], ov: {"docId/eventId": 0|1} } }
//   targets  { day: target that applied that day }
//   sprints  [ finished sprints ]
//   meta     { schema, created, backupAt }
export const SCHEMA = 1;
/** Any change of more than this many words at once is listed as its own line. */
export const BIG = 80;

export const defaultSettings = () => ({ dayStart: 3, floorZero: true, notes: true, marker: 'ask', autoInclude: true, chime: true });
export const defaultGoal = () => ({ rev: 0, mode: 'none', perDay: 500, days: [false, true, true, true, true, true, false], toGo: 0, start: null, due: null, dueDay: true });
export const emptySnapshot = () => ({ meta: { schema: SCHEMA, created: 0, backupAt: 0 }, set: defaultSettings(), goal: defaultGoal(), docs: {}, days: {}, extra: {}, targets: {}, sprints: [] });
export const emptyBucket = () => ({ n: 0, ev: [], h: {}, rb: 0, u: 0, lc: null });

/** Is this event counted toward its day? A user's choice (override) wins over the default. */
export function isCounted(ev, docId, extra) {
  const ov = extra && extra.ov ? extra.ov[docId + '/' + ev.i] : undefined;
  return ov === undefined ? ev.c === 1 : ov === 1;
}

/** Words for one document on one day. */
export function bucketTotal(bucket, docId, extra) {
  let t = bucket.n || 0;
  for (const ev of bucket.ev || []) if (isCounted(ev, docId, extra)) t += ev.w;
  return t;
}

/** Raw net for a day across documents and manual entries (may be negative). */
export function dayNet(snap, day) {
  const buckets = snap.days[day] || {};
  const extra = snap.extra[day];
  let t = 0;
  for (const id of Object.keys(buckets)) t += bucketTotal(buckets[id], id, extra);
  for (const m of (extra && extra.m) || []) t += m.w;
  return t;
}

/** The day's number as shown and as fed to goals: never below zero unless the user chose full net. */
export function dayTotal(snap, day) {
  const n = dayNet(snap, day);
  return snap.set.floorZero ? Math.max(0, n) : n;
}

/** Every day that has anything recorded, sorted. */
export function recordedDays(snap) {
  return [...new Set([...Object.keys(snap.days), ...Object.keys(snap.extra).filter((d) => ((snap.extra[d].m) || []).length)])].sort();
}

/** The hour the writing day starts at. A change made today applies from tomorrow. */
export function dayStartAt(set, todayWithCurrent) {
  const next = set.dayStartNext;
  return next && todayWithCurrent >= next.from ? next.v : set.dayStart;
}

let seq = 0;
/** Short unique id. `rand` can be supplied by tests. */
export function newId(rand = Math.random) { seq = (seq + 1) % 1e6; return Date.now().toString(36) + seq.toString(36) + Math.floor(rand() * 1296).toString(36); }

/** Small, stable hash for telling locations apart without storing the path itself. */
export function hashText(s) {
  let a = 0x811c9dc5, b = 0x1b873593;
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i);
    a = Math.imul(a ^ c, 0x01000193); b = Math.imul(b ^ c, 0x85ebca6b) ^ (b >>> 13);
  }
  return ((a >>> 0).toString(36) + (b >>> 0).toString(36));
}
/** Same file reached two ways should look the same. */
export function normalizeUrl(u) {
  if (!u) return null;
  let s = String(u).trim().replace(/\\/g, '/').replace(/[?#].*$/, '');
  try { s = decodeURIComponent(s); } catch { /* keep as is */ }
  return s.toLowerCase();
}
/** File name without folder, for display only. */
export function fileName(u) {
  if (!u) return 'Unsaved document';
  const s = String(u).replace(/\\/g, '/').replace(/[?#].*$/, '');
  let n = s.slice(s.lastIndexOf('/') + 1);
  try { n = decodeURIComponent(n); } catch { /* keep */ }
  return n || 'Document';
}
