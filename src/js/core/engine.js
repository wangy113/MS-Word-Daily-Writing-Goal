// The counting rules. Pure functions: they take what is known and return what to record.
//
// Ledger rule, checked by the tests: for every document
//     first count + everything recorded since = current count
// "Everything recorded" is typed words (n), listed events (ev, except "existing"),
// and changes deliberately not credited (rb).
import { BIG, emptyBucket, newId, hashText, normalizeUrl, fileName } from './model.js';

const total = (c) => (c.cb || 0) + (c.cn || 0);

/**
 * Which stored record is this document?
 * @param {Record<string, any>} docs
 * @param {{guid: string | null, url: string | null, count: {cb: number, cn: number | null}}} seen
 * @returns {{kind: 'same' | 'renamed' | 'copy' | 'new', id: string | null}}
 */
export function identify(docs, seen) {
  const u = seen.url ? hashText(normalizeUrl(seen.url)) : null;
  const all = Object.values(docs);
  const byUrl = u ? all.find((r) => r.u === u) : null;
  const byGuid = seen.guid ? all.find((r) => r.g === seen.guid) : null;
  if (byGuid) {
    if (!byGuid.u || !u || byGuid.u === u) return { kind: 'same', id: byGuid.id };
    if (byUrl) return { kind: 'same', id: byUrl.id };
    if (total(byGuid) === total(seen.count)) return { kind: 'renamed', id: byGuid.id };
    return { kind: 'copy', id: null };
  }
  if (byUrl) return { kind: 'same', id: byUrl.id };
  return { kind: 'new', id: null };
}

/** A fresh record for a document seen for the first time. */
export function newRecord({ url, guid, count, src, now, on }) {
  return { id: newId(), g: guid || null, u: url ? hashText(normalizeUrl(url)) : null, nm: fileName(url), on: on !== false,
    c0: total(count), cb: count.cb, cn: count.cn ?? null, src, t: now, first: now };
}

function withBucket(out, day, bucket) {
  const b = out.buckets[day] || (out.buckets[day] = bucket ? structuredCloneSafe(bucket) : emptyBucket());
  return b;
}
const structuredCloneSafe = (o) => JSON.parse(JSON.stringify(o));
const addEvent = (b, now, w, k, c) => { const ev = { i: newId(), t: now, w, k, c }; b.ev.push(ev); return ev; };

/**
 * Split a change between "credit it" and "note it but don't credit".
 * Only the main text and notes that were counted the same way both times are comparable.
 */
function comparable(rec, count, src) {
  if (rec.src !== src) return { delta: 0, rb: total(count) - total(rec) };
  const body = count.cb - rec.cb;
  if (rec.cn === null || count.cn === null) return { delta: body, rb: (count.cn || 0) - (rec.cn || 0) };
  return { delta: body + (count.cn - rec.cn), rb: 0 };
}

/**
 * The tracker has just opened in a document.
 * @param {{rec: any | null, fresh: any, count: {cb: number, cn: number | null}, src: string, now: number, day: string,
 *          lastSeenDay: string | null, lastSavedDay: string | null, getBucket: (day: string) => any | null}} a
 *   rec    the stored record, or null when `fresh` (from newRecord) should be used
 * @returns {{rec: any, buckets: Record<string, any>, notices: any[]}}
 */
export function openDocument(a) {
  const out = { rec: null, buckets: {}, notices: [] };
  if (!a.rec) {
    const rec = { ...a.fresh };
    out.rec = rec;
    if (rec.c0 > 0 && rec.on) {
      const b = withBucket(out, a.day, a.getBucket(a.day));
      const ev = addEvent(b, a.now, rec.c0, 'existing', 0);
      b.u = a.now; b.lc = { cb: rec.cb, cn: rec.cn };
      out.notices.push({ kind: 'existing', day: a.day, ev });
    }
    return out;
  }
  const rec = { ...a.rec };
  const { delta, rb } = comparable(rec, a.count, a.src);
  let day = a.day;
  const b = () => withBucket(out, day, a.getBucket(day));
  if (!rec.on) {
    if (delta + rb !== 0) b().rb += delta + rb;
  } else {
    if (rb !== 0) b().rb += rb;
    if (delta !== 0 && Math.abs(delta) <= BIG) {
      const bk = b(); bk.n += delta;
    } else if (delta > BIG) {
      // Written while the tracker was closed: credit the day the document was last saved,
      // when that day lies between the last time we looked and today.
      if (a.lastSavedDay && a.lastSeenDay && a.lastSavedDay >= a.lastSeenDay && a.lastSavedDay < a.day) day = a.lastSavedDay;
      const ev = addEvent(b(), a.now, delta, 'closed', 1);
      out.notices.push({ kind: 'closed', day, ev });
    } else if (delta < -BIG) {
      const ev = addEvent(b(), a.now, delta, 'closed', 0);
      out.notices.push({ kind: 'closed', day, ev });
    }
  }
  rec.cb = a.count.cb; rec.cn = a.count.cn ?? null; rec.src = a.src; rec.t = a.now;
  for (const k of Object.keys(out.buckets)) { out.buckets[k].u = a.now; out.buckets[k].lc = { cb: rec.cb, cn: rec.cn }; }
  out.rec = rec;
  return out;
}

/**
 * A recount while the tracker is open.
 * @param {{rec: any, count: {cb: number, cn: number | null}, src: string, now: number, day: string, hour: number,
 *          bucket: any | null, othersOnly?: boolean}} a
 *   othersOnly  Word reported changes by co-authors only since the last recount
 * @returns {{rec: any, bucket: any | null, typed: number, notice: any | null}}
 */
export function observe(a) {
  const { delta, rb } = comparable(a.rec, a.count, a.src);
  if (delta === 0 && rb === 0) return { rec: a.rec, bucket: null, typed: 0, notice: null };
  const rec = { ...a.rec, cb: a.count.cb, cn: a.count.cn ?? null, src: a.src, t: a.now };
  const b = a.bucket ? structuredCloneSafe(a.bucket) : emptyBucket();
  let typed = 0, notice = null;
  b.rb += rb;
  if (!rec.on || a.othersOnly) {
    b.rb += delta;
  } else if (delta > BIG) {
    notice = { kind: 'paste', day: a.day, ev: addEvent(b, a.now, delta, 'paste', 1) };
  } else if (delta < -BIG) {
    notice = { kind: 'cut', day: a.day, ev: addEvent(b, a.now, delta, 'cut', 0) };
  } else if (delta !== 0) {
    b.n += delta; typed = delta;
    const h = String(a.hour); b.h[h] = (b.h[h] || 0) + delta;
  }
  b.u = a.now; b.lc = { cb: rec.cb, cn: rec.cn };
  return { rec, bucket: b, typed, notice };
}

/** Everything recorded for one document, for the ledger rule. */
export function ledgerSum(buckets) {
  let s = 0;
  for (const b of buckets) { s += (b.n || 0) + (b.rb || 0); for (const ev of b.ev || []) if (ev.k !== 'existing') s += ev.w; }
  return s;
}

/**
 * If the last write of the previous session was only half saved, trust the bucket.
 * @param {any} rec @param {any[]} buckets every bucket of this document
 */
export function reconcile(rec, buckets) {
  let newest = null;
  for (const b of buckets) if (b.lc && (!newest || b.u > newest.u)) newest = b;
  if (newest && newest.u > rec.t) return { ...rec, cb: newest.lc.cb, cn: newest.lc.cn, t: newest.u };
  return rec;
}
