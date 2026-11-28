import test from 'node:test';
import assert from 'node:assert/strict';
import { identify, newRecord, openDocument, observe, ledgerSum, reconcile } from '../../src/js/core/engine.js';
import { BIG, emptySnapshot, dayTotal } from '../../src/js/core/model.js';
import { exportBackup, importBackup, mergeSnapshots } from '../../src/js/core/backup.js';

const c = (cb, cn = null) => ({ cb, cn });
const DAY = '2026-11-28';
function world() {
  const buckets = {};   // day -> bucket (one document)
  return { buckets, get: (d) => buckets[d] || null, apply(res) { for (const [d, b] of Object.entries(res.buckets || {})) buckets[d] = b; if (res.bucket) buckets[res.day || DAY] = res.bucket; } };
}

test('first sight: existing words are listed but not counted', () => {
  const w = world();
  const fresh = newRecord({ url: 'C:\\a\\Draft.docx', guid: null, count: c(1200), src: 'body', now: 1, on: true });
  const r = openDocument({ rec: null, fresh, count: c(1200), src: 'body', now: 1, day: DAY, lastSeenDay: null, lastSavedDay: null, getBucket: w.get });
  assert.equal(r.notices[0].kind, 'existing');
  assert.equal(r.buckets[DAY].ev[0].c, 0);
  assert.equal(r.rec.nm, 'Draft.docx');
  const empty = openDocument({ rec: null, fresh: newRecord({ url: null, guid: null, count: c(0), src: 'body', now: 1 }), count: c(0), src: 'body', now: 1, day: DAY, lastSeenDay: null, lastSavedDay: null, getBucket: w.get });
  assert.deepEqual(empty.notices, []);
});

test('typing, a big paste and a big delete', () => {
  let rec = newRecord({ url: 'x', guid: null, count: c(100), src: 'body', now: 1 });
  let r = observe({ rec, count: c(112), src: 'body', now: 2, day: DAY, hour: 9, bucket: null });
  assert.equal(r.bucket.n, 12); assert.equal(r.typed, 12); assert.equal(r.bucket.h['9'], 12);
  r = observe({ rec: r.rec, count: c(112 + BIG + 1), src: 'body', now: 3, day: DAY, hour: 9, bucket: r.bucket });
  assert.equal(r.notice.kind, 'paste'); assert.equal(r.notice.ev.c, 1); assert.equal(r.typed, 0);
  r = observe({ rec: r.rec, count: c(50), src: 'body', now: 4, day: DAY, hour: 9, bucket: r.bucket });
  assert.equal(r.notice.kind, 'cut'); assert.equal(r.notice.ev.c, 0);
  r = observe({ rec: r.rec, count: c(45), src: 'body', now: 5, day: DAY, hour: 10, bucket: r.bucket });
  assert.equal(r.bucket.n, 7);
  assert.equal(rec.c0 + ledgerSum([r.bucket]), 45);
});

test('co-author only, excluded document, and a change of counting method are never credited', () => {
  const rec = newRecord({ url: 'x', guid: null, count: c(100, 10), src: 'body', now: 1 });
  let r = observe({ rec, count: c(140, 10), src: 'body', now: 2, day: DAY, hour: 9, bucket: null, othersOnly: true });
  assert.equal(r.bucket.n, 0); assert.equal(r.bucket.rb, 40);
  r = observe({ rec: { ...rec, on: false }, count: c(130, 10), src: 'body', now: 2, day: DAY, hour: 9, bucket: null });
  assert.equal(r.bucket.rb, 30);
  r = observe({ rec, count: c(90, 10), src: 'final', now: 2, day: DAY, hour: 9, bucket: null });
  assert.equal(r.bucket.n, 0); assert.equal(r.bucket.rb, -10); assert.equal(r.rec.src, 'final');
  // notes unavailable this time: body change still credited, notes difference set aside
  r = observe({ rec, count: c(105, null), src: 'body', now: 2, day: DAY, hour: 9, bucket: null });
  assert.equal(r.bucket.n, 5); assert.equal(r.bucket.rb, -10);
});

test('growth while closed goes to the day it was last saved; shrinkage is not subtracted; small tails just count', () => {
  const w = world();
  const rec = { ...newRecord({ url: 'x', guid: null, count: c(1000), src: 'body', now: 1 }) };
  let r = openDocument({ rec, fresh: null, count: c(1400), src: 'body', now: 9, day: DAY, lastSeenDay: '2026-11-25', lastSavedDay: '2026-11-26', getBucket: w.get });
  assert.equal(r.notices[0].day, '2026-11-26'); assert.equal(r.buckets['2026-11-26'].ev[0].c, 1);
  r = openDocument({ rec, fresh: null, count: c(1400), src: 'body', now: 9, day: DAY, lastSeenDay: '2026-11-25', lastSavedDay: null, getBucket: w.get });
  assert.equal(r.notices[0].day, DAY);
  r = openDocument({ rec, fresh: null, count: c(1400), src: 'body', now: 9, day: DAY, lastSeenDay: DAY, lastSavedDay: DAY, getBucket: w.get });
  assert.equal(r.notices[0].day, DAY);
  r = openDocument({ rec, fresh: null, count: c(500), src: 'body', now: 9, day: DAY, lastSeenDay: '2026-11-25', lastSavedDay: '2026-11-26', getBucket: w.get });
  assert.equal(r.notices[0].ev.c, 0); assert.equal(r.notices[0].day, DAY);
  r = openDocument({ rec, fresh: null, count: c(1030), src: 'body', now: 9, day: DAY, lastSeenDay: '2026-11-25', lastSavedDay: '2026-11-26', getBucket: w.get });
  assert.equal(r.buckets[DAY].n, 30); assert.deepEqual(r.notices, []);
  // an existing bucket for that day is extended, not replaced
  w.buckets['2026-11-26'] = { n: 77, ev: [], h: {}, rb: 0, u: 1, lc: null };
  r = openDocument({ rec, fresh: null, count: c(1400), src: 'body', now: 9, day: DAY, lastSeenDay: '2026-11-25', lastSavedDay: '2026-11-26', getBucket: w.get });
  assert.equal(r.buckets['2026-11-26'].n, 77);
});

test('identity: same, renamed, copy, new', () => {
  const rec = { ...newRecord({ url: 'C:\\a\\One.docx', guid: 'g1', count: c(500), src: 'body', now: 1 }) };
  const docs = { [rec.id]: rec };
  assert.equal(identify(docs, { guid: 'g1', url: 'C:\\a\\One.docx', count: c(650) }).kind, 'same');
  assert.equal(identify(docs, { guid: 'g1', url: 'c:/A/one.docx', count: c(650) }).kind, 'same');
  assert.equal(identify(docs, { guid: 'g1', url: 'C:\\a\\Renamed.docx', count: c(500) }).kind, 'renamed');
  assert.equal(identify(docs, { guid: 'g1', url: 'C:\\a\\Copy.docx', count: c(900) }).kind, 'copy');
  assert.equal(identify(docs, { guid: 'g1', url: null, count: c(900) }).kind, 'same');
  assert.equal(identify(docs, { guid: null, url: 'C:\\a\\Other.docx', count: c(1) }).kind, 'new');
  const plain = { ...newRecord({ url: 'C:\\a\\Plain.docx', guid: null, count: c(5), src: 'body', now: 1 }) };
  assert.equal(identify({ [plain.id]: plain }, { guid: null, url: 'C:\\a\\Plain.docx', count: c(9) }).kind, 'same');
});

test('half-saved last write: the bucket is trusted', () => {
  const rec = { id: 'a', cb: 100, cn: null, t: 5 };
  assert.equal(reconcile(rec, [{ u: 9, lc: { cb: 130, cn: null } }, { u: 3, lc: { cb: 90, cn: null } }]).cb, 130);
  assert.equal(reconcile(rec, [{ u: 4, lc: { cb: 90, cn: null } }]).cb, 100);
});

test('ledger rule holds through random typing, pastes, deletes, closing, crashes and day changes', () => {
  let seed = 12345;
  const rnd = () => { seed = (seed * 1103515245 + 12345) & 0x7fffffff; return seed / 0x7fffffff; };
  for (let run = 0; run < 60; run++) {
    const w = world();
    let actual = Math.floor(rnd() * 3000), now = 1000, dayN = 0;
    const day = () => '2026-12-' + String(1 + dayN).padStart(2, '0');
    let saved = { rec: null }, live = null;
    const open = () => {
      const stored = saved.rec ? reconcile(saved.rec, Object.values(w.buckets)) : null;
      const r = openDocument({ rec: stored, fresh: stored ? null : newRecord({ url: 'x', guid: null, count: c(actual), src: 'body', now }), count: c(actual), src: 'body', now, day: day(),
        lastSeenDay: stored ? day() : null, lastSavedDay: rnd() < 0.5 && dayN > 0 ? '2026-12-' + String(dayN).padStart(2, '0') : null, getBucket: w.get });
      for (const [d, b] of Object.entries(r.buckets)) w.buckets[d] = b;
      live = r.rec; saved.rec = r.rec;
    };
    open();
    for (let step = 0; step < 80; step++) {
      now += 1000;
      const p = rnd();
      if (p < 0.5) actual += Math.floor(rnd() * 20);
      else if (p < 0.6) actual = Math.max(0, actual - Math.floor(rnd() * 15));
      else if (p < 0.7) actual += 100 + Math.floor(rnd() * 900);
      else if (p < 0.78) actual = Math.max(0, actual - 100 - Math.floor(rnd() * 500));
      else if (p < 0.84) { dayN = Math.min(27, dayN + 1); }
      else if (p < 0.92) { actual += Math.floor(rnd() * 400) - 100; actual = Math.max(0, actual); open(); continue; }  // closed, edited, reopened
      const r = observe({ rec: live, count: c(actual), src: 'body', now, day: day(), hour: 9, bucket: w.get(day()) });
      if (r.bucket) {
        const crash = rnd();
        if (crash < 0.04) { live = saved.rec; open(); continue; }                 // nothing saved, panel reopened
        w.buckets[day()] = r.bucket;
        if (crash < 0.08) { live = saved.rec; open(); continue; }                 // bucket saved, record not
        saved.rec = r.rec; live = r.rec;
      }
      assert.equal(live.c0 + ledgerSum(Object.values(w.buckets)), actual, `run ${run} step ${step}`);
    }
  }
});

test('backup: round trip, restoring twice changes nothing, newer data wins, settings kept unless asked', () => {
  const a = emptySnapshot();
  a.meta.created = 5; a.goal.mode = 'fixed';
  a.docs.d1 = { id: 'd1', g: 'g1', u: 'u1', nm: 'One.docx', cb: 100, cn: null, t: 10 };
  a.days['2026-11-20'] = { d1: { n: 300, ev: [{ i: 'e', t: 1, w: 500, k: 'paste', c: 1 }], h: {}, rb: 0, u: 10 } };
  a.extra['2026-11-20'] = { m: [{ i: 'm1', t: 2, w: 40 }], ov: { 'd1/e': 0 } };
  a.sprints.push({ i: 's1', t0: 1, ms: 60000, w: 30 });
  const text = 'Some heading\n' + exportBackup(a) + '\nfooter';
  assert.ok(!/\s/.test(exportBackup(a)));
  const back = importBackup(text);
  assert.deepEqual(back.days, a.days);
  assert.throws(() => importBackup('nothing here'), /No Writing Goal backup/);
  assert.throws(() => importBackup('WG-BACKUP-1:AAAA:END'), /damaged|not a Writing Goal/);

  // live data moved on after the backup; the same document has a different local id
  const live = emptySnapshot();
  live.goal.mode = 'deadline';
  live.docs.zz = { id: 'zz', g: 'g1', u: 'u1', nm: 'One.docx', cb: 250, cn: null, t: 99 };
  live.days['2026-11-20'] = { zz: { n: 320, ev: [], h: {}, rb: 0, u: 50 } };
  live.days['2026-11-21'] = { zz: { n: 150, ev: [], h: {}, rb: 0, u: 99 } };
  const once = mergeSnapshots(live, back);
  const twice = mergeSnapshots(once, back);
  assert.deepEqual(twice, once);
  assert.equal(Object.keys(once.docs).length, 1);
  assert.equal(once.docs.zz.cb, 250, 'newer record kept');
  assert.equal(once.days['2026-11-20'].zz.n, 320, 'newer bucket kept');
  assert.equal(once.goal.mode, 'deadline');
  assert.equal(dayTotal(once, '2026-11-20'), 360);
  assert.equal(once.sprints.length, 1);
  assert.equal(mergeSnapshots(live, back, 'replace').goal.mode, 'fixed');
  // restore onto nothing (after a wipe)
  const fresh = mergeSnapshots(emptySnapshot(), back);
  assert.equal(dayTotal(fresh, '2026-11-20'), 340, '300 typed + 40 by hand; the paste was excluded by the user');
});
