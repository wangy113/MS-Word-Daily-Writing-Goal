// Reads and writes the tracker's data as separate small entries, so two open panels
// never overwrite each other: each (day, document) entry has exactly one writer.
import { emptySnapshot, defaultSettings, defaultGoal, SCHEMA } from '../core/model.js';

export class Data {
  /** @param {import('./store.js').Store} store */
  constructor(store) {
    this.store = store;
    this.cache = null;
    store.onChange((key) => { if (key === null || !/^(lease|chk|spc|sp$)/.test(key)) this.cache = null; });
  }
  /** Everything, as one object. Cached until something changes. */
  snap() {
    if (this.cache) return this.cache;
    const st = this.store;
    const s = emptySnapshot();
    s.meta = { ...s.meta, ...st.get('meta', {}) };
    s.set = { ...defaultSettings(), ...st.get('set', {}) };
    s.goal = { ...defaultGoal(), ...st.get('goal', {}) };
    s.sprints = st.get('spl', []) || [];
    for (const k of st.keys()) {
      if (k.startsWith('doc:')) { const r = st.get(k); if (r && r.id) s.docs[r.id] = r; }
      else if (k.startsWith('d:')) { const day = k.slice(2, 12), id = k.slice(13); const b = st.get(k); if (b) (s.days[day] = s.days[day] || {})[id] = b; }
      else if (k.startsWith('x:')) { const x = st.get(k); if (x) s.extra[k.slice(2)] = { m: x.m || [], ov: x.ov || {} }; }
      else if (k.startsWith('tgt:')) { s.targets[k.slice(4)] = st.get(k); }
    }
    this.cache = s;
    return s;
  }
  get newerSchema() { return (this.store.get('meta', {}).schema || 0) > SCHEMA; }
  ensureMeta(now) { const m = this.store.get('meta', null); if (!m) this.store.set('meta', { schema: SCHEMA, created: now, backupAt: 0 }); return !m; }
  bucket(day, id) { return this.store.get('d:' + day + ':' + id, null); }
  bucketsOf(id) { return this.store.keys('d:').filter((k) => k.slice(13) === id).map((k) => this.store.get(k)).filter(Boolean); }
  saveBucket(day, id, b) { return this.store.set('d:' + day + ':' + id, b); }
  saveDoc(rec) { return this.store.set('doc:' + rec.id, rec); }
  saveSettings(set) { this.store.set('set', set); }
  saveGoal(goal) { this.store.set('goal', goal); }
  saveTarget(day, t) { const k = 'tgt:' + day; if (JSON.stringify(this.store.get(k, undefined)) !== JSON.stringify(t)) this.store.set(k, t); }
  extra(day) { const x = this.store.get('x:' + day, null) || {}; return { m: x.m || [], ov: x.ov || {} }; }
  saveExtra(day, x) { this.store.set('x:' + day, x); }
  setOverride(day, docId, evId, counted) { const x = this.extra(day); x.ov[docId + '/' + evId] = counted ? 1 : 0; this.saveExtra(day, x); }
  addManual(day, entry) { const x = this.extra(day); x.m.push(entry); this.saveExtra(day, x); }
  removeManual(day, id) { const x = this.extra(day); x.m = x.m.filter((m) => m.i !== id); this.saveExtra(day, x); }
  markBackup(now) { this.store.set('meta', { ...this.store.get('meta', { schema: SCHEMA, created: now }), backupAt: now }); }
  /** Replace stored data with a snapshot (used by restore). */
  writeSnapshot(s) {
    const st = this.store;
    for (const k of st.keys()) if (/^(doc:|d:|x:|tgt:)/.test(k)) st.remove(k);
    st.set('meta', { ...s.meta, schema: SCHEMA });
    st.set('set', s.set); st.set('goal', s.goal); st.set('spl', s.sprints || []);
    for (const r of Object.values(s.docs)) st.set('doc:' + r.id, r);
    for (const [day, bs] of Object.entries(s.days)) for (const [id, b] of Object.entries(bs)) st.set('d:' + day + ':' + id, b);
    for (const [day, x] of Object.entries(s.extra)) st.set('x:' + day, x);
    for (const [day, t] of Object.entries(s.targets)) st.set('tgt:' + day, t);
    this.cache = null;
  }
}
