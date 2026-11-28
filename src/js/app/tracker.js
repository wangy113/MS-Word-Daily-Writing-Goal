// The controller for one panel: reads the document through the host, applies the counting
// rules from core/engine.js and saves the results. No DOM and no direct Office calls here.
import { dayKey, hourOf, addDays } from '../core/time.js';
import { identify, newRecord, openDocument, observe, reconcile } from '../core/engine.js';
import { dayStartAt, hashText, normalizeUrl, fileName, newId } from '../core/model.js';
import { targetFor, isWritingDay } from '../core/pacing.js';
import { startSprint, finishSprint, remaining } from '../core/sprint.js';
import { exportBackup, importBackup, mergeSnapshots, describe } from '../core/backup.js';
import { Lease } from '../store/lease.js';

const clamp = (v, lo, hi) => Math.min(hi, Math.max(lo, v));

export class Tracker {
  /** @param {{host: any, store: any, data: any, paneId: string, now?: () => number}} o */
  constructor(o) {
    this.host = o.host; this.store = o.store; this.data = o.data; this.paneId = o.paneId;
    this.now = o.now || (() => Date.now());
    this.lease = new Lease(o.store, o.paneId, this.now);
    this.listeners = new Set();
    this.rec = null; this.src = 'body';
    this.busy = false; this.again = false; this.seq = 0; this.lastMs = 0; this.lastEnd = 0; this.firstSignal = 0; this.timer = 0;
    this.localN = 0; this.remoteN = 0; this.eventsOn = false; this.fails = 0; this.skipNext = false; this.needNewGuid = false;
    this.lastUrl = null; this.clockAt = { wall: this.now(), mono: performance.now() };
    this.state = { status: 'starting', readOnly: false, count: /** @type {any} */ (null), askMarker: false, wiped: false, error: '',
      events: false, slowMs: 0, clockChanged: false, final: false };
  }

  on(fn) { this.listeners.add(fn); return () => this.listeners.delete(fn); }
  emit(what = 'change') { this.maintain(); for (const fn of this.listeners) { try { fn(what); } catch (e) { console.error(e); } } }
  snap() { return this.data.snap(); }
  today() {
    const set = this.snap().set, t = this.now();
    return dayKey(t, dayStartAt(set, dayKey(t, set.dayStart)));
  }
  dayOf(ms) { const set = this.snap().set; return dayKey(ms, dayStartAt(set, dayKey(ms, set.dayStart))); }

  /** Small upkeep done whenever something changes: remember today's target, apply a pending day-start. */
  maintain() {
    const snap = this.snap(), set = snap.set, today = this.today();
    if (set.dayStartNext && dayKey(this.now(), set.dayStart) >= set.dayStartNext.from) {
      const next = { ...set, dayStart: set.dayStartNext.v }; delete next.dayStartNext;
      this.data.saveSettings(next);
    }
    const g = snap.goal;
    this.data.saveTarget(today, g.mode === 'none' ? null : { t: targetFor(snap, today), rest: !isWritingDay(g, today) });
  }

  // ------------------------------------------------------------------ start-up
  async start() {
    this.data.ensureMeta(this.now());
    if (this.data.newerSchema) { this.state.status = 'stale'; this.emit(); return; }
    if (this.host.kind !== 'word') { this.state.status = 'manual'; this.emit(); return; }
    await this.openHere();
    this.eventsOn = await this.host.onChange((e) => {
      if (e.source === 'remote') this.remoteN++; else this.localN++;
      this.schedule();
    });
    this.state.events = this.eventsOn;
    this.safety = setInterval(() => this.recount(), 30000);
    this.beat = setInterval(() => this.heartbeat(), 3000);
    this.urlPoll = setInterval(() => this.checkUrl(), 20000);
    if (typeof document !== 'undefined') document.addEventListener('visibilitychange', () => { if (!document.hidden) this.recount(); });
    addEventListener('pagehide', () => this.stop());
    if (!this.eventsOn) this.pollLoop();
    this.emit();
  }
  stop() { clearInterval(this.safety); clearInterval(this.beat); clearInterval(this.urlPoll); clearTimeout(this.timer); clearTimeout(this.poller); this.lease.release(); }

  /** Without change events (older Word): look every few seconds, slowing down while nothing changes. */
  pollLoop(wait = 3000) {
    this.poller = setTimeout(async () => {
      const before = this.rec ? this.rec.t : 0;
      await this.recount();
      const changed = this.rec && this.rec.t !== before;
      this.pollLoop(changed ? 3000 : Math.min(15000, wait * 1.5));
    }, Math.max(wait, clamp(20 * this.lastMs, 0, 30000)));
  }

  pick(raw, src) {
    const set = this.snap().set;
    const useFinal = src === 'final' && raw.bodyFinal !== null;
    const notes = !set.notes ? null : useFinal && raw.notesFinal !== null ? raw.notesFinal : raw.notes;
    return { cb: useFinal ? raw.bodyFinal : raw.body, cn: notes === undefined ? null : notes };
  }

  async readFirst() {
    const raw = await this.host.count({ notes: this.snap().set.notes, final: !!this.host.sets.word14 });
    this.lastMs = raw.ms || 0;
    // A document with tracked changes: count the final text, so accepting edits changes nothing.
    this.src = raw.bodyFinal !== null && raw.bodyFinal !== raw.body ? 'final' : 'body';
    this.state.final = this.src === 'final';
    return this.pick(raw, this.src);
  }

  async openHere() {
    const st = this.state;
    st.readOnly = this.host.isReadOnly();
    let count;
    try { count = await this.readFirst(); } catch (e) {
      st.status = 'error'; st.error = String((e && (e.code || e.name)) || 'error'); this.fails++;
      this.timer = setTimeout(() => this.openHere().then(() => this.emit()), [2000, 5000, 15000, 60000][Math.min(3, this.fails - 1)]);
      this.emit(); return;
    }
    this.fails = 0; st.error = '';
    const marker = this.host.getMarker();
    const url = await this.host.getUrl();
    const props = await this.host.docProps();
    this.lastUrl = url;
    const snap = this.snap();
    st.wiped = !!marker.id && Object.keys(snap.docs).length === 0 && Object.keys(snap.days).length === 0;
    const ident = identify(snap.docs, { guid: marker.id, url, count });
    let rec = ident.id ? snap.docs[ident.id] : null;
    const u = url ? hashText(normalizeUrl(url)) : null;
    if (rec && u && rec.u !== u) rec = { ...rec, u, nm: fileName(url) };
    if (rec && marker.id && !rec.g) rec = { ...rec, g: marker.id };
    this.needNewGuid = ident.kind === 'copy' && !!marker.id;
    const fresh = rec ? null : newRecord({ url, guid: this.needNewGuid ? null : marker.id, count, src: this.src, now: this.now(), on: snap.set.autoInclude });
    const id = (rec || fresh).id;
    if (!this.lease.acquire(id)) {
      this.rec = rec || fresh; st.status = 'follower'; st.count = count; this.pendingOpen = true; this.emit(); return;
    }
    this.pendingOpen = false;
    this.applyOpen(rec, fresh, count, props);
  }

  applyOpen(rec, fresh, count, props) {
    const now = this.now(), today = this.today();
    if (rec) rec = reconcile(rec, this.data.bucketsOf(rec.id));
    const res = openDocument({ rec, fresh, count, src: this.src, now, day: today,
      lastSeenDay: rec ? this.dayOf(rec.t) : null, lastSavedDay: props && props.lastSaved ? this.dayOf(props.lastSaved) : null,
      getBucket: (d) => this.data.bucket(d, (rec || fresh).id) });
    for (const [d, b] of Object.entries(res.buckets)) this.data.saveBucket(d, res.rec.id, b);
    this.data.saveDoc(res.rec);
    this.rec = res.rec;
    this.state.count = count;
    this.state.status = res.rec.on ? 'tracking' : 'paused';
    this.clockAt = { wall: now, mono: performance.now() };
    this.emit('opened');
  }

  // ------------------------------------------------------------------ live counting
  /** After a change: wait for a pause of 1 s, at most 5 s, and never hammer a slow document. */
  schedule() {
    const now = performance.now();
    if (!this.firstSignal) this.firstSignal = now;
    const due = Math.min(now + 1000, this.firstSignal + 5000);
    const earliest = this.lastEnd + clamp(20 * this.lastMs, 0, 30000);
    clearTimeout(this.timer);
    this.timer = setTimeout(() => this.recount(), Math.max(0, Math.max(due, earliest) - now));
  }

  async recount() {
    if (this.host.kind !== 'word' || !this.rec || this.state.status === 'stale') return;
    if (this.busy) { this.again = true; return; }
    if (this.state.status === 'error' || this.pendingOpen) return;
    this.busy = true; this.firstSignal = 0;
    const mySeq = ++this.seq;
    const localN = this.localN, remoteN = this.remoteN;
    this.localN = 0; this.remoteN = 0;
    try {
      const raw = await this.host.count({ notes: this.snap().set.notes, final: this.src === 'final' });
      if (mySeq !== this.seq) return;                       // a newer read has replaced this one
      this.lastMs = raw.ms || 0; this.state.slowMs = this.lastMs > 400 ? this.lastMs : 0;
      this.fails = 0; this.state.error = '';
      if (!this.lease.mine()) { this.state.status = 'follower'; this.pendingOpen = true; this.emit(); return; }
      const count = this.pick(raw, this.src);
      const now = this.now();
      // If the PC clock jumped, treat the change like a reopening: nothing large slips through unlisted.
      const drift = Math.abs((now - this.clockAt.wall) - (performance.now() - this.clockAt.mono));
      this.clockAt = { wall: now, mono: performance.now() };
      if (drift > 120000) { this.state.clockChanged = true; this.applyOpen(this.rec, null, count, null); return; }
      const today = this.today();
      const othersOnly = this.skipNext || (this.eventsOn && remoteN > 0 && localN === 0);
      this.skipNext = false;
      const res = observe({ rec: this.rec, count, src: this.src, now, day: today, hour: hourOf(now), bucket: this.data.bucket(today, this.rec.id), othersOnly });
      this.state.count = count;
      if (res.bucket) {
        this.data.saveBucket(today, res.rec.id, res.bucket);
        this.data.saveDoc(res.rec);
        this.rec = res.rec;
        if (res.typed) { this.creditSprint(res.typed, now); this.maybeMark(); }
        this.emit(res.notice ? 'notice' : 'change');
      } else this.emit('tick');
    } catch (e) {
      this.localN += localN; this.remoteN += remoteN;
      this.fails++; this.state.error = String((e && (e.code || e.name)) || 'error');
      clearTimeout(this.timer);
      this.timer = setTimeout(() => this.recount(), [2000, 5000, 15000, 60000][Math.min(3, this.fails - 1)]);
      this.emit('tick');
    } finally {
      this.busy = false; this.lastEnd = performance.now();
      if (this.again) { this.again = false; this.schedule(); }
    }
  }

  heartbeat() {
    if (!this.rec) return;
    if (this.pendingOpen) {
      if (this.lease.acquire(this.rec.id)) this.openHere();
    } else if (!this.lease.renew()) { this.state.status = 'follower'; this.pendingOpen = true; this.emit(); }
  }

  /** First save and Save As change where the document lives. */
  async checkUrl() {
    if (!this.rec || this.pendingOpen || this.busy) return;
    const url = await this.host.getUrl();
    if (url === this.lastUrl) return;
    this.lastUrl = url;
    if (!url) return;
    const u = hashText(normalizeUrl(url));
    if (!this.rec.u) { this.rec = { ...this.rec, u, nm: fileName(url) }; this.data.saveDoc(this.rec); this.emit(); return; }
    if (this.rec.u === u) return;
    // Save As: the window now shows a different file. It becomes its own document, counted from here.
    const old = this.rec;
    const fresh = newRecord({ url, guid: null, count: { cb: old.cb, cn: old.cn }, src: this.src, now: this.now(), on: old.on });
    fresh.from = old.id;
    this.lease.release(); this.lease.acquire(fresh.id);
    this.data.saveDoc(fresh);
    this.rec = fresh; this.needNewGuid = !!old.g;
    this.maybeMark(true);
    this.emit();
  }

  // ------------------------------------------------------------------ the marker (only with consent)
  maybeMark(silent = false) {
    if (this.state.readOnly || !this.rec || (this.rec.g && !this.needNewGuid) || this.rec.mk === 0) return;
    const pref = this.snap().set.marker;
    if (pref === 'always') this.writeMarker();
    else if (pref === 'ask' && !silent) { this.state.askMarker = true; }
  }
  async writeMarker() {
    const guid = (globalThis.crypto && crypto.randomUUID) ? crypto.randomUUID() : newId() + newId();
    const ok = await this.host.setMarker(guid, true);
    if (ok && this.rec) { this.rec = { ...this.rec, g: guid, mk: 1 }; this.data.saveDoc(this.rec); this.needNewGuid = false; }
    this.state.askMarker = false; this.emit();
    return ok;
  }
  /** @param {'yes' | 'no' | 'always' | 'never'} answer */
  async answerMarker(answer) {
    this.state.askMarker = false;
    if (answer === 'always' || answer === 'never') this.setSettings({ marker: answer });
    if (answer === 'yes' || answer === 'always') return this.writeMarker();
    if (this.rec) { this.rec = { ...this.rec, mk: 0 }; this.data.saveDoc(this.rec); }
    this.emit();
    return false;
  }
  async removeMarker() {
    const ok = await this.host.removeMarker();
    if (ok && this.rec) { this.rec = { ...this.rec, g: null, mk: 0 }; this.data.saveDoc(this.rec); }
    this.emit();
    return ok;
  }
  hasMarker() { return !!(this.rec && this.rec.g && this.host.getMarker().id); }

  // ------------------------------------------------------------------ what the user can change
  setCounted(day, docId, evId, counted) { this.data.setOverride(day, docId, evId, counted); this.emit(); }
  addManual(day, words, note) { this.data.addManual(day, { i: newId(), t: this.now(), w: Math.round(words), note: (note || '').slice(0, 60) }); this.emit(); }
  removeManual(day, id) { this.data.removeManual(day, id); this.emit(); }
  setDocOn(on) {
    if (!this.rec) return;
    this.rec = { ...this.rec, on: !!on }; this.data.saveDoc(this.rec);
    if (this.state.status === 'tracking' || this.state.status === 'paused') this.state.status = on ? 'tracking' : 'paused';
    this.emit();
  }
  setGoal(goal) { this.data.saveGoal({ ...goal, rev: (this.snap().goal.rev || 0) + 1 }); this.emit(); }
  setSettings(patch) {
    const set = { ...this.snap().set };
    if (patch.dayStart !== undefined && patch.dayStart !== set.dayStart) {
      set.dayStartNext = { v: patch.dayStart, from: addDays(dayKey(this.now(), set.dayStart), 1) };
      patch = { ...patch }; delete patch.dayStart;
    }
    this.data.saveSettings({ ...set, ...patch });
    this.emit();
    if (patch.notes !== undefined) this.recount();
  }

  // ------------------------------------------------------------------ sprints
  sprint() {
    const sp = this.store.get('sp', null);
    if (!sp) return null;
    let words = 0;
    for (const k of this.store.keys('spc:' + sp.i + ':')) words += this.store.get(k, 0) || 0;
    return { ...sp, words, left: remaining(sp, this.now()) };
  }
  startSprint(minutes) { for (const k of this.store.keys('spc:')) this.store.remove(k); this.store.set('sp', startSprint(this.now(), minutes)); this.emit('sprint'); }
  creditSprint(typed, now) {
    const sp = this.store.get('sp', null);
    if (!sp || now < sp.t0 || now > sp.t0 + sp.dur || !this.rec) return;
    const k = 'spc:' + sp.i + ':' + this.rec.id;
    this.store.set(k, (this.store.get(k, 0) || 0) + typed);
  }
  /** Ends the running sprint (when time is up, or early when the user stops it). */
  endSprint(early = false) {
    const sp = this.sprint();
    if (!sp) return null;
    const entry = finishSprint(sp, Math.max(0, sp.words), this.now(), this.dayOf(sp.t0), early);
    const log = this.store.get('spl', []) || [];
    if (!log.some((s) => s.i === entry.i)) { log.push(entry); this.store.set('spl', log.slice(-500)); }
    this.store.remove('sp');
    for (const k of this.store.keys('spc:' + sp.i + ':')) this.store.remove(k);
    this.emit('sprintDone');
    return entry;
  }

  // ------------------------------------------------------------------ backup
  backupText() { return exportBackup(this.snap()); }
  async backupToDocument() {
    const snap = this.snap();
    const where = await this.host.writeDocument([
      'Writing Goal backup', 'Saved ' + new Date(this.now()).toLocaleString() + '. ' + describe(snap) + '.',
      'Keep this document somewhere safe. To restore: open it, click Writing Goal, then Settings > Backup > Restore from this document.',
      this.backupText()]);
    if (where === 'here') this.skipNext = true;
    this.data.markBackup(this.now()); this.emit();
    return where;
  }
  markBackedUp() { this.data.markBackup(this.now()); this.emit(); }
  /** @param {string} text @param {'keep' | 'replace'} settings */
  async restore(text, settings = 'keep') {
    const incoming = importBackup(text);
    const merged = mergeSnapshots(this.snap(), incoming, settings);
    this.data.writeSnapshot(merged);
    this.state.wiped = false;
    if (this.host.kind === 'word' && this.rec) {
      const mine = Object.values(merged.docs).find((r) => r.id === this.rec.id || (this.rec.g && r.g === this.rec.g) || (this.rec.u && r.u === this.rec.u));
      if (mine) { this.rec = { ...mine, cb: this.rec.cb, cn: this.rec.cn, src: this.rec.src, t: this.now() }; this.data.saveDoc(this.rec); this.lease.acquire(this.rec.id); }
    }
    this.emit();
    return describe(incoming);
  }
  async restoreFromDocument(settings = 'keep') { return this.restore(await this.host.readBodyText(), settings); }
}
