// The only code that touches browser storage. Keys are namespaced "wg1:".
// Reads never throw: a damaged value is reported and treated as missing.
export const PREFIX = 'wg1:';

/** In-memory stand-in used by tests and when browser storage is blocked. */
export class MemoryStorage {
  constructor() { this.m = new Map(); }
  get length() { return this.m.size; }
  key(i) { return [...this.m.keys()][i] ?? null; }
  getItem(k) { return this.m.has(k) ? this.m.get(k) : null; }
  setItem(k, v) { this.m.set(k, String(v)); }
  removeItem(k) { this.m.delete(k); }
}

export class Store {
  /** @param {Storage | MemoryStorage | null} [backend] */
  constructor(backend) {
    this.problems = [];      // {key, why}
    this.persistent = true;
    this.full = false;
    this.listeners = new Set();
    if (backend === undefined) {
      try {
        backend = globalThis.localStorage;
        const probe = PREFIX + '__probe';
        backend.setItem(probe, '1'); backend.removeItem(probe);
      } catch { backend = null; }
    }
    if (!backend) { backend = new MemoryStorage(); this.persistent = false; }
    this.b = backend;
    if (typeof globalThis.addEventListener === 'function' && this.b === globalThis.localStorage) {
      globalThis.addEventListener('storage', (e) => {
        if (e.key === null || e.key.startsWith(PREFIX)) this.emit(e.key ? e.key.slice(PREFIX.length) : null);
      });
    }
  }
  emit(key) { for (const fn of this.listeners) { try { fn(key); } catch { /* listener errors never break storage */ } } }
  /** Called for changes made by other panels (and, via notify(), our own). */
  onChange(fn) { this.listeners.add(fn); return () => this.listeners.delete(fn); }

  get(key, fallback = null) {
    let raw;
    try { raw = this.b.getItem(PREFIX + key); } catch { return fallback; }
    if (raw === null || raw === undefined) return fallback;
    try { return JSON.parse(raw); } catch {
      this.problems.push({ key, why: 'unreadable' });
      return fallback;
    }
  }
  /** @returns {boolean} true if saved */
  set(key, value) {
    try { this.b.setItem(PREFIX + key, JSON.stringify(value)); this.full = false; this.emit(key); return true; } catch (e) {
      this.full = true; this.problems.push({ key, why: 'not saved: ' + (e && e.name) });
      return false;
    }
  }
  remove(key) { try { this.b.removeItem(PREFIX + key); this.emit(key); } catch { /* ignore */ } }
  /** All our keys (without the namespace) that start with `prefix`. */
  keys(prefix = '') {
    const out = [];
    try {
      for (let i = 0; i < this.b.length; i++) {
        const k = this.b.key(i);
        if (k && k.startsWith(PREFIX + prefix)) out.push(k.slice(PREFIX.length));
      }
    } catch { /* ignore */ }
    return out.sort();
  }
  /** Approximate characters used by our keys. */
  size() {
    let n = 0;
    for (const k of this.keys()) { try { n += k.length + (this.b.getItem(PREFIX + k) || '').length; } catch { /* ignore */ } }
    return n;
  }
}
