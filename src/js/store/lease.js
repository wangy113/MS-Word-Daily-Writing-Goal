// One panel per document may count. A panel holds a short lease in shared storage and
// renews it; if it stops (closed, crashed, hidden for long), another panel takes over.
const TTL = 10000;

export class Lease {
  constructor(store, paneId, now = () => Date.now()) { this.store = store; this.paneId = paneId; this.now = now; this.id = null; }
  key() { return 'lease:' + this.id; }
  /** @returns {boolean} true when this panel holds the lease for `id` */
  acquire(id) {
    if (this.id && this.id !== id) this.release();
    this.id = id;
    const cur = this.store.get(this.key(), null);
    const t = this.now();
    if (cur && cur.p !== this.paneId && t - cur.t < TTL && t >= cur.t - 1000) return false;
    this.store.set(this.key(), { p: this.paneId, t });
    const check = this.store.get(this.key(), null);
    return !!check && check.p === this.paneId;
  }
  /** Is the lease still ours? Checked before every credit. */
  mine() { if (!this.id) return false; const cur = this.store.get(this.key(), null); return !!cur && cur.p === this.paneId; }
  renew() { return this.id ? this.acquire(this.id) : false; }
  release() { if (this.id && this.mine()) this.store.remove(this.key()); this.id = null; }
}
