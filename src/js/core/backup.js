// Backup and restore. Pure: works on snapshots, never on storage.
import { SCHEMA, emptySnapshot } from './model.js';

const START = 'WG-BACKUP-1:', END = ':END';

function toBase64(str) {
  const bytes = new TextEncoder().encode(str);
  let bin = '';
  for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return btoa(bin);
}
function fromBase64(b64) {
  const bin = atob(b64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  return new TextDecoder().decode(bytes);
}

/** One line of text holding everything. Contains no spaces, so it adds one "word" to a document. */
export function exportBackup(snap) { return START + toBase64(JSON.stringify(snap)) + END; }

/** Finds and reads a backup anywhere in `text`. Throws a plain message if there is none or it is damaged. */
export function importBackup(text) {
  const m = /WG-BACKUP-1:([A-Za-z0-9+/=\s]+?):END/.exec(text || '');
  if (!m) throw new Error('No Writing Goal backup was found in that text.');
  let snap;
  try { snap = JSON.parse(fromBase64(m[1].replace(/\s+/g, ''))); } catch { throw new Error('The backup is damaged and cannot be read.'); }
  if (!snap || typeof snap !== 'object' || !snap.meta || typeof snap.days !== 'object') throw new Error('That is not a Writing Goal backup.');
  if (snap.meta.schema > SCHEMA) throw new Error('This backup was made by a newer version of Writing Goal. Reload the panel and try again.');
  return { ...emptySnapshot(), ...snap };
}

/**
 * Combines two snapshots. For every entry the newer one wins, so restoring the same
 * backup twice, or restoring onto newer data, never doubles anything.
 * @param {'keep' | 'replace'} settings keep the current goal and settings, or take the backup's
 */
export function mergeSnapshots(current, incoming, settings = 'keep') {
  const out = JSON.parse(JSON.stringify(current));
  const inc = JSON.parse(JSON.stringify(incoming));
  // Documents: match by id, else by marker, else by location; the newer record wins.
  const idMap = {};
  for (const [id, rec] of Object.entries(inc.docs || {})) {
    const here = out.docs[id] || Object.values(out.docs).find((r) => (rec.g && r.g === rec.g) || (rec.u && r.u === rec.u && !r.g && !rec.g));
    if (here) { idMap[id] = here.id; if ((rec.t || 0) > (here.t || 0)) out.docs[here.id] = { ...rec, id: here.id }; }
    else { idMap[id] = id; out.docs[id] = rec; }
  }
  for (const [day, buckets] of Object.entries(inc.days || {})) {
    out.days[day] = out.days[day] || {};
    for (const [id, b] of Object.entries(buckets)) {
      const to = idMap[id] || id;
      const have = out.days[day][to];
      // A bucket that only says "this document already had words" (written after a wipe) never beats real history.
      const trivial = (x) => !x.n && !x.rb && (x.ev || []).every((e) => e.k === 'existing');
      if (!have || (trivial(have) && !trivial(b)) || (!trivial(b) && (b.u || 0) > (have.u || 0))) out.days[day][to] = b;
    }
  }
  for (const [day, x] of Object.entries(inc.extra || {})) {
    const have = out.extra[day] || (out.extra[day] = { m: [], ov: {} });
    have.m = have.m || []; have.ov = have.ov || {};
    for (const m of x.m || []) if (!have.m.some((h) => h.i === m.i)) have.m.push(m);
    for (const [k, v] of Object.entries(x.ov || {})) {
      const [id, ev] = k.split('/');
      const key = (idMap[id] || id) + '/' + ev;
      if (have.ov[key] === undefined) have.ov[key] = v;
    }
  }
  for (const [day, t] of Object.entries(inc.targets || {})) if (out.targets[day] === undefined) out.targets[day] = t;
  const seen = new Set(out.sprints.map((s) => s.i));
  for (const s of inc.sprints || []) if (!seen.has(s.i)) out.sprints.push(s);
  out.sprints.sort((a, b) => a.t0 - b.t0);
  if (settings === 'replace') { out.set = { ...out.set, ...inc.set }; out.goal = { ...inc.goal, rev: Math.max(out.goal.rev || 0, inc.goal.rev || 0) + 1 }; }
  out.meta.created = Math.min(out.meta.created || Infinity, inc.meta.created || Infinity);
  if (!Number.isFinite(out.meta.created)) out.meta.created = 0;
  return out;
}

/** A short human summary of a snapshot, for the top of a backup document. */
export function describe(snap) {
  const days = Object.keys(snap.days).length;
  return days + (days === 1 ? ' day' : ' days') + ' of history, ' + Object.keys(snap.docs).length + ' documents';
}
