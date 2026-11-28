// "Check my setup": measures how this Word really behaves and builds a numbers-only report.
// Nothing here reads or reports document text or file names.
import { h, clear, fmt, signed } from './dom.js';

const violations = [];
if (typeof document !== 'undefined') {
  document.addEventListener('securitypolicyviolation', (e) => {
    let where = 'inline';
    try { where = new URL(e.blockedURI).host || e.blockedURI; } catch { where = String(e.blockedURI || 'inline').slice(0, 30); }
    violations.push(e.violatedDirective + ' ' + where);
  });
}

/**
 * @param {HTMLElement} root
 * @param {{host: any, store: any, build: string, paneId: string}} app
 */
export function mountCheck(root, app) {
  const { host, store, build, paneId } = app;
  const inWord = host.kind === 'word';
  const r = {
    counts: /** @type {any} */ (null), live: /** @type {any} */ (null),
    events: { local: 0, remote: 0, selection: 0, registered: /** @type {boolean | null} */ (null), last: 0 },
    statusBar: /** @type {number | null} */ (null),
    storage: { ok: false, persistent: store.persistent, runs: 0, firstSeen: 0, restartOk: /** @type {boolean | null} */ (null) },
    panes: 1, dialog: /** @type {any} */ ({ tried: false }), sound: /** @type {string} */ ('not tried'),
    marker: /** @type {any} */ ({ tried: false }), urlKind: 'unknown', readOnly: false, recounts: 0,
  };

  // ---- storage: does it keep data between sessions? ----
  const first = store.get('chk:first', null);
  const now = Date.now();
  if (!first) store.set('chk:first', now);
  r.storage.firstSeen = first || now;
  r.storage.runs = (store.get('chk:runs', 0) || 0) + 1;
  r.storage.ok = store.set('chk:runs', r.storage.runs);
  r.storage.restartOk = r.storage.runs > 1 ? true : null;

  // ---- other open panels: each one leaves a heartbeat in shared storage ----
  const beat = () => store.set('chk:pane:' + paneId, Date.now());
  const countPanes = () => {
    const t = Date.now();
    let n = 0;
    for (const k of store.keys('chk:pane:')) {
      const seen = store.get(k, 0);
      if (t - seen < 7000) n++; else if (t - seen > 60000) store.remove(k);
    }
    r.panes = Math.max(1, n);
  };
  beat();
  const beatTimer = setInterval(() => { beat(); countPanes(); paint(); }, 2500);
  addEventListener('pagehide', () => { clearInterval(beatTimer); store.remove('chk:pane:' + paneId); });

  // ---- live count and change events ----
  let timer = 0;
  async function recount() {
    try {
      r.live = await host.count({ notes: true, final: false });
      r.recounts++;
      r.counts = await host.probe();
    } catch (e) { r.live = { error: String((e && (e.code || e.name)) || 'error') }; }
    paint();
  }
  const schedule = () => { clearTimeout(timer); timer = setTimeout(recount, 1000); };
  host.onChange((e) => { r.events[e.source === 'remote' ? 'remote' : 'local']++; r.events.last = Date.now(); schedule(); paint(); })
    .then((ok) => { r.events.registered = ok; paint(); });
  host.onSelection(() => { r.events.selection++; });
  const safety = setInterval(recount, 30000);
  addEventListener('pagehide', () => clearInterval(safety));

  async function fullProbe() {
    r.counts = await host.probe();
    const url = await host.getUrl();
    r.urlKind = !url ? 'unsaved' : /^https?:/i.test(url) ? 'cloud' : /^standalone:/.test(url) ? 'browser' : 'local';
    r.readOnly = host.isReadOnly();
    paint();
  }

  // ---- tests the user starts ----
  async function testDialog() {
    r.dialog = { tried: true, opened: false };
    paint();
    let handle = null;
    const res = await host.openDialog('dashboard.html?check=1', (msg) => {
      try {
        const m = JSON.parse(msg);
        if (m.type === 'check') { r.dialog.seesStorage = !!m.sees; r.dialog.messageUp = true; if (handle && handle.send) r.dialog.sent = handle.send(JSON.stringify({ type: 'ping' })); }
        if (m.type === 'pong') { r.dialog.messageDown = true; }
        if (m.type === 'close' && handle && handle.close) handle.close();
      } catch { /* ignore */ }
      paint();
    }, { height: 45, width: 35 });
    handle = res;
    r.dialog.opened = !!res.ok;
    if (!res.ok) r.dialog.code = res.code;
    paint();
  }

  function testSound() {
    try {
      const Ctx = window.AudioContext || /** @type {any} */ (window).webkitAudioContext;
      const ctx = new Ctx();
      const o = ctx.createOscillator(), g = ctx.createGain();
      o.frequency.value = 660; g.gain.setValueAtTime(0.0001, ctx.currentTime);
      g.gain.exponentialRampToValueAtTime(0.2, ctx.currentTime + 0.02);
      g.gain.exponentialRampToValueAtTime(0.0001, ctx.currentTime + 0.5);
      o.connect(g).connect(ctx.destination); o.start(); o.stop(ctx.currentTime + 0.55);
      r.sound = 'played (' + ctx.state + ')';
    } catch (e) { r.sound = 'failed: ' + String((e && e.name) || e); }
    paint();
  }

  async function testMarker() {
    r.marker = { tried: true };
    const before = await host.docProps();
    const ok = await host.setMarker('check-' + paneId, false);
    const after = await host.docProps();
    const readBack = host.getMarker().id === 'check-' + paneId;
    const removed = await host.removeMarker();
    r.marker = { tried: true, ok, readBack, removed, savedBefore: before.saved, savedAfter: after.saved };
    paint();
  }

  // ---- report ----
  function report() {
    const i = host.info();
    const yn = (v) => (v === true ? 'yes' : v === false ? 'no' : 'unknown');
    const c = r.counts || {};
    const live = r.live || {};
    const lines = [
      'Writing Goal check - build ' + build + ' - ' + new Date().toISOString().slice(0, 16),
      'mode=' + host.kind + (host.reason ? '(' + host.reason + ')' : '') + ' host=' + i.host + ' platform=' + i.platform + ' version=' + i.version,
      'sets ' + Object.entries(host.sets).map(([k, v]) => k + '=' + (v ? 'Y' : 'N')).join(' '),
      'count.body words=' + (c.body ? c.body.words : 'n/a') + ' dashSplit=' + (c.body ? c.body.dashSplit : 'n/a') + ' chars=' + (c.body ? c.body.chars : 'n/a') + ' ms=' + (c.body ? c.body.ms : 'n/a') + (c.bodyError ? ' error=' + c.bodyError : ''),
      'count.final words=' + (c.final ? c.final.words : 'n/a'),
      'count.notes words=' + (c.notes ? c.notes.words : 'n/a') + ' ms=' + (c.notes ? c.notes.ms : 'n/a') + (c.notesError ? ' error=' + c.notesError : ''),
      'live body=' + (live.body ?? 'n/a') + ' notes=' + (live.notes ?? 'n/a') + ' ms=' + (live.ms !== undefined ? Math.round(live.ms) : 'n/a') + ' recounts=' + r.recounts + (live.error ? ' error=' + live.error : ''),
      'statusbar=' + (r.statusBar ?? 'not entered') + (r.statusBar !== null && live.body !== undefined ? ' diffBody=' + (live.body - r.statusBar) + ' diffBodyPlusNotes=' + (live.body + (live.notes || 0) - r.statusBar) : ''),
      'events registered=' + yn(r.events.registered) + ' local=' + r.events.local + ' remote=' + r.events.remote + ' selection=' + r.events.selection,
      'storage saved=' + yn(r.storage.ok) + ' persistent=' + yn(r.storage.persistent) + ' runs=' + r.storage.runs + ' keptAfterRestart=' + yn(r.storage.restartOk) + ' chars=' + store.size(),
      'panels seen=' + r.panes,
      'popout tried=' + yn(r.dialog.tried) + ' opened=' + yn(r.dialog.opened) + (r.dialog.code !== undefined ? ' code=' + r.dialog.code : '') + ' seesStorage=' + yn(r.dialog.seesStorage) + ' msgUp=' + yn(r.dialog.messageUp) + ' msgDown=' + yn(r.dialog.messageDown),
      'sound=' + r.sound,
      'marker tried=' + yn(r.marker.tried) + (r.marker.tried ? ' saved=' + yn(r.marker.ok) + ' readBack=' + yn(r.marker.readBack) + ' removed=' + yn(r.marker.removed) + ' docSavedBefore=' + yn(r.marker.savedBefore) + ' docSavedAfter=' + yn(r.marker.savedAfter) : ''),
      'document location=' + r.urlKind + ' readOnly=' + yn(r.readOnly),
      'policy violations=' + violations.length + (violations.length ? ' [' + [...new Set(violations)].slice(0, 5).join('; ') + ']' : ''),
      'screen=' + innerWidth + 'x' + innerHeight + ' dark=' + yn(host.isDark()) + ' problems=' + store.problems.length,
    ];
    return lines.join('\n');
  }

  // ---- drawing ----
  const el = {
    live: h('div', { class: 'check-live' }), steps: h('div'), report: /** @type {HTMLTextAreaElement} */ (h('textarea', { class: 'report', readonly: true, rows: 9, 'aria-label': 'Report text' })),
    copied: h('span', { class: 'quiet', role: 'status' }),
  };
  const statusInput = /** @type {HTMLInputElement} */ (h('input', { type: 'number', min: '0', inputmode: 'numeric', id: 'chk-status', class: 'field', placeholder: 'e.g. 1532',
    oninput: () => { const v = parseInt(statusInput.value, 10); r.statusBar = Number.isFinite(v) ? v : null; paint(); } }));

  function row(state, title, detail, action) {
    return h('li', { class: 'check-row is-' + state },
      h('span', { class: 'check-mark', 'aria-hidden': 'true', text: state === 'ok' ? '\u{2713}' : state === 'bad' ? '!' : '\u{2022}' }),
      h('div', { class: 'check-body' }, h('strong', { text: title }), h('span', { class: 'quiet', text: detail }), action || null));
  }
  const btn = (label, fn) => h('button', { type: 'button', class: 'btn small', onclick: fn, text: label });

  function paint() {
    const live = r.live;
    clear(el.live);
    if (!inWord) {
      el.live.append(h('p', { class: 'note', text: 'This page is open in a browser, not inside Word, so there is no document to read. Open it from the Writing Goal button in Word to run the check.' }));
    } else if (!live) {
      el.live.append(h('p', { class: 'quiet', text: 'Reading your document\u{2026}' }));
    } else if (live.error) {
      el.live.append(h('p', { class: 'note is-bad', text: 'Word did not let the tracker read this document (' + live.error + '). If the yellow "Protected View" bar is showing, choose Enable Editing and try again.' }),
        btn('Try again', recount));
    } else {
      const total = live.body + (live.notes || 0);
      el.live.append(
        h('div', { class: 'figure' }, h('span', { class: 'figure-n', text: fmt(total) }), h('span', { class: 'figure-l', text: 'words in this document' })),
        h('p', { class: 'quiet', text: fmt(live.body) + ' in the main text' + (live.notes !== null ? ', ' + fmt(live.notes) + ' in footnotes and endnotes' : '') + '. Type a few words: this number should follow within a couple of seconds.' }));
      if (r.statusBar !== null) {
        const d = total - r.statusBar;
        el.live.append(h('p', { class: 'note ' + (Math.abs(d) <= Math.max(3, r.statusBar * 0.01) ? 'is-ok' : ''), text: d === 0 ? 'Exactly the same as Word.' : 'Tracker ' + signed(d) + ' compared with Word (' + (r.statusBar ? (Math.abs(d) / r.statusBar * 100).toFixed(1) : '0') + '%).' }));
      }
    }

    clear(el.steps);
    const list = h('ul', { class: 'check-list' });
    if (inWord) {
      list.append(
        row(r.events.registered === false ? 'bad' : r.events.local > 0 ? 'ok' : 'wait', 'Word tells the tracker when you type',
          r.events.registered === false ? 'Not available in this Word. The tracker will re-read the document every few seconds instead.'
            : r.events.local > 0 ? r.events.local + (r.events.local === 1 ? ' change' : ' changes') + ' noticed so far.' : 'Waiting for you to type something in the document.'),
        row(r.storage.ok && r.storage.persistent ? (r.storage.restartOk ? 'ok' : 'wait') : 'bad', 'Your numbers are kept on this PC',
          !r.storage.ok || !r.storage.persistent ? 'Storage is blocked here, so history would be lost when Word closes.'
            : r.storage.restartOk ? 'Still here after ' + r.storage.runs + ' openings.' : 'Saved. Close Word completely, open it again and return here to confirm it stays.'),
        row(r.panes > 1 ? 'ok' : 'wait', 'Two documents add up', r.panes > 1 ? r.panes + ' open panels can see each other.' : 'Open a second document and click Writing Goal there too. Then look back here.'),
        row(r.dialog.tried ? (r.dialog.opened && r.dialog.seesStorage ? 'ok' : r.dialog.opened ? 'wait' : 'bad') : 'wait', 'The dashboard window can open',
          !r.dialog.tried ? 'Opens a small window for a moment.' : !r.dialog.opened ? 'Word did not open the window (code ' + r.dialog.code + ').'
            : r.dialog.seesStorage ? 'Opened and can read your numbers.' : r.dialog.messageUp ? 'Opened, but it cannot read the saved numbers directly. The tracker will pass them across instead.' : 'Opened. Waiting for it to answer\u{2026}',
          btn(r.dialog.tried ? 'Test again' : 'Test the window', testDialog)),
        row(r.sound.startsWith('played') ? 'ok' : r.sound.startsWith('failed') ? 'bad' : 'wait', 'The sprint chime can play',
          r.sound.startsWith('played') ? 'A short tone was sent to your speakers. If you heard nothing, check your volume.' : r.sound.startsWith('failed') ? 'Sound is blocked here; sprints will use a visual signal only.' : 'Plays one short tone.',
          btn('Play the tone', testSound)),
        row(r.marker.tried ? (r.marker.ok && r.marker.readBack ? 'ok' : 'bad') : 'wait', 'Optional: the reopen marker',
          !r.marker.tried ? 'Saves a tiny invisible marker in this document and removes it again, to see how Word reacts. Use a scratch document, not real work.'
            : r.marker.ok ? 'Saved and removed. Word marked the document as changed: ' + (r.marker.savedAfter === false ? 'yes' : r.marker.savedAfter === true ? 'no' : 'unknown') + '.' : 'Word refused to save the marker (the document may be read-only).',
          btn(r.marker.tried ? 'Test again' : 'Test on this document', testMarker)));
    }
    el.steps.append(list);
    el.report.value = report();
  }

  async function copy() {
    const text = report();
    el.report.value = text;
    let ok = false;
    try { await navigator.clipboard.writeText(text); ok = true; } catch {
      try { el.report.focus(); el.report.select(); ok = document.execCommand('copy'); } catch { ok = false; }
    }
    el.copied.textContent = ok ? 'Copied. Paste it into your chat with Claude.' : 'Could not copy automatically. Click in the box, press Ctrl+A then Ctrl+C.';
  }

  clear(root).append(
    h('section', { class: 'card' },
      h('h2', { text: 'Check my setup' }),
      h('p', { class: 'lede', text: inWord ? 'This compares the tracker with your Word. It reads numbers only, never your text.' : 'Browser mode' }),
      el.live,
      inWord ? h('div', { class: 'field-row' },
        h('label', { for: 'chk-status', text: 'Word\u{2019}s status bar says' }), statusInput,
        h('p', { class: 'quiet', text: 'Look at the bottom-left of the Word window (\u{201C}1,532 words\u{201D}) and type that number.' })) : null,
      inWord ? btn('Recount now', () => { recount(); fullProbe(); }) : null),
    h('section', { class: 'card' }, h('h3', { text: 'Five quick checks' }), el.steps),
    h('section', { class: 'card' },
      h('h3', { text: 'Send the result' }),
      h('p', { class: 'quiet', text: 'The report below contains numbers and yes/no answers only.' }),
      el.report,
      h('div', { class: 'actions' }, h('button', { type: 'button', class: 'btn primary', onclick: copy, text: 'Copy report' }), el.copied)));

  paint();
  if (inWord) { recount(); fullProbe(); }
  return { report, state: r };
}
