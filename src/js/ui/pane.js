// The side panel: Today, History, Sprint and Settings.
import { h, clear, fmt, signed } from './dom.js';
import { ring, dayBars, heatmap } from './charts.js';
import { mountCheck } from './view-check.js';
import { addDays, niceDay, DAY_NAMES, isDayKey } from '../core/time.js';
import { dayTotal, dayNet, bucketTotal } from '../core/model.js';
import { targetFor, isWritingDay, deadlineStatus, goalProblem, writingDays } from '../core/pacing.js';
import { streaks } from '../core/streak.js';
import { summary, daySeries, dayEntries, perDocument } from '../core/stats.js';
import { PRESETS, clock } from '../core/sprint.js';

const TABS = [['today', 'Today'], ['history', 'History'], ['sprint', 'Sprint'], ['settings', 'Settings']];
const plural = (n, one, many) => fmt(n) + ' ' + (Math.abs(n) === 1 ? one : many || one + 's');

/** @param {HTMLElement} root @param {{host: any, store: any, data: any, tracker: any, build: string, paneId: string, latest: string | null}} app */
export function mountPane(root, app) {
  const { host, tracker, data, store } = app;
  const ui = { tab: 'today', range: 7, openDay: /** @type {string | null} */ (null), addOpen: false, goalDraft: /** @type {any} */ (null), section: '', msg: '', sprintDone: /** @type {any} */ (null), checkMounted: false };
  const view = h('main', { id: 'view', tabindex: '-1' });
  const chip = h('span', { class: 'chip', role: 'status' });
  const tabs = h('nav', { class: 'tabs', role: 'tablist', 'aria-label': 'Writing Goal' }, TABS.map(([id, label]) => h('button', { type: 'button', role: 'tab', id: 'tab-' + id, 'data-tab': id, text: label,
    onclick: () => go(id), onkeydown: (e) => { const i = TABS.findIndex((t) => t[0] === id); if (e.key === 'ArrowRight' || e.key === 'ArrowLeft') { const n = TABS[(i + (e.key === 'ArrowRight' ? 1 : TABS.length - 1)) % TABS.length][0]; go(n); document.getElementById('tab-' + n).focus(); } } })));
  const live = h('div', { class: 'sr', 'aria-live': 'polite' });
  clear(root).append(h('header', { class: 'top' }, h('h1', { text: 'Writing Goal' }), chip), tabs, view, live);

  function go(tab, section) { ui.tab = tab; if (section !== undefined) ui.section = section; ui.checkMounted = false; render(true); }

  // ---------------------------------------------------------------- shared bits
  const btn = (label, fn, cls = '') => h('button', { type: 'button', class: 'btn ' + cls, onclick: fn, text: label });
  const today = () => tracker.today();

  function chipText() {
    const st = tracker.state;
    const map = { starting: ['Starting', 'wait'], tracking: [st.readOnly ? 'Counting (read-only file)' : 'Counting this document', 'ok'], paused: ['Not counting this document', 'warn'],
      follower: ['Open in another window', 'warn'], manual: ['Browser mode', 'warn'], error: ['Can\u{2019}t read this document', 'bad'], stale: ['Update needed', 'warn'] };
    const [text, kind] = map[st.status] || ['', 'wait'];
    chip.textContent = text; chip.className = 'chip is-' + kind;
  }

  function eventLine(day, e) {
    const w = fmt(Math.abs(e.words));
    const where = e.name;
    let text, flip;
    if (e.type === 'existing') { text = `${where} already had ${w} words when you started tracking it.`; flip = e.counted ? ['Counted.', 'Don\u{2019}t count'] : ['Not counted.', 'Count them']; }
    else if (e.type === 'closed' && e.words > 0) { text = `${where} grew by ${w} words while the tracker was closed.`; flip = e.counted ? ['Counted.', 'Don\u{2019}t count'] : ['Not counted.', 'Count them']; }
    else if (e.type === 'closed') { text = `${where} shrank by ${w} words while the tracker was closed.`; flip = e.counted ? ['Subtracted.', 'Don\u{2019}t subtract'] : ['Not subtracted.', 'Subtract']; }
    else if (e.type === 'paste') { text = `Big paste (+${w}) in ${where}.`; flip = e.counted ? ['Counted.', 'Don\u{2019}t count'] : ['Not counted.', 'Count it']; }
    else if (e.type === 'cut') { text = `Big deletion (\u{2212}${w}) in ${where}.`; flip = e.counted ? ['Subtracted.', 'Don\u{2019}t subtract'] : ['Not subtracted.', 'Subtract']; }
    else return null;
    return h('li', { class: 'line' }, h('span', null, text + ' ', h('strong', { text: flip[0] })),
      btn(flip[1], () => tracker.setCounted(day, e.docId, e.evId, !e.counted), 'link'));
  }

  function addWordsForm(day, onDone) {
    const n = /** @type {HTMLInputElement} */ (h('input', { type: 'number', class: 'field', id: 'add-n', placeholder: 'e.g. 250', inputmode: 'numeric' }));
    const note = /** @type {HTMLInputElement} */ (h('input', { type: 'text', class: 'field wide', id: 'add-note', maxlength: '60', placeholder: 'Where? (optional)' }));
    const err = h('p', { class: 'err', role: 'alert' });
    return h('form', { class: 'inline-form', onsubmit: (e) => { e.preventDefault(); const v = parseInt(n.value, 10); if (!Number.isFinite(v) || v === 0) { err.textContent = 'Enter a number of words. Use a minus sign to take words away.'; return; } tracker.addManual(day, v, note.value); onDone(); } },
      h('label', { for: 'add-n', text: 'Words to add for ' + niceDay(day) }), n, h('label', { for: 'add-note', class: 'sr', text: 'Note' }), note, err,
      h('div', { class: 'actions' }, h('button', { type: 'submit', class: 'btn primary', text: 'Add words' }), btn('Cancel', onDone, 'link')));
  }

  // ---------------------------------------------------------------- Today
  function viewToday() {
    const snap = data.snap(), day = today(), st = tracker.state, g = snap.goal;
    const total = dayTotal(snap, day), net = dayNet(snap, day), target = targetFor(snap, day);
    const out = [];
    if (st.status === 'stale') out.push(h('div', { class: 'note is-warn' }, 'A newer version of Writing Goal has saved data here. ', btn('Reload', () => location.reload(), 'link')));
    if (st.wiped) out.push(h('section', { class: 'card callout' }, h('h3', { text: 'Your Writing Goal history seems to have been cleared' }),
      h('p', { class: 'quiet', text: 'This document was tracked before, but there is no history on this PC. If you made a backup, restore it before you carry on.' }),
      h('div', { class: 'actions' }, btn('Restore a backup', () => go('settings', 'backup'), 'primary'), btn('Start fresh', () => { st.wiped = false; render(true); }, 'link'))));
    if (st.status === 'error') out.push(h('div', { class: 'note is-bad' }, 'Word did not let the tracker read this document (' + st.error + '). If the yellow Protected View bar is showing, choose Enable Editing. It will try again by itself.'));

    // the number
    const met = target !== null && target > 0 && total >= target;
    const rest = target === 0 && g.mode !== 'none';
    let sub;
    if (target === null) sub = 'Words today';
    else if (rest) sub = isWritingDay(g, day) ? 'Nothing left to write today' : 'Rest day. Anything you write is a bonus.';
    else if (met) sub = total > target ? 'Goal met, ' + fmt(total - target) + ' extra' : 'Goal met';
    else sub = fmt(target - total) + ' to go of ' + fmt(target);
    out.push(h('section', { class: 'hero' + (met ? ' is-met' : '') },
      h('div', { class: 'hero-ring' }, ring(target ? total / target : met ? 1 : 0, met), h('div', { class: 'hero-n' }, h('span', { class: 'figure-n', text: fmt(total) }), met ? h('span', { class: 'tick', 'aria-hidden': 'true', text: '\u{2713}' }) : null)),
      h('p', { class: 'hero-sub', text: sub }),
      net < 0 && snap.set.floorZero ? h('p', { class: 'quiet', text: 'You removed more than you wrote today (' + signed(net) + '). The day stays at zero.' }) : null));

    // chips
    const sk = streaks(snap, day), sum = summary(snap, day), ds = deadlineStatus(snap, day);
    const chips = [h('div', { class: 'stat' }, h('strong', { text: plural(sk.current, 'day') }), h('span', { text: 'streak' })),
      h('div', { class: 'stat' }, h('strong', { text: fmt(sum.week) }), h('span', { text: 'this week' }))];
    if (ds && ds.state !== 'before') chips.push(h('div', { class: 'stat' }, h('strong', { text: ds.state === 'complete' ? 'Done' : fmt(Math.abs(ds.ahead)) }), h('span', { text: ds.state === 'complete' ? 'goal reached' : ds.ahead >= 0 ? 'ahead of plan' : 'behind plan' })));
    else chips.push(h('div', { class: 'stat' }, h('strong', { text: fmt(sum.average) }), h('span', { text: 'daily average' })));
    out.push(h('section', { class: 'stats' }, chips));

    if (g.mode === 'none') out.push(h('section', { class: 'card callout' }, h('h3', { text: 'Set a goal' }), h('p', { class: 'quiet', text: 'Choose a number of words per day, or a total and a due date, and this panel tells you how much to write today.' }), btn('Set a goal', () => go('settings', 'goal'), 'primary')));
    else if (ds) out.push(h('section', { class: 'card' }, h('h3', { text: ds.state === 'complete' ? 'Goal reached' : 'Due ' + niceDay(g.due, day) }),
      h('div', { class: 'meter', role: 'img', 'aria-label': fmt(ds.done) + ' of ' + fmt(ds.toGo) + ' words' }, h('span', { style: { width: Math.min(100, ds.toGo ? ds.done / ds.toGo * 100 : 0) + '%' } })),
      h('p', { class: 'quiet', text: ds.state === 'before' ? 'Starts ' + niceDay(g.start, day) + '. ' + fmt(ds.toGo) + ' words over ' + plural(ds.daysLeft, 'writing day') + '.'
        : ds.state === 'late' ? fmt(ds.remaining) + ' words short. The due date passed ' + plural(ds.daysLate, 'day') + ' ago.'
        : ds.state === 'complete' ? fmt(ds.done) + ' words written.'
        : fmt(ds.done) + ' of ' + fmt(ds.toGo) + ' written, ' + fmt(ds.remaining) + ' left over ' + plural(ds.daysLeft, 'writing day') + '.' + (ds.finish && ds.finish > g.due ? ' At your recent pace you would finish ' + niceDay(ds.finish, day) + '.' : '') }),
      ds.state === 'late' || ds.state === 'complete' ? btn('Change the goal', () => go('settings', 'goal'), 'small') : null));

    // marker question
    if (st.askMarker) out.push(h('section', { class: 'card callout' }, h('h3', { text: 'Reopen automatically with this document?' }),
      h('p', { class: 'quiet', text: 'Writing Goal can open by itself next time you open this document, and recognise it after a rename. To do that it saves a small invisible marker in the file: no text and no word counts. People you send the file to will not see the tracker.' }),
      h('div', { class: 'actions' }, btn('Yes', () => tracker.answerMarker('yes'), 'primary'), btn('Always, for my documents', () => tracker.answerMarker('always')), btn('Not this one', () => tracker.answerMarker('no'), 'link'), btn('Never', () => tracker.answerMarker('never'), 'link'))));

    // this document
    if (host.kind === 'word' && tracker.rec) {
      const rec = tracker.rec, b = (snap.days[day] || {})[rec.id];
      const mine = b ? bucketTotal(b, rec.id, snap.extra[day]) : 0;
      out.push(h('section', { class: 'card' }, h('h3', { text: 'This document' }),
        h('p', { class: 'doc-name', text: rec.nm, title: rec.nm }),
        h('p', { class: 'quiet', text: st.status === 'follower' ? 'It is being counted in another Word window. Totals here still update.'
          : (rec.on ? signed(mine) + ' today, ' : 'Not counted. ') + fmt((st.count ? st.count.cb + (st.count.cn || 0) : 0)) + ' words in all' + (st.final ? ' (tracked changes: counting the final text)' : '') + '.' }),
        st.slowMs ? h('p', { class: 'quiet', text: 'This is a large document, so the count updates a little less often.' }) : null,
        st.clockChanged ? h('p', { class: 'quiet', text: 'Your PC clock changed, so the last change was listed below instead of being counted as typing.' }) : null,
        h('label', { class: 'check' }, h('input', { type: 'checkbox', checked: rec.on, onchange: (e) => tracker.setDocOn(e.target.checked) }), ' Count this document toward my goal')));
    }
    if (host.kind !== 'word') out.push(h('div', { class: 'note', text: 'This is the browser version. It cannot read Word, so add your words by hand below. Open Writing Goal from Word\u{2019}s Home tab to count automatically.' }));

    // lines needing a look
    const lines = dayEntries(snap, day).map((e) => eventLine(day, e)).filter(Boolean);
    const yesterday = addDays(day, -7);
    for (const d of Object.keys(snap.days).filter((k) => k < day && k >= yesterday).sort()) {
      for (const e of dayEntries(snap, d)) if (e.type === 'closed' && tracker.dayOf(e.t) === day) { const li = eventLine(d, e); if (li) { li.prepend(h('span', { class: 'when', text: niceDay(d) + ': ' })); lines.push(li); } }
    }
    if (lines.length) out.push(h('section', { class: 'card' }, h('h3', { text: 'Worth a look' }), h('ul', { class: 'lines' }, lines)));

    // other documents today
    const others = perDocument(snap, day, day).filter((r) => !tracker.rec || r.id !== tracker.rec.id);
    if (others.length) out.push(h('section', { class: 'card' }, h('h3', { text: 'Also today' }), h('ul', { class: 'rows' }, others.map((r) => h('li', null, h('span', { text: r.name, title: r.name }), h('span', { text: signed(r.words) }))))));

    // backup nudge
    const days = Object.keys(snap.days).length;
    if (days >= 7 && tracker.now() - (snap.meta.backupAt || 0) > 14 * 86400000) out.push(h('div', { class: 'note' }, snap.meta.backupAt ? 'Your last backup is more than two weeks old. ' : 'Your history lives only on this PC. ', btn('Back up now', () => go('settings', 'backup'), 'link')));

    out.push(ui.addOpen ? h('section', { class: 'card' }, addWordsForm(day, () => { ui.addOpen = false; render(true); }))
      : h('div', { class: 'actions pad' }, btn('Start a sprint', () => go('sprint'), 'primary'), btn('Add words', () => { ui.addOpen = true; render(true); }), btn('Dashboard', openDashboard)));
    if (ui.msg) out.push(h('p', { class: 'quiet', role: 'status', text: ui.msg }));
    return out;
  }

  async function openDashboard() {
    ui.msg = '';
    const res = await host.openDialog('dashboard.html', (msg) => {
      try { const m = JSON.parse(msg); if (m.type === 'need-snapshot' && res.send) res.send(JSON.stringify({ type: 'snapshot', snap: data.snap(), today: today() })); if (m.type === 'close' && res.close) res.close(); } catch { /* ignore */ }
    });
    if (!res.ok) { ui.msg = res.code === 12007 ? 'The dashboard is already open.' : 'Word could not open the dashboard window. The History tab shows the same numbers.'; render(true); }
  }

  // ---------------------------------------------------------------- History
  function viewHistory() {
    const snap = data.snap(), day = today();
    const rows = daySeries(snap, addDays(day, -(ui.range - 1)), day, day);
    const sk = streaks(snap, day), sum = summary(snap, day);
    const heat = daySeries(snap, addDays(day, -104), day, day);
    const out = [h('section', { class: 'card' },
      h('div', { class: 'row' }, h('h2', { text: 'Last ' + ui.range + ' days' }),
        h('div', { class: 'seg', role: 'group', 'aria-label': 'Range' }, [7, 30].map((n) => h('button', { type: 'button', class: ui.range === n ? 'is-on' : '', 'aria-pressed': String(ui.range === n), text: n + ' days', onclick: () => { ui.range = n; render(true); } })))),
      h('div', { class: 'chart-wrap' }, dayBars(rows, { today: day, onPick: (d) => { ui.openDay = d; render(true); } })),
      h('p', { class: 'quiet legend' }, h('span', { class: 'key k-bar' }), ' words written  ', h('span', { class: 'key k-line' }), ' target'))];
    out.push(h('section', { class: 'stats four' },
      h('div', { class: 'stat' }, h('strong', { text: plural(sk.current, 'day') }), h('span', { text: 'current streak' })),
      h('div', { class: 'stat' }, h('strong', { text: plural(sk.longest, 'day') }), h('span', { text: 'longest streak' })),
      h('div', { class: 'stat' }, h('strong', { text: fmt(sum.average) }), h('span', { text: 'average on writing days' })),
      h('div', { class: 'stat' }, h('strong', { text: fmt(sum.best.total) }), h('span', { text: sum.best.day ? 'best day, ' + niceDay(sum.best.day, day) : 'best day' }))));
    out.push(h('section', { class: 'card' }, h('h3', { text: 'Last 15 weeks' }), h('div', { class: 'chart-wrap scroll' }, heatmap(heat, { today: day })),
      h('p', { class: 'quiet', text: fmt(sum.month) + ' words this month, ' + fmt(sum.all) + ' in all.' })));
    const list = h('ul', { class: 'days' });
    for (const r of rows.slice().reverse()) {
      const open = ui.openDay === r.day;
      const li = h('li', { class: open ? 'is-open' : '' }, h('button', { type: 'button', class: 'day-row', 'aria-expanded': String(open), onclick: () => { ui.openDay = open ? null : r.day; ui.addOpen = false; render(true); } },
        h('span', { text: r.day === day ? 'Today' : niceDay(r.day, day) }), h('span', { class: 'quiet', text: r.target === null ? '' : r.target === 0 ? 'rest' : 'of ' + fmt(r.target) }), h('strong', { text: fmt(r.total) })));
      if (open) {
        const entries = dayEntries(snap, r.day);
        li.append(h('div', { class: 'day-detail' },
          entries.length ? h('ul', { class: 'lines' }, entries.map((e) => e.type === 'typed' ? h('li', { class: 'line' }, h('span', { text: e.name + ': ' + signed(e.words) + ' typed' }))
            : e.type === 'manual' ? h('li', { class: 'line' }, h('span', { text: e.name + ': ' + signed(e.words) }), btn('Remove', () => tracker.removeManual(r.day, e.manualId), 'link')) : eventLine(r.day, e))) : h('p', { class: 'quiet', text: 'Nothing recorded.' }),
          ui.addOpen ? addWordsForm(r.day, () => { ui.addOpen = false; render(true); }) : btn('Add words to this day', () => { ui.addOpen = true; render(true); }, 'small')));
      }
      list.append(li);
    }
    out.push(h('section', { class: 'card' }, h('h3', { text: 'Day by day' }), list, h('div', { class: 'actions pad' }, btn('Open the dashboard', openDashboard))));
    return out;
  }

  // ---------------------------------------------------------------- Sprint
  let sprintTimer = 0;
  const sprintClock = h('span', { class: 'figure-n', role: 'timer' });
  const sprintWords = h('p', { class: 'hero-sub' });
  function tickSprint() {
    const sp = tracker.sprint();
    if (!sp) return;
    if (sp.left <= 0) { const done = tracker.endSprint(false); chime(); ui.sprintDone = done; live.textContent = 'Sprint finished: ' + fmt(done.w) + ' words.'; if (ui.tab !== 'sprint') go('sprint'); return; }
    sprintClock.textContent = clock(sp.left);
    const mins = (sp.dur - sp.left) / 60000;
    sprintWords.textContent = plural(Math.max(0, sp.words), 'word') + (mins > 0.5 ? ', ' + (Math.max(0, sp.words) / mins).toFixed(0) + ' a minute' : '');
  }
  let audio = null;
  function primeAudio() { try { const C = window.AudioContext || /** @type {any} */ (window).webkitAudioContext; audio = audio || new C(); if (audio.state === 'suspended') audio.resume(); } catch { audio = null; } }
  function chime() {
    if (!data.snap().set.chime || !audio) return;
    try {
      [660, 880].forEach((f, i) => { const o = audio.createOscillator(), g = audio.createGain(), t = audio.currentTime + i * 0.22;
        o.frequency.value = f; g.gain.setValueAtTime(0.0001, t); g.gain.exponentialRampToValueAtTime(0.18, t + 0.02); g.gain.exponentialRampToValueAtTime(0.0001, t + 0.5);
        o.connect(g).connect(audio.destination); o.start(t); o.stop(t + 0.55); });
    } catch { /* silent */ }
  }
  function viewSprint() {
    const sp = tracker.sprint(), snap = data.snap();
    const out = [];
    if (sp) {
      tickSprint();
      out.push(h('section', { class: 'hero is-sprint' }, sprintClock, sprintWords, h('div', { class: 'actions center' }, btn('Stop now', () => { ui.sprintDone = tracker.endSprint(true); render(true); }))));
      out.push(h('p', { class: 'quiet center', text: host.kind === 'word' ? 'Only typing counts in a sprint. Pasted text does not.' : 'In the browser version sprints time you but cannot count words.' }));
    } else {
      if (ui.sprintDone) out.push(h('section', { class: 'card callout is-done' }, h('h3', { text: 'Sprint finished' }), h('p', { text: plural(ui.sprintDone.w, 'word') + ' in ' + Math.round(ui.sprintDone.ms / 60000) + ' minutes' + (ui.sprintDone.wpm ? ', ' + ui.sprintDone.wpm + ' a minute.' : '.') })));
      const custom = /** @type {HTMLInputElement} */ (h('input', { type: 'number', class: 'field', id: 'sp-min', min: '1', max: '180', placeholder: 'minutes', inputmode: 'numeric' }));
      const start = (m) => { primeAudio(); ui.sprintDone = null; tracker.startSprint(m); render(true); };
      out.push(h('section', { class: 'card' }, h('h2', { text: 'Start a sprint' }), h('p', { class: 'quiet', text: 'Write without stopping until the time is up. The panel shows how many words you typed.' }),
        h('div', { class: 'presets' }, PRESETS.map((m) => btn(m + ' min', () => start(m), m === 25 ? 'primary' : ''))),
        h('form', { class: 'inline-form row', onsubmit: (e) => { e.preventDefault(); const m = parseInt(custom.value, 10); if (m >= 1 && m <= 180) start(m); } }, h('label', { for: 'sp-min', text: 'Or your own length' }), custom, h('button', { type: 'submit', class: 'btn', text: 'Start' }))));
    }
    const log = (snap.sprints || []).slice(-10).reverse();
    out.push(h('section', { class: 'card' }, h('h3', { text: 'Recent sprints' }), log.length ? h('ul', { class: 'rows' }, log.map((s) => h('li', null, h('span', { text: niceDay(s.day, today()) + ', ' + Math.round(s.ms / 60000) + ' min' }), h('span', { text: plural(s.w, 'word') })))) : h('p', { class: 'quiet', text: 'None yet.' })));
    return out;
  }

  // ---------------------------------------------------------------- Settings
  function goalForm() {
    const snap = data.snap(), day = today();
    if (!ui.goalDraft) {
      const g = JSON.parse(JSON.stringify(snap.goal));
      const ds = deadlineStatus(snap, day);
      if (g.mode === 'deadline' && ds) { g.toGo = ds.state === 'before' ? g.toGo : ds.remaining; if (g.start < day) g.start = day; }
      if (!g.start) g.start = day;
      ui.goalDraft = g;
    }
    const d = ui.goalDraft;
    const redraw = () => render(true);
    const radio = (mode, label, hint) => h('label', { class: 'choice' }, h('input', { type: 'radio', name: 'mode', value: mode, checked: d.mode === mode, onchange: () => { d.mode = mode; redraw(); } }), h('span', null, h('strong', { text: label }), h('span', { class: 'quiet', text: hint })));
    const num = (id, key, ph) => h('input', { type: 'number', class: 'field', id, min: '1', value: d[key] || '', placeholder: ph, inputmode: 'numeric', oninput: (e) => { d[key] = parseInt(e.target.value, 10) || 0; preview(); } });
    const date = (id, key) => h('input', { type: 'date', class: 'field', id, value: d[key] || '', min: key === 'due' ? day : undefined, oninput: (e) => { d[key] = isDayKey(e.target.value) ? e.target.value : null; preview(); } });
    const prev = h('p', { class: 'note', role: 'status' });
    const err = h('p', { class: 'err', role: 'alert' });
    function preview() {
      const problem = goalProblem(d, day);
      if (d.mode === 'none') prev.textContent = 'No target. The panel still counts your words and keeps your history.';
      else if (problem) prev.textContent = problem;
      else if (d.mode === 'fixed') prev.textContent = fmt(d.perDay) + ' words on each writing day.';
      else { const n = writingDays(d, d.start < day ? day : d.start, d.due); prev.textContent = 'About ' + fmt(Math.ceil(d.toGo / n)) + ' words on each of ' + plural(n, 'writing day') + '. Miss a day and the rest is shared out again.'; }
    }
    const form = h('form', { class: 'form', onsubmit: (e) => { e.preventDefault(); const p = goalProblem(d, day); if (p) { err.textContent = p; return; } tracker.setGoal(d); ui.goalDraft = null; ui.msg = 'Goal saved.'; go('today'); } },
      h('fieldset', null, h('legend', { text: 'What kind of goal?' }),
        radio('deadline', 'Finish by a date', 'A number of words and a due date. Each day\u{2019}s target adjusts.'),
        radio('fixed', 'The same number every day', 'For example 500 words on each writing day.'),
        radio('none', 'No goal', 'Just count.')),
      d.mode === 'fixed' ? h('div', { class: 'field-row' }, h('label', { for: 'g-per', text: 'Words per writing day' }), num('g-per', 'perDay', '500')) : null,
      d.mode === 'deadline' ? [
        h('div', { class: 'field-row' }, h('label', { for: 'g-togo', text: 'Words still to write' }), num('g-togo', 'toGo', '39000'), h('p', { class: 'quiet', text: 'For a 60,000-word piece with 21,000 written, enter 39,000.' })),
        h('div', { class: 'field-row two' }, h('div', null, h('label', { for: 'g-start', text: 'Start counting on' }), date('g-start', 'start')), h('div', null, h('label', { for: 'g-due', text: 'Due on' }), date('g-due', 'due'))),
        h('label', { class: 'check' }, h('input', { type: 'checkbox', checked: d.dueDay, onchange: (e) => { d.dueDay = e.target.checked; preview(); } }), ' I will also write on the due date')] : null,
      d.mode !== 'none' ? h('fieldset', null, h('legend', { text: 'Days you write' }), h('div', { class: 'weekdays' }, [1, 2, 3, 4, 5, 6, 0].map((i) => h('label', { class: 'daybox' }, h('input', { type: 'checkbox', checked: d.days[i], onchange: (e) => { d.days[i] = e.target.checked; preview(); } }), h('span', { text: DAY_NAMES[i] }))))) : null,
      prev, err, h('div', { class: 'actions' }, h('button', { type: 'submit', class: 'btn primary', text: 'Save goal' }), btn('Cancel', () => { ui.goalDraft = null; go('today'); }, 'link')));
    preview();
    return form;
  }

  function viewSettings() {
    const snap = data.snap(), set = snap.set;
    const sec = (id, title, body) => { const open = ui.section === id; return h('section', { class: 'acc' + (open ? ' is-open' : '') }, h('h2', null, h('button', { type: 'button', class: 'acc-head', 'aria-expanded': String(open), onclick: () => { ui.section = open ? '' : id; ui.checkMounted = false; if (id !== 'goal') ui.goalDraft = null; render(true); } }, title)), open ? h('div', { class: 'acc-body' }, body()) : null); };
    const toggle = (label, key, hint) => h('label', { class: 'check' }, h('input', { type: 'checkbox', checked: !!set[key], onchange: (e) => tracker.setSettings({ [key]: e.target.checked }) }), h('span', null, ' ' + label, hint ? h('span', { class: 'quiet block', text: hint }) : null));
    const status = h('p', { class: 'quiet', role: 'status', text: ui.msg });
    const say = (m) => { ui.msg = m; status.textContent = m; };
    const out = [
      sec('goal', 'Goal', () => goalForm()),
      sec('count', 'Counting', () => [
        h('div', { class: 'field-row' }, h('label', { for: 's-start', text: 'My writing day starts at' }),
          h('select', { class: 'field', id: 's-start', onchange: (e) => tracker.setSettings({ dayStart: parseInt(e.target.value, 10) }) }, [0, 1, 2, 3, 4, 5, 6].map((hr) => h('option', { value: hr, selected: (set.dayStartNext ? set.dayStartNext.v : set.dayStart) === hr, text: hr === 0 ? 'midnight' : hr + ':00 a.m.' }))),
          h('p', { class: 'quiet', text: 'Words written before this hour count for the evening before. A change applies from tomorrow.' })),
        toggle('A day never goes below zero', 'floorZero', 'On days when you cut more than you write, the day shows 0 instead of a negative number.'),
        toggle('Count footnotes and endnotes', 'notes'),
        toggle('Play a chime when a sprint ends', 'chime'),
        h('p', { class: 'quiet', text: 'Typing counts by itself. Anything over 80 words at once (a paste, a big deletion) is listed on Today so you can decide.' })]),
      sec('docs', 'Documents', () => [
        toggle('Count new documents automatically', 'autoInclude', 'Off: a document only counts after you tick \u{201C}Count this document\u{201D} on Today.'),
        h('div', { class: 'field-row' }, h('label', { for: 's-marker', text: 'Reopen the panel with documents I have tracked' }),
          h('select', { class: 'field wide', id: 's-marker', onchange: (e) => tracker.setSettings({ marker: e.target.value }) }, [['ask', 'Ask me for each document'], ['always', 'Always'], ['never', 'Never']].map(([v, t]) => h('option', { value: v, selected: set.marker === v, text: t }))),
          h('p', { class: 'quiet', text: 'This saves a small invisible marker in the document (no text, no counts).' })),
        host.kind === 'word' && tracker.hasMarker() ? btn('Remove the marker from this document', async () => { say((await tracker.removeMarker()) ? 'Marker removed.' : 'Word would not change this document.'); }) : null,
        h('h3', { text: 'Documents counted so far' }),
        h('ul', { class: 'rows' }, Object.values(snap.docs).sort((a, b) => b.t - a.t).slice(0, 12).map((r) => h('li', null, h('span', { text: r.nm, title: r.nm }), h('span', { class: 'quiet', text: r.on ? 'counted' : 'not counted' }))))]),
      sec('backup', 'Backup and restore', () => {
        const box = /** @type {HTMLTextAreaElement} */ (h('textarea', { class: 'report', rows: 4, 'aria-label': 'Backup text', placeholder: 'Paste a backup here to restore it' }));
        const keep = /** @type {HTMLInputElement} */ (h('input', { type: 'checkbox' }));
        const run = async (fn) => { try { say('Restored: ' + (await fn()) + '.'); render(true); } catch (e) { say(String((e && e.message) || e)); } };
        return [h('p', { class: 'quiet', text: 'Your history lives on this PC only. A backup is one line of text holding all of it.' + (snap.meta.backupAt ? ' Last backup: ' + new Date(snap.meta.backupAt).toLocaleDateString() + '.' : '') }),
          host.kind === 'word' ? h('div', { class: 'actions' }, btn('Save a backup as a Word document', async () => { try { const where = await tracker.backupToDocument(); say(where === 'new' ? 'A new document with your backup has opened. Save it somewhere safe.' : 'The backup was added to the end of this document. Save it somewhere safe.'); } catch { say('Word could not create the document. Use Copy backup text instead.'); } }, 'primary')) : null,
          h('div', { class: 'actions' }, btn('Copy backup text', async () => { const t = tracker.backupText(); box.value = t; let ok = false; try { await navigator.clipboard.writeText(t); ok = true; } catch { try { box.select(); ok = document.execCommand('copy'); } catch { ok = false; } } tracker.markBackedUp(); say(ok ? 'Copied. Paste it into a document or a note and keep it.' : 'Select the text in the box and press Ctrl+C.'); })),
          h('h3', { text: 'Restore' }),
          h('label', { class: 'check' }, keep, ' Also restore the goal and settings from the backup'),
          host.kind === 'word' ? h('div', { class: 'actions' }, btn('Restore from this document', () => run(() => tracker.restoreFromDocument(keep.checked ? 'replace' : 'keep')))) : null,
          box, h('div', { class: 'actions' }, btn('Restore from the pasted text', () => run(() => tracker.restore(box.value, keep.checked ? 'replace' : 'keep')))),
          h('p', { class: 'quiet', text: 'Restoring adds the backup to what is here; the newer entry wins, so nothing is counted twice.' })];
      }),
      sec('check', 'Check my setup', () => { const box = h('div', { class: 'check-host' }); app.check = mountCheck(box, app); ui.checkMounted = true; return box; }),
      sec('about', 'About', () => [h('p', { text: 'Version ' + app.build + (app.latest && app.latest !== app.build ? ' (a newer version is ready)' : '') }),
        h('p', { class: 'quiet', text: 'Your word counts are kept on this PC and are never uploaded.' }),
        h('div', { class: 'actions' }, btn('Reload', () => location.reload()), h('a', { class: 'btn link', href: 'help.html', target: '_blank', rel: 'noopener', text: 'Help' }))]),
      status];
    return out;
  }

  // ---------------------------------------------------------------- render loop
  let pending = false;
  function render(force = false) {
    chipText();
    for (const b of tabs.children) { const on = b.getAttribute('data-tab') === ui.tab; b.setAttribute('aria-selected', String(on)); b.tabIndex = on ? 0 : -1; }
    const a = document.activeElement;
    const typing = a && view.contains(a) && /^(INPUT|TEXTAREA|SELECT)$/.test(a.tagName);
    if (!force && (typing || (ui.tab === 'settings' && (ui.checkMounted || ui.goalDraft)))) { pending = true; return; }
    pending = false;
    const keepFocus = a && view.contains(a) && a.id ? a.id : null;
    const body = ui.tab === 'today' ? viewToday() : ui.tab === 'history' ? viewHistory() : ui.tab === 'sprint' ? viewSprint() : viewSettings();
    view.setAttribute('aria-labelledby', 'tab-' + ui.tab); view.setAttribute('role', 'tabpanel');
    clear(view).append(...body.filter(Boolean));
    if (keepFocus) { const el = document.getElementById(keepFocus); if (el) el.focus(); }
    if (ui.tab !== 'settings') ui.msg = '';
  }
  view.addEventListener('focusout', () => setTimeout(() => { if (pending) render(); }, 50));
  let lastGoalMet = null;
  tracker.on((what) => {
    if (what === 'tick' && ui.tab !== 'today') return;
    render();
    const snap = data.snap(), day = today(), t = targetFor(snap, day), met = t !== null && t > 0 && dayTotal(snap, day) >= t;
    if (lastGoalMet === false && met) live.textContent = 'Goal met for today.';
    lastGoalMet = met;
  });
  store.onChange((key) => { if (key === null || /^(d:|x:|doc:|goal|set|spl|sp$|tgt:)/.test(key)) render(); });
  sprintTimer = setInterval(() => { tickSprint(); if (ui.tab === 'today') chipText(); }, 1000);
  setInterval(() => render(), 60000);                       // day rollover and "to go" stay fresh
  addEventListener('pagehide', () => clearInterval(sprintTimer));
  render(true);
  return { go, render, ui };
}
