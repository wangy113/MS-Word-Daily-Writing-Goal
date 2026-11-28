// Entry point for the pop-out dashboard (also works as an ordinary browser page).
import { Store } from './store/store.js';
import { Data } from './store/data.js';
import { dialogSide } from './office/host-word.js';
import { h, clear, fmt, signed } from './ui/dom.js';
import { dayBars, heatmap, progressLine, nameBars } from './ui/charts.js';
import { dayKey, addDays, niceDay, daysBetween } from './core/time.js';
import { dayStartAt, dayNet } from './core/model.js';
import { deadlineStatus, plannedBy } from './core/pacing.js';
import { streaks } from './core/streak.js';
import { summary, daySeries, perDocument, cumulativeSeries } from './core/stats.js';

const params = new URLSearchParams(location.search);

async function start() {
  const boot = /** @type {any} */ (window).__wg || {};
  const root = document.getElementById('app') || document.body;
  let info = null;
  try { info = boot.ready ? await boot.ready : null; } catch { info = null; }
  const inOffice = !!(info && info.host);
  const store = new Store();
  const violations = [];
  document.addEventListener('securitypolicyviolation', (e) => violations.push(e.violatedDirective));

  if (params.get('check')) {                                  // the small window opened by "Check my setup"
    const sees = store.persistent && store.get('chk:first', null) !== null;
    clear(root).append(h('main', { class: 'dash-check' }, h('h1', { text: 'Writing Goal' }),
      h('p', { class: 'lede', text: sees ? 'This window can read the tracker\u{2019}s saved numbers.' : 'This window opened, but it cannot see the tracker\u{2019}s saved numbers.' }),
      inOffice ? h('button', { type: 'button', class: 'btn primary', text: 'Close', onclick: () => dialogSide.tell(JSON.stringify({ type: 'close' })) }) : null));
    if (inOffice) {
      dialogSide.listen((text) => { try { if (JSON.parse(text).type === 'ping') dialogSide.tell(JSON.stringify({ type: 'pong', violations: violations.length })); } catch { /* ignore */ } });
      dialogSide.tell(JSON.stringify({ type: 'check', sees, violations: violations.length }));
    }
    if (boot.started) boot.started();
    return;
  }

  const data = new Data(store);
  const ui = { range: 30, pushed: /** @type {any} */ (null) };
  const getSnap = () => ui.pushed ? ui.pushed.snap : data.snap();
  const getToday = () => { if (ui.pushed) return ui.pushed.today; const s = data.snap().set, t = Date.now(); return dayKey(t, dayStartAt(s, dayKey(t, s.dayStart))); };

  function render() {
    const snap = getSnap(), today = getToday();
    const sum = summary(snap, today), sk = streaks(snap, today), ds = deadlineStatus(snap, today), g = snap.goal;
    const from = addDays(today, -(ui.range - 1));
    const rows = daySeries(snap, from, today, today);
    const tile = (n, label, extra) => h('div', { class: 'tile' }, h('span', { class: 'tile-n', text: n }), h('span', { class: 'tile-l', text: label }), extra ? h('span', { class: 'quiet', text: extra }) : null);
    const empty = !sum.firstDay;
    const out = [h('header', { class: 'dash-top' }, h('div', null, h('h1', { text: 'Writing Goal' }), h('p', { class: 'lede', text: niceDay(today) + (g.mode === 'deadline' && g.due ? ' \u{2014} due ' + niceDay(g.due, today) : '') })),
      inOffice ? h('button', { type: 'button', class: 'btn', text: 'Close', onclick: () => dialogSide.tell(JSON.stringify({ type: 'close' })) }) : null)];
    if (empty) out.push(h('p', { class: 'note', text: 'Nothing has been counted yet. Open a document in Word, click Writing Goal and start writing; this page fills in as you go.' }));
    out.push(h('section', { class: 'tiles' },
      tile(fmt(sum.today), 'today'), tile(fmt(sum.week), 'this week'), tile(fmt(sum.month), 'this month'), tile(fmt(sum.all), 'in all'),
      tile(String(sk.current), sk.current === 1 ? 'day streak' : 'day streak', 'longest ' + sk.longest), tile(fmt(sum.average), 'average writing day'), tile(fmt(sum.best.total), 'best day', sum.best.day ? niceDay(sum.best.day, today) : '')));

    if (ds && g.start && g.due) {
      const span = daysBetween(g.start, g.due);
      const actual = cumulativeSeries(snap, g.start, g.due, today);
      const plan = span.map((d) => ({ day: d, total: plannedBy(g, d) }));
      out.push(h('section', { class: 'panel wide' }, h('h2', { text: ds.state === 'complete' ? 'Goal reached' : fmt(ds.done) + ' of ' + fmt(ds.toGo) + ' words' }),
        h('p', { class: 'quiet', text: ds.state === 'before' ? 'Starts ' + niceDay(g.start, today) + '.' : ds.state === 'late' ? fmt(ds.remaining) + ' short; the due date has passed.'
          : ds.state === 'complete' ? 'Well done.' : (ds.ahead >= 0 ? fmt(ds.ahead) + ' ahead of plan' : fmt(-ds.ahead) + ' behind plan') + ', ' + fmt(ds.remaining) + ' left over ' + ds.daysLeft + ' writing days' + (ds.finish ? '. At your recent pace: ' + niceDay(ds.finish, today) + '.' : '.') }),
        progressLine(actual, plan, { today })));
    }

    out.push(h('section', { class: 'panel wide' }, h('div', { class: 'row' }, h('h2', { text: 'Words per day' }),
      h('div', { class: 'seg', role: 'group', 'aria-label': 'Range' }, [30, 90].map((n) => h('button', { type: 'button', class: ui.range === n ? 'is-on' : '', 'aria-pressed': String(ui.range === n), text: n + ' days', onclick: () => { ui.range = n; render(); } })))),
      dayBars(rows, { width: 900, height: 200, today }), h('p', { class: 'quiet legend' }, h('span', { class: 'key k-bar' }), ' words written  ', h('span', { class: 'key k-line' }), ' target')));

    out.push(h('section', { class: 'panel wide' }, h('h2', { text: 'The last year' }), h('div', { class: 'scroll' }, heatmap(daySeries(snap, addDays(today, -363), today, today), { today, cell: 16 }))));
    const docs = perDocument(snap, from, today).slice(0, 10);
    out.push(h('section', { class: 'panel' }, h('h2', { text: 'Where the words went' }), h('p', { class: 'quiet', text: 'Last ' + ui.range + ' days' }), docs.length ? nameBars(docs) : h('p', { class: 'quiet', text: 'Nothing yet.' })));
    const sprints = (snap.sprints || []).slice(-8).reverse();
    out.push(h('section', { class: 'panel' }, h('h2', { text: 'Sprints' }), sprints.length ? h('table', { class: 'table' }, h('thead', null, h('tr', null, h('th', { text: 'Day' }), h('th', { text: 'Minutes' }), h('th', { text: 'Words' }), h('th', { text: 'A minute' }))),
      h('tbody', null, sprints.map((s) => h('tr', null, h('td', { text: niceDay(s.day, today) }), h('td', { text: String(Math.round(s.ms / 60000)) }), h('td', { text: fmt(s.w) }), h('td', { text: String(s.wpm) }))))) : h('p', { class: 'quiet', text: 'No sprints yet.' })));
    out.push(h('section', { class: 'panel wide' }, h('h2', { text: 'Day by day' }), h('p', { class: 'quiet', text: 'Select the table and copy it to paste into Excel.' }),
      h('div', { class: 'scroll tall' }, h('table', { class: 'table' }, h('thead', null, h('tr', null, h('th', { text: 'Date' }), h('th', { text: 'Day' }), h('th', { text: 'Words' }), h('th', { text: 'Target' }), h('th', { text: 'Net change' }))),
        h('tbody', null, rows.slice().reverse().map((r) => h('tr', null, h('td', { text: r.day }), h('td', { text: niceDay(r.day).slice(0, 3) }), h('td', { text: String(r.total) }), h('td', { text: r.target === null ? '' : String(r.target) }), h('td', { text: signed(dayNet(snap, r.day)) }))))))));
    clear(root).append(h('main', { class: 'dash' }, out));
  }

  render();
  if (boot.started) boot.started();
  store.onChange((key) => { if (!ui.pushed && (key === null || /^(d:|x:|goal|set|spl|tgt:|doc:)/.test(key))) render(); });
  setInterval(() => { if (!ui.pushed) render(); }, 60000);
  if (inOffice) {
    dialogSide.listen((text) => { try { const m = JSON.parse(text); if (m.type === 'snapshot') { ui.pushed = m; render(); } } catch { /* ignore */ } });
    const snap = data.snap();
    // If this window cannot see the panel's storage, ask the panel to pass the numbers across.
    if (!store.persistent || (Object.keys(snap.days).length === 0 && store.get('meta', null) === null)) dialogSide.tell(JSON.stringify({ type: 'need-snapshot' }));
  }
}
start().catch((e) => { const boot = /** @type {any} */ (window).__wg; if (boot && boot.fail) boot.fail(e); });
