import test from 'node:test';
import assert from 'node:assert/strict';
import { emptySnapshot } from '../../src/js/core/model.js';
import { targetFor, isWritingDay, writingDays, deadlineStatus, plannedBy, goalProblem } from '../../src/js/core/pacing.js';
import { streaks, dayOutcome } from '../../src/js/core/streak.js';
import { summary, daySeries, perDocument, dayEntries } from '../../src/js/core/stats.js';

function snapWith(goal, words = {}) {
  const s = emptySnapshot();
  Object.assign(s.goal, goal);
  s.docs.a = { id: 'a', nm: 'Thesis.docx' };
  for (const [day, w] of Object.entries(words)) s.days[day] = { a: { n: w, ev: [], h: {}, rb: 0, u: 1 } };
  return s;
}
const MF = [false, true, true, true, true, true, false];
const deadline = { mode: 'deadline', toGo: 24000, start: '2026-11-30', due: '2026-12-18', days: MF, dueDay: true };

test('worked example: 24,000 words over 15 weekdays re-balances', () => {
  assert.equal(writingDays(deadline, '2026-11-30', '2026-12-18'), 15);
  let s = snapWith(deadline);
  assert.equal(targetFor(s, '2026-11-30'), 1600);
  s = snapWith(deadline, { '2026-11-30': 1900 });
  assert.equal(targetFor(s, '2026-12-01'), 1579);
  assert.equal(targetFor(s, '2026-12-02'), 1700);          // Tuesday was missed
  s = snapWith(deadline, { '2026-11-30': 1900, '2026-12-02': 1700, '2026-12-03': 1500 });
  assert.equal(targetFor(s, '2026-12-04'), Math.ceil(18900 / 11));
  assert.equal(targetFor(s, '2026-12-05'), 0);             // Saturday
  const st = deadlineStatus(s, '2026-12-04');
  assert.equal(st.done, 5100); assert.equal(st.remaining, 18900); assert.equal(st.daysLeft, 11);
  assert.equal(st.average, 1275);
  assert.equal(plannedBy(deadline, '2026-12-04'), 8000);
  assert.equal(st.ahead, 5100 - 8000);
  assert.equal(st.finish, '2026-12-25');                   // 15 more weekdays after Fri 4 Dec
});

test('edges: before start, due today, late, complete, negative day, floor', () => {
  let s = snapWith(deadline, { '2026-11-28': 900 });
  assert.equal(targetFor(s, '2026-11-28'), 0);
  assert.equal(deadlineStatus(s, '2026-11-28').state, 'before');
  assert.equal(deadlineStatus(s, '2026-11-28').done, 0, 'words before the start do not count');
  s = snapWith(deadline, { '2026-12-01': 20000 });
  assert.equal(targetFor(s, '2026-12-18'), 4000);
  assert.equal(deadlineStatus(s, '2026-12-18').state, 'dueToday');
  assert.equal(targetFor(snapWith({ ...deadline, dueDay: false }, {}), '2026-12-18'), 0);
  assert.equal(deadlineStatus(s, '2026-12-21').state, 'late');
  assert.equal(targetFor(s, '2026-12-21'), 0);
  s = snapWith(deadline, { '2026-12-01': 24000 });
  assert.equal(deadlineStatus(s, '2026-12-02').state, 'complete');
  assert.equal(targetFor(s, '2026-12-02'), 0);
  s = snapWith(deadline, { '2026-11-30': 1900, '2026-12-01': -400 });
  assert.equal(targetFor(s, '2026-12-02'), 1700, 'a negative day counts as zero by default');
  s.set.floorZero = false;
  assert.equal(targetFor(s, '2026-12-02'), Math.ceil(22500 / 13));
});

test('fixed goal and no goal', () => {
  const s = snapWith({ mode: 'fixed', perDay: 500, days: MF });
  assert.equal(targetFor(s, '2026-11-30'), 500);
  assert.equal(targetFor(s, '2026-11-29'), 0);
  assert.equal(targetFor(snapWith({ mode: 'none' }), '2026-11-30'), null);
  assert.ok(isWritingDay(s.goal, '2026-12-25'));
});

test('goal form problems are explained', () => {
  assert.equal(goalProblem({ ...deadline }, '2026-11-28'), null);
  assert.match(goalProblem({ ...deadline, due: '2026-11-01' }, '2026-11-28'), /before the start/);
  assert.match(goalProblem({ ...deadline, days: Array(7).fill(false) }, '2026-11-28'), /at least one day/);
  assert.match(goalProblem({ ...deadline, toGo: 0 }, '2026-11-28'), /how many words/);
  assert.match(goalProblem({ ...deadline, start: '2026-12-19', due: '2026-12-20' }, '2026-11-28'), /no writing days/);
  assert.match(goalProblem({ mode: 'fixed', perDay: 0, days: MF }, '2026-11-28'), /each day/);
});

test('streaks: rest days are skipped, today pending does not break, a miss does', () => {
  const g = { mode: 'fixed', perDay: 500, days: MF };
  // Mon 23 .. Fri 27 met, weekend rest, Mon 30 today not yet met
  let s = snapWith(g, { '2026-11-23': 500, '2026-11-24': 700, '2026-11-25': 500, '2026-11-26': 900, '2026-11-27': 500, '2026-11-30': 100 });
  assert.deepEqual(streaks(s, '2026-11-30'), { current: 5, longest: 5 });
  s.days['2026-11-30'].a.n = 500;
  assert.equal(streaks(s, '2026-11-30').current, 6);
  s = snapWith(g, { '2026-11-23': 500, '2026-11-24': 100, '2026-11-25': 500, '2026-11-26': 900 });
  assert.deepEqual(streaks(s, '2026-11-26'), { current: 2, longest: 2 });
  assert.equal(dayOutcome(s, '2026-11-28', '2026-11-30'), 'rest');
  // remembered targets win for past days
  s.targets['2026-11-24'] = { t: 100, rest: false };
  assert.equal(streaks(s, '2026-11-26').current, 4);
  // no goal: any words count
  s = snapWith({ mode: 'none' }, { '2026-11-25': 5, '2026-11-26': 1 });
  assert.equal(streaks(s, '2026-11-26').current, 2);
});

test('summaries, events and overrides', () => {
  const s = snapWith({ mode: 'fixed', perDay: 500, days: MF }, { '2026-11-25': 300, '2026-11-26': 800 });
  s.days['2026-11-26'].a.ev = [{ i: 'e1', t: 5, w: 1200, k: 'paste', c: 1 }, { i: 'e2', t: 6, w: -900, k: 'cut', c: 0 }];
  s.extra['2026-11-26'] = { m: [{ i: 'm1', t: 7, w: 50, note: 'Notebook' }], ov: {} };
  assert.equal(summary(s, '2026-11-26').today, 2050);
  s.extra['2026-11-26'].ov['a/e1'] = 0; s.extra['2026-11-26'].ov['a/e2'] = 1;
  assert.equal(summary(s, '2026-11-26').today, 0, '800 - 900 + 50 = -50, floored');
  const lines = dayEntries(s, '2026-11-26');
  assert.deepEqual(lines.map((l) => [l.type, l.words, l.counted]), [['typed', 800, true], ['paste', 1200, false], ['cut', -900, true], ['manual', 50, true]]);
  assert.equal(daySeries(s, '2026-11-25', '2026-11-26', '2026-11-26')[0].target, 500);
  assert.deepEqual(perDocument(s, '2026-11-25', '2026-11-26').map((r) => [r.name, r.words]), [['Thesis.docx', 200], ['Added by hand', 50]]);
});
