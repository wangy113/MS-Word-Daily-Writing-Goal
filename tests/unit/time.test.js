import test from 'node:test';
import assert from 'node:assert/strict';
import { dayKey, addDays, diffDays, weekday, daysBetween, weekStart, isDayKey, niceDay } from '../../src/js/core/time.js';

const at = (y, mo, d, h, mi = 0) => new Date(y, mo - 1, d, h, mi).getTime();

test('day starts at the chosen hour', () => {
  assert.equal(dayKey(at(2026, 11, 28, 2, 59), 3), '2026-11-27');
  assert.equal(dayKey(at(2026, 11, 28, 3, 0), 3), '2026-11-28');
  assert.equal(dayKey(at(2026, 11, 28, 0, 0), 0), '2026-11-28');
  assert.equal(dayKey(at(2026, 1, 1, 1, 0), 3), '2025-12-31');
  assert.equal(dayKey(at(2026, 3, 1, 1, 0), 3), '2026-02-28');
});

test('daylight-saving days keep words on the right day (any time zone)', () => {
  // Around every clock change in 2027, walk hour by hour: the key must only ever move forward,
  // and must match the wall clock rule exactly.
  for (const [mo, d] of [[3, 14], [3, 28], [4, 4], [9, 26], [10, 31], [11, 7]]) {
    let last = '';
    for (let t = at(2027, mo, d - 1, 12); t < at(2027, mo, d + 1, 12); t += 15 * 60000) {
      const k = dayKey(t, 3);
      const w = new Date(t);
      const cal = new Date(w.getFullYear(), w.getMonth(), w.getDate() - (w.getHours() < 3 ? 1 : 0));
      assert.equal(k, `${cal.getFullYear()}-${String(cal.getMonth() + 1).padStart(2, '0')}-${String(cal.getDate()).padStart(2, '0')}`);
      assert.ok(k >= last); last = k;
    }
  }
});

test('calendar maths', () => {
  assert.equal(addDays('2026-12-31', 1), '2027-01-01');
  assert.equal(addDays('2028-03-01', -1), '2028-02-29');
  assert.equal(diffDays('2026-11-28', '2026-12-18'), 20);
  assert.equal(weekday('2026-11-30'), 1);
  assert.equal(weekStart('2026-11-29'), '2026-11-23');
  assert.equal(weekStart('2026-11-30'), '2026-11-30');
  assert.deepEqual(daysBetween('2026-11-29', '2026-12-01'), ['2026-11-29', '2026-11-30', '2026-12-01']);
  assert.ok(isDayKey('2026-02-28')); assert.ok(!isDayKey('2026-02-30')); assert.ok(!isDayKey('x'));
  assert.equal(niceDay('2026-11-26'), 'Thu 26 Nov');
});
