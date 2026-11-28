// Streaks. Pure.
// A streak day is a writing day on which the target was met. Rest days are skipped:
// they neither break a streak nor add to it. With no goal, any day with words counts.
import { addDays } from './time.js';
import { dayTotal, recordedDays } from './model.js';
import { isWritingDay, targetFor } from './pacing.js';

/** @returns {'met' | 'missed' | 'rest'} */
export function dayOutcome(snap, day, today) {
  const g = snap.goal;
  const total = dayTotal(snap, day);
  if (g.mode === 'none') return total >= 1 ? 'met' : 'missed';
  const stored = snap.targets[day];
  let target;
  if (day === today || stored === undefined) {
    if (g.mode === 'deadline' && g.start && day < g.start) return total >= 1 ? 'met' : 'rest';
    if (!isWritingDay(g, day)) return 'rest';
    target = targetFor(snap, day);
  } else {
    if (stored === null) return total >= 1 ? 'met' : 'missed';
    if (stored.rest) return 'rest';
    target = stored.t;
  }
  if (target === 0) return 'met';
  return total >= target ? 'met' : 'missed';
}

export function streaks(snap, today) {
  const days = recordedDays(snap);
  const first = days.length ? days[0] : today;
  let current = 0;
  for (let d = today, i = 0; d >= first && i < 4000; d = addDays(d, -1), i++) {
    const o = dayOutcome(snap, d, today);
    if (o === 'met') current++;
    else if (o === 'missed' && d !== today) break;
  }
  let longest = 0, run = 0;
  for (let d = first, i = 0; d <= today && i < 4000; d = addDays(d, 1), i++) {
    const o = dayOutcome(snap, d, today);
    if (o === 'met') { run++; longest = Math.max(longest, run); } else if (o === 'missed' && d !== today) run = 0;
  }
  return { current, longest: Math.max(longest, current) };
}
