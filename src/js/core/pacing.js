// Targets, the plan line and projections. Pure.
import { addDays, diffDays, weekday, daysBetween } from './time.js';
import { dayTotal } from './model.js';

/** Does the user write on this day under this goal? */
export function isWritingDay(goal, day) {
  if (!goal.days[weekday(day)]) return false;
  if (goal.mode !== 'deadline') return true;
  if (!goal.start || !goal.due) return false;
  if (day < goal.start) return false;
  return day < goal.due || (day === goal.due && goal.dueDay);
}

/** Number of writing days from a to b inclusive. */
export function writingDays(goal, a, b) {
  if (!a || !b || diffDays(a, b) < 0) return 0;
  let n = 0;
  for (const d of daysBetween(a, b)) if (isWritingDay(goal, d)) n++;
  return n;
}

/** Words counted toward a deadline goal before `day` (from the goal's start). */
export function doneBefore(snap, day) {
  const g = snap.goal;
  if (g.mode !== 'deadline' || !g.start || day <= g.start) return 0;
  let t = 0;
  const seen = new Set([...Object.keys(snap.days), ...Object.keys(snap.extra)]);
  for (const d of seen) if (d >= g.start && d < day) t += dayTotal(snap, d);
  return t;
}

/**
 * The number to write on `day`. null when there is no goal.
 * Deadline: what is left before the day starts, shared over the writing days left.
 */
export function targetFor(snap, day) {
  const g = snap.goal;
  if (g.mode === 'none') return null;
  if (g.mode === 'fixed') return isWritingDay(g, day) ? Math.max(0, Math.round(g.perDay)) : 0;
  if (!g.start || !g.due || !isWritingDay(g, day)) return 0;
  const left = writingDays(g, day, g.due);
  if (left <= 0) return 0;
  return Math.ceil(Math.max(0, g.toGo - doneBefore(snap, day)) / left);
}

/** Where the plan says the running total should be by the end of `day`. */
export function plannedBy(goal, day) {
  if (goal.mode !== 'deadline' || !goal.start || !goal.due) return null;
  const all = writingDays(goal, goal.start, goal.due);
  if (all <= 0) return 0;
  if (day < goal.start) return 0;
  const upTo = diffDays(day, goal.due) < 0 ? goal.due : day;
  return Math.round(goal.toGo * writingDays(goal, goal.start, upTo) / all);
}

/**
 * Everything the Goal view needs for a deadline goal.
 * @returns {null | {toGo: number, done: number, remaining: number, daysLeft: number, state: 'before'|'running'|'dueToday'|'late'|'complete',
 *   ahead: number, average: number | null, finish: string | null, daysLate: number}}
 */
export function deadlineStatus(snap, today) {
  const g = snap.goal;
  if (g.mode !== 'deadline' || !g.start || !g.due) return null;
  const done = doneBefore(snap, today) + (today >= g.start ? dayTotal(snap, today) : 0);
  const remaining = Math.max(0, g.toGo - done);
  const daysLeft = writingDays(g, today < g.start ? g.start : today, g.due);
  let state = 'running';
  if (remaining === 0 && g.toGo > 0) state = 'complete';
  else if (today < g.start) state = 'before';
  else if (diffDays(g.due, today) > 0) state = 'late';
  else if (today === g.due) state = 'dueToday';
  // Ahead or behind: against where the plan says you should be at the end of today.
  const ahead = done - (plannedBy(g, today) || 0);
  // Average over the last 14 writing days before today (needs at least 3).
  let n = 0, sum = 0;
  for (let d = addDays(today, -1), i = 0; i < 60 && n < 14 && d >= g.start; d = addDays(d, -1), i++) {
    if (g.days[weekday(d)]) { n++; sum += dayTotal(snap, d); }
  }
  const average = n >= 3 ? sum / n : null;
  let finish = null;
  if (average && average > 0 && remaining > 0) {
    let need = Math.ceil(remaining / average);
    let d = today;
    for (let i = 0; i < 3650 && need > 0; i++) { d = addDays(d, 1); if (g.days[weekday(d)]) need--; }
    finish = d;
  }
  return { toGo: g.toGo, done, remaining, daysLeft, state: /** @type {any} */ (state), ahead, average, finish, daysLate: Math.max(0, diffDays(g.due, today)) };
}

/** Checks a goal the user typed in. Returns a plain message, or null when it is fine. */
export function goalProblem(goal, today) {
  if (goal.mode === 'none') return null;
  if (!goal.days.some(Boolean)) return 'Pick at least one day of the week to write on.';
  if (goal.mode === 'fixed') return goal.perDay > 0 ? null : 'Enter how many words you want to write each day.';
  if (!(goal.toGo > 0)) return 'Enter how many words you still need to write.';
  if (!goal.due) return 'Choose the date it is due.';
  if (!goal.start) return 'Choose a start date.';
  if (goal.due < goal.start) return 'The due date is before the start date.';
  if (goal.due < today) return 'The due date has already passed.';
  if (writingDays(goal, goal.start < today ? today : goal.start, goal.due) === 0) return 'There are no writing days left before the due date. Add a weekday or move the date.';
  return null;
}
