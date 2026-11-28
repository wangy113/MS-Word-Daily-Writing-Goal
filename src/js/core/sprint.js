// Timed sprints. Pure. Time comes from the wall clock, so a reloaded panel carries on.
import { newId } from './model.js';

export const PRESETS = [10, 15, 25, 45];
export const startSprint = (now, minutes) => ({ i: newId(), t0: now, dur: Math.max(1, Math.round(minutes)) * 60000 });
/** Milliseconds left, never negative and never more than the sprint's length (clock changes). */
export const remaining = (sp, now) => Math.min(sp.dur, Math.max(0, sp.t0 + sp.dur - now));
export const isOver = (sp, now) => remaining(sp, now) === 0;
/** @param {number} words typed during the sprint @param {boolean} [early] stopped by the user */
export function finishSprint(sp, words, now, day, early = false) {
  const ms = early ? Math.min(sp.dur, Math.max(1000, now - sp.t0)) : sp.dur;
  return { i: sp.i, t0: sp.t0, ms, w: words, day, wpm: Math.round(words / (ms / 60000) * 10) / 10 };
}
export const clock = (ms) => { const s = Math.ceil(ms / 1000); return Math.floor(s / 60) + ':' + String(s % 60).padStart(2, '0'); };
