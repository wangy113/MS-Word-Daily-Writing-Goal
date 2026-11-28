// Small hand-drawn SVG charts. One hue for magnitude, neutral ink for the target/plan,
// thin marks, a hover/focus tooltip on every mark, and colours taken from CSS variables.
import { h, s, fmt } from './dom.js';
import { niceDay, weekday, addDays, weekStart, monthName, diffDays } from '../core/time.js';

let tip = null;
function tooltip() {
  if (!tip) { tip = h('div', { class: 'tip', role: 'tooltip' }); tip.hidden = true; document.body.append(tip); }
  return tip;
}
function showTip(target, text) {
  const t = tooltip();
  t.textContent = text; t.hidden = false;
  const r = target.getBoundingClientRect();
  const w = t.offsetWidth, x = Math.min(innerWidth - w - 6, Math.max(6, r.left + r.width / 2 - w / 2));
  t.style.left = x + scrollX + 'px';
  t.style.top = Math.max(4, r.top - t.offsetHeight - 6) + scrollY + 'px';
}
function hoverable(el, text) {
  el.setAttribute('tabindex', '0');
  el.setAttribute('aria-label', text);
  el.addEventListener('pointerenter', () => showTip(el, text));
  el.addEventListener('pointerleave', () => { tooltip().hidden = true; });
  el.addEventListener('focus', () => showTip(el, text));
  el.addEventListener('blur', () => { tooltip().hidden = true; });
  return el;
}
const niceMax = (v) => { if (v <= 0) return 100; const p = Math.pow(10, Math.floor(Math.log10(v))); const m = v / p; return (m <= 1 ? 1 : m <= 1.5 ? 1.5 : m <= 2 ? 2 : m <= 3 ? 3 : m <= 4 ? 4 : m <= 5 ? 5 : m <= 7.5 ? 7.5 : 10) * p; };

/** Progress ring. `ratio` 0..1+, `met` draws the full ring in the "done" colour. */
export function ring(ratio, met, size = 132) {
  const r = size / 2 - 8, c = 2 * Math.PI * r, p = Math.max(0, Math.min(1, ratio || 0));
  return s('svg', { class: 'ring' + (met ? ' is-met' : ''), viewBox: `0 0 ${size} ${size}`, width: size, height: size, 'aria-hidden': 'true' },
    s('circle', { class: 'ring-track', cx: size / 2, cy: size / 2, r, fill: 'none', 'stroke-width': 8 }),
    p > 0 ? s('circle', { class: 'ring-fill', cx: size / 2, cy: size / 2, r, fill: 'none', 'stroke-width': 8, 'stroke-linecap': 'round',
      'stroke-dasharray': `${c * p} ${c}`, transform: `rotate(-90 ${size / 2} ${size / 2})` }) : null);
}

/**
 * Daily bars with the target drawn as a step line.
 * @param {{day: string, total: number, target: number | null, writing: boolean}[]} rows
 */
export function dayBars(rows, { width = 320, height = 140, today = '', onPick = null } = {}) {
  const padL = 30, padB = 18, padT = 6, W = width - padL - 2, H = height - padB - padT;
  const max = niceMax(Math.max(1, ...rows.map((r) => Math.max(r.total, r.target || 0))));
  const step = W / rows.length, bw = Math.max(2, Math.min(22, step - 2));
  const y = (v) => padT + H - (Math.max(0, v) / max) * H;
  const svg = s('svg', { class: 'chart bars', viewBox: `0 0 ${width} ${height}`, width: '100%', role: 'img', 'aria-label': 'Words written each day' });
  for (const g of [0, 0.5, 1]) {
    svg.append(s('line', { class: 'grid', x1: padL, x2: width - 2, y1: y(max * g), y2: y(max * g) }),
      s('text', { class: 'axis', x: padL - 4, y: y(max * g) + 3, 'text-anchor': 'end' }, fmt(max * g)));
  }
  rows.forEach((r, i) => {
    const x = padL + i * step + (step - bw) / 2;
    const hgt = Math.max(r.total > 0 ? 2 : 0, (Math.max(0, r.total) / max) * H);
    const label = niceDay(r.day) + ': ' + fmt(r.total) + ' words' + (r.target ? ' of ' + fmt(r.target) : r.target === 0 && !r.writing ? ' (rest day)' : '');
    const g = s('g', { class: 'bar' + (r.day === today ? ' is-today' : '') + (r.target && r.total >= r.target ? ' is-met' : '') });
    g.append(s('rect', { class: 'hit', x: padL + i * step, y: padT, width: step, height: H, fill: 'transparent' }));
    if (hgt > 0) g.append(s('path', { class: 'fill', d: `M${x},${y(0)} v${-(hgt - Math.min(3, hgt))} q0,${-Math.min(3, hgt)} ${Math.min(3, bw / 2)},${-Math.min(3, hgt)} h${bw - 2 * Math.min(3, bw / 2)} q${Math.min(3, bw / 2)},0 ${Math.min(3, bw / 2)},${Math.min(3, hgt)} v${hgt - Math.min(3, hgt)} z` }));
    hoverable(g, label);
    if (onPick) { g.style.cursor = 'pointer'; g.addEventListener('click', () => onPick(r.day)); g.addEventListener('keydown', (e) => { if (e.key === 'Enter') onPick(r.day); }); }
    svg.append(g);
    if (r.target) svg.append(s('line', { class: 'target', x1: padL + i * step + 1, x2: padL + (i + 1) * step - 1, y1: y(r.target), y2: y(r.target) }));
    const every = rows.length > 14 ? 7 : rows.length > 7 ? 2 : 1;
    if ((rows.length - 1 - i) % every === 0) svg.append(s('text', { class: 'axis', x: padL + i * step + step / 2, y: height - 4, 'text-anchor': 'middle' }, rows.length > 7 ? String(Number(r.day.slice(8))) : niceDay(r.day).slice(0, 3)));
  });
  return svg;
}

/** Calendar heatmap: one column per week (Monday first), darker = more words. */
export function heatmap(rows, { today = '', cell = 14, gap = 2 } = {}) {
  if (!rows.length) return h('div');
  const first = weekStart(rows[0].day);
  const weeks = Math.floor(diffDays(first, rows[rows.length - 1].day) / 7) + 1;
  const max = Math.max(1, ...rows.map((r) => r.total));
  const left = 18, top = 14, width = left + weeks * (cell + gap), height = top + 7 * (cell + gap);
  const svg = s('svg', { class: 'chart heat', viewBox: `0 0 ${width} ${height}`, width, height, role: 'img', 'aria-label': 'Calendar of words written' });
  ['M', 'W', 'F'].forEach((d, i) => svg.append(s('text', { class: 'axis', x: 0, y: top + (i * 2) * (cell + gap) + cell - 3 }, d)));
  let lastMonth = '';
  for (const r of rows) {
    const w = Math.floor(diffDays(first, r.day) / 7), d = (weekday(r.day) + 6) % 7;
    const level = r.total <= 0 ? 0 : Math.min(4, 1 + Math.floor((r.total / max) * 3.999));
    const m = monthName(r.day);
    if (d === 0 && m !== lastMonth) { svg.append(s('text', { class: 'axis', x: left + w * (cell + gap), y: 9 }, m)); lastMonth = m; }
    svg.append(hoverable(s('rect', { class: 'cell l' + level + (r.day === today ? ' is-today' : ''), x: left + w * (cell + gap), y: top + d * (cell + gap), width: cell, height: cell, rx: 3 }),
      niceDay(r.day) + ': ' + fmt(r.total) + ' words'));
  }
  return svg;
}

/** Running total against the straight plan line. */
export function progressLine(actual, plan, { width = 640, height = 220, today = '' } = {}) {
  const padL = 44, padB = 20, padT = 10, padR = 70, W = width - padL - padR, H = height - padB - padT;
  const n = Math.max(actual.length, 2);
  const max = niceMax(Math.max(1, ...actual.map((p) => p.total || 0), ...plan.map((p) => p.total || 0)));
  const x = (i) => padL + (i / (n - 1)) * W, y = (v) => padT + H - (v / max) * H;
  const svg = s('svg', { class: 'chart line', viewBox: `0 0 ${width} ${height}`, width: '100%', role: 'img', 'aria-label': 'Words written so far against the plan' });
  for (const g of [0, 0.5, 1]) svg.append(s('line', { class: 'grid', x1: padL, x2: width - padR, y1: y(max * g), y2: y(max * g) }), s('text', { class: 'axis', x: padL - 6, y: y(max * g) + 3, 'text-anchor': 'end' }, fmt(max * g)));
  const path = (pts) => pts.map((p, i) => (p.total === null ? null : [x(i), y(p.total)])).filter(Boolean).map((p, i) => (i ? 'L' : 'M') + p[0].toFixed(1) + ',' + p[1].toFixed(1)).join(' ');
  if (plan.length) {
    svg.append(s('path', { class: 'plan', d: path(plan), fill: 'none' }));
    svg.append(s('text', { class: 'label', x: x(plan.length - 1) + 6, y: y(plan[plan.length - 1].total) + 4 }, 'Plan'));
  }
  const done = actual.filter((p) => p.total !== null);
  if (done.length) {
    svg.append(s('path', { class: 'actual', d: path(actual), fill: 'none' }));
    const last = done.length - 1;
    svg.append(s('circle', { class: 'dot', cx: x(last), cy: y(done[last].total), r: 4 }));
    svg.append(s('text', { class: 'label strong', x: x(last) + 8, y: y(done[last].total) + 18 }, 'You: ' + fmt(done[last].total)));
  }
  actual.forEach((p, i) => {
    if (i === 0 || i === n - 1 || p.day === today) svg.append(s('text', { class: 'axis', x: x(i), y: height - 4, 'text-anchor': i === 0 ? 'start' : i === n - 1 ? 'end' : 'middle' }, niceDay(p.day).slice(4)));
    const text = niceDay(p.day) + ': ' + (p.total === null ? 'not yet' : fmt(p.total) + ' words') + (plan[i] ? ', plan ' + fmt(plan[i].total) : '');
    svg.append(hoverable(s('rect', { class: 'hit', x: x(i) - W / n / 2, y: padT, width: W / n, height: H, fill: 'transparent' }), text));
  });
  return svg;
}

/** Horizontal bars for "words per document". */
export function nameBars(rows) {
  const max = Math.max(1, ...rows.map((r) => Math.abs(r.words)));
  return h('ul', { class: 'namebars' }, rows.map((r) => h('li', null,
    h('span', { class: 'nb-name', text: r.name, title: r.name }),
    h('span', { class: 'nb-track' }, h('span', { class: 'nb-fill', style: { width: Math.max(1, Math.abs(r.words) / max * 100) + '%' } })),
    h('span', { class: 'nb-val', text: fmt(r.words) }))));
}
export { addDays };
