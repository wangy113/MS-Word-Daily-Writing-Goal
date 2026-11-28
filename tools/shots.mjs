// Takes screenshots of every view with sample data, for visual review. Output: tests/e2e/shots/
import fs from 'node:fs';
import path from 'node:path';
import { setup, started, SHOTS } from '../tests/e2e/harness.js';

const t = await setup();
fs.mkdirSync(SHOTS, { recursive: true });
const seed = () => {
  if (localStorage.getItem('wg1:meta')) return;
  const pad = (n) => String(n).padStart(2, '0');
  const key = (d) => d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
  const now = new Date(); if (now.getHours() < 3) now.setDate(now.getDate() - 1);
  let r = 7; const rnd = () => { r = (r * 16807) % 2147483647; return r / 2147483647; };
  const start = new Date(now); start.setDate(start.getDate() - 20);
  const due = new Date(now); due.setDate(due.getDate() + 24);
  localStorage.setItem('wg1:meta', JSON.stringify({ schema: 1, created: 1, backupAt: Date.now() }));
  localStorage.setItem('wg1:set', JSON.stringify({ marker: 'never' }));
  localStorage.setItem('wg1:goal', JSON.stringify({ rev: 1, mode: 'deadline', toGo: 30000, start: key(start), due: key(due), dueDay: true, days: [false, true, true, true, true, true, false], perDay: 500 }));
  localStorage.setItem('wg1:doc:d1', JSON.stringify({ id: 'd1', nm: 'Chapter 3 - Methods.docx', on: true, u: 'x1', g: null, cb: 9000, cn: 0, c0: 0, src: 'body', t: 1 }));
  localStorage.setItem('wg1:doc:d2', JSON.stringify({ id: 'd2', nm: 'Course map review notes.docx', on: true, u: 'x2', g: null, cb: 2000, cn: 0, c0: 0, src: 'body', t: 1 }));
  for (let i = 100; i >= 1; i--) {
    const d = new Date(now); d.setDate(d.getDate() - i);
    const wd = d.getDay(); if (wd === 0 || wd === 6 || rnd() < 0.18) continue;
    const n = Math.round(300 + rnd() * 1100);
    localStorage.setItem('wg1:d:' + key(d) + ':d1', JSON.stringify({ n, ev: [], h: {}, rb: 0, u: d.getTime() }));
    if (rnd() < 0.3) localStorage.setItem('wg1:d:' + key(d) + ':d2', JSON.stringify({ n: Math.round(rnd() * 400), ev: [], h: {}, rb: 0, u: d.getTime() }));
  }
  localStorage.setItem('wg1:spl', JSON.stringify([{ i: 's1', t0: 1, ms: 1500000, w: 612, day: key(now), wpm: 24.5 }, { i: 's2', t0: 2, ms: 900000, w: 301, day: key(now), wpm: 20.1 }]));
};
for (const dark of [false, true]) {
  for (const width of [320, 350]) {
    const ctx = await t.context({ viewport: { width, height: 760 } });
    await ctx.addInitScript(seed);
    const page = await t.open(ctx, 'taskpane.html', { url: 'C:\\w\\Chapter 4 - Results.docx', text: Array(1840).fill('w').join(' '), dark });
    await started(page);
    await page.waitForFunction(() => window.__wgApp.tracker.state.status === 'tracking');
    await page.evaluate(() => window.__fake.type(430)); await page.waitForTimeout(1600);
    await page.evaluate(() => window.__fake.type(60)); await page.waitForTimeout(1600);
    const tag = `${width}${dark ? '-dark' : ''}`;
    const shot = (name) => page.screenshot({ path: path.join(SHOTS, `${name}-${tag}.png`), fullPage: true });
    await shot('today');
    if (width === 350) {
      await page.evaluate(() => window.__wgApp.pane.go('history')); await page.waitForTimeout(100); await shot('history');
      await page.evaluate(() => window.__wgApp.pane.go('sprint')); await page.waitForTimeout(100); await shot('sprint');
      await page.evaluate(() => window.__wgApp.tracker.startSprint(25)); await page.waitForTimeout(1200); await shot('sprint-running');
      await page.evaluate(() => window.__wgApp.tracker.endSprint(true));
      await page.evaluate(() => window.__wgApp.pane.go('settings', 'goal')); await page.waitForTimeout(100); await shot('settings-goal');
      await page.evaluate(() => window.__wgApp.pane.go('settings', 'backup')); await page.waitForTimeout(100); await shot('settings-backup');
      const dash = await ctx.newPage(); await dash.setViewportSize({ width: 1280, height: 900 });
      await dash.addInitScript((c) => { window.__fakeConfig = c; }, { dark });
      await dash.goto(t.url + '/dashboard.html'); await dash.waitForSelector('.tile-n');
      await dash.screenshot({ path: path.join(SHOTS, `dashboard-${dark ? 'dark' : 'light'}.png`), fullPage: true });
    }
    await ctx.close();
  }
}
const ctx = await t.context({ viewport: { width: 350, height: 700 } });
const fresh = await t.open(ctx, 'taskpane.html', { url: 'C:\\w\\New.docx', text: 'one two three' });
await started(fresh); await fresh.waitForTimeout(800);
await fresh.screenshot({ path: path.join(SHOTS, 'today-firstrun-350.png'), fullPage: true });
await t.close();
console.log('shots written to', SHOTS);
