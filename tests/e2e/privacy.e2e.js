import test, { before, after } from 'node:test';
import assert from 'node:assert/strict';
import { setup, started, OFFICE_URL } from './harness.js';

let t;
before(async () => { t = await setup(); });
after(async () => { await t.close(); });

test('the pages ask the network for nothing except their own files and the Office library', async () => {
  const ctx = await t.context();
  const page = await t.open(ctx, 'taskpane.html', { text: 'one two three' });
  await started(page);
  await page.waitForFunction(() => window.__wgApp.tracker.state.status === 'tracking');
  await page.evaluate(() => window.__fake.type(120));
  await page.waitForFunction(() => window.__wgApp.total() === 120);
  for (const tab of ['history', 'sprint', 'settings']) await page.evaluate((x) => window.__wgApp.pane.go(x, 'backup'), tab);
  const [dash] = await Promise.all([ctx.waitForEvent('page'), page.evaluate(() => window.__wgApp.pane.go('today')).then(() => page.getByRole('button', { name: 'Dashboard' }).click())]);
  await dash.waitForSelector('.tile-n');
  const outside = ctx.requests.filter((u) => !u.startsWith(t.url + '/') && u !== OFFICE_URL);
  assert.deepEqual(outside, []);
  await ctx.close();
});

test('the dashboard runs under its content-security policy with no violations, with the real Office library too', async () => {
  for (const office of ['fake', 'real']) {
    const ctx = await t.context({ office });
    const page = await t.open(ctx, 'dashboard.html');
    const violations = [];
    await page.exposeFunction('__violation', (v) => violations.push(v));
    await page.evaluate(() => document.addEventListener('securitypolicyviolation', (e) => window.__violation(e.violatedDirective + ' ' + e.blockedURI)));
    await page.reload();
    await page.waitForSelector('.tiles');
    const csp = await page.evaluate(() => document.querySelector('meta[http-equiv="Content-Security-Policy"]').content);
    assert.match(csp, /default-src 'none'/); assert.match(csp, /connect-src 'self'/);
    assert.deepEqual(violations, [], office);
    assert.deepEqual(page.errors.filter((e) => /Content Security|Refused/i.test(e)), [], office);
    await ctx.close();
  }
});
