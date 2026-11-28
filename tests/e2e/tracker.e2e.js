import test, { before, after } from 'node:test';
import assert from 'node:assert/strict';
import { setup, started } from './harness.js';

let t;
before(async () => { t = await setup(); });
after(async () => { await t.close(); });

const words = (n) => Array(n).fill('word').join(' ');
const total = (page, n, day) => page.waitForFunction(([v, d]) => window.__wgApp.total(d || undefined) === v, [n, day || null], { timeout: 20000 });
const tracking = (page) => page.waitForFunction(() => ['tracking', 'paused', 'follower'].includes(window.__wgApp.tracker.state.status), null, { timeout: 15000 });
async function panel(ctx, fake) { const page = await t.open(ctx, 'taskpane.html', fake); await started(page); await tracking(page); return page; }
const never = { marker: 'never' };
const presetSettings = (ctx, set) => ctx.addInitScript((s) => { if (!localStorage.getItem('wg1:set')) localStorage.setItem('wg1:set', JSON.stringify(s)); }, set);

test('typing counts; words already there do not, until asked; paste and big delete are listed and can be flipped', async () => {
  const ctx = await t.context(); await presetSettings(ctx, never);
  const page = await panel(ctx, { text: words(1000) });
  await total(page, 0);
  await page.evaluate(() => window.__fake.type(12));
  await total(page, 12);
  assert.equal(await page.textContent('.hero .figure-n'), '12');
  await page.getByRole('button', { name: 'Count them' }).click();
  await total(page, 1012);
  await page.getByRole('button', { name: 'Don\u{2019}t count' }).click();
  await total(page, 12);
  await page.evaluate(() => window.__fake.paste(500));
  await total(page, 512);
  await page.getByText('Big paste (+500)').waitFor();
  await page.getByRole('button', { name: 'Don\u{2019}t count' }).click();
  await total(page, 12);
  await page.evaluate(() => window.__fake.deleteWords(200));
  await page.getByText('Big deletion').waitFor();
  await total(page, 12);
  await page.getByRole('button', { name: 'Subtract' }).click();
  await total(page, 0);                                       // 12 - 200, never below zero
  assert.equal(await page.evaluate(() => window.__fake.maxConcurrentRuns), 1);
  assert.deepEqual(page.errors, []);
  await ctx.close();
});

test('two documents add up; the same document in two windows is counted once and hands over', async () => {
  const ctx = await t.context(); await presetSettings(ctx, never);
  const a = await panel(ctx, { url: 'C:\\w\\A.docx' });
  const b = await panel(ctx, { url: 'C:\\w\\B.docx' });
  await a.evaluate(() => window.__fake.type(10));
  await b.evaluate(() => window.__fake.type(7));
  await total(a, 17); await total(b, 17);
  await b.getByText('Also today').waitFor();
  const same = { url: 'C:\\w\\Same.docx', docKey: 'same', shared: true };
  const c = await panel(ctx, same);
  const d = await panel(ctx, same);
  assert.equal(await d.evaluate(() => window.__wgApp.tracker.state.status), 'follower');
  await c.evaluate(() => window.__fake.type(20));
  await total(c, 37); await total(d, 37);
  await c.close();
  await d.waitForFunction(() => window.__wgApp.tracker.state.status === 'tracking', null, { timeout: 25000 });
  await d.evaluate(() => window.__fake.type(3));
  await total(d, 40);
  await ctx.close();
});

test('a copy that carries the same marker becomes its own document', async () => {
  const ctx = await t.context(); await presetSettings(ctx, { marker: 'always' });
  const a = await panel(ctx, { url: 'C:\\w\\Thesis.docx', text: words(100) });
  await a.evaluate(() => window.__fake.type(5));
  await total(a, 5);
  await a.waitForFunction(() => !!window.__fake.doc.settings['wg.id']);
  const guid = await a.evaluate(() => window.__fake.doc.settings);
  assert.equal(guid['Office.AutoShowTaskpaneWithDocument'], true);
  const b = await panel(ctx, { url: 'C:\\w\\Thesis-v2.docx', text: words(400), settings: guid });
  assert.equal(await b.evaluate(() => window.__wgApp.tracker.state.status), 'tracking');
  await b.evaluate(() => window.__fake.type(6));
  await total(b, 11);
  await b.waitForFunction((g) => window.__fake.doc.settings['wg.id'] && window.__fake.doc.settings['wg.id'] !== g, guid['wg.id']);
  assert.equal(await b.evaluate(() => Object.keys(window.__wgApp.data.snap().docs).length), 2);
  await ctx.close();
});

test('co-author edits are not credited; tracked changes count the final text; read-only is never written to', async () => {
  const ctx = await t.context(); await presetSettings(ctx, { marker: 'always' });
  const a = await panel(ctx, { url: 'C:\\w\\Shared.docx' });
  await a.evaluate(() => window.__fake.type(40, { source: 'Remote' }));
  await a.waitForFunction(() => window.__wgApp.tracker.rec.cb === 40);
  await total(a, 0);
  await a.evaluate(() => window.__fake.type(4));
  await total(a, 4);
  const b = await panel(ctx, { url: 'C:\\w\\Tracked.docx', text: words(100), deleted: words(30) });
  assert.equal(await b.evaluate(() => window.__wgApp.tracker.src), 'final');
  await b.evaluate(() => window.__fake.type(5));
  await total(b, 9);
  await b.evaluate(() => window.__fake.trackDelete(3));
  await total(b, 6);
  await b.evaluate(() => window.__fake.acceptAll());
  await b.waitForTimeout(2500);
  await total(b, 6);
  const c = await panel(ctx, { url: 'C:\\w\\Locked.docx', readOnly: true });
  await c.evaluate(() => window.__fake.type(8));
  await total(c, 14);
  assert.equal(await c.evaluate(() => window.__fake.settingsSaves), 0);
  await ctx.close();
});

test('older Word without change events still counts; failed reads recover', async () => {
  const ctx = await t.context(); await presetSettings(ctx, never);
  const a = await panel(ctx, { url: 'C:\\w\\Old.docx', sets: { WordApi: 1.3, DialogApi: 1.1 } });
  await a.evaluate(() => window.__fake.type(9));
  await total(a, 9);
  const b = await panel(ctx, { url: 'C:\\w\\Flaky.docx' });
  await b.evaluate(() => { window.__fake.failNext(2); window.__fake.type(5); });
  await total(b, 14);
  await ctx.close();
});

test('the marker is only written after a yes', async () => {
  const ctx = await t.context();
  const page = await panel(ctx, { url: 'C:\\w\\Ask.docx' });
  assert.equal(await page.evaluate(() => window.__fake.settingsSaves), 0);
  await page.evaluate(() => window.__fake.type(3));
  await page.getByText('Reopen automatically with this document?').waitFor();
  assert.equal(await page.evaluate(() => window.__fake.settingsSaves), 0);
  await page.getByRole('button', { name: 'Yes', exact: true }).click();
  await page.waitForFunction(() => window.__fake.doc.settings['Office.AutoShowTaskpaneWithDocument'] === true);
  await page.evaluate(() => window.__wgApp.pane.go('settings', 'docs'));
  await page.getByRole('button', { name: 'Remove the marker from this document' }).click();
  await page.waitForFunction(() => Object.keys(window.__fake.doc.settings).length === 0);
  await ctx.close();
});

test('day rollover at 3 a.m., growth while closed credited to the saved day, sprint and Save As (fake clock)', async () => {
  const ctx = await t.context(); await presetSettings(ctx, never);
  const page = await ctx.newPage();
  let clockNow = new Date(2026, 10, 28, 23, 0, 0).getTime();
  await page.clock.install({ time: clockNow });
  await page.addInitScript((c) => { window.__fakeConfig = c; }, { url: 'C:\\w\\Night.docx' });
  await page.goto(t.url + '/taskpane.html');
  const tick = async (ms = 2500) => { await page.clock.runFor(ms); clockNow += ms; };
  const jumpTo = async (date) => { const ms = date.getTime() - clockNow; await page.clock.fastForward(ms); clockNow += ms; await tick(); };
  const is = async (n, day) => assert.equal(await page.evaluate((d) => window.__wgApp.total(d), day), n, day);
  const until = async (pg, f) => { for (let i = 0; i < 300; i++) { if (await pg.evaluate(f)) return; await pg.clock.runFor(100); if (pg === page) clockNow += 100; await new Promise((r) => setTimeout(r, 30)); } throw new Error('timed out: ' + f); };
  await until(page, () => !!window.__wgApp && window.__wgApp.tracker.state.status === 'tracking');
  await page.evaluate(() => window.__fake.type(10)); await tick();
  await is(10, '2026-11-28');
  await jumpTo(new Date(2026, 10, 29, 2, 59, 0));
  await page.evaluate(() => window.__fake.type(5)); await tick(1500);
  await is(15, '2026-11-28');
  await jumpTo(new Date(2026, 10, 29, 3, 1, 0));
  await page.evaluate(() => window.__fake.type(7)); await tick();
  await is(7, '2026-11-29'); await is(15, '2026-11-28');
  // sprint: 10 minutes, 30 words typed
  await jumpTo(new Date(2026, 10, 29, 9, 0, 0));
  await page.evaluate(() => window.__wgApp.tracker.startSprint(10));
  await page.evaluate(() => window.__fake.type(30)); await tick();
  await jumpTo(new Date(2026, 10, 29, 9, 10, 5));
  const log = await page.evaluate(() => window.__wgApp.data.snap().sprints);
  assert.equal(log.length, 1); assert.equal(log[0].w, 30); assert.equal(log[0].day, '2026-11-29');
  // Save As: the window now shows another file; it is counted from here as its own document
  await page.evaluate(() => window.__fake.saveAs('C:\\w\\Night-v2.docx'));
  await tick(21000); await tick();
  assert.equal(await page.evaluate(() => window.__wgApp.tracker.rec.nm), 'Night-v2.docx');
  await page.evaluate(() => window.__fake.type(4)); await tick();
  await is(41, '2026-11-29');
  assert.equal(await page.evaluate(() => Object.keys(window.__wgApp.data.snap().docs).length), 2);
  await page.close();
  // two days later the original grew by 300 words with the tracker closed; it was last saved on the 30th
  const again = await ctx.newPage();
  await again.clock.install({ time: new Date(2026, 11, 1, 10, 0, 0) });
  await again.addInitScript((c) => { window.__fakeConfig = c; }, { url: 'C:\\w\\Night.docx', text: Array(52 + 300).fill('w').join(' '), lastSaved: new Date(2026, 10, 30, 16, 0, 0).getTime() });
  await again.goto(t.url + '/taskpane.html');
  await until(again, () => !!window.__wgApp && window.__wgApp.tracker.state.status === 'tracking');
  await again.clock.runFor(1000);
  assert.equal(await again.evaluate(() => window.__wgApp.total('2026-11-30')), 300);
  assert.equal(await again.evaluate(() => window.__wgApp.total('2026-12-01')), 0);
  assert.ok((await again.textContent('#view')).includes('grew by 300 words while the tracker was closed'));
  await ctx.close();
});

test('goal form, deadline pacing and goal met', async () => {
  const ctx = await t.context(); await presetSettings(ctx, never);
  const page = await panel(ctx, { url: 'C:\\w\\Goal.docx' });
  await page.getByRole('button', { name: 'Set a goal' }).click();
  await page.getByText('The same number every day').click();
  await page.fill('#g-per', '20');
  for (const d of ['Sat', 'Sun']) await page.locator('.daybox', { hasText: d }).click();
  await page.getByRole('button', { name: 'Save goal' }).click();
  await page.getByText('20 to go of 20').waitFor();
  await page.evaluate(() => window.__fake.type(25));
  await page.getByText('Goal met, 5 extra').waitFor();
  assert.equal(await page.evaluate(() => { const a = window.__wgApp; return a.data.snap().targets[a.tracker.today()].t; }), 20);
  // deadline: 1,000 more words over the next 10 days
  await page.evaluate(() => { const a = window.__wgApp, d = a.tracker.today(); const due = new Date(Date.UTC(+d.slice(0, 4), +d.slice(5, 7) - 1, +d.slice(8) + 9)).toISOString().slice(0, 10);
    a.tracker.setGoal({ mode: 'deadline', toGo: 1000, start: d, due, dueDay: true, days: Array(7).fill(true), perDay: 0 }); });
  await page.getByText('75 to go of 100').waitFor();
  await page.getByText('25 of 1,000 written').waitFor();
  await ctx.close();
});

test('backup into a Word document, wipe, and restore without double counting', async () => {
  const ctx = await t.context(); await presetSettings(ctx, { marker: 'always' });
  const page = await panel(ctx, { url: 'C:\\w\\Keep.docx' });
  await page.evaluate(() => window.__fake.type(33));
  await total(page, 33);
  await page.waitForFunction(() => !!window.__fake.doc.settings['wg.id']);
  await page.evaluate(() => window.__wgApp.pane.go('settings', 'backup'));
  await page.getByRole('button', { name: 'Save a backup as a Word document' }).click();
  await page.waitForFunction(() => window.__fake.createdDocs.length === 1);
  const { text, marker } = await page.evaluate(() => ({ text: window.__fake.createdDocs[0].join('\n'), marker: window.__fake.doc.settings }));
  assert.match(text, /WG-BACKUP-1:/);
  await ctx.close();
  // a new profile: storage is empty, the document still carries its marker
  const ctx2 = await t.context(); await presetSettings(ctx2, { marker: 'always' });
  const p2 = await panel(ctx2, { url: 'C:\\w\\Keep.docx', text: words(33), settings: marker });
  await p2.getByText('history seems to have been cleared').waitFor();
  await p2.getByRole('button', { name: 'Restore a backup' }).click();
  await p2.locator('textarea[aria-label="Backup text"]').fill(text);
  await p2.getByRole('button', { name: 'Restore from the pasted text' }).click();
  await total(p2, 33);
  await p2.getByRole('button', { name: 'Restore from the pasted text' }).click();   // twice changes nothing
  await p2.waitForTimeout(300);
  await total(p2, 33);
  await p2.evaluate(() => window.__fake.type(2));
  await total(p2, 35);
  await ctx2.close();
});

test('dashboard opens from the panel and shows the same numbers; browser mode adds words by hand', async () => {
  const ctx = await t.context(); await presetSettings(ctx, never);
  const page = await panel(ctx, { url: 'C:\\w\\Dash.docx' });
  await page.evaluate(() => window.__fake.type(42));
  await total(page, 42);
  const [dash] = await Promise.all([ctx.waitForEvent('page'), page.getByRole('button', { name: 'Dashboard' }).click()]);
  await dash.waitForSelector('.tile-n');
  assert.equal(await dash.locator('.tile-n').first().textContent(), '42');
  await page.evaluate(() => window.__fake.type(8));
  await dash.waitForFunction(() => document.querySelector('.tile-n').textContent === '50');
  assert.deepEqual(dash.errors || [], []);
  await ctx.close();
  const web = await t.context({ office: 'real' });
  const w = await t.open(web, 'taskpane.html'); await started(w);
  await w.getByRole('button', { name: 'Add words' }).click();
  await w.fill('#add-n', '250');
  await w.getByRole('button', { name: 'Add words' }).click();
  await total(w, 250);
  await web.close();
});
