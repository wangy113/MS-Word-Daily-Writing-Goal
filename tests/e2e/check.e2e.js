import test, { before, after } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { setup, started, SHOTS } from './harness.js';
const openCheck = async (page) => { await started(page); await page.evaluate(() => window.__wgApp.pane.go('settings', 'check')); await page.waitForFunction(() => !!window.__wgApp.check); };

let t;
before(async () => { t = await setup(); fs.mkdirSync(SHOTS, { recursive: true }); });
after(async () => { await t.close(); });

test('inside Word: live count follows typing, events are seen, report has numbers only', async () => {
  const ctx = await t.context();
  const page = await t.open(ctx, 'taskpane.html', { text: 'alpha beta gamma secretword', notes: 'one two' });
  await openCheck(page);
  await page.waitForSelector('.check-host .figure-n');
  assert.equal(await page.textContent('.check-host .figure-n'), '6');
  await page.evaluate(() => window.__fake.type(10));
  await page.waitForFunction(() => document.querySelector('.check-host .figure-n').textContent === '16');
  await page.fill('#chk-status', '16');
  await page.waitForSelector('.note.is-ok');
  const report = await page.evaluate(() => window.__wgApp.check.report());
  assert.match(report, /mode=word/);
  assert.match(report, /count\.body words=14/);
  assert.match(report, /count\.notes words=2/);
  assert.match(report, /events registered=yes local=1/);
  assert.match(report, /statusbar=16 diffBody=-2 diffBodyPlusNotes=0/);
  assert.match(report, /document location=local/);
  assert.ok(!report.includes('secretword') && !report.includes('Draft'), 'report must not contain text or file names');
  assert.equal(await page.evaluate(() => window.__fake.maxConcurrentRuns), 1, 'Word.run calls never overlap');
  assert.deepEqual(page.errors, []);
  await page.screenshot({ path: path.join(SHOTS, 'check-word-350.png'), fullPage: true });
  await ctx.close();
});

test('two panels see each other; storage survives a reload', async () => {
  const ctx = await t.context();
  const a = await t.open(ctx, 'taskpane.html', { text: 'one two' });
  const b = await t.open(ctx, 'taskpane.html', { text: 'three' });
  await openCheck(a); await openCheck(b);
  await a.waitForFunction(() => window.__wgApp.check.state.panes === 2, null, { timeout: 10000 });
  await b.close();
  await a.reload(); await openCheck(a);
  assert.equal(await a.evaluate(() => window.__wgApp.check.state.storage.restartOk), true);
  await ctx.close();
});

test('pop-out window opens, reads storage and exchanges messages; marker test restores the document', async () => {
  const ctx = await t.context();
  const page = await t.open(ctx, 'taskpane.html', { text: 'one two' });
  await openCheck(page);
  const [popup] = await Promise.all([ctx.waitForEvent('page'), page.getByRole('button', { name: 'Test the window' }).click()]);
  await page.waitForFunction(() => { const d = window.__wgApp.check.state.dialog; return d.seesStorage && d.messageUp && d.messageDown; });
  await Promise.all([popup.waitForEvent('close'), popup.getByRole('button', { name: 'Close' }).click()]);
  await page.getByRole('button', { name: 'Test on this document' }).click();
  await page.waitForFunction(() => window.__wgApp.check.state.marker.removed === true);
  const m = await page.evaluate(() => ({ m: window.__wgApp.check.state.marker, bag: window.__fake.doc.settings }));
  assert.equal(m.m.ok, true); assert.equal(m.m.readBack, true); assert.equal(m.m.savedAfter, false);
  assert.deepEqual(m.bag, {});
  await ctx.close();
});

test('slow Word start-up is never mistaken for a browser', async () => {
  const ctx = await t.context();
  const page = await t.open(ctx, 'taskpane.html', { text: 'one', readyDelay: 6000 });
  await started(page);
  assert.equal(await page.evaluate(() => window.__wgApp.host.kind), 'word');
  await ctx.close();
});

test('old Word without change events or notes still counts', async () => {
  const ctx = await t.context();
  const page = await t.open(ctx, 'taskpane.html', { text: 'a b c', notes: 'x y', sets: { WordApi: 1.3, DialogApi: 1.1 } });
  await openCheck(page);
  await page.waitForFunction(() => document.querySelector('.check-host .figure-n')?.textContent === '3');
  const rep = await page.evaluate(() => window.__wgApp.check.report());
  assert.match(rep, /events registered=no/);
  assert.match(rep, /count\.final words=n\/a/);
  await ctx.close();
});

test('browser: real Office library gives browser mode; blocked library too', async () => {
  for (const office of ['real', 'blocked']) {
    const ctx = await t.context({ office });
    const page = await t.open(ctx, 'taskpane.html');
    await started(page);
    assert.equal(await page.evaluate(() => window.__wgApp.host.kind), 'standalone', office);
    if (office === 'real') await page.screenshot({ path: path.join(SHOTS, 'check-browser-350.png'), fullPage: true });
    await ctx.close();
  }
});

test('a read failure is explained and recovers', async () => {
  const ctx = await t.context();
  const page = await t.open(ctx, 'taskpane.html', { text: 'a b c' });
  await openCheck(page);
  await page.waitForSelector('.check-host .figure-n');
  await page.evaluate(() => { window.__fake.failNext(1); });
  await page.getByRole('button', { name: 'Recount now' }).click();
  await page.waitForFunction(() => !!document.querySelector('.check-host .figure-n, .check-host .note.is-bad'));
  await page.getByRole('button', { name: /Recount now|Try again/ }).first().click();
  await page.waitForSelector('.check-host .figure-n');
  await ctx.close();
});
