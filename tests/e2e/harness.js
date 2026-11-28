// Shared set-up for the end-to-end tests: a local server for docs/, a browser, and the
// stand-in Office library served in place of Microsoft's.
import { createRequire } from 'node:module';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { startServer } from '../../tools/serve.mjs';

const require = createRequire(import.meta.url);
let chromium;
try { ({ chromium } = require('playwright')); } catch { throw new Error('These tests need Playwright (npm i -g playwright) with Chromium installed.'); }

const HERE = path.dirname(fileURLToPath(import.meta.url));
export const OFFICE_URL = 'https://appsforoffice.microsoft.com/lib/1/hosted/office.js';
const FAKE = fs.readFileSync(path.join(HERE, 'fake-office.js'), 'utf8');
export const SHOTS = path.join(HERE, 'shots');

export async function setup() {
  const { server, url } = await startServer(0);
  const browser = await chromium.launch();
  return {
    url, browser,
    /** A fresh browser profile (its own storage). office: 'fake' | 'real' | 'blocked'. */
    async context(opts = {}) {
      const { office = 'fake', ...rest } = opts;
      const ctx = await browser.newContext({ viewport: { width: 350, height: 800 }, ...rest });
      const requests = [];
      ctx.on('request', (r) => requests.push(r.url()));
      if (office === 'fake') await ctx.route(OFFICE_URL, (route) => route.fulfill({ contentType: 'text/javascript', body: FAKE }));
      if (office === 'blocked') await ctx.route(OFFICE_URL, (route) => route.abort());
      ctx.requests = requests;
      return ctx;
    },
    /** Opens a page of the site as one Word document's panel. `fake` configures the stand-in document. */
    async open(ctx, file = 'taskpane.html', fake = {}) {
      const page = await ctx.newPage();
      const errors = [];
      page.on('pageerror', (e) => errors.push(String(e)));
      page.on('console', (m) => { if (m.type() === 'error') errors.push(m.text()); });
      page.errors = errors;
      await page.addInitScript((c) => { if (!window.opener) window.__fakeConfig = c; }, fake);
      await page.goto(url + '/' + file);
      return page;
    },
    async close() { await browser.close(); await new Promise((r) => server.close(r)); },
  };
}
export const started = (page) => page.waitForFunction(() => !!window.__wgApp || !!document.querySelector('.dash-check, #boot-error'), null, { timeout: 15000 });
