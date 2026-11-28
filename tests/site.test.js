import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { runBuild } from '../tools/build.mjs';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const DOCS = path.join(ROOT, 'docs');
const walk = (d) => fs.readdirSync(d, { withFileTypes: true }).flatMap((e) => (e.isDirectory() ? walk(path.join(d, e.name)) : [path.join(d, e.name)]));

test('links and scripts in every page point at files that exist', () => {
  for (const f of fs.readdirSync(DOCS).filter((n) => n.endsWith('.html'))) {
    const html = fs.readFileSync(path.join(DOCS, f), 'utf8');
    for (const m of html.matchAll(/(?:href|src)="([^"#?]+)(?:[#?][^"]*)?"/g)) {
      if (/^(https?:|mailto:)/.test(m[1])) continue;
      assert.ok(fs.existsSync(path.join(DOCS, m[1])), `${f}: ${m[1]}`);
    }
  }
});

test('built files in docs/app match the sources (run npm run build)', async () => {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'wg-build-'));
  fs.mkdirSync(path.join(tmp, 'app'));
  await runBuild(tmp);
  for (const f of ['version.json', 'app/pane.js', 'app/dashboard.js', 'app/pane.css', 'app/dashboard.css']) {
    assert.equal(fs.readFileSync(path.join(DOCS, f), 'utf8'), fs.readFileSync(path.join(tmp, f), 'utf8'), f + ' is stale');
  }
  fs.rmSync(tmp, { recursive: true, force: true });
});

test('layering: core is pure; only the store touches storage; only host-word touches Office', () => {
  for (const f of walk(path.join(ROOT, 'src/js'))) {
    const rel = path.relative(path.join(ROOT, 'src/js'), f).split(path.sep).join('/');
    const src = fs.readFileSync(f, 'utf8').replace(/\/\*[\s\S]*?\*\/|\/\/.*$/gm, '');
    if (rel.startsWith('core/')) assert.ok(!/\b(document|window|localStorage|Office|Word)\./.test(src), rel + ' must be pure');
    if (!rel.startsWith('store/')) assert.ok(!/\blocalStorage\b/.test(src), rel + ' must not touch storage directly');
    if (rel !== 'office/host-word.js') assert.ok(!/\b(Office|Word)\.(context|run|onReady)\b/.test(src), rel + ' must not call Office');
    assert.ok(!/history\.(pushState|replaceState)/.test(src), rel + ' must not use history API (Office removes it)');
  }
});

test('shells load the Office library first, then boot.js, and nothing else', () => {
  for (const f of ['taskpane.html', 'dashboard.html']) {
    const html = fs.readFileSync(path.join(DOCS, f), 'utf8');
    const scripts = [...html.matchAll(/<script src="([^"]+)"/g)].map((m) => m[1]);
    assert.deepEqual(scripts, ['https://appsforoffice.microsoft.com/lib/1/hosted/office.js', 'boot.js']);
    assert.ok(!/<script>/.test(html), 'no inline scripts');
  }
});
