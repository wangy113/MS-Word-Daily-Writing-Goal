// Builds docs/app/* from src/ and writes docs/version.json.
// The build id is a hash of the source tree, so the same sources always give the same output.
import { build } from 'esbuild';
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');

function walk(dir) {
  return fs.readdirSync(dir, { withFileTypes: true }).flatMap((e) =>
    e.isDirectory() ? walk(path.join(dir, e.name)) : [path.join(dir, e.name)]).sort();
}

export function buildId() {
  const h = crypto.createHash('sha256');
  for (const f of walk(path.join(ROOT, 'src'))) {
    h.update(path.relative(ROOT, f).split(path.sep).join('/'));
    h.update(fs.readFileSync(f));
  }
  return h.digest('hex').slice(0, 10);
}

export async function runBuild(outDir = path.join(ROOT, 'docs')) {
  const id = buildId();
  const common = { bundle: true, target: 'es2020', charset: 'utf8', logLevel: 'silent', legalComments: 'none',
    define: { __BUILD__: JSON.stringify(id) } };
  await build({ ...common, entryPoints: [path.join(ROOT, 'src/js/pane-main.js')], format: 'iife', outfile: path.join(outDir, 'app/pane.js') });
  await build({ ...common, entryPoints: [path.join(ROOT, 'src/js/dash-main.js')], format: 'iife', outfile: path.join(outDir, 'app/dashboard.js') });
  await build({ ...common, entryPoints: [path.join(ROOT, 'src/css/pane.css')], outfile: path.join(outDir, 'app/pane.css') });
  await build({ ...common, entryPoints: [path.join(ROOT, 'src/css/dashboard.css')], outfile: path.join(outDir, 'app/dashboard.css') });
  fs.writeFileSync(path.join(outDir, 'version.json'), JSON.stringify({ build: id }) + '\n');
  return id;
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  console.log('built ' + await runBuild());
}
