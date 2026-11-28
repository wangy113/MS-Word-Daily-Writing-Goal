// Entry point for the side panel.
import { detectHost } from './office/host.js';
import { Store } from './store/store.js';
import { Data } from './store/data.js';
import { Tracker } from './app/tracker.js';
import { mountPane } from './ui/pane.js';
import { dayTotal } from './core/model.js';

/* global __BUILD__ */
const BUILD = typeof __BUILD__ === 'string' ? __BUILD__ : 'dev';

async function start() {
  const boot = /** @type {any} */ (window).__wg || {};
  const root = document.getElementById('app') || document.body;
  const host = await detectHost();
  const store = new Store();
  const data = new Data(store);
  const paneId = Math.random().toString(36).slice(2, 10);
  const dark = host.isDark();
  if (dark !== null) document.documentElement.dataset.theme = dark ? 'dark' : 'light';
  document.documentElement.dataset.mode = host.kind;
  const tracker = new Tracker({ host, store, data, paneId });
  const app = { host, store, data, tracker, build: BUILD, paneId, latest: boot.latest || null, check: null, pane: null, total: null };
  app.pane = mountPane(root, app);
  app.total = (day) => dayTotal(data.snap(), day || tracker.today());
  /** @type {any} */ (window).__wgApp = app;
  if (boot.started) boot.started();
  await tracker.start();
}

start().catch((e) => {
  const boot = /** @type {any} */ (window).__wg;
  if (boot && boot.fail) boot.fail(e); else console.error(e);
});
