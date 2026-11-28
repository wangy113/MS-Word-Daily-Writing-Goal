// Entry point for the side panel.
import { detectHost } from './office/host.js';
import { Store } from './store/store.js';
import { h, clear } from './ui/dom.js';
import { mountCheck } from './ui/view-check.js';

/* global __BUILD__ */
const BUILD = typeof __BUILD__ === 'string' ? __BUILD__ : 'dev';

async function start() {
  const boot = /** @type {any} */ (window).__wg || {};
  const root = document.getElementById('app') || document.body;
  const host = await detectHost();
  const store = new Store();
  const paneId = Math.random().toString(36).slice(2, 10);
  const dark = host.isDark();
  if (dark !== null) document.documentElement.dataset.theme = dark ? 'dark' : 'light';
  document.documentElement.dataset.mode = host.kind;

  const main = h('main', { id: 'view' });
  clear(root).append(
    h('header', { class: 'top' },
      h('h1', { text: 'Writing Goal' }),
      h('span', { class: 'chip', text: host.kind === 'word' ? 'Connected to Word' : 'Browser mode' })),
    h('p', { class: 'banner', text: 'First version: this checks that everything works on your PC. The tracker itself (targets, history, sprints, dashboard) arrives here automatically, with no reinstall.' }),
    main,
    h('footer', { class: 'foot' },
      h('span', { class: 'quiet', text: 'Version ' + BUILD + (boot.latest && boot.latest !== BUILD ? ' (update available)' : '') }),
      h('button', { type: 'button', class: 'btn link', onclick: () => location.reload(), text: 'Reload' }),
      h('a', { class: 'btn link', href: 'help.html', target: '_blank', rel: 'noopener', text: 'Help' })));
  const check = mountCheck(main, { host, store, build: BUILD, paneId });
  /** @type {any} */ (window).__wgApp = { host, store, check, build: BUILD };
  if (boot.started) boot.started();
}

start().catch((e) => {
  const boot = /** @type {any} */ (window).__wg;
  if (boot && boot.fail) boot.fail(e); else console.error(e);
});
