// Entry point for the pop-out window. In this first version it only answers the setup check.
import { Store } from './store/store.js';
import { dialogSide } from './office/host-word.js';
import { h, clear } from './ui/dom.js';

async function start() {
  const boot = /** @type {any} */ (window).__wg || {};
  const root = document.getElementById('app') || document.body;
  let info = null;
  try { info = boot.ready ? await boot.ready : null; } catch { info = null; }
  const inOffice = !!(info && info.host);
  const store = new Store();
  const sees = store.persistent && store.get('chk:first', null) !== null;
  const status = h('p', { class: 'lede', text: sees ? 'This window can read the tracker\u{2019}s saved numbers.' : 'This window opened, but it cannot see the tracker\u{2019}s saved numbers.' });
  clear(root).append(h('main', { class: 'dash-check' },
    h('h1', { text: 'Writing Goal' }), status,
    h('p', { class: 'quiet', text: inOffice ? 'You can close this window. The full dashboard will appear here in the next version.' : 'The full dashboard will appear here in the next version.' }),
    inOffice ? h('button', { type: 'button', class: 'btn primary', text: 'Close', onclick: () => dialogSide.tell(JSON.stringify({ type: 'close' })) }) : null));
  if (inOffice) {
    dialogSide.listen((text) => {
      try { if (JSON.parse(text).type === 'ping') dialogSide.tell(JSON.stringify({ type: 'pong' })); } catch { /* ignore */ }
    });
    dialogSide.tell(JSON.stringify({ type: 'check', sees }));
  }
  if (boot.started) boot.started();
}
start().catch((e) => { const boot = /** @type {any} */ (window).__wg; if (boot && boot.fail) boot.fail(e); });
