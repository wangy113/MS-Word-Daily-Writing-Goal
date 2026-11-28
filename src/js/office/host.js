// Decides whether we are inside Word or in an ordinary browser tab.
import { createWordHost } from './host-word.js';
import { createStandaloneHost } from './host-standalone.js';

/**
 * boot.js stores Office's own "ready" answer in window.__wg.ready.
 * We wait for that answer however long it takes: a slow Word start-up must never
 * be mistaken for "not in Word".
 */
export async function detectHost() {
  const boot = /** @type {any} */ (globalThis).__wg || {};
  if (!boot.ready) return createStandaloneHost('no-office-library');
  let info;
  try { info = await boot.ready; } catch { info = null; }
  if (info && info.host === 'Word' && typeof (/** @type {any} */ (globalThis).Word) !== 'undefined') return createWordHost();
  if (info && info.host) return createStandaloneHost('other-office-app');
  return createStandaloneHost(info && info.officeMissing ? 'no-office-library' : 'browser');
}
