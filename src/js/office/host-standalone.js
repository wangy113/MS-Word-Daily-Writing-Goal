// Manual mode: the same app in an ordinary browser tab, with no document to read.
export function createStandaloneHost(reason = 'browser') {
  let manual = 0;
  const listeners = new Set();
  return {
    kind: /** @type {'standalone'} */ ('standalone'),
    reason,
    sets: { word13: false, word14: false, word15: false, word16: false, hidden13: false, dialog11: false, dialog12: false },
    info: () => ({ host: 'Browser', platform: '', version: '' }),
    setManualCount(n) { manual = Math.max(0, Math.round(n) || 0); for (const fn of listeners) fn({ source: 'local', kind: 'manual' }); },
    async count() { return { body: manual, bodyFinal: null, notes: null, notesFinal: null, ms: 0 }; },
    async probe() { return { body: { words: manual, dashSplit: manual, chars: 0, ms: 0 }, final: null }; },
    async onChange(fn) { listeners.add(fn); return true; },
    onSelection() {},
    async getUrl() { return 'standalone:manual'; },
    isReadOnly: () => false,
    async docProps() { return { created: null, lastSaved: null, saved: null }; },
    getMarker: () => ({ id: null, autoOpen: false }),
    async setMarker() { return false; },
    async removeMarker() { return false; },
    async openDialog(page) { const w = window.open(page, '_blank'); return { ok: !!w, send: () => false, close: () => { try { w && w.close(); } catch { /* ignore */ } } }; },
    isDark: () => null,
    async readBodyText() { return ''; },
    async writeDocument() { throw new Error('not in Word'); },
  };
}
