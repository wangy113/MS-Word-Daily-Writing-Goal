// @ts-check
/// <reference types="office-js" />
// Every call into Office or Word lives in this file.
// Requirement sets are checked before use; nothing here assumes a newer Word than it finds.
import { countWords, countWordsDashSplit } from '../core/count.js';

const MARKER_KEY = 'wg.id';
const AUTO_OPEN_KEY = 'Office.AutoShowTaskpaneWithDocument';

/** @param {string} name @param {string} v */
function has(name, v) {
  try { return Office.context.requirements.isSetSupported(name, v); } catch { return false; }
}

/** Runs async jobs strictly one after another, so two Word.run calls never overlap. */
function makeQueue() {
  /** @type {Promise<any>} */
  let tail = Promise.resolve();
  return function enqueue(job) {
    const run = tail.then(job, job);
    tail = run.then(() => undefined, () => undefined);
    return run;
  };
}

export function createWordHost() {
  const enqueue = makeQueue();
  const sets = {
    word13: has('WordApi', '1.3'), word14: has('WordApi', '1.4'), word15: has('WordApi', '1.5'),
    word16: has('WordApi', '1.6'), hidden13: has('WordApiHiddenDocument', '1.3'),
    dialog11: has('DialogApi', '1.1'), dialog12: has('DialogApi', '1.2'),
  };
  /** @type {Set<(e: {source: 'local' | 'remote', kind: string}) => void>} */
  const changeListeners = new Set();
  let eventsRegistered = false;
  /** @type {Office.Dialog | null} */
  let dialog = null;

  function emitChange(source, kind) {
    for (const fn of changeListeners) { try { fn({ source, kind }); } catch { /* keep going */ } }
  }

  /** Reads the main text. One round trip. */
  function readBody(wantFinal) {
    return enqueue(() => Word.run(async (ctx) => {
      const body = ctx.document.body;
      body.load('text');
      const fin = wantFinal && sets.word14 ? body.getReviewedText('Current') : null;
      const t0 = performance.now();
      await ctx.sync();
      return { text: body.text || '', finalText: fin ? (fin.value || '') : null, ms: performance.now() - t0 };
    }));
  }

  /** Reads footnotes and endnotes as two bodies. Separate call so a failure never breaks the main count. */
  function readNotes(wantFinal) {
    return enqueue(() => Word.run(async (ctx) => {
      const fb = ctx.document.getFootnoteBody();
      const eb = ctx.document.getEndnoteBody();
      fb.load('text'); eb.load('text');
      const ff = wantFinal ? fb.getReviewedText('Current') : null;
      const ef = wantFinal ? eb.getReviewedText('Current') : null;
      const t0 = performance.now();
      await ctx.sync();
      return {
        text: (fb.text || '') + '\n' + (eb.text || ''),
        finalText: ff && ef ? (ff.value || '') + '\n' + (ef.value || '') : null,
        ms: performance.now() - t0,
      };
    }));
  }

  return {
    kind: /** @type {'word'} */ ('word'),
    sets,

    info() {
      /** @type {any} */
      const d = Office.context.diagnostics || {};
      return { host: String(d.host || 'Word'), platform: String(d.platform || ''), version: String(d.version || '') };
    },

    /**
     * Word counts for this document.
     * @param {{notes?: boolean, final?: boolean}} [opts]
     * @returns {Promise<{body: number, bodyFinal: number | null, notes: number | null, notesFinal: number | null, ms: number}>}
     */
    async count(opts = {}) {
      const b = await readBody(!!opts.final);
      const out = { body: countWords(b.text), bodyFinal: b.finalText === null ? null : countWords(b.finalText),
        notes: /** @type {number | null} */ (null), notesFinal: /** @type {number | null} */ (null), ms: b.ms };
      if (opts.notes && sets.word15) {
        try {
          const n = await readNotes(!!opts.final);
          out.notes = countWords(n.text);
          out.notesFinal = n.finalText === null ? null : countWords(n.finalText);
          out.ms += n.ms;
        } catch { /* notes unavailable for this document: body only */ }
      }
      return out;
    },

    /** Detailed numbers for "Check my setup". Never returns document text. */
    async probe() {
      /** @type {Record<string, any>} */
      const r = {};
      try {
        const b = await readBody(true);
        r.body = { words: countWords(b.text), dashSplit: countWordsDashSplit(b.text), chars: b.text.length, ms: Math.round(b.ms) };
        r.final = b.finalText === null ? null : { words: countWords(b.finalText), chars: b.finalText.length };
      } catch (e) { r.bodyError = errName(e); }
      if (sets.word15) {
        try { const n = await readNotes(false); r.notes = { words: countWords(n.text), ms: Math.round(n.ms) }; } catch (e) { r.notesError = errName(e); }
      }
      return r;
    },

    /** Calls back after each change to the document. `source` says whether it was this user or a co-author. */
    async onChange(fn) {
      changeListeners.add(fn);
      if (eventsRegistered || !sets.word16) return sets.word16;
      eventsRegistered = true;
      try {
        await enqueue(() => Word.run(async (ctx) => {
          const d = ctx.document;
          /** @param {string} kind */
          const handler = (kind) => async (/** @type {any} */ args) => {
            emitChange(args && args.source === 'Remote' ? 'remote' : 'local', kind);
          };
          d.onParagraphChanged.add(handler('changed'));
          d.onParagraphAdded.add(handler('added'));
          d.onParagraphDeleted.add(handler('deleted'));
          await ctx.sync();
        }));
        return true;
      } catch { eventsRegistered = false; return false; }
    },

    /** Cursor/selection movement: a cheap hint that the user is active. */
    onSelection(fn) {
      try {
        Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, () => fn());
      } catch { /* optional */ }
    },

    /** @returns {Promise<string | null>} the document's current location, or null if never saved */
    getUrl() {
      return new Promise((resolve) => {
        try {
          Office.context.document.getFilePropertiesAsync((r) => {
            const u = r.status === Office.AsyncResultStatus.Succeeded && r.value ? r.value.url : null;
            resolve(u || Office.context.document.url || null);
          });
        } catch { resolve(Office.context.document.url || null); }
      });
    },

    isReadOnly() {
      try { return Office.context.document.mode === Office.DocumentMode.ReadOnly; } catch { return false; }
    },

    /** @returns {Promise<{created: number | null, lastSaved: number | null, saved: boolean | null}>} */
    docProps() {
      return enqueue(() => Word.run(async (ctx) => {
        const doc = ctx.document;
        doc.load('saved');
        const props = sets.word13 ? doc.properties : null;
        if (props) props.load('creationDate,lastSaveTime');
        await ctx.sync();
        const ms = (/** @type {any} */ d) => { const t = d ? new Date(d).getTime() : NaN; return Number.isFinite(t) && t > 0 ? t : null; };
        return { created: props ? ms(props.creationDate) : null, lastSaved: props ? ms(props.lastSaveTime) : null, saved: !!doc.saved };
      })).catch(() => ({ created: null, lastSaved: null, saved: null }));
    },

    /** @returns {{id: string | null, autoOpen: boolean}} */
    getMarker() {
      try {
        const s = Office.context.document.settings;
        const id = s.get(MARKER_KEY);
        return { id: typeof id === 'string' && id ? id : null, autoOpen: s.get(AUTO_OPEN_KEY) === true };
      } catch { return { id: null, autoOpen: false }; }
    },

    /** Saves the invisible marker in the document. Only ever called after the user has agreed. */
    setMarker(id, autoOpen) {
      return new Promise((resolve) => {
        try {
          const s = Office.context.document.settings;
          s.set(MARKER_KEY, id);
          s.set(AUTO_OPEN_KEY, !!autoOpen);
          s.saveAsync((r) => resolve(r.status === Office.AsyncResultStatus.Succeeded));
        } catch { resolve(false); }
      });
    },

    removeMarker() {
      return new Promise((resolve) => {
        try {
          const s = Office.context.document.settings;
          s.remove(MARKER_KEY);
          s.remove(AUTO_OPEN_KEY);
          s.saveAsync((r) => resolve(r.status === Office.AsyncResultStatus.Succeeded));
        } catch { resolve(false); }
      });
    },

    /**
     * Opens a page of this site in Office's pop-out window.
     * @param {string} page e.g. "dashboard.html"
     * @param {(msg: string) => void} onMessage
     * @returns {Promise<{ok: boolean, code?: number, send?: (text: string) => boolean, close?: () => void}>}
     */
    openDialog(page, onMessage, size = { height: 85, width: 80 }) {
      return new Promise((resolve) => {
        if (!sets.dialog11) { resolve({ ok: false, code: -1 }); return; }
        if (dialog) { try { dialog.close(); } catch { /* already gone */ } dialog = null; }
        const url = new URL(page, location.href).href;
        Office.context.ui.displayDialogAsync(url, size, (r) => {
          if (r.status !== Office.AsyncResultStatus.Succeeded) { resolve({ ok: false, code: r.error && r.error.code }); return; }
          const dlg = r.value;
          dialog = dlg;
          dlg.addEventHandler(Office.EventType.DialogMessageReceived, (/** @type {any} */ arg) => {
            try { onMessage(String(arg.message)); } catch { /* ignore */ }
          });
          dlg.addEventHandler(Office.EventType.DialogEventReceived, () => { if (dialog === dlg) dialog = null; });
          resolve({
            ok: true,
            send: (text) => { try { if (!sets.dialog12) return false; dlg.messageChild(text); return true; } catch { return false; } },
            close: () => { try { dlg.close(); } catch { /* already closed */ } if (dialog === dlg) dialog = null; },
          });
        });
      });
    },

    /** @returns {boolean | null} */
    isDark() {
      try {
        /** @type {any} */
        const t = Office.context.officeTheme;
        if (t && typeof t.isDarkTheme === 'boolean') return t.isDarkTheme;
        if (t && typeof t.bodyBackgroundColor === 'string') return luminance(t.bodyBackgroundColor) < 0.4;
      } catch { /* fall through */ }
      return null;
    },

    /** Whole text of this document's main body (used only to find a backup block the user asked to restore). */
    readBodyText() { return readBody(false).then((b) => b.text); },

    /**
     * Puts text into a new Word document (or, failing that, at the end of this one).
     * @param {string[]} paragraphs
     * @returns {Promise<'new' | 'here'>}
     */
    writeDocument(paragraphs) {
      return enqueue(() => Word.run(async (ctx) => {
        if (sets.hidden13) {
          const created = ctx.application.createDocument();
          await ctx.sync();
          for (const p of paragraphs) created.body.insertParagraph(p, 'End');
          created.open();
          await ctx.sync();
          return /** @type {'new'} */ ('new');
        }
        for (const p of paragraphs) ctx.document.body.insertParagraph(p, 'End');
        await ctx.sync();
        return /** @type {'here'} */ ('here');
      }));
    },
  };
}

/** @param {any} e */
function errName(e) { return String((e && (e.code || e.name)) || 'error').slice(0, 40); }

/** @param {string} hex */
function luminance(hex) {
  const m = /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})/i.exec(hex);
  if (!m) return 1;
  return (parseInt(m[1], 16) * 0.299 + parseInt(m[2], 16) * 0.587 + parseInt(m[3], 16) * 0.114) / 255;
}

/** Code for the pop-out page: talk to the panel that opened it. */
export const dialogSide = {
  /** @param {string} text */
  tell(text) { try { Office.context.ui.messageParent(text); return true; } catch { return false; } },
  /** @param {(text: string) => void} fn */
  listen(fn) {
    try {
      Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, (/** @type {any} */ arg) => fn(String(arg.message)));
      return true;
    } catch { return false; }
  },
};
