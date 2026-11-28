(() => {
  // src/js/core/count.js
  var WORD_RUN = /[^\x00-\x20\x85\u{1680}\u{2000}-\u{200A}\u{2028}\u{2029}\u{205F}\u{3000}]+/gu;
  var HAS_CJK = /[\u{2E80}-\u{9FFF}\u{F900}-\u{FAFF}\u{FF00}-\u{FFEF}]/u;
  var CJK_CHAR = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\u{3001}-\u{303F}\u{FF01}-\u{FF60}]/gu;
  function countWords(text) {
    if (!text) return 0;
    let cjk = 0;
    if (HAS_CJK.test(text)) {
      text = text.replace(CJK_CHAR, () => {
        cjk++;
        return " ";
      });
    }
    const runs = text.match(WORD_RUN);
    return cjk + (runs ? runs.length : 0);
  }
  function countWordsDashSplit(text) {
    if (!text) return 0;
    return countWords(text.replace(/[\u{2013}\u{2014}]/gu, " "));
  }

  // src/js/office/host-word.js
  var MARKER_KEY = "wg.id";
  var AUTO_OPEN_KEY = "Office.AutoShowTaskpaneWithDocument";
  function has(name, v) {
    try {
      return Office.context.requirements.isSetSupported(name, v);
    } catch {
      return false;
    }
  }
  function makeQueue() {
    let tail = Promise.resolve();
    return function enqueue(job) {
      const run = tail.then(job, job);
      tail = run.then(() => void 0, () => void 0);
      return run;
    };
  }
  function createWordHost() {
    const enqueue = makeQueue();
    const sets = {
      word13: has("WordApi", "1.3"),
      word14: has("WordApi", "1.4"),
      word15: has("WordApi", "1.5"),
      word16: has("WordApi", "1.6"),
      hidden13: has("WordApiHiddenDocument", "1.3"),
      dialog11: has("DialogApi", "1.1"),
      dialog12: has("DialogApi", "1.2")
    };
    const changeListeners = /* @__PURE__ */ new Set();
    let eventsRegistered = false;
    let dialog = null;
    function emitChange(source, kind) {
      for (const fn of changeListeners) {
        try {
          fn({ source, kind });
        } catch {
        }
      }
    }
    function readBody(wantFinal) {
      return enqueue(() => Word.run(async (ctx) => {
        const body = ctx.document.body;
        body.load("text");
        const fin = wantFinal && sets.word14 ? body.getReviewedText("Current") : null;
        const t0 = performance.now();
        await ctx.sync();
        return { text: body.text || "", finalText: fin ? fin.value || "" : null, ms: performance.now() - t0 };
      }));
    }
    function readNotes(wantFinal) {
      return enqueue(() => Word.run(async (ctx) => {
        const fb = ctx.document.getFootnoteBody();
        const eb = ctx.document.getEndnoteBody();
        fb.load("text");
        eb.load("text");
        const ff = wantFinal ? fb.getReviewedText("Current") : null;
        const ef = wantFinal ? eb.getReviewedText("Current") : null;
        const t0 = performance.now();
        await ctx.sync();
        return {
          text: (fb.text || "") + "\n" + (eb.text || ""),
          finalText: ff && ef ? (ff.value || "") + "\n" + (ef.value || "") : null,
          ms: performance.now() - t0
        };
      }));
    }
    return {
      kind: (
        /** @type {'word'} */
        "word"
      ),
      sets,
      info() {
        const d = Office.context.diagnostics || {};
        return { host: String(d.host || "Word"), platform: String(d.platform || ""), version: String(d.version || "") };
      },
      /**
       * Word counts for this document.
       * @param {{notes?: boolean, final?: boolean}} [opts]
       * @returns {Promise<{body: number, bodyFinal: number | null, notes: number | null, notesFinal: number | null, ms: number}>}
       */
      async count(opts = {}) {
        const b = await readBody(!!opts.final);
        const out = {
          body: countWords(b.text),
          bodyFinal: b.finalText === null ? null : countWords(b.finalText),
          notes: (
            /** @type {number | null} */
            null
          ),
          notesFinal: (
            /** @type {number | null} */
            null
          ),
          ms: b.ms
        };
        if (opts.notes && sets.word15) {
          try {
            const n = await readNotes(!!opts.final);
            out.notes = countWords(n.text);
            out.notesFinal = n.finalText === null ? null : countWords(n.finalText);
            out.ms += n.ms;
          } catch {
          }
        }
        return out;
      },
      /** Detailed numbers for "Check my setup". Never returns document text. */
      async probe() {
        const r = {};
        try {
          const b = await readBody(true);
          r.body = { words: countWords(b.text), dashSplit: countWordsDashSplit(b.text), chars: b.text.length, ms: Math.round(b.ms) };
          r.final = b.finalText === null ? null : { words: countWords(b.finalText), chars: b.finalText.length };
        } catch (e) {
          r.bodyError = errName(e);
        }
        if (sets.word15) {
          try {
            const n = await readNotes(false);
            r.notes = { words: countWords(n.text), ms: Math.round(n.ms) };
          } catch (e) {
            r.notesError = errName(e);
          }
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
            const handler = (kind) => async (args) => {
              emitChange(args && args.source === "Remote" ? "remote" : "local", kind);
            };
            d.onParagraphChanged.add(handler("changed"));
            d.onParagraphAdded.add(handler("added"));
            d.onParagraphDeleted.add(handler("deleted"));
            await ctx.sync();
          }));
          return true;
        } catch {
          eventsRegistered = false;
          return false;
        }
      },
      /** Cursor/selection movement: a cheap hint that the user is active. */
      onSelection(fn) {
        try {
          Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, () => fn());
        } catch {
        }
      },
      /** @returns {Promise<string | null>} the document's current location, or null if never saved */
      getUrl() {
        return new Promise((resolve) => {
          try {
            Office.context.document.getFilePropertiesAsync((r) => {
              const u = r.status === Office.AsyncResultStatus.Succeeded && r.value ? r.value.url : null;
              resolve(u || Office.context.document.url || null);
            });
          } catch {
            resolve(Office.context.document.url || null);
          }
        });
      },
      isReadOnly() {
        try {
          return Office.context.document.mode === Office.DocumentMode.ReadOnly;
        } catch {
          return false;
        }
      },
      /** @returns {Promise<{created: number | null, lastSaved: number | null, saved: boolean | null}>} */
      docProps() {
        return enqueue(() => Word.run(async (ctx) => {
          const doc = ctx.document;
          doc.load("saved");
          const props = sets.word13 ? doc.properties : null;
          if (props) props.load("creationDate,lastSaveTime");
          await ctx.sync();
          const ms = (d) => {
            const t = d ? new Date(d).getTime() : NaN;
            return Number.isFinite(t) && t > 0 ? t : null;
          };
          return { created: props ? ms(props.creationDate) : null, lastSaved: props ? ms(props.lastSaveTime) : null, saved: !!doc.saved };
        })).catch(() => ({ created: null, lastSaved: null, saved: null }));
      },
      /** @returns {{id: string | null, autoOpen: boolean}} */
      getMarker() {
        try {
          const s = Office.context.document.settings;
          const id = s.get(MARKER_KEY);
          return { id: typeof id === "string" && id ? id : null, autoOpen: s.get(AUTO_OPEN_KEY) === true };
        } catch {
          return { id: null, autoOpen: false };
        }
      },
      /** Saves the invisible marker in the document. Only ever called after the user has agreed. */
      setMarker(id, autoOpen) {
        return new Promise((resolve) => {
          try {
            const s = Office.context.document.settings;
            s.set(MARKER_KEY, id);
            s.set(AUTO_OPEN_KEY, !!autoOpen);
            s.saveAsync((r) => resolve(r.status === Office.AsyncResultStatus.Succeeded));
          } catch {
            resolve(false);
          }
        });
      },
      removeMarker() {
        return new Promise((resolve) => {
          try {
            const s = Office.context.document.settings;
            s.remove(MARKER_KEY);
            s.remove(AUTO_OPEN_KEY);
            s.saveAsync((r) => resolve(r.status === Office.AsyncResultStatus.Succeeded));
          } catch {
            resolve(false);
          }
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
          if (!sets.dialog11) {
            resolve({ ok: false, code: -1 });
            return;
          }
          if (dialog) {
            try {
              dialog.close();
            } catch {
            }
            dialog = null;
          }
          const url = new URL(page, location.href).href;
          Office.context.ui.displayDialogAsync(url, size, (r) => {
            if (r.status !== Office.AsyncResultStatus.Succeeded) {
              resolve({ ok: false, code: r.error && r.error.code });
              return;
            }
            const dlg = r.value;
            dialog = dlg;
            dlg.addEventHandler(Office.EventType.DialogMessageReceived, (arg) => {
              try {
                onMessage(String(arg.message));
              } catch {
              }
            });
            dlg.addEventHandler(Office.EventType.DialogEventReceived, () => {
              if (dialog === dlg) dialog = null;
            });
            resolve({
              ok: true,
              send: (text) => {
                try {
                  if (!sets.dialog12) return false;
                  dlg.messageChild(text);
                  return true;
                } catch {
                  return false;
                }
              },
              close: () => {
                try {
                  dlg.close();
                } catch {
                }
                if (dialog === dlg) dialog = null;
              }
            });
          });
        });
      },
      /** @returns {boolean | null} */
      isDark() {
        try {
          const t = Office.context.officeTheme;
          if (t && typeof t.isDarkTheme === "boolean") return t.isDarkTheme;
          if (t && typeof t.bodyBackgroundColor === "string") return luminance(t.bodyBackgroundColor) < 0.4;
        } catch {
        }
        return null;
      },
      /** Whole text of this document's main body (used only to find a backup block the user asked to restore). */
      readBodyText() {
        return readBody(false).then((b) => b.text);
      },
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
            for (const p of paragraphs) created.body.insertParagraph(p, "End");
            created.open();
            await ctx.sync();
            return (
              /** @type {'new'} */
              "new"
            );
          }
          for (const p of paragraphs) ctx.document.body.insertParagraph(p, "End");
          await ctx.sync();
          return (
            /** @type {'here'} */
            "here"
          );
        }));
      }
    };
  }
  function errName(e) {
    return String(e && (e.code || e.name) || "error").slice(0, 40);
  }
  function luminance(hex) {
    const m = /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})/i.exec(hex);
    if (!m) return 1;
    return (parseInt(m[1], 16) * 0.299 + parseInt(m[2], 16) * 0.587 + parseInt(m[3], 16) * 0.114) / 255;
  }

  // src/js/office/host-standalone.js
  function createStandaloneHost(reason = "browser") {
    let manual = 0;
    const listeners = /* @__PURE__ */ new Set();
    return {
      kind: (
        /** @type {'standalone'} */
        "standalone"
      ),
      reason,
      sets: { word13: false, word14: false, word15: false, word16: false, hidden13: false, dialog11: false, dialog12: false },
      info: () => ({ host: "Browser", platform: "", version: "" }),
      setManualCount(n) {
        manual = Math.max(0, Math.round(n) || 0);
        for (const fn of listeners) fn({ source: "local", kind: "manual" });
      },
      async count() {
        return { body: manual, bodyFinal: null, notes: null, notesFinal: null, ms: 0 };
      },
      async probe() {
        return { body: { words: manual, dashSplit: manual, chars: 0, ms: 0 }, final: null };
      },
      async onChange(fn) {
        listeners.add(fn);
        return true;
      },
      onSelection() {
      },
      async getUrl() {
        return "standalone:manual";
      },
      isReadOnly: () => false,
      async docProps() {
        return { created: null, lastSaved: null, saved: null };
      },
      getMarker: () => ({ id: null, autoOpen: false }),
      async setMarker() {
        return false;
      },
      async removeMarker() {
        return false;
      },
      async openDialog(page) {
        const w = window.open(page, "_blank");
        return { ok: !!w, send: () => false, close: () => {
          try {
            w && w.close();
          } catch {
          }
        } };
      },
      isDark: () => null,
      async readBodyText() {
        return "";
      },
      async writeDocument() {
        throw new Error("not in Word");
      }
    };
  }

  // src/js/office/host.js
  async function detectHost() {
    const boot = (
      /** @type {any} */
      globalThis.__wg || {}
    );
    if (!boot.ready) return createStandaloneHost("no-office-library");
    let info;
    try {
      info = await boot.ready;
    } catch {
      info = null;
    }
    if (info && info.host === "Word" && typeof /** @type {any} */
    globalThis.Word !== "undefined") return createWordHost();
    if (info && info.host) return createStandaloneHost("other-office-app");
    return createStandaloneHost(info && info.officeMissing ? "no-office-library" : "browser");
  }

  // src/js/store/store.js
  var PREFIX = "wg1:";
  var MemoryStorage = class {
    constructor() {
      this.m = /* @__PURE__ */ new Map();
    }
    get length() {
      return this.m.size;
    }
    key(i) {
      return [...this.m.keys()][i] ?? null;
    }
    getItem(k) {
      return this.m.has(k) ? this.m.get(k) : null;
    }
    setItem(k, v) {
      this.m.set(k, String(v));
    }
    removeItem(k) {
      this.m.delete(k);
    }
  };
  var Store = class {
    /** @param {Storage | MemoryStorage | null} [backend] */
    constructor(backend) {
      this.problems = [];
      this.persistent = true;
      this.full = false;
      this.listeners = /* @__PURE__ */ new Set();
      if (backend === void 0) {
        try {
          backend = globalThis.localStorage;
          const probe = PREFIX + "__probe";
          backend.setItem(probe, "1");
          backend.removeItem(probe);
        } catch {
          backend = null;
        }
      }
      if (!backend) {
        backend = new MemoryStorage();
        this.persistent = false;
      }
      this.b = backend;
      if (typeof globalThis.addEventListener === "function" && this.b === globalThis.localStorage) {
        globalThis.addEventListener("storage", (e) => {
          if (e.key === null || e.key.startsWith(PREFIX)) this.emit(e.key ? e.key.slice(PREFIX.length) : null);
        });
      }
    }
    emit(key) {
      for (const fn of this.listeners) {
        try {
          fn(key);
        } catch {
        }
      }
    }
    /** Called for changes made by other panels (and, via notify(), our own). */
    onChange(fn) {
      this.listeners.add(fn);
      return () => this.listeners.delete(fn);
    }
    get(key, fallback = null) {
      let raw;
      try {
        raw = this.b.getItem(PREFIX + key);
      } catch {
        return fallback;
      }
      if (raw === null || raw === void 0) return fallback;
      try {
        return JSON.parse(raw);
      } catch {
        this.problems.push({ key, why: "unreadable" });
        return fallback;
      }
    }
    /** @returns {boolean} true if saved */
    set(key, value) {
      try {
        this.b.setItem(PREFIX + key, JSON.stringify(value));
        this.full = false;
        this.emit(key);
        return true;
      } catch (e) {
        this.full = true;
        this.problems.push({ key, why: "not saved: " + (e && e.name) });
        return false;
      }
    }
    remove(key) {
      try {
        this.b.removeItem(PREFIX + key);
        this.emit(key);
      } catch {
      }
    }
    /** All our keys (without the namespace) that start with `prefix`. */
    keys(prefix = "") {
      const out = [];
      try {
        for (let i = 0; i < this.b.length; i++) {
          const k = this.b.key(i);
          if (k && k.startsWith(PREFIX + prefix)) out.push(k.slice(PREFIX.length));
        }
      } catch {
      }
      return out.sort();
    }
    /** Approximate characters used by our keys. */
    size() {
      let n = 0;
      for (const k of this.keys()) {
        try {
          n += k.length + (this.b.getItem(PREFIX + k) || "").length;
        } catch {
        }
      }
      return n;
    }
  };

  // src/js/ui/dom.js
  function h(tag, attrs, ...kids) {
    const el = document.createElement(tag);
    if (attrs) {
      for (const [k, v] of Object.entries(attrs)) {
        if (v === null || v === void 0 || v === false) continue;
        if (k === "class") el.className = v;
        else if (k === "text") el.textContent = v;
        else if (k.startsWith("on") && typeof v === "function") el.addEventListener(k.slice(2), v);
        else if (k === "style" && typeof v === "object") Object.assign(el.style, v);
        else if (v === true) el.setAttribute(k, "");
        else el.setAttribute(k, String(v));
      }
    }
    append(el, kids);
    return el;
  }
  function append(el, kids) {
    for (const kid of kids) {
      if (kid === null || kid === void 0 || kid === false) continue;
      if (Array.isArray(kid)) append(el, kid);
      else el.append(kid instanceof Node ? kid : document.createTextNode(String(kid)));
    }
  }
  function clear(el) {
    while (el.firstChild) el.removeChild(el.firstChild);
    return el;
  }
  var fmt = (n) => typeof n === "number" && Number.isFinite(n) ? Math.round(n).toLocaleString("en-US") : "–";
  var signed = (n) => (n > 0 ? "+" : n < 0 ? "−" : "") + fmt(Math.abs(n));

  // src/js/ui/view-check.js
  var violations = [];
  if (typeof document !== "undefined") {
    document.addEventListener("securitypolicyviolation", (e) => {
      let where = "inline";
      try {
        where = new URL(e.blockedURI).host || e.blockedURI;
      } catch {
        where = String(e.blockedURI || "inline").slice(0, 30);
      }
      violations.push(e.violatedDirective + " " + where);
    });
  }
  function mountCheck(root, app) {
    const { host, store, build, paneId } = app;
    const inWord = host.kind === "word";
    const r = {
      counts: (
        /** @type {any} */
        null
      ),
      live: (
        /** @type {any} */
        null
      ),
      events: { local: 0, remote: 0, selection: 0, registered: (
        /** @type {boolean | null} */
        null
      ), last: 0 },
      statusBar: (
        /** @type {number | null} */
        null
      ),
      storage: { ok: false, persistent: store.persistent, runs: 0, firstSeen: 0, restartOk: (
        /** @type {boolean | null} */
        null
      ) },
      panes: 1,
      dialog: (
        /** @type {any} */
        { tried: false }
      ),
      sound: (
        /** @type {string} */
        "not tried"
      ),
      marker: (
        /** @type {any} */
        { tried: false }
      ),
      urlKind: "unknown",
      readOnly: false,
      recounts: 0
    };
    const first = store.get("chk:first", null);
    const now = Date.now();
    if (!first) store.set("chk:first", now);
    r.storage.firstSeen = first || now;
    r.storage.runs = (store.get("chk:runs", 0) || 0) + 1;
    r.storage.ok = store.set("chk:runs", r.storage.runs);
    r.storage.restartOk = r.storage.runs > 1 ? true : null;
    const beat = () => store.set("chk:pane:" + paneId, Date.now());
    const countPanes = () => {
      const t = Date.now();
      let n = 0;
      for (const k of store.keys("chk:pane:")) {
        const seen = store.get(k, 0);
        if (t - seen < 7e3) n++;
        else if (t - seen > 6e4) store.remove(k);
      }
      r.panes = Math.max(1, n);
    };
    beat();
    const beatTimer = setInterval(() => {
      beat();
      countPanes();
      paint();
    }, 2500);
    addEventListener("pagehide", () => {
      clearInterval(beatTimer);
      store.remove("chk:pane:" + paneId);
    });
    let timer = 0;
    async function recount() {
      try {
        r.live = await host.count({ notes: true, final: false });
        r.recounts++;
        r.counts = await host.probe();
      } catch (e) {
        r.live = { error: String(e && (e.code || e.name) || "error") };
      }
      paint();
    }
    const schedule = () => {
      clearTimeout(timer);
      timer = setTimeout(recount, 1e3);
    };
    host.onChange((e) => {
      r.events[e.source === "remote" ? "remote" : "local"]++;
      r.events.last = Date.now();
      schedule();
      paint();
    }).then((ok) => {
      r.events.registered = ok;
      paint();
    });
    host.onSelection(() => {
      r.events.selection++;
    });
    const safety = setInterval(recount, 3e4);
    addEventListener("pagehide", () => clearInterval(safety));
    async function fullProbe() {
      r.counts = await host.probe();
      const url = await host.getUrl();
      r.urlKind = !url ? "unsaved" : /^https?:/i.test(url) ? "cloud" : /^standalone:/.test(url) ? "browser" : "local";
      r.readOnly = host.isReadOnly();
      paint();
    }
    async function testDialog() {
      r.dialog = { tried: true, opened: false };
      paint();
      let handle = null;
      const res = await host.openDialog("dashboard.html?check=1", (msg) => {
        try {
          const m = JSON.parse(msg);
          if (m.type === "check") {
            r.dialog.seesStorage = !!m.sees;
            r.dialog.messageUp = true;
            if (handle && handle.send) r.dialog.sent = handle.send(JSON.stringify({ type: "ping" }));
          }
          if (m.type === "pong") {
            r.dialog.messageDown = true;
          }
          if (m.type === "close" && handle && handle.close) handle.close();
        } catch {
        }
        paint();
      }, { height: 45, width: 35 });
      handle = res;
      r.dialog.opened = !!res.ok;
      if (!res.ok) r.dialog.code = res.code;
      paint();
    }
    function testSound() {
      try {
        const Ctx = window.AudioContext || /** @type {any} */
        window.webkitAudioContext;
        const ctx = new Ctx();
        const o = ctx.createOscillator(), g = ctx.createGain();
        o.frequency.value = 660;
        g.gain.setValueAtTime(1e-4, ctx.currentTime);
        g.gain.exponentialRampToValueAtTime(0.2, ctx.currentTime + 0.02);
        g.gain.exponentialRampToValueAtTime(1e-4, ctx.currentTime + 0.5);
        o.connect(g).connect(ctx.destination);
        o.start();
        o.stop(ctx.currentTime + 0.55);
        r.sound = "played (" + ctx.state + ")";
      } catch (e) {
        r.sound = "failed: " + String(e && e.name || e);
      }
      paint();
    }
    async function testMarker() {
      r.marker = { tried: true };
      const before = await host.docProps();
      const ok = await host.setMarker("check-" + paneId, false);
      const after = await host.docProps();
      const readBack = host.getMarker().id === "check-" + paneId;
      const removed = await host.removeMarker();
      r.marker = { tried: true, ok, readBack, removed, savedBefore: before.saved, savedAfter: after.saved };
      paint();
    }
    function report() {
      const i = host.info();
      const yn = (v) => v === true ? "yes" : v === false ? "no" : "unknown";
      const c = r.counts || {};
      const live = r.live || {};
      const lines = [
        "Writing Goal check - build " + build + " - " + (/* @__PURE__ */ new Date()).toISOString().slice(0, 16),
        "mode=" + host.kind + (host.reason ? "(" + host.reason + ")" : "") + " host=" + i.host + " platform=" + i.platform + " version=" + i.version,
        "sets " + Object.entries(host.sets).map(([k, v]) => k + "=" + (v ? "Y" : "N")).join(" "),
        "count.body words=" + (c.body ? c.body.words : "n/a") + " dashSplit=" + (c.body ? c.body.dashSplit : "n/a") + " chars=" + (c.body ? c.body.chars : "n/a") + " ms=" + (c.body ? c.body.ms : "n/a") + (c.bodyError ? " error=" + c.bodyError : ""),
        "count.final words=" + (c.final ? c.final.words : "n/a"),
        "count.notes words=" + (c.notes ? c.notes.words : "n/a") + " ms=" + (c.notes ? c.notes.ms : "n/a") + (c.notesError ? " error=" + c.notesError : ""),
        "live body=" + (live.body ?? "n/a") + " notes=" + (live.notes ?? "n/a") + " ms=" + (live.ms !== void 0 ? Math.round(live.ms) : "n/a") + " recounts=" + r.recounts + (live.error ? " error=" + live.error : ""),
        "statusbar=" + (r.statusBar ?? "not entered") + (r.statusBar !== null && live.body !== void 0 ? " diffBody=" + (live.body - r.statusBar) + " diffBodyPlusNotes=" + (live.body + (live.notes || 0) - r.statusBar) : ""),
        "events registered=" + yn(r.events.registered) + " local=" + r.events.local + " remote=" + r.events.remote + " selection=" + r.events.selection,
        "storage saved=" + yn(r.storage.ok) + " persistent=" + yn(r.storage.persistent) + " runs=" + r.storage.runs + " keptAfterRestart=" + yn(r.storage.restartOk) + " chars=" + store.size(),
        "panels seen=" + r.panes,
        "popout tried=" + yn(r.dialog.tried) + " opened=" + yn(r.dialog.opened) + (r.dialog.code !== void 0 ? " code=" + r.dialog.code : "") + " seesStorage=" + yn(r.dialog.seesStorage) + " msgUp=" + yn(r.dialog.messageUp) + " msgDown=" + yn(r.dialog.messageDown),
        "sound=" + r.sound,
        "marker tried=" + yn(r.marker.tried) + (r.marker.tried ? " saved=" + yn(r.marker.ok) + " readBack=" + yn(r.marker.readBack) + " removed=" + yn(r.marker.removed) + " docSavedBefore=" + yn(r.marker.savedBefore) + " docSavedAfter=" + yn(r.marker.savedAfter) : ""),
        "document location=" + r.urlKind + " readOnly=" + yn(r.readOnly),
        "policy violations=" + violations.length + (violations.length ? " [" + [...new Set(violations)].slice(0, 5).join("; ") + "]" : ""),
        "screen=" + innerWidth + "x" + innerHeight + " dark=" + yn(host.isDark()) + " problems=" + store.problems.length
      ];
      return lines.join("\n");
    }
    const el = {
      live: h("div", { class: "check-live" }),
      steps: h("div"),
      report: (
        /** @type {HTMLTextAreaElement} */
        h("textarea", { class: "report", readonly: true, rows: 9, "aria-label": "Report text" })
      ),
      copied: h("span", { class: "quiet", role: "status" })
    };
    const statusInput = (
      /** @type {HTMLInputElement} */
      h("input", {
        type: "number",
        min: "0",
        inputmode: "numeric",
        id: "chk-status",
        class: "field",
        placeholder: "e.g. 1532",
        oninput: () => {
          const v = parseInt(statusInput.value, 10);
          r.statusBar = Number.isFinite(v) ? v : null;
          paint();
        }
      })
    );
    function row(state, title, detail, action) {
      return h(
        "li",
        { class: "check-row is-" + state },
        h("span", { class: "check-mark", "aria-hidden": "true", text: state === "ok" ? "✓" : state === "bad" ? "!" : "•" }),
        h("div", { class: "check-body" }, h("strong", { text: title }), h("span", { class: "quiet", text: detail }), action || null)
      );
    }
    const btn = (label, fn) => h("button", { type: "button", class: "btn small", onclick: fn, text: label });
    function paint() {
      const live = r.live;
      clear(el.live);
      if (!inWord) {
        el.live.append(h("p", { class: "note", text: "This page is open in a browser, not inside Word, so there is no document to read. Open it from the Writing Goal button in Word to run the check." }));
      } else if (!live) {
        el.live.append(h("p", { class: "quiet", text: "Reading your document…" }));
      } else if (live.error) {
        el.live.append(
          h("p", { class: "note is-bad", text: "Word did not let the tracker read this document (" + live.error + '). If the yellow "Protected View" bar is showing, choose Enable Editing and try again.' }),
          btn("Try again", recount)
        );
      } else {
        const total = live.body + (live.notes || 0);
        el.live.append(
          h("div", { class: "figure" }, h("span", { class: "figure-n", text: fmt(total) }), h("span", { class: "figure-l", text: "words in this document" })),
          h("p", { class: "quiet", text: fmt(live.body) + " in the main text" + (live.notes !== null ? ", " + fmt(live.notes) + " in footnotes and endnotes" : "") + ". Type a few words: this number should follow within a couple of seconds." })
        );
        if (r.statusBar !== null) {
          const d = total - r.statusBar;
          el.live.append(h("p", { class: "note " + (Math.abs(d) <= Math.max(3, r.statusBar * 0.01) ? "is-ok" : ""), text: d === 0 ? "Exactly the same as Word." : "Tracker " + signed(d) + " compared with Word (" + (r.statusBar ? (Math.abs(d) / r.statusBar * 100).toFixed(1) : "0") + "%)." }));
        }
      }
      clear(el.steps);
      const list = h("ul", { class: "check-list" });
      if (inWord) {
        list.append(
          row(
            r.events.registered === false ? "bad" : r.events.local > 0 ? "ok" : "wait",
            "Word tells the tracker when you type",
            r.events.registered === false ? "Not available in this Word. The tracker will re-read the document every few seconds instead." : r.events.local > 0 ? r.events.local + (r.events.local === 1 ? " change" : " changes") + " noticed so far." : "Waiting for you to type something in the document."
          ),
          row(
            r.storage.ok && r.storage.persistent ? r.storage.restartOk ? "ok" : "wait" : "bad",
            "Your numbers are kept on this PC",
            !r.storage.ok || !r.storage.persistent ? "Storage is blocked here, so history would be lost when Word closes." : r.storage.restartOk ? "Still here after " + r.storage.runs + " openings." : "Saved. Close Word completely, open it again and return here to confirm it stays."
          ),
          row(r.panes > 1 ? "ok" : "wait", "Two documents add up", r.panes > 1 ? r.panes + " open panels can see each other." : "Open a second document and click Writing Goal there too. Then look back here."),
          row(
            r.dialog.tried ? r.dialog.opened && r.dialog.seesStorage ? "ok" : r.dialog.opened ? "wait" : "bad" : "wait",
            "The dashboard window can open",
            !r.dialog.tried ? "Opens a small window for a moment." : !r.dialog.opened ? "Word did not open the window (code " + r.dialog.code + ")." : r.dialog.seesStorage ? "Opened and can read your numbers." : r.dialog.messageUp ? "Opened, but it cannot read the saved numbers directly. The tracker will pass them across instead." : "Opened. Waiting for it to answer…",
            btn(r.dialog.tried ? "Test again" : "Test the window", testDialog)
          ),
          row(
            r.sound.startsWith("played") ? "ok" : r.sound.startsWith("failed") ? "bad" : "wait",
            "The sprint chime can play",
            r.sound.startsWith("played") ? "A short tone was sent to your speakers. If you heard nothing, check your volume." : r.sound.startsWith("failed") ? "Sound is blocked here; sprints will use a visual signal only." : "Plays one short tone.",
            btn("Play the tone", testSound)
          ),
          row(
            r.marker.tried ? r.marker.ok && r.marker.readBack ? "ok" : "bad" : "wait",
            "Optional: the reopen marker",
            !r.marker.tried ? "Saves a tiny invisible marker in this document and removes it again, to see how Word reacts. Use a scratch document, not real work." : r.marker.ok ? "Saved and removed. Word marked the document as changed: " + (r.marker.savedAfter === false ? "yes" : r.marker.savedAfter === true ? "no" : "unknown") + "." : "Word refused to save the marker (the document may be read-only).",
            btn(r.marker.tried ? "Test again" : "Test on this document", testMarker)
          )
        );
      }
      el.steps.append(list);
      el.report.value = report();
    }
    async function copy() {
      const text = report();
      el.report.value = text;
      let ok = false;
      try {
        await navigator.clipboard.writeText(text);
        ok = true;
      } catch {
        try {
          el.report.focus();
          el.report.select();
          ok = document.execCommand("copy");
        } catch {
          ok = false;
        }
      }
      el.copied.textContent = ok ? "Copied. Paste it into your chat with Claude." : "Could not copy automatically. Click in the box, press Ctrl+A then Ctrl+C.";
    }
    clear(root).append(
      h(
        "section",
        { class: "card" },
        h("h2", { text: "Check my setup" }),
        h("p", { class: "lede", text: inWord ? "This compares the tracker with your Word. It reads numbers only, never your text." : "Browser mode" }),
        el.live,
        inWord ? h(
          "div",
          { class: "field-row" },
          h("label", { for: "chk-status", text: "Word’s status bar says" }),
          statusInput,
          h("p", { class: "quiet", text: "Look at the bottom-left of the Word window (“1,532 words”) and type that number." })
        ) : null,
        inWord ? btn("Recount now", () => {
          recount();
          fullProbe();
        }) : null
      ),
      h("section", { class: "card" }, h("h3", { text: "Five quick checks" }), el.steps),
      h(
        "section",
        { class: "card" },
        h("h3", { text: "Send the result" }),
        h("p", { class: "quiet", text: "The report below contains numbers and yes/no answers only." }),
        el.report,
        h("div", { class: "actions" }, h("button", { type: "button", class: "btn primary", onclick: copy, text: "Copy report" }), el.copied)
      )
    );
    paint();
    if (inWord) {
      recount();
      fullProbe();
    }
    return { report, state: r };
  }

  // src/js/pane-main.js
  var BUILD = true ? "8d3f3ab8d5" : "dev";
  async function start() {
    const boot = (
      /** @type {any} */
      window.__wg || {}
    );
    const root = document.getElementById("app") || document.body;
    const host = await detectHost();
    const store = new Store();
    const paneId = Math.random().toString(36).slice(2, 10);
    const dark = host.isDark();
    if (dark !== null) document.documentElement.dataset.theme = dark ? "dark" : "light";
    document.documentElement.dataset.mode = host.kind;
    const main = h("main", { id: "view" });
    clear(root).append(
      h(
        "header",
        { class: "top" },
        h("h1", { text: "Writing Goal" }),
        h("span", { class: "chip", text: host.kind === "word" ? "Connected to Word" : "Browser mode" })
      ),
      h("p", { class: "banner", text: "First version: this checks that everything works on your PC. The tracker itself (targets, history, sprints, dashboard) arrives here automatically, with no reinstall." }),
      main,
      h(
        "footer",
        { class: "foot" },
        h("span", { class: "quiet", text: "Version " + BUILD + (boot.latest && boot.latest !== BUILD ? " (update available)" : "") }),
        h("button", { type: "button", class: "btn link", onclick: () => location.reload(), text: "Reload" }),
        h("a", { class: "btn link", href: "help.html", target: "_blank", rel: "noopener", text: "Help" })
      )
    );
    const check = mountCheck(main, { host, store, build: BUILD, paneId });
    window.__wgApp = { host, store, check, build: BUILD };
    if (boot.started) boot.started();
  }
  start().catch((e) => {
    const boot = (
      /** @type {any} */
      window.__wg
    );
    if (boot && boot.fail) boot.fail(e);
    else console.error(e);
  });
})();
