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
          const s2 = Office.context.document.settings;
          const id = s2.get(MARKER_KEY);
          return { id: typeof id === "string" && id ? id : null, autoOpen: s2.get(AUTO_OPEN_KEY) === true };
        } catch {
          return { id: null, autoOpen: false };
        }
      },
      /** Saves the invisible marker in the document. Only ever called after the user has agreed. */
      setMarker(id, autoOpen) {
        return new Promise((resolve) => {
          try {
            const s2 = Office.context.document.settings;
            s2.set(MARKER_KEY, id);
            s2.set(AUTO_OPEN_KEY, !!autoOpen);
            s2.saveAsync((r) => resolve(r.status === Office.AsyncResultStatus.Succeeded));
          } catch {
            resolve(false);
          }
        });
      },
      removeMarker() {
        return new Promise((resolve) => {
          try {
            const s2 = Office.context.document.settings;
            s2.remove(MARKER_KEY);
            s2.remove(AUTO_OPEN_KEY);
            s2.saveAsync((r) => resolve(r.status === Office.AsyncResultStatus.Succeeded));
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

  // src/js/core/model.js
  var SCHEMA = 1;
  var BIG = 80;
  var defaultSettings = () => ({ dayStart: 3, floorZero: true, notes: true, marker: "ask", autoInclude: true, chime: true });
  var defaultGoal = () => ({ rev: 0, mode: "none", perDay: 500, days: [false, true, true, true, true, true, false], toGo: 0, start: null, due: null, dueDay: true });
  var emptySnapshot = () => ({ meta: { schema: SCHEMA, created: 0, backupAt: 0 }, set: defaultSettings(), goal: defaultGoal(), docs: {}, days: {}, extra: {}, targets: {}, sprints: [] });
  var emptyBucket = () => ({ n: 0, ev: [], h: {}, rb: 0, u: 0, lc: null });
  function isCounted(ev, docId, extra) {
    const ov = extra && extra.ov ? extra.ov[docId + "/" + ev.i] : void 0;
    return ov === void 0 ? ev.c === 1 : ov === 1;
  }
  function bucketTotal(bucket, docId, extra) {
    let t = bucket.n || 0;
    for (const ev of bucket.ev || []) if (isCounted(ev, docId, extra)) t += ev.w;
    return t;
  }
  function dayNet(snap, day) {
    const buckets = snap.days[day] || {};
    const extra = snap.extra[day];
    let t = 0;
    for (const id of Object.keys(buckets)) t += bucketTotal(buckets[id], id, extra);
    for (const m of extra && extra.m || []) t += m.w;
    return t;
  }
  function dayTotal(snap, day) {
    const n = dayNet(snap, day);
    return snap.set.floorZero ? Math.max(0, n) : n;
  }
  function recordedDays(snap) {
    return [.../* @__PURE__ */ new Set([...Object.keys(snap.days), ...Object.keys(snap.extra).filter((d) => (snap.extra[d].m || []).length)])].sort();
  }
  function dayStartAt(set, todayWithCurrent) {
    const next = set.dayStartNext;
    return next && todayWithCurrent >= next.from ? next.v : set.dayStart;
  }
  var seq = 0;
  function newId(rand = Math.random) {
    seq = (seq + 1) % 1e6;
    return Date.now().toString(36) + seq.toString(36) + Math.floor(rand() * 1296).toString(36);
  }
  function hashText(s2) {
    let a = 2166136261, b = 461845907;
    for (let i = 0; i < s2.length; i++) {
      const c = s2.charCodeAt(i);
      a = Math.imul(a ^ c, 16777619);
      b = Math.imul(b ^ c, 2246822507) ^ b >>> 13;
    }
    return (a >>> 0).toString(36) + (b >>> 0).toString(36);
  }
  function normalizeUrl(u) {
    if (!u) return null;
    let s2 = String(u).trim().replace(/\\/g, "/").replace(/[?#].*$/, "");
    try {
      s2 = decodeURIComponent(s2);
    } catch {
    }
    return s2.toLowerCase();
  }
  function fileName(u) {
    if (!u) return "Unsaved document";
    const s2 = String(u).replace(/\\/g, "/").replace(/[?#].*$/, "");
    let n = s2.slice(s2.lastIndexOf("/") + 1);
    try {
      n = decodeURIComponent(n);
    } catch {
    }
    return n || "Document";
  }

  // src/js/store/data.js
  var Data = class {
    /** @param {import('./store.js').Store} store */
    constructor(store) {
      this.store = store;
      this.cache = null;
      store.onChange((key) => {
        if (key === null || !/^(lease|chk|spc|sp$)/.test(key)) this.cache = null;
      });
    }
    /** Everything, as one object. Cached until something changes. */
    snap() {
      if (this.cache) return this.cache;
      const st = this.store;
      const s2 = emptySnapshot();
      s2.meta = { ...s2.meta, ...st.get("meta", {}) };
      s2.set = { ...defaultSettings(), ...st.get("set", {}) };
      s2.goal = { ...defaultGoal(), ...st.get("goal", {}) };
      s2.sprints = st.get("spl", []) || [];
      for (const k of st.keys()) {
        if (k.startsWith("doc:")) {
          const r = st.get(k);
          if (r && r.id) s2.docs[r.id] = r;
        } else if (k.startsWith("d:")) {
          const day = k.slice(2, 12), id = k.slice(13);
          const b = st.get(k);
          if (b) (s2.days[day] = s2.days[day] || {})[id] = b;
        } else if (k.startsWith("x:")) {
          const x = st.get(k);
          if (x) s2.extra[k.slice(2)] = { m: x.m || [], ov: x.ov || {} };
        } else if (k.startsWith("tgt:")) {
          s2.targets[k.slice(4)] = st.get(k);
        }
      }
      this.cache = s2;
      return s2;
    }
    get newerSchema() {
      return (this.store.get("meta", {}).schema || 0) > SCHEMA;
    }
    ensureMeta(now) {
      const m = this.store.get("meta", null);
      if (!m) this.store.set("meta", { schema: SCHEMA, created: now, backupAt: 0 });
      return !m;
    }
    bucket(day, id) {
      return this.store.get("d:" + day + ":" + id, null);
    }
    bucketsOf(id) {
      return this.store.keys("d:").filter((k) => k.slice(13) === id).map((k) => this.store.get(k)).filter(Boolean);
    }
    saveBucket(day, id, b) {
      return this.store.set("d:" + day + ":" + id, b);
    }
    saveDoc(rec) {
      return this.store.set("doc:" + rec.id, rec);
    }
    saveSettings(set) {
      this.store.set("set", set);
    }
    saveGoal(goal) {
      this.store.set("goal", goal);
    }
    saveTarget(day, t) {
      const k = "tgt:" + day;
      if (JSON.stringify(this.store.get(k, void 0)) !== JSON.stringify(t)) this.store.set(k, t);
    }
    extra(day) {
      const x = this.store.get("x:" + day, null) || {};
      return { m: x.m || [], ov: x.ov || {} };
    }
    saveExtra(day, x) {
      this.store.set("x:" + day, x);
    }
    setOverride(day, docId, evId, counted) {
      const x = this.extra(day);
      x.ov[docId + "/" + evId] = counted ? 1 : 0;
      this.saveExtra(day, x);
    }
    addManual(day, entry) {
      const x = this.extra(day);
      x.m.push(entry);
      this.saveExtra(day, x);
    }
    removeManual(day, id) {
      const x = this.extra(day);
      x.m = x.m.filter((m) => m.i !== id);
      this.saveExtra(day, x);
    }
    markBackup(now) {
      this.store.set("meta", { ...this.store.get("meta", { schema: SCHEMA, created: now }), backupAt: now });
    }
    /** Replace stored data with a snapshot (used by restore). */
    writeSnapshot(s2) {
      const st = this.store;
      for (const k of st.keys()) if (/^(doc:|d:|x:|tgt:)/.test(k)) st.remove(k);
      st.set("meta", { ...s2.meta, schema: SCHEMA });
      st.set("set", s2.set);
      st.set("goal", s2.goal);
      st.set("spl", s2.sprints || []);
      for (const r of Object.values(s2.docs)) st.set("doc:" + r.id, r);
      for (const [day, bs] of Object.entries(s2.days)) for (const [id, b] of Object.entries(bs)) st.set("d:" + day + ":" + id, b);
      for (const [day, x] of Object.entries(s2.extra)) st.set("x:" + day, x);
      for (const [day, t] of Object.entries(s2.targets)) st.set("tgt:" + day, t);
      this.cache = null;
    }
  };

  // src/js/core/time.js
  var pad = (n) => String(n).padStart(2, "0");
  function dayKey(ms, dayStart = 0) {
    const d = new Date(ms);
    let y = d.getFullYear(), m = d.getMonth(), day = d.getDate();
    if (d.getHours() < dayStart) {
      const p = new Date(Date.UTC(y, m, day) - 864e5);
      y = p.getUTCFullYear();
      m = p.getUTCMonth();
      day = p.getUTCDate();
    }
    return y + "-" + pad(m + 1) + "-" + pad(day);
  }
  var hourOf = (ms) => new Date(ms).getHours();
  var toUTC = (key) => {
    const [y, m, d] = key.split("-").map(Number);
    return Date.UTC(y, m - 1, d);
  };
  var fromUTC = (t) => {
    const d = new Date(t);
    return d.getUTCFullYear() + "-" + pad(d.getUTCMonth() + 1) + "-" + pad(d.getUTCDate());
  };
  var isDayKey = (s2) => typeof s2 === "string" && /^\d{4}-\d{2}-\d{2}$/.test(s2) && fromUTC(toUTC(s2)) === s2;
  var addDays = (key, n) => fromUTC(toUTC(key) + n * 864e5);
  var diffDays = (a, b) => Math.round((toUTC(b) - toUTC(a)) / 864e5);
  var weekday = (key) => new Date(toUTC(key)).getUTCDay();
  function daysBetween(a, b) {
    const out = [];
    for (let k = a; diffDays(k, b) >= 0 && out.length < 4e3; k = addDays(k, 1)) out.push(k);
    return out;
  }
  var MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
  var DAYS = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"];
  var DAY_NAMES = DAYS;
  function niceDay(key, nearKey) {
    const [y, m, d] = key.split("-").map(Number);
    const base = DAYS[weekday(key)] + " " + d + " " + MONTHS[m - 1];
    return nearKey && nearKey.slice(0, 4) !== key.slice(0, 4) ? base + " " + y : base;
  }
  var monthName = (key) => MONTHS[Number(key.slice(5, 7)) - 1];
  var weekStart = (key) => addDays(key, -((weekday(key) + 6) % 7));

  // src/js/core/engine.js
  var total = (c) => (c.cb || 0) + (c.cn || 0);
  function identify(docs, seen) {
    const u = seen.url ? hashText(normalizeUrl(seen.url)) : null;
    const all = Object.values(docs);
    const byUrl = u ? all.find((r) => r.u === u) : null;
    const byGuid = seen.guid ? all.find((r) => r.g === seen.guid) : null;
    if (byGuid) {
      if (!byGuid.u || !u || byGuid.u === u) return { kind: "same", id: byGuid.id };
      if (byUrl) return { kind: "same", id: byUrl.id };
      if (total(byGuid) === total(seen.count)) return { kind: "renamed", id: byGuid.id };
      return { kind: "copy", id: null };
    }
    if (byUrl) return { kind: "same", id: byUrl.id };
    return { kind: "new", id: null };
  }
  function newRecord({ url, guid, count, src, now, on }) {
    return {
      id: newId(),
      g: guid || null,
      u: url ? hashText(normalizeUrl(url)) : null,
      nm: fileName(url),
      on: on !== false,
      c0: total(count),
      cb: count.cb,
      cn: count.cn ?? null,
      src,
      t: now,
      first: now
    };
  }
  function withBucket(out, day, bucket) {
    const b = out.buckets[day] || (out.buckets[day] = bucket ? structuredCloneSafe(bucket) : emptyBucket());
    return b;
  }
  var structuredCloneSafe = (o) => JSON.parse(JSON.stringify(o));
  var addEvent = (b, now, w, k, c) => {
    const ev = { i: newId(), t: now, w, k, c };
    b.ev.push(ev);
    return ev;
  };
  function comparable(rec, count, src) {
    if (rec.src !== src) return { delta: 0, rb: total(count) - total(rec) };
    const body = count.cb - rec.cb;
    if (rec.cn === null || count.cn === null) return { delta: body, rb: (count.cn || 0) - (rec.cn || 0) };
    return { delta: body + (count.cn - rec.cn), rb: 0 };
  }
  function openDocument(a) {
    const out = { rec: null, buckets: {}, notices: [] };
    if (!a.rec) {
      const rec2 = { ...a.fresh };
      out.rec = rec2;
      if (rec2.c0 > 0 && rec2.on) {
        const b2 = withBucket(out, a.day, a.getBucket(a.day));
        const ev = addEvent(b2, a.now, rec2.c0, "existing", 0);
        b2.u = a.now;
        b2.lc = { cb: rec2.cb, cn: rec2.cn };
        out.notices.push({ kind: "existing", day: a.day, ev });
      }
      return out;
    }
    const rec = { ...a.rec };
    const { delta, rb } = comparable(rec, a.count, a.src);
    let day = a.day;
    const b = () => withBucket(out, day, a.getBucket(day));
    if (!rec.on) {
      if (delta + rb !== 0) b().rb += delta + rb;
    } else {
      if (rb !== 0) b().rb += rb;
      if (delta !== 0 && Math.abs(delta) <= BIG) {
        const bk = b();
        bk.n += delta;
      } else if (delta > BIG) {
        if (a.lastSavedDay && a.lastSeenDay && a.lastSavedDay >= a.lastSeenDay && a.lastSavedDay < a.day) day = a.lastSavedDay;
        const ev = addEvent(b(), a.now, delta, "closed", 1);
        out.notices.push({ kind: "closed", day, ev });
      } else if (delta < -BIG) {
        const ev = addEvent(b(), a.now, delta, "closed", 0);
        out.notices.push({ kind: "closed", day, ev });
      }
    }
    rec.cb = a.count.cb;
    rec.cn = a.count.cn ?? null;
    rec.src = a.src;
    rec.t = a.now;
    for (const k of Object.keys(out.buckets)) {
      out.buckets[k].u = a.now;
      out.buckets[k].lc = { cb: rec.cb, cn: rec.cn };
    }
    out.rec = rec;
    return out;
  }
  function observe(a) {
    const { delta, rb } = comparable(a.rec, a.count, a.src);
    if (delta === 0 && rb === 0) return { rec: a.rec, bucket: null, typed: 0, notice: null };
    const rec = { ...a.rec, cb: a.count.cb, cn: a.count.cn ?? null, src: a.src, t: a.now };
    const b = a.bucket ? structuredCloneSafe(a.bucket) : emptyBucket();
    let typed = 0, notice = null;
    b.rb += rb;
    if (!rec.on || a.othersOnly) {
      b.rb += delta;
    } else if (delta > BIG) {
      notice = { kind: "paste", day: a.day, ev: addEvent(b, a.now, delta, "paste", 1) };
    } else if (delta < -BIG) {
      notice = { kind: "cut", day: a.day, ev: addEvent(b, a.now, delta, "cut", 0) };
    } else if (delta !== 0) {
      b.n += delta;
      typed = delta;
      const h2 = String(a.hour);
      b.h[h2] = (b.h[h2] || 0) + delta;
    }
    b.u = a.now;
    b.lc = { cb: rec.cb, cn: rec.cn };
    return { rec, bucket: b, typed, notice };
  }
  function reconcile(rec, buckets) {
    let newest = null;
    for (const b of buckets) if (b.lc && (!newest || b.u > newest.u)) newest = b;
    if (newest && newest.u > rec.t) return { ...rec, cb: newest.lc.cb, cn: newest.lc.cn, t: newest.u };
    return rec;
  }

  // src/js/core/pacing.js
  function isWritingDay(goal, day) {
    if (!goal.days[weekday(day)]) return false;
    if (goal.mode !== "deadline") return true;
    if (!goal.start || !goal.due) return false;
    if (day < goal.start) return false;
    return day < goal.due || day === goal.due && goal.dueDay;
  }
  function writingDays(goal, a, b) {
    if (!a || !b || diffDays(a, b) < 0) return 0;
    let n = 0;
    for (const d of daysBetween(a, b)) if (isWritingDay(goal, d)) n++;
    return n;
  }
  function doneBefore(snap, day) {
    const g = snap.goal;
    if (g.mode !== "deadline" || !g.start || day <= g.start) return 0;
    let t = 0;
    const seen = /* @__PURE__ */ new Set([...Object.keys(snap.days), ...Object.keys(snap.extra)]);
    for (const d of seen) if (d >= g.start && d < day) t += dayTotal(snap, d);
    return t;
  }
  function targetFor(snap, day) {
    const g = snap.goal;
    if (g.mode === "none") return null;
    if (g.mode === "fixed") return isWritingDay(g, day) ? Math.max(0, Math.round(g.perDay)) : 0;
    if (!g.start || !g.due || !isWritingDay(g, day)) return 0;
    const left = writingDays(g, day, g.due);
    if (left <= 0) return 0;
    return Math.ceil(Math.max(0, g.toGo - doneBefore(snap, day)) / left);
  }
  function plannedBy(goal, day) {
    if (goal.mode !== "deadline" || !goal.start || !goal.due) return null;
    const all = writingDays(goal, goal.start, goal.due);
    if (all <= 0) return 0;
    if (day < goal.start) return 0;
    const upTo = diffDays(day, goal.due) < 0 ? goal.due : day;
    return Math.round(goal.toGo * writingDays(goal, goal.start, upTo) / all);
  }
  function deadlineStatus(snap, today) {
    const g = snap.goal;
    if (g.mode !== "deadline" || !g.start || !g.due) return null;
    const done = doneBefore(snap, today) + (today >= g.start ? dayTotal(snap, today) : 0);
    const remaining2 = Math.max(0, g.toGo - done);
    const daysLeft = writingDays(g, today < g.start ? g.start : today, g.due);
    let state = "running";
    if (remaining2 === 0 && g.toGo > 0) state = "complete";
    else if (today < g.start) state = "before";
    else if (diffDays(g.due, today) > 0) state = "late";
    else if (today === g.due) state = "dueToday";
    const ahead = done - (plannedBy(g, today) || 0);
    let n = 0, sum = 0;
    for (let d = addDays(today, -1), i = 0; i < 60 && n < 14 && d >= g.start; d = addDays(d, -1), i++) {
      if (g.days[weekday(d)]) {
        n++;
        sum += dayTotal(snap, d);
      }
    }
    const average = n >= 3 ? sum / n : null;
    let finish = null;
    if (average && average > 0 && remaining2 > 0) {
      let need = Math.ceil(remaining2 / average);
      let d = today;
      for (let i = 0; i < 3650 && need > 0; i++) {
        d = addDays(d, 1);
        if (g.days[weekday(d)]) need--;
      }
      finish = d;
    }
    return { toGo: g.toGo, done, remaining: remaining2, daysLeft, state: (
      /** @type {any} */
      state
    ), ahead, average, finish, daysLate: Math.max(0, diffDays(g.due, today)) };
  }
  function goalProblem(goal, today) {
    if (goal.mode === "none") return null;
    if (!goal.days.some(Boolean)) return "Pick at least one day of the week to write on.";
    if (goal.mode === "fixed") return goal.perDay > 0 ? null : "Enter how many words you want to write each day.";
    if (!(goal.toGo > 0)) return "Enter how many words you still need to write.";
    if (!goal.due) return "Choose the date it is due.";
    if (!goal.start) return "Choose a start date.";
    if (goal.due < goal.start) return "The due date is before the start date.";
    if (goal.due < today) return "The due date has already passed.";
    if (writingDays(goal, goal.start < today ? today : goal.start, goal.due) === 0) return "There are no writing days left before the due date. Add a weekday or move the date.";
    return null;
  }

  // src/js/core/sprint.js
  var PRESETS = [10, 15, 25, 45];
  var startSprint = (now, minutes) => ({ i: newId(), t0: now, dur: Math.max(1, Math.round(minutes)) * 6e4 });
  var remaining = (sp, now) => Math.min(sp.dur, Math.max(0, sp.t0 + sp.dur - now));
  function finishSprint(sp, words, now, day, early = false) {
    const ms = early ? Math.min(sp.dur, Math.max(1e3, now - sp.t0)) : sp.dur;
    return { i: sp.i, t0: sp.t0, ms, w: words, day, wpm: Math.round(words / (ms / 6e4) * 10) / 10 };
  }
  var clock = (ms) => {
    const s2 = Math.ceil(ms / 1e3);
    return Math.floor(s2 / 60) + ":" + String(s2 % 60).padStart(2, "0");
  };

  // src/js/core/backup.js
  var START = "WG-BACKUP-1:";
  var END = ":END";
  function toBase64(str) {
    const bytes = new TextEncoder().encode(str);
    let bin = "";
    for (let i = 0; i < bytes.length; i += 32768) bin += String.fromCharCode(...bytes.subarray(i, i + 32768));
    return btoa(bin);
  }
  function fromBase64(b64) {
    const bin = atob(b64);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    return new TextDecoder().decode(bytes);
  }
  function exportBackup(snap) {
    return START + toBase64(JSON.stringify(snap)) + END;
  }
  function importBackup(text) {
    const m = /WG-BACKUP-1:([A-Za-z0-9+/=\s]+?):END/.exec(text || "");
    if (!m) throw new Error("No Writing Goal backup was found in that text.");
    let snap;
    try {
      snap = JSON.parse(fromBase64(m[1].replace(/\s+/g, "")));
    } catch {
      throw new Error("The backup is damaged and cannot be read.");
    }
    if (!snap || typeof snap !== "object" || !snap.meta || typeof snap.days !== "object") throw new Error("That is not a Writing Goal backup.");
    if (snap.meta.schema > SCHEMA) throw new Error("This backup was made by a newer version of Writing Goal. Reload the panel and try again.");
    return { ...emptySnapshot(), ...snap };
  }
  function mergeSnapshots(current, incoming, settings = "keep") {
    const out = JSON.parse(JSON.stringify(current));
    const inc = JSON.parse(JSON.stringify(incoming));
    const idMap = {};
    for (const [id, rec] of Object.entries(inc.docs || {})) {
      const here = out.docs[id] || Object.values(out.docs).find((r) => rec.g && r.g === rec.g || rec.u && r.u === rec.u && !r.g && !rec.g);
      if (here) {
        idMap[id] = here.id;
        if ((rec.t || 0) > (here.t || 0)) out.docs[here.id] = { ...rec, id: here.id };
      } else {
        idMap[id] = id;
        out.docs[id] = rec;
      }
    }
    for (const [day, buckets] of Object.entries(inc.days || {})) {
      out.days[day] = out.days[day] || {};
      for (const [id, b] of Object.entries(buckets)) {
        const to = idMap[id] || id;
        const have = out.days[day][to];
        const trivial = (x) => !x.n && !x.rb && (x.ev || []).every((e) => e.k === "existing");
        if (!have || trivial(have) && !trivial(b) || !trivial(b) && (b.u || 0) > (have.u || 0)) out.days[day][to] = b;
      }
    }
    for (const [day, x] of Object.entries(inc.extra || {})) {
      const have = out.extra[day] || (out.extra[day] = { m: [], ov: {} });
      have.m = have.m || [];
      have.ov = have.ov || {};
      for (const m of x.m || []) if (!have.m.some((h2) => h2.i === m.i)) have.m.push(m);
      for (const [k, v] of Object.entries(x.ov || {})) {
        const [id, ev] = k.split("/");
        const key = (idMap[id] || id) + "/" + ev;
        if (have.ov[key] === void 0) have.ov[key] = v;
      }
    }
    for (const [day, t] of Object.entries(inc.targets || {})) if (out.targets[day] === void 0) out.targets[day] = t;
    const seen = new Set(out.sprints.map((s2) => s2.i));
    for (const s2 of inc.sprints || []) if (!seen.has(s2.i)) out.sprints.push(s2);
    out.sprints.sort((a, b) => a.t0 - b.t0);
    if (settings === "replace") {
      out.set = { ...out.set, ...inc.set };
      out.goal = { ...inc.goal, rev: Math.max(out.goal.rev || 0, inc.goal.rev || 0) + 1 };
    }
    out.meta.created = Math.min(out.meta.created || Infinity, inc.meta.created || Infinity);
    if (!Number.isFinite(out.meta.created)) out.meta.created = 0;
    return out;
  }
  function describe(snap) {
    const days = Object.keys(snap.days).length;
    return days + (days === 1 ? " day" : " days") + " of history, " + Object.keys(snap.docs).length + " documents";
  }

  // src/js/store/lease.js
  var TTL = 1e4;
  var Lease = class {
    constructor(store, paneId, now = () => Date.now()) {
      this.store = store;
      this.paneId = paneId;
      this.now = now;
      this.id = null;
    }
    key() {
      return "lease:" + this.id;
    }
    /** @returns {boolean} true when this panel holds the lease for `id` */
    acquire(id) {
      if (this.id && this.id !== id) this.release();
      this.id = id;
      const cur = this.store.get(this.key(), null);
      const t = this.now();
      if (cur && cur.p !== this.paneId && t - cur.t < TTL && t >= cur.t - 1e3) return false;
      this.store.set(this.key(), { p: this.paneId, t });
      const check = this.store.get(this.key(), null);
      return !!check && check.p === this.paneId;
    }
    /** Is the lease still ours? Checked before every credit. */
    mine() {
      if (!this.id) return false;
      const cur = this.store.get(this.key(), null);
      return !!cur && cur.p === this.paneId;
    }
    renew() {
      return this.id ? this.acquire(this.id) : false;
    }
    release() {
      if (this.id && this.mine()) this.store.remove(this.key());
      this.id = null;
    }
  };

  // src/js/app/tracker.js
  var clamp = (v, lo, hi) => Math.min(hi, Math.max(lo, v));
  var Tracker = class {
    /** @param {{host: any, store: any, data: any, paneId: string, now?: () => number}} o */
    constructor(o) {
      this.host = o.host;
      this.store = o.store;
      this.data = o.data;
      this.paneId = o.paneId;
      this.now = o.now || (() => Date.now());
      this.lease = new Lease(o.store, o.paneId, this.now);
      this.listeners = /* @__PURE__ */ new Set();
      this.rec = null;
      this.src = "body";
      this.busy = false;
      this.again = false;
      this.seq = 0;
      this.lastMs = 0;
      this.lastEnd = 0;
      this.firstSignal = 0;
      this.timer = 0;
      this.localN = 0;
      this.remoteN = 0;
      this.eventsOn = false;
      this.fails = 0;
      this.skipNext = false;
      this.needNewGuid = false;
      this.lastUrl = null;
      this.clockAt = { wall: this.now(), mono: performance.now() };
      this.state = {
        status: "starting",
        readOnly: false,
        count: (
          /** @type {any} */
          null
        ),
        askMarker: false,
        wiped: false,
        error: "",
        events: false,
        slowMs: 0,
        clockChanged: false,
        final: false
      };
    }
    on(fn) {
      this.listeners.add(fn);
      return () => this.listeners.delete(fn);
    }
    emit(what = "change") {
      this.maintain();
      for (const fn of this.listeners) {
        try {
          fn(what);
        } catch (e) {
          console.error(e);
        }
      }
    }
    snap() {
      return this.data.snap();
    }
    today() {
      const set = this.snap().set, t = this.now();
      return dayKey(t, dayStartAt(set, dayKey(t, set.dayStart)));
    }
    dayOf(ms) {
      const set = this.snap().set;
      return dayKey(ms, dayStartAt(set, dayKey(ms, set.dayStart)));
    }
    /** Small upkeep done whenever something changes: remember today's target, apply a pending day-start. */
    maintain() {
      const snap = this.snap(), set = snap.set, today = this.today();
      if (set.dayStartNext && dayKey(this.now(), set.dayStart) >= set.dayStartNext.from) {
        const next = { ...set, dayStart: set.dayStartNext.v };
        delete next.dayStartNext;
        this.data.saveSettings(next);
      }
      const g = snap.goal;
      this.data.saveTarget(today, g.mode === "none" ? null : { t: targetFor(snap, today), rest: !isWritingDay(g, today) });
    }
    // ------------------------------------------------------------------ start-up
    async start() {
      this.data.ensureMeta(this.now());
      if (this.data.newerSchema) {
        this.state.status = "stale";
        this.emit();
        return;
      }
      if (this.host.kind !== "word") {
        this.state.status = "manual";
        this.emit();
        return;
      }
      await this.openHere();
      this.eventsOn = await this.host.onChange((e) => {
        if (e.source === "remote") this.remoteN++;
        else this.localN++;
        this.schedule();
      });
      this.state.events = this.eventsOn;
      this.safety = setInterval(() => this.recount(), 3e4);
      this.beat = setInterval(() => this.heartbeat(), 3e3);
      this.urlPoll = setInterval(() => this.checkUrl(), 2e4);
      if (typeof document !== "undefined") document.addEventListener("visibilitychange", () => {
        if (!document.hidden) this.recount();
      });
      addEventListener("pagehide", () => this.stop());
      if (!this.eventsOn) this.pollLoop();
      this.emit();
    }
    stop() {
      clearInterval(this.safety);
      clearInterval(this.beat);
      clearInterval(this.urlPoll);
      clearTimeout(this.timer);
      clearTimeout(this.poller);
      this.lease.release();
    }
    /** Without change events (older Word): look every few seconds, slowing down while nothing changes. */
    pollLoop(wait = 3e3) {
      this.poller = setTimeout(async () => {
        const before = this.rec ? this.rec.t : 0;
        await this.recount();
        const changed = this.rec && this.rec.t !== before;
        this.pollLoop(changed ? 3e3 : Math.min(15e3, wait * 1.5));
      }, Math.max(wait, clamp(20 * this.lastMs, 0, 3e4)));
    }
    pick(raw, src) {
      const set = this.snap().set;
      const useFinal = src === "final" && raw.bodyFinal !== null;
      const notes = !set.notes ? null : useFinal && raw.notesFinal !== null ? raw.notesFinal : raw.notes;
      return { cb: useFinal ? raw.bodyFinal : raw.body, cn: notes === void 0 ? null : notes };
    }
    async readFirst() {
      const raw = await this.host.count({ notes: this.snap().set.notes, final: !!this.host.sets.word14 });
      this.lastMs = raw.ms || 0;
      this.src = raw.bodyFinal !== null && raw.bodyFinal !== raw.body ? "final" : "body";
      this.state.final = this.src === "final";
      return this.pick(raw, this.src);
    }
    async openHere() {
      const st = this.state;
      st.readOnly = this.host.isReadOnly();
      let count;
      try {
        count = await this.readFirst();
      } catch (e) {
        st.status = "error";
        st.error = String(e && (e.code || e.name) || "error");
        this.fails++;
        this.timer = setTimeout(() => this.openHere().then(() => this.emit()), [2e3, 5e3, 15e3, 6e4][Math.min(3, this.fails - 1)]);
        this.emit();
        return;
      }
      this.fails = 0;
      st.error = "";
      const marker = this.host.getMarker();
      const url = await this.host.getUrl();
      const props = await this.host.docProps();
      this.lastUrl = url;
      const snap = this.snap();
      st.wiped = !!marker.id && Object.keys(snap.docs).length === 0 && Object.keys(snap.days).length === 0;
      const ident = identify(snap.docs, { guid: marker.id, url, count });
      let rec = ident.id ? snap.docs[ident.id] : null;
      const u = url ? hashText(normalizeUrl(url)) : null;
      if (rec && u && rec.u !== u) rec = { ...rec, u, nm: fileName(url) };
      if (rec && marker.id && !rec.g) rec = { ...rec, g: marker.id };
      this.needNewGuid = ident.kind === "copy" && !!marker.id;
      const fresh = rec ? null : newRecord({ url, guid: this.needNewGuid ? null : marker.id, count, src: this.src, now: this.now(), on: snap.set.autoInclude });
      const id = (rec || fresh).id;
      if (!this.lease.acquire(id)) {
        this.rec = rec || fresh;
        st.status = "follower";
        st.count = count;
        this.pendingOpen = true;
        this.emit();
        return;
      }
      this.pendingOpen = false;
      this.applyOpen(rec, fresh, count, props);
    }
    applyOpen(rec, fresh, count, props) {
      const now = this.now(), today = this.today();
      if (rec) rec = reconcile(rec, this.data.bucketsOf(rec.id));
      const res = openDocument({
        rec,
        fresh,
        count,
        src: this.src,
        now,
        day: today,
        lastSeenDay: rec ? this.dayOf(rec.t) : null,
        lastSavedDay: props && props.lastSaved ? this.dayOf(props.lastSaved) : null,
        getBucket: (d) => this.data.bucket(d, (rec || fresh).id)
      });
      for (const [d, b] of Object.entries(res.buckets)) this.data.saveBucket(d, res.rec.id, b);
      this.data.saveDoc(res.rec);
      this.rec = res.rec;
      this.state.count = count;
      this.state.status = res.rec.on ? "tracking" : "paused";
      this.clockAt = { wall: now, mono: performance.now() };
      this.emit("opened");
    }
    // ------------------------------------------------------------------ live counting
    /** After a change: wait for a pause of 1 s, at most 5 s, and never hammer a slow document. */
    schedule() {
      const now = performance.now();
      if (!this.firstSignal) this.firstSignal = now;
      const due = Math.min(now + 1e3, this.firstSignal + 5e3);
      const earliest = this.lastEnd + clamp(20 * this.lastMs, 0, 3e4);
      clearTimeout(this.timer);
      this.timer = setTimeout(() => this.recount(), Math.max(0, Math.max(due, earliest) - now));
    }
    async recount() {
      if (this.host.kind !== "word" || !this.rec || this.state.status === "stale") return;
      if (this.busy) {
        this.again = true;
        return;
      }
      if (this.state.status === "error" || this.pendingOpen) return;
      this.busy = true;
      this.firstSignal = 0;
      const mySeq = ++this.seq;
      const localN = this.localN, remoteN = this.remoteN;
      this.localN = 0;
      this.remoteN = 0;
      try {
        const raw = await this.host.count({ notes: this.snap().set.notes, final: this.src === "final" });
        if (mySeq !== this.seq) return;
        this.lastMs = raw.ms || 0;
        this.state.slowMs = this.lastMs > 400 ? this.lastMs : 0;
        this.fails = 0;
        this.state.error = "";
        if (!this.lease.mine()) {
          this.state.status = "follower";
          this.pendingOpen = true;
          this.emit();
          return;
        }
        const count = this.pick(raw, this.src);
        const now = this.now();
        const drift = Math.abs(now - this.clockAt.wall - (performance.now() - this.clockAt.mono));
        this.clockAt = { wall: now, mono: performance.now() };
        if (drift > 12e4) {
          this.state.clockChanged = true;
          this.applyOpen(this.rec, null, count, null);
          return;
        }
        const today = this.today();
        const othersOnly = this.skipNext || this.eventsOn && remoteN > 0 && localN === 0;
        this.skipNext = false;
        const res = observe({ rec: this.rec, count, src: this.src, now, day: today, hour: hourOf(now), bucket: this.data.bucket(today, this.rec.id), othersOnly });
        this.state.count = count;
        if (res.bucket) {
          this.data.saveBucket(today, res.rec.id, res.bucket);
          this.data.saveDoc(res.rec);
          this.rec = res.rec;
          if (res.typed) {
            this.creditSprint(res.typed, now);
            this.maybeMark();
          }
          this.emit(res.notice ? "notice" : "change");
        } else this.emit("tick");
      } catch (e) {
        this.localN += localN;
        this.remoteN += remoteN;
        this.fails++;
        this.state.error = String(e && (e.code || e.name) || "error");
        clearTimeout(this.timer);
        this.timer = setTimeout(() => this.recount(), [2e3, 5e3, 15e3, 6e4][Math.min(3, this.fails - 1)]);
        this.emit("tick");
      } finally {
        this.busy = false;
        this.lastEnd = performance.now();
        if (this.again) {
          this.again = false;
          this.schedule();
        }
      }
    }
    heartbeat() {
      if (!this.rec) return;
      if (this.pendingOpen) {
        if (this.lease.acquire(this.rec.id)) this.openHere();
      } else if (!this.lease.renew()) {
        this.state.status = "follower";
        this.pendingOpen = true;
        this.emit();
      }
    }
    /** First save and Save As change where the document lives. */
    async checkUrl() {
      if (!this.rec || this.pendingOpen || this.busy) return;
      const url = await this.host.getUrl();
      if (url === this.lastUrl) return;
      this.lastUrl = url;
      if (!url) return;
      const u = hashText(normalizeUrl(url));
      if (!this.rec.u) {
        this.rec = { ...this.rec, u, nm: fileName(url) };
        this.data.saveDoc(this.rec);
        this.emit();
        return;
      }
      if (this.rec.u === u) return;
      const old = this.rec;
      const fresh = newRecord({ url, guid: null, count: { cb: old.cb, cn: old.cn }, src: this.src, now: this.now(), on: old.on });
      fresh.from = old.id;
      this.lease.release();
      this.lease.acquire(fresh.id);
      this.data.saveDoc(fresh);
      this.rec = fresh;
      this.needNewGuid = !!old.g;
      this.maybeMark(true);
      this.emit();
    }
    // ------------------------------------------------------------------ the marker (only with consent)
    maybeMark(silent = false) {
      if (this.state.readOnly || !this.rec || this.rec.g && !this.needNewGuid || this.rec.mk === 0) return;
      const pref = this.snap().set.marker;
      if (pref === "always") this.writeMarker();
      else if (pref === "ask" && !silent) {
        this.state.askMarker = true;
      }
    }
    async writeMarker() {
      const guid = globalThis.crypto && crypto.randomUUID ? crypto.randomUUID() : newId() + newId();
      const ok = await this.host.setMarker(guid, true);
      if (ok && this.rec) {
        this.rec = { ...this.rec, g: guid, mk: 1 };
        this.data.saveDoc(this.rec);
        this.needNewGuid = false;
      }
      this.state.askMarker = false;
      this.emit();
      return ok;
    }
    /** @param {'yes' | 'no' | 'always' | 'never'} answer */
    async answerMarker(answer) {
      this.state.askMarker = false;
      if (answer === "always" || answer === "never") this.setSettings({ marker: answer });
      if (answer === "yes" || answer === "always") return this.writeMarker();
      if (this.rec) {
        this.rec = { ...this.rec, mk: 0 };
        this.data.saveDoc(this.rec);
      }
      this.emit();
      return false;
    }
    async removeMarker() {
      const ok = await this.host.removeMarker();
      if (ok && this.rec) {
        this.rec = { ...this.rec, g: null, mk: 0 };
        this.data.saveDoc(this.rec);
      }
      this.emit();
      return ok;
    }
    hasMarker() {
      return !!(this.rec && this.rec.g && this.host.getMarker().id);
    }
    // ------------------------------------------------------------------ what the user can change
    setCounted(day, docId, evId, counted) {
      this.data.setOverride(day, docId, evId, counted);
      this.emit();
    }
    addManual(day, words, note) {
      this.data.addManual(day, { i: newId(), t: this.now(), w: Math.round(words), note: (note || "").slice(0, 60) });
      this.emit();
    }
    removeManual(day, id) {
      this.data.removeManual(day, id);
      this.emit();
    }
    setDocOn(on) {
      if (!this.rec) return;
      this.rec = { ...this.rec, on: !!on };
      this.data.saveDoc(this.rec);
      if (this.state.status === "tracking" || this.state.status === "paused") this.state.status = on ? "tracking" : "paused";
      this.emit();
    }
    setGoal(goal) {
      this.data.saveGoal({ ...goal, rev: (this.snap().goal.rev || 0) + 1 });
      this.emit();
    }
    setSettings(patch) {
      const set = { ...this.snap().set };
      if (patch.dayStart !== void 0 && patch.dayStart !== set.dayStart) {
        set.dayStartNext = { v: patch.dayStart, from: addDays(dayKey(this.now(), set.dayStart), 1) };
        patch = { ...patch };
        delete patch.dayStart;
      }
      this.data.saveSettings({ ...set, ...patch });
      this.emit();
      if (patch.notes !== void 0) this.recount();
    }
    // ------------------------------------------------------------------ sprints
    sprint() {
      const sp = this.store.get("sp", null);
      if (!sp) return null;
      let words = 0;
      for (const k of this.store.keys("spc:" + sp.i + ":")) words += this.store.get(k, 0) || 0;
      return { ...sp, words, left: remaining(sp, this.now()) };
    }
    startSprint(minutes) {
      for (const k of this.store.keys("spc:")) this.store.remove(k);
      this.store.set("sp", startSprint(this.now(), minutes));
      this.emit("sprint");
    }
    creditSprint(typed, now) {
      const sp = this.store.get("sp", null);
      if (!sp || now < sp.t0 || now > sp.t0 + sp.dur || !this.rec) return;
      const k = "spc:" + sp.i + ":" + this.rec.id;
      this.store.set(k, (this.store.get(k, 0) || 0) + typed);
    }
    /** Ends the running sprint (when time is up, or early when the user stops it). */
    endSprint(early = false) {
      const sp = this.sprint();
      if (!sp) return null;
      const entry = finishSprint(sp, Math.max(0, sp.words), this.now(), this.dayOf(sp.t0), early);
      const log = this.store.get("spl", []) || [];
      if (!log.some((s2) => s2.i === entry.i)) {
        log.push(entry);
        this.store.set("spl", log.slice(-500));
      }
      this.store.remove("sp");
      for (const k of this.store.keys("spc:" + sp.i + ":")) this.store.remove(k);
      this.emit("sprintDone");
      return entry;
    }
    // ------------------------------------------------------------------ backup
    backupText() {
      return exportBackup(this.snap());
    }
    async backupToDocument() {
      const snap = this.snap();
      const where = await this.host.writeDocument([
        "Writing Goal backup",
        "Saved " + new Date(this.now()).toLocaleString() + ". " + describe(snap) + ".",
        "Keep this document somewhere safe. To restore: open it, click Writing Goal, then Settings > Backup > Restore from this document.",
        this.backupText()
      ]);
      if (where === "here") this.skipNext = true;
      this.data.markBackup(this.now());
      this.emit();
      return where;
    }
    markBackedUp() {
      this.data.markBackup(this.now());
      this.emit();
    }
    /** @param {string} text @param {'keep' | 'replace'} settings */
    async restore(text, settings = "keep") {
      const incoming = importBackup(text);
      const merged = mergeSnapshots(this.snap(), incoming, settings);
      this.data.writeSnapshot(merged);
      this.state.wiped = false;
      if (this.host.kind === "word" && this.rec) {
        const mine = Object.values(merged.docs).find((r) => r.id === this.rec.id || this.rec.g && r.g === this.rec.g || this.rec.u && r.u === this.rec.u);
        if (mine) {
          this.rec = { ...mine, cb: this.rec.cb, cn: this.rec.cn, src: this.rec.src, t: this.now() };
          this.data.saveDoc(this.rec);
          this.lease.acquire(this.rec.id);
        }
      }
      this.emit();
      return describe(incoming);
    }
    async restoreFromDocument(settings = "keep") {
      return this.restore(await this.host.readBodyText(), settings);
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
  var SVG = "http://www.w3.org/2000/svg";
  function s(tag, attrs, ...kids) {
    const el = document.createElementNS(SVG, tag);
    if (attrs) for (const [k, v] of Object.entries(attrs)) {
      if (v !== null && v !== void 0 && v !== false) el.setAttribute(k, String(v));
    }
    for (const kid of kids.flat()) {
      if (kid) el.append(kid instanceof Node ? kid : document.createTextNode(String(kid)));
    }
    return el;
  }
  function clear(el) {
    while (el.firstChild) el.removeChild(el.firstChild);
    return el;
  }
  var fmt = (n) => typeof n === "number" && Number.isFinite(n) ? Math.round(n).toLocaleString("en-US") : "–";
  var signed = (n) => (n > 0 ? "+" : n < 0 ? "−" : "") + fmt(Math.abs(n));

  // src/js/ui/charts.js
  var tip = null;
  function tooltip() {
    if (!tip) {
      tip = h("div", { class: "tip", role: "tooltip" });
      tip.hidden = true;
      document.body.append(tip);
    }
    return tip;
  }
  function showTip(target, text) {
    const t = tooltip();
    t.textContent = text;
    t.hidden = false;
    const r = target.getBoundingClientRect();
    const w = t.offsetWidth, x = Math.min(innerWidth - w - 6, Math.max(6, r.left + r.width / 2 - w / 2));
    t.style.left = x + scrollX + "px";
    t.style.top = Math.max(4, r.top - t.offsetHeight - 6) + scrollY + "px";
  }
  function hoverable(el, text) {
    el.setAttribute("tabindex", "0");
    el.setAttribute("aria-label", text);
    el.addEventListener("pointerenter", () => showTip(el, text));
    el.addEventListener("pointerleave", () => {
      tooltip().hidden = true;
    });
    el.addEventListener("focus", () => showTip(el, text));
    el.addEventListener("blur", () => {
      tooltip().hidden = true;
    });
    return el;
  }
  var niceMax = (v) => {
    if (v <= 0) return 100;
    const p = Math.pow(10, Math.floor(Math.log10(v)));
    const m = v / p;
    return (m <= 1 ? 1 : m <= 1.5 ? 1.5 : m <= 2 ? 2 : m <= 3 ? 3 : m <= 4 ? 4 : m <= 5 ? 5 : m <= 7.5 ? 7.5 : 10) * p;
  };
  function ring(ratio, met, size = 132) {
    const r = size / 2 - 8, c = 2 * Math.PI * r, p = Math.max(0, Math.min(1, ratio || 0));
    return s(
      "svg",
      { class: "ring" + (met ? " is-met" : ""), viewBox: `0 0 ${size} ${size}`, width: size, height: size, "aria-hidden": "true" },
      s("circle", { class: "ring-track", cx: size / 2, cy: size / 2, r, fill: "none", "stroke-width": 8 }),
      p > 0 ? s("circle", {
        class: "ring-fill",
        cx: size / 2,
        cy: size / 2,
        r,
        fill: "none",
        "stroke-width": 8,
        "stroke-linecap": "round",
        "stroke-dasharray": `${c * p} ${c}`,
        transform: `rotate(-90 ${size / 2} ${size / 2})`
      }) : null
    );
  }
  function dayBars(rows, { width = 320, height = 140, today = "", onPick = null } = {}) {
    const padL = 30, padB = 18, padT = 6, W = width - padL - 2, H = height - padB - padT;
    const max = niceMax(Math.max(1, ...rows.map((r) => Math.max(r.total, r.target || 0))));
    const step = W / rows.length, bw = Math.max(2, Math.min(22, step - 2));
    const y = (v) => padT + H - Math.max(0, v) / max * H;
    const svg = s("svg", { class: "chart bars", viewBox: `0 0 ${width} ${height}`, width: "100%", role: "img", "aria-label": "Words written each day" });
    for (const g of [0, 0.5, 1]) {
      svg.append(
        s("line", { class: "grid", x1: padL, x2: width - 2, y1: y(max * g), y2: y(max * g) }),
        s("text", { class: "axis", x: padL - 4, y: y(max * g) + 3, "text-anchor": "end" }, fmt(max * g))
      );
    }
    rows.forEach((r, i) => {
      const x = padL + i * step + (step - bw) / 2;
      const hgt = Math.max(r.total > 0 ? 2 : 0, Math.max(0, r.total) / max * H);
      const label = niceDay(r.day) + ": " + fmt(r.total) + " words" + (r.target ? " of " + fmt(r.target) : r.target === 0 && !r.writing ? " (rest day)" : "");
      const g = s("g", { class: "bar" + (r.day === today ? " is-today" : "") + (r.target && r.total >= r.target ? " is-met" : "") });
      g.append(s("rect", { class: "hit", x: padL + i * step, y: padT, width: step, height: H, fill: "transparent" }));
      if (hgt > 0) g.append(s("path", { class: "fill", d: `M${x},${y(0)} v${-(hgt - Math.min(3, hgt))} q0,${-Math.min(3, hgt)} ${Math.min(3, bw / 2)},${-Math.min(3, hgt)} h${bw - 2 * Math.min(3, bw / 2)} q${Math.min(3, bw / 2)},0 ${Math.min(3, bw / 2)},${Math.min(3, hgt)} v${hgt - Math.min(3, hgt)} z` }));
      hoverable(g, label);
      if (onPick) {
        g.style.cursor = "pointer";
        g.addEventListener("click", () => onPick(r.day));
        g.addEventListener("keydown", (e) => {
          if (e.key === "Enter") onPick(r.day);
        });
      }
      svg.append(g);
      if (r.target) svg.append(s("line", { class: "target", x1: padL + i * step + 1, x2: padL + (i + 1) * step - 1, y1: y(r.target), y2: y(r.target) }));
      const every = rows.length > 14 ? 7 : rows.length > 7 ? 2 : 1;
      if ((rows.length - 1 - i) % every === 0) svg.append(s("text", { class: "axis", x: padL + i * step + step / 2, y: height - 4, "text-anchor": "middle" }, rows.length > 7 ? String(Number(r.day.slice(8))) : niceDay(r.day).slice(0, 3)));
    });
    return svg;
  }
  function heatmap(rows, { today = "", cell = 14, gap = 2 } = {}) {
    if (!rows.length) return h("div");
    const first = weekStart(rows[0].day);
    const weeks = Math.floor(diffDays(first, rows[rows.length - 1].day) / 7) + 1;
    const max = Math.max(1, ...rows.map((r) => r.total));
    const left = 18, top = 14, width = left + weeks * (cell + gap), height = top + 7 * (cell + gap);
    const svg = s("svg", { class: "chart heat", viewBox: `0 0 ${width} ${height}`, width, height, role: "img", "aria-label": "Calendar of words written" });
    ["M", "W", "F"].forEach((d, i) => svg.append(s("text", { class: "axis", x: 0, y: top + i * 2 * (cell + gap) + cell - 3 }, d)));
    let lastMonth = "";
    for (const r of rows) {
      const w = Math.floor(diffDays(first, r.day) / 7), d = (weekday(r.day) + 6) % 7;
      const level = r.total <= 0 ? 0 : Math.min(4, 1 + Math.floor(r.total / max * 3.999));
      const m = monthName(r.day);
      if (d === 0 && m !== lastMonth) {
        svg.append(s("text", { class: "axis", x: left + w * (cell + gap), y: 9 }, m));
        lastMonth = m;
      }
      svg.append(hoverable(
        s("rect", { class: "cell l" + level + (r.day === today ? " is-today" : ""), x: left + w * (cell + gap), y: top + d * (cell + gap), width: cell, height: cell, rx: 3 }),
        niceDay(r.day) + ": " + fmt(r.total) + " words"
      ));
    }
    return svg;
  }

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
        const total2 = live.body + (live.notes || 0);
        el.live.append(
          h("div", { class: "figure" }, h("span", { class: "figure-n", text: fmt(total2) }), h("span", { class: "figure-l", text: "words in this document" })),
          h("p", { class: "quiet", text: fmt(live.body) + " in the main text" + (live.notes !== null ? ", " + fmt(live.notes) + " in footnotes and endnotes" : "") + ". Type a few words: this number should follow within a couple of seconds." })
        );
        if (r.statusBar !== null) {
          const d = total2 - r.statusBar;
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

  // src/js/core/streak.js
  function dayOutcome(snap, day, today) {
    const g = snap.goal;
    const total2 = dayTotal(snap, day);
    if (g.mode === "none") return total2 >= 1 ? "met" : "missed";
    const stored = snap.targets[day];
    let target;
    if (day === today || stored === void 0) {
      if (g.mode === "deadline" && g.start && day < g.start) return total2 >= 1 ? "met" : "rest";
      if (!isWritingDay(g, day)) return "rest";
      target = targetFor(snap, day);
    } else {
      if (stored === null) return total2 >= 1 ? "met" : "missed";
      if (stored.rest) return "rest";
      target = stored.t;
    }
    if (target === 0) return "met";
    return total2 >= target ? "met" : "missed";
  }
  function streaks(snap, today) {
    const days = recordedDays(snap);
    const first = days.length ? days[0] : today;
    let current = 0;
    for (let d = today, i = 0; d >= first && i < 4e3; d = addDays(d, -1), i++) {
      const o = dayOutcome(snap, d, today);
      if (o === "met") current++;
      else if (o === "missed" && d !== today) break;
    }
    let longest = 0, run = 0;
    for (let d = first, i = 0; d <= today && i < 4e3; d = addDays(d, 1), i++) {
      const o = dayOutcome(snap, d, today);
      if (o === "met") {
        run++;
        longest = Math.max(longest, run);
      } else if (o === "missed" && d !== today) run = 0;
    }
    return { current, longest: Math.max(longest, current) };
  }

  // src/js/core/stats.js
  function rangeTotal(snap, from, to) {
    let t = 0;
    for (const d of recordedDays(snap)) if (d >= from && d <= to) t += dayTotal(snap, d);
    return t;
  }
  function targetOn(snap, day, today) {
    if (day !== today && snap.targets[day] !== void 0) {
      const s2 = snap.targets[day];
      return s2 === null ? null : s2.rest ? 0 : s2.t;
    }
    return targetFor(snap, day);
  }
  function daySeries(snap, from, to, today) {
    return daysBetween(from, to).map((day) => ({
      day,
      total: dayTotal(snap, day),
      net: dayNet(snap, day),
      target: day > today ? null : targetOn(snap, day, today),
      writing: snap.goal.mode === "none" ? true : isWritingDay(snap.goal, day)
    }));
  }
  function summary(snap, today) {
    const days = recordedDays(snap);
    const monthFrom = today.slice(0, 8) + "01";
    let all = 0, best = { day: null, total: 0 }, active = 0;
    for (const d of days) {
      const t = dayTotal(snap, d);
      all += t;
      if (t > 0) active++;
      if (t > best.total) best = { day: d, total: t };
    }
    return {
      today: dayTotal(snap, today),
      week: rangeTotal(snap, weekStart(today), today),
      month: rangeTotal(snap, monthFrom, today),
      all,
      best,
      activeDays: active,
      average: active ? Math.round(all / active) : 0,
      firstDay: days[0] || null
    };
  }
  function perDocument(snap, from, to) {
    const out = /* @__PURE__ */ new Map();
    for (const [day, buckets] of Object.entries(snap.days)) {
      if (day < from || day > to) continue;
      for (const [id, b] of Object.entries(buckets)) out.set(id, (out.get(id) || 0) + bucketTotal(b, id, snap.extra[day]));
    }
    let manual = 0;
    for (const [day, x] of Object.entries(snap.extra)) if (day >= from && day <= to) for (const m of x.m || []) manual += m.w;
    const rows = [...out.entries()].map(([id, words]) => ({ id, name: snap.docs[id] ? snap.docs[id].nm : "A document", words }));
    if (manual) rows.push({ id: "(manual)", name: "Added by hand", words: manual });
    return rows.filter((r) => r.words !== 0).sort((a, b) => b.words - a.words);
  }
  function dayEntries(snap, day) {
    const lines = [];
    const extra = snap.extra[day];
    for (const [id, b] of Object.entries(snap.days[day] || {})) {
      const name = snap.docs[id] ? snap.docs[id].nm : "A document";
      if (b.n) lines.push({ type: "typed", docId: id, name, words: b.n, counted: true, t: b.u });
      for (const ev of b.ev || []) lines.push({ type: ev.k, docId: id, evId: ev.i, name, words: ev.w, counted: isCounted(ev, id, extra), t: ev.t });
    }
    for (const m of extra && extra.m || []) lines.push({ type: "manual", manualId: m.i, name: m.note || "Added by hand", words: m.w, counted: true, t: m.t });
    return lines.sort((a, b) => a.t - b.t);
  }

  // src/js/ui/pane.js
  var TABS = [["today", "Today"], ["history", "History"], ["sprint", "Sprint"], ["settings", "Settings"]];
  var plural = (n, one, many) => fmt(n) + " " + (Math.abs(n) === 1 ? one : many || one + "s");
  function mountPane(root, app) {
    const { host, tracker, data, store } = app;
    const ui = { tab: "today", range: 7, openDay: (
      /** @type {string | null} */
      null
    ), addOpen: false, goalDraft: (
      /** @type {any} */
      null
    ), section: "", msg: "", sprintDone: (
      /** @type {any} */
      null
    ), checkMounted: false };
    const view = h("main", { id: "view", tabindex: "-1" });
    const chip = h("span", { class: "chip", role: "status" });
    const tabs = h("nav", { class: "tabs", role: "tablist", "aria-label": "Writing Goal" }, TABS.map(([id, label]) => h("button", {
      type: "button",
      role: "tab",
      id: "tab-" + id,
      "data-tab": id,
      text: label,
      onclick: () => go(id),
      onkeydown: (e) => {
        const i = TABS.findIndex((t) => t[0] === id);
        if (e.key === "ArrowRight" || e.key === "ArrowLeft") {
          const n = TABS[(i + (e.key === "ArrowRight" ? 1 : TABS.length - 1)) % TABS.length][0];
          go(n);
          document.getElementById("tab-" + n).focus();
        }
      }
    })));
    const live = h("div", { class: "sr", "aria-live": "polite" });
    clear(root).append(h("header", { class: "top" }, h("h1", { text: "Writing Goal" }), chip), tabs, view, live);
    function go(tab, section) {
      ui.tab = tab;
      if (section !== void 0) ui.section = section;
      ui.checkMounted = false;
      render(true);
    }
    const btn = (label, fn, cls = "") => h("button", { type: "button", class: "btn " + cls, onclick: fn, text: label });
    const today = () => tracker.today();
    function chipText() {
      const st = tracker.state;
      const map = {
        starting: ["Starting", "wait"],
        tracking: [st.readOnly ? "Counting (read-only file)" : "Counting this document", "ok"],
        paused: ["Not counting this document", "warn"],
        follower: ["Open in another window", "warn"],
        manual: ["Browser mode", "warn"],
        error: ["Can’t read this document", "bad"],
        stale: ["Update needed", "warn"]
      };
      const [text, kind] = map[st.status] || ["", "wait"];
      chip.textContent = text;
      chip.className = "chip is-" + kind;
    }
    function eventLine(day, e) {
      const w = fmt(Math.abs(e.words));
      const where = e.name;
      let text, flip;
      if (e.type === "existing") {
        text = `${where} already had ${w} words when you started tracking it.`;
        flip = e.counted ? ["Counted.", "Don’t count"] : ["Not counted.", "Count them"];
      } else if (e.type === "closed" && e.words > 0) {
        text = `${where} grew by ${w} words while the tracker was closed.`;
        flip = e.counted ? ["Counted.", "Don’t count"] : ["Not counted.", "Count them"];
      } else if (e.type === "closed") {
        text = `${where} shrank by ${w} words while the tracker was closed.`;
        flip = e.counted ? ["Subtracted.", "Don’t subtract"] : ["Not subtracted.", "Subtract"];
      } else if (e.type === "paste") {
        text = `Big paste (+${w}) in ${where}.`;
        flip = e.counted ? ["Counted.", "Don’t count"] : ["Not counted.", "Count it"];
      } else if (e.type === "cut") {
        text = `Big deletion (−${w}) in ${where}.`;
        flip = e.counted ? ["Subtracted.", "Don’t subtract"] : ["Not subtracted.", "Subtract"];
      } else return null;
      return h(
        "li",
        { class: "line" },
        h("span", null, text + " ", h("strong", { text: flip[0] })),
        btn(flip[1], () => tracker.setCounted(day, e.docId, e.evId, !e.counted), "link")
      );
    }
    function addWordsForm(day, onDone) {
      const n = (
        /** @type {HTMLInputElement} */
        h("input", { type: "number", class: "field", id: "add-n", placeholder: "e.g. 250", inputmode: "numeric" })
      );
      const note = (
        /** @type {HTMLInputElement} */
        h("input", { type: "text", class: "field wide", id: "add-note", maxlength: "60", placeholder: "Where? (optional)" })
      );
      const err = h("p", { class: "err", role: "alert" });
      return h(
        "form",
        { class: "inline-form", onsubmit: (e) => {
          e.preventDefault();
          const v = parseInt(n.value, 10);
          if (!Number.isFinite(v) || v === 0) {
            err.textContent = "Enter a number of words. Use a minus sign to take words away.";
            return;
          }
          tracker.addManual(day, v, note.value);
          onDone();
        } },
        h("label", { for: "add-n", text: "Words to add for " + niceDay(day) }),
        n,
        h("label", { for: "add-note", class: "sr", text: "Note" }),
        note,
        err,
        h("div", { class: "actions" }, h("button", { type: "submit", class: "btn primary", text: "Add words" }), btn("Cancel", onDone, "link"))
      );
    }
    function viewToday() {
      const snap = data.snap(), day = today(), st = tracker.state, g = snap.goal;
      const total2 = dayTotal(snap, day), net = dayNet(snap, day), target = targetFor(snap, day);
      const out = [];
      if (st.status === "stale") out.push(h("div", { class: "note is-warn" }, "A newer version of Writing Goal has saved data here. ", btn("Reload", () => location.reload(), "link")));
      if (st.wiped) out.push(h(
        "section",
        { class: "card callout" },
        h("h3", { text: "Your Writing Goal history seems to have been cleared" }),
        h("p", { class: "quiet", text: "This document was tracked before, but there is no history on this PC. If you made a backup, restore it before you carry on." }),
        h("div", { class: "actions" }, btn("Restore a backup", () => go("settings", "backup"), "primary"), btn("Start fresh", () => {
          st.wiped = false;
          render(true);
        }, "link"))
      ));
      if (st.status === "error") out.push(h("div", { class: "note is-bad" }, "Word did not let the tracker read this document (" + st.error + "). If the yellow Protected View bar is showing, choose Enable Editing. It will try again by itself."));
      const met = target !== null && target > 0 && total2 >= target;
      const rest = target === 0 && g.mode !== "none";
      let sub;
      if (target === null) sub = "Words today";
      else if (rest) sub = isWritingDay(g, day) ? "Nothing left to write today" : "Rest day. Anything you write is a bonus.";
      else if (met) sub = total2 > target ? "Goal met, " + fmt(total2 - target) + " extra" : "Goal met";
      else sub = fmt(target - total2) + " to go of " + fmt(target);
      out.push(h(
        "section",
        { class: "hero" + (met ? " is-met" : "") },
        h("div", { class: "hero-ring" }, ring(target ? total2 / target : met ? 1 : 0, met), h("div", { class: "hero-n" }, h("span", { class: "figure-n", text: fmt(total2) }), met ? h("span", { class: "tick", "aria-hidden": "true", text: "✓" }) : null)),
        h("p", { class: "hero-sub", text: sub }),
        net < 0 && snap.set.floorZero ? h("p", { class: "quiet", text: "You removed more than you wrote today (" + signed(net) + "). The day stays at zero." }) : null
      ));
      const sk = streaks(snap, day), sum = summary(snap, day), ds = deadlineStatus(snap, day);
      const chips = [
        h("div", { class: "stat" }, h("strong", { text: plural(sk.current, "day") }), h("span", { text: "streak" })),
        h("div", { class: "stat" }, h("strong", { text: fmt(sum.week) }), h("span", { text: "this week" }))
      ];
      if (ds && ds.state !== "before") chips.push(h("div", { class: "stat" }, h("strong", { text: ds.state === "complete" ? "Done" : fmt(Math.abs(ds.ahead)) }), h("span", { text: ds.state === "complete" ? "goal reached" : ds.ahead >= 0 ? "ahead of plan" : "behind plan" })));
      else chips.push(h("div", { class: "stat" }, h("strong", { text: fmt(sum.average) }), h("span", { text: "daily average" })));
      out.push(h("section", { class: "stats" }, chips));
      if (g.mode === "none") out.push(h("section", { class: "card callout" }, h("h3", { text: "Set a goal" }), h("p", { class: "quiet", text: "Choose a number of words per day, or a total and a due date, and this panel tells you how much to write today." }), btn("Set a goal", () => go("settings", "goal"), "primary")));
      else if (ds) out.push(h(
        "section",
        { class: "card" },
        h("h3", { text: ds.state === "complete" ? "Goal reached" : "Due " + niceDay(g.due, day) }),
        h("div", { class: "meter", role: "img", "aria-label": fmt(ds.done) + " of " + fmt(ds.toGo) + " words" }, h("span", { style: { width: Math.min(100, ds.toGo ? ds.done / ds.toGo * 100 : 0) + "%" } })),
        h("p", { class: "quiet", text: ds.state === "before" ? "Starts " + niceDay(g.start, day) + ". " + fmt(ds.toGo) + " words over " + plural(ds.daysLeft, "writing day") + "." : ds.state === "late" ? fmt(ds.remaining) + " words short. The due date passed " + plural(ds.daysLate, "day") + " ago." : ds.state === "complete" ? fmt(ds.done) + " words written." : fmt(ds.done) + " of " + fmt(ds.toGo) + " written, " + fmt(ds.remaining) + " left over " + plural(ds.daysLeft, "writing day") + "." + (ds.finish && ds.finish > g.due ? " At your recent pace you would finish " + niceDay(ds.finish, day) + "." : "") }),
        ds.state === "late" || ds.state === "complete" ? btn("Change the goal", () => go("settings", "goal"), "small") : null
      ));
      if (st.askMarker) out.push(h(
        "section",
        { class: "card callout" },
        h("h3", { text: "Reopen automatically with this document?" }),
        h("p", { class: "quiet", text: "Writing Goal can open by itself next time you open this document, and recognise it after a rename. To do that it saves a small invisible marker in the file: no text and no word counts. People you send the file to will not see the tracker." }),
        h("div", { class: "actions" }, btn("Yes", () => tracker.answerMarker("yes"), "primary"), btn("Always, for my documents", () => tracker.answerMarker("always")), btn("Not this one", () => tracker.answerMarker("no"), "link"), btn("Never", () => tracker.answerMarker("never"), "link"))
      ));
      if (host.kind === "word" && tracker.rec) {
        const rec = tracker.rec, b = (snap.days[day] || {})[rec.id];
        const mine = b ? bucketTotal(b, rec.id, snap.extra[day]) : 0;
        out.push(h(
          "section",
          { class: "card" },
          h("h3", { text: "This document" }),
          h("p", { class: "doc-name", text: rec.nm, title: rec.nm }),
          h("p", { class: "quiet", text: st.status === "follower" ? "It is being counted in another Word window. Totals here still update." : (rec.on ? signed(mine) + " today, " : "Not counted. ") + fmt(st.count ? st.count.cb + (st.count.cn || 0) : 0) + " words in all" + (st.final ? " (tracked changes: counting the final text)" : "") + "." }),
          st.slowMs ? h("p", { class: "quiet", text: "This is a large document, so the count updates a little less often." }) : null,
          st.clockChanged ? h("p", { class: "quiet", text: "Your PC clock changed, so the last change was listed below instead of being counted as typing." }) : null,
          h("label", { class: "check" }, h("input", { type: "checkbox", checked: rec.on, onchange: (e) => tracker.setDocOn(e.target.checked) }), " Count this document toward my goal")
        ));
      }
      if (host.kind !== "word") out.push(h("div", { class: "note", text: "This is the browser version. It cannot read Word, so add your words by hand below. Open Writing Goal from Word’s Home tab to count automatically." }));
      const lines = dayEntries(snap, day).map((e) => eventLine(day, e)).filter(Boolean);
      const yesterday = addDays(day, -7);
      for (const d of Object.keys(snap.days).filter((k) => k < day && k >= yesterday).sort()) {
        for (const e of dayEntries(snap, d)) if (e.type === "closed" && tracker.dayOf(e.t) === day) {
          const li = eventLine(d, e);
          if (li) {
            li.prepend(h("span", { class: "when", text: niceDay(d) + ": " }));
            lines.push(li);
          }
        }
      }
      if (lines.length) out.push(h("section", { class: "card" }, h("h3", { text: "Worth a look" }), h("ul", { class: "lines" }, lines)));
      const others = perDocument(snap, day, day).filter((r) => !tracker.rec || r.id !== tracker.rec.id);
      if (others.length) out.push(h("section", { class: "card" }, h("h3", { text: "Also today" }), h("ul", { class: "rows" }, others.map((r) => h("li", null, h("span", { text: r.name, title: r.name }), h("span", { text: signed(r.words) }))))));
      const days = Object.keys(snap.days).length;
      if (days >= 7 && tracker.now() - (snap.meta.backupAt || 0) > 14 * 864e5) out.push(h("div", { class: "note" }, snap.meta.backupAt ? "Your last backup is more than two weeks old. " : "Your history lives only on this PC. ", btn("Back up now", () => go("settings", "backup"), "link")));
      out.push(ui.addOpen ? h("section", { class: "card" }, addWordsForm(day, () => {
        ui.addOpen = false;
        render(true);
      })) : h("div", { class: "actions pad" }, btn("Start a sprint", () => go("sprint"), "primary"), btn("Add words", () => {
        ui.addOpen = true;
        render(true);
      }), btn("Dashboard", openDashboard)));
      if (ui.msg) out.push(h("p", { class: "quiet", role: "status", text: ui.msg }));
      return out;
    }
    async function openDashboard() {
      ui.msg = "";
      const res = await host.openDialog("dashboard.html", (msg) => {
        try {
          const m = JSON.parse(msg);
          if (m.type === "need-snapshot" && res.send) res.send(JSON.stringify({ type: "snapshot", snap: data.snap(), today: today() }));
          if (m.type === "close" && res.close) res.close();
        } catch {
        }
      });
      if (!res.ok) {
        ui.msg = res.code === 12007 ? "The dashboard is already open." : "Word could not open the dashboard window. The History tab shows the same numbers.";
        render(true);
      }
    }
    function viewHistory() {
      const snap = data.snap(), day = today();
      const rows = daySeries(snap, addDays(day, -(ui.range - 1)), day, day);
      const sk = streaks(snap, day), sum = summary(snap, day);
      const heat = daySeries(snap, addDays(day, -104), day, day);
      const out = [h(
        "section",
        { class: "card" },
        h(
          "div",
          { class: "row" },
          h("h2", { text: "Last " + ui.range + " days" }),
          h("div", { class: "seg", role: "group", "aria-label": "Range" }, [7, 30].map((n) => h("button", { type: "button", class: ui.range === n ? "is-on" : "", "aria-pressed": String(ui.range === n), text: n + " days", onclick: () => {
            ui.range = n;
            render(true);
          } })))
        ),
        h("div", { class: "chart-wrap" }, dayBars(rows, { today: day, onPick: (d) => {
          ui.openDay = d;
          render(true);
        } })),
        h("p", { class: "quiet legend" }, h("span", { class: "key k-bar" }), " words written  ", h("span", { class: "key k-line" }), " target")
      )];
      out.push(h(
        "section",
        { class: "stats four" },
        h("div", { class: "stat" }, h("strong", { text: plural(sk.current, "day") }), h("span", { text: "current streak" })),
        h("div", { class: "stat" }, h("strong", { text: plural(sk.longest, "day") }), h("span", { text: "longest streak" })),
        h("div", { class: "stat" }, h("strong", { text: fmt(sum.average) }), h("span", { text: "average on writing days" })),
        h("div", { class: "stat" }, h("strong", { text: fmt(sum.best.total) }), h("span", { text: sum.best.day ? "best day, " + niceDay(sum.best.day, day) : "best day" }))
      ));
      out.push(h(
        "section",
        { class: "card" },
        h("h3", { text: "Last 15 weeks" }),
        h("div", { class: "chart-wrap scroll" }, heatmap(heat, { today: day })),
        h("p", { class: "quiet", text: fmt(sum.month) + " words this month, " + fmt(sum.all) + " in all." })
      ));
      const list = h("ul", { class: "days" });
      for (const r of rows.slice().reverse()) {
        const open = ui.openDay === r.day;
        const li = h("li", { class: open ? "is-open" : "" }, h(
          "button",
          { type: "button", class: "day-row", "aria-expanded": String(open), onclick: () => {
            ui.openDay = open ? null : r.day;
            ui.addOpen = false;
            render(true);
          } },
          h("span", { text: r.day === day ? "Today" : niceDay(r.day, day) }),
          h("span", { class: "quiet", text: r.target === null ? "" : r.target === 0 ? "rest" : "of " + fmt(r.target) }),
          h("strong", { text: fmt(r.total) })
        ));
        if (open) {
          const entries = dayEntries(snap, r.day);
          li.append(h(
            "div",
            { class: "day-detail" },
            entries.length ? h("ul", { class: "lines" }, entries.map((e) => e.type === "typed" ? h("li", { class: "line" }, h("span", { text: e.name + ": " + signed(e.words) + " typed" })) : e.type === "manual" ? h("li", { class: "line" }, h("span", { text: e.name + ": " + signed(e.words) }), btn("Remove", () => tracker.removeManual(r.day, e.manualId), "link")) : eventLine(r.day, e))) : h("p", { class: "quiet", text: "Nothing recorded." }),
            ui.addOpen ? addWordsForm(r.day, () => {
              ui.addOpen = false;
              render(true);
            }) : btn("Add words to this day", () => {
              ui.addOpen = true;
              render(true);
            }, "small")
          ));
        }
        list.append(li);
      }
      out.push(h("section", { class: "card" }, h("h3", { text: "Day by day" }), list, h("div", { class: "actions pad" }, btn("Open the dashboard", openDashboard))));
      return out;
    }
    let sprintTimer = 0;
    const sprintClock = h("span", { class: "figure-n", role: "timer" });
    const sprintWords = h("p", { class: "hero-sub" });
    function tickSprint() {
      const sp = tracker.sprint();
      if (!sp) return;
      if (sp.left <= 0) {
        const done = tracker.endSprint(false);
        chime();
        ui.sprintDone = done;
        live.textContent = "Sprint finished: " + fmt(done.w) + " words.";
        if (ui.tab !== "sprint") go("sprint");
        return;
      }
      sprintClock.textContent = clock(sp.left);
      const mins = (sp.dur - sp.left) / 6e4;
      sprintWords.textContent = plural(Math.max(0, sp.words), "word") + (mins > 0.5 ? ", " + (Math.max(0, sp.words) / mins).toFixed(0) + " a minute" : "");
    }
    let audio = null;
    function primeAudio() {
      try {
        const C = window.AudioContext || /** @type {any} */
        window.webkitAudioContext;
        audio = audio || new C();
        if (audio.state === "suspended") audio.resume();
      } catch {
        audio = null;
      }
    }
    function chime() {
      if (!data.snap().set.chime || !audio) return;
      try {
        [660, 880].forEach((f, i) => {
          const o = audio.createOscillator(), g = audio.createGain(), t = audio.currentTime + i * 0.22;
          o.frequency.value = f;
          g.gain.setValueAtTime(1e-4, t);
          g.gain.exponentialRampToValueAtTime(0.18, t + 0.02);
          g.gain.exponentialRampToValueAtTime(1e-4, t + 0.5);
          o.connect(g).connect(audio.destination);
          o.start(t);
          o.stop(t + 0.55);
        });
      } catch {
      }
    }
    function viewSprint() {
      const sp = tracker.sprint(), snap = data.snap();
      const out = [];
      if (sp) {
        tickSprint();
        out.push(h("section", { class: "hero is-sprint" }, sprintClock, sprintWords, h("div", { class: "actions center" }, btn("Stop now", () => {
          ui.sprintDone = tracker.endSprint(true);
          render(true);
        }))));
        out.push(h("p", { class: "quiet center", text: host.kind === "word" ? "Only typing counts in a sprint. Pasted text does not." : "In the browser version sprints time you but cannot count words." }));
      } else {
        if (ui.sprintDone) out.push(h("section", { class: "card callout is-done" }, h("h3", { text: "Sprint finished" }), h("p", { text: plural(ui.sprintDone.w, "word") + " in " + Math.round(ui.sprintDone.ms / 6e4) + " minutes" + (ui.sprintDone.wpm ? ", " + ui.sprintDone.wpm + " a minute." : ".") })));
        const custom = (
          /** @type {HTMLInputElement} */
          h("input", { type: "number", class: "field", id: "sp-min", min: "1", max: "180", placeholder: "minutes", inputmode: "numeric" })
        );
        const start2 = (m) => {
          primeAudio();
          ui.sprintDone = null;
          tracker.startSprint(m);
          render(true);
        };
        out.push(h(
          "section",
          { class: "card" },
          h("h2", { text: "Start a sprint" }),
          h("p", { class: "quiet", text: "Write without stopping until the time is up. The panel shows how many words you typed." }),
          h("div", { class: "presets" }, PRESETS.map((m) => btn(m + " min", () => start2(m), m === 25 ? "primary" : ""))),
          h("form", { class: "inline-form row", onsubmit: (e) => {
            e.preventDefault();
            const m = parseInt(custom.value, 10);
            if (m >= 1 && m <= 180) start2(m);
          } }, h("label", { for: "sp-min", text: "Or your own length" }), custom, h("button", { type: "submit", class: "btn", text: "Start" }))
        ));
      }
      const log = (snap.sprints || []).slice(-10).reverse();
      out.push(h("section", { class: "card" }, h("h3", { text: "Recent sprints" }), log.length ? h("ul", { class: "rows" }, log.map((s2) => h("li", null, h("span", { text: niceDay(s2.day, today()) + ", " + Math.round(s2.ms / 6e4) + " min" }), h("span", { text: plural(s2.w, "word") })))) : h("p", { class: "quiet", text: "None yet." })));
      return out;
    }
    function goalForm() {
      const snap = data.snap(), day = today();
      if (!ui.goalDraft) {
        const g = JSON.parse(JSON.stringify(snap.goal));
        const ds = deadlineStatus(snap, day);
        if (g.mode === "deadline" && ds) {
          g.toGo = ds.state === "before" ? g.toGo : ds.remaining;
          if (g.start < day) g.start = day;
        }
        if (!g.start) g.start = day;
        ui.goalDraft = g;
      }
      const d = ui.goalDraft;
      const redraw = () => render(true);
      const radio = (mode, label, hint) => h("label", { class: "choice" }, h("input", { type: "radio", name: "mode", value: mode, checked: d.mode === mode, onchange: () => {
        d.mode = mode;
        redraw();
      } }), h("span", null, h("strong", { text: label }), h("span", { class: "quiet", text: hint })));
      const num = (id, key, ph) => h("input", { type: "number", class: "field", id, min: "1", value: d[key] || "", placeholder: ph, inputmode: "numeric", oninput: (e) => {
        d[key] = parseInt(e.target.value, 10) || 0;
        preview();
      } });
      const date = (id, key) => h("input", { type: "date", class: "field", id, value: d[key] || "", min: key === "due" ? day : void 0, oninput: (e) => {
        d[key] = isDayKey(e.target.value) ? e.target.value : null;
        preview();
      } });
      const prev = h("p", { class: "note", role: "status" });
      const err = h("p", { class: "err", role: "alert" });
      function preview() {
        const problem = goalProblem(d, day);
        if (d.mode === "none") prev.textContent = "No target. The panel still counts your words and keeps your history.";
        else if (problem) prev.textContent = problem;
        else if (d.mode === "fixed") prev.textContent = fmt(d.perDay) + " words on each writing day.";
        else {
          const n = writingDays(d, d.start < day ? day : d.start, d.due);
          prev.textContent = "About " + fmt(Math.ceil(d.toGo / n)) + " words on each of " + plural(n, "writing day") + ". Miss a day and the rest is shared out again.";
        }
      }
      const form = h(
        "form",
        { class: "form", onsubmit: (e) => {
          e.preventDefault();
          const p = goalProblem(d, day);
          if (p) {
            err.textContent = p;
            return;
          }
          tracker.setGoal(d);
          ui.goalDraft = null;
          ui.msg = "Goal saved.";
          go("today");
        } },
        h(
          "fieldset",
          null,
          h("legend", { text: "What kind of goal?" }),
          radio("deadline", "Finish by a date", "A number of words and a due date. Each day’s target adjusts."),
          radio("fixed", "The same number every day", "For example 500 words on each writing day."),
          radio("none", "No goal", "Just count.")
        ),
        d.mode === "fixed" ? h("div", { class: "field-row" }, h("label", { for: "g-per", text: "Words per writing day" }), num("g-per", "perDay", "500")) : null,
        d.mode === "deadline" ? [
          h("div", { class: "field-row" }, h("label", { for: "g-togo", text: "Words still to write" }), num("g-togo", "toGo", "39000"), h("p", { class: "quiet", text: "For a 60,000-word piece with 21,000 written, enter 39,000." })),
          h("div", { class: "field-row two" }, h("div", null, h("label", { for: "g-start", text: "Start counting on" }), date("g-start", "start")), h("div", null, h("label", { for: "g-due", text: "Due on" }), date("g-due", "due"))),
          h("label", { class: "check" }, h("input", { type: "checkbox", checked: d.dueDay, onchange: (e) => {
            d.dueDay = e.target.checked;
            preview();
          } }), " I will also write on the due date")
        ] : null,
        d.mode !== "none" ? h("fieldset", null, h("legend", { text: "Days you write" }), h("div", { class: "weekdays" }, [1, 2, 3, 4, 5, 6, 0].map((i) => h("label", { class: "daybox" }, h("input", { type: "checkbox", checked: d.days[i], onchange: (e) => {
          d.days[i] = e.target.checked;
          preview();
        } }), h("span", { text: DAY_NAMES[i] }))))) : null,
        prev,
        err,
        h("div", { class: "actions" }, h("button", { type: "submit", class: "btn primary", text: "Save goal" }), btn("Cancel", () => {
          ui.goalDraft = null;
          go("today");
        }, "link"))
      );
      preview();
      return form;
    }
    function viewSettings() {
      const snap = data.snap(), set = snap.set;
      const sec = (id, title, body) => {
        const open = ui.section === id;
        return h("section", { class: "acc" + (open ? " is-open" : "") }, h("h2", null, h("button", { type: "button", class: "acc-head", "aria-expanded": String(open), onclick: () => {
          ui.section = open ? "" : id;
          ui.checkMounted = false;
          if (id !== "goal") ui.goalDraft = null;
          render(true);
        } }, title)), open ? h("div", { class: "acc-body" }, body()) : null);
      };
      const toggle = (label, key, hint) => h("label", { class: "check" }, h("input", { type: "checkbox", checked: !!set[key], onchange: (e) => tracker.setSettings({ [key]: e.target.checked }) }), h("span", null, " " + label, hint ? h("span", { class: "quiet block", text: hint }) : null));
      const status = h("p", { class: "quiet", role: "status", text: ui.msg });
      const say = (m) => {
        ui.msg = m;
        status.textContent = m;
      };
      const out = [
        sec("goal", "Goal", () => goalForm()),
        sec("count", "Counting", () => [
          h(
            "div",
            { class: "field-row" },
            h("label", { for: "s-start", text: "My writing day starts at" }),
            h("select", { class: "field", id: "s-start", onchange: (e) => tracker.setSettings({ dayStart: parseInt(e.target.value, 10) }) }, [0, 1, 2, 3, 4, 5, 6].map((hr) => h("option", { value: hr, selected: (set.dayStartNext ? set.dayStartNext.v : set.dayStart) === hr, text: hr === 0 ? "midnight" : hr + ":00 a.m." }))),
            h("p", { class: "quiet", text: "Words written before this hour count for the evening before. A change applies from tomorrow." })
          ),
          toggle("A day never goes below zero", "floorZero", "On days when you cut more than you write, the day shows 0 instead of a negative number."),
          toggle("Count footnotes and endnotes", "notes"),
          toggle("Play a chime when a sprint ends", "chime"),
          h("p", { class: "quiet", text: "Typing counts by itself. Anything over 80 words at once (a paste, a big deletion) is listed on Today so you can decide." })
        ]),
        sec("docs", "Documents", () => [
          toggle("Count new documents automatically", "autoInclude", "Off: a document only counts after you tick “Count this document” on Today."),
          h(
            "div",
            { class: "field-row" },
            h("label", { for: "s-marker", text: "Reopen the panel with documents I have tracked" }),
            h("select", { class: "field wide", id: "s-marker", onchange: (e) => tracker.setSettings({ marker: e.target.value }) }, [["ask", "Ask me for each document"], ["always", "Always"], ["never", "Never"]].map(([v, t]) => h("option", { value: v, selected: set.marker === v, text: t }))),
            h("p", { class: "quiet", text: "This saves a small invisible marker in the document (no text, no counts)." })
          ),
          host.kind === "word" && tracker.hasMarker() ? btn("Remove the marker from this document", async () => {
            say(await tracker.removeMarker() ? "Marker removed." : "Word would not change this document.");
          }) : null,
          h("h3", { text: "Documents counted so far" }),
          h("ul", { class: "rows" }, Object.values(snap.docs).sort((a, b) => b.t - a.t).slice(0, 12).map((r) => h("li", null, h("span", { text: r.nm, title: r.nm }), h("span", { class: "quiet", text: r.on ? "counted" : "not counted" }))))
        ]),
        sec("backup", "Backup and restore", () => {
          const box = (
            /** @type {HTMLTextAreaElement} */
            h("textarea", { class: "report", rows: 4, "aria-label": "Backup text", placeholder: "Paste a backup here to restore it" })
          );
          const keep = (
            /** @type {HTMLInputElement} */
            h("input", { type: "checkbox" })
          );
          const run = async (fn) => {
            try {
              say("Restored: " + await fn() + ".");
              render(true);
            } catch (e) {
              say(String(e && e.message || e));
            }
          };
          return [
            h("p", { class: "quiet", text: "Your history lives on this PC only. A backup is one line of text holding all of it." + (snap.meta.backupAt ? " Last backup: " + new Date(snap.meta.backupAt).toLocaleDateString() + "." : "") }),
            host.kind === "word" ? h("div", { class: "actions" }, btn("Save a backup as a Word document", async () => {
              try {
                const where = await tracker.backupToDocument();
                say(where === "new" ? "A new document with your backup has opened. Save it somewhere safe." : "The backup was added to the end of this document. Save it somewhere safe.");
              } catch {
                say("Word could not create the document. Use Copy backup text instead.");
              }
            }, "primary")) : null,
            h("div", { class: "actions" }, btn("Copy backup text", async () => {
              const t = tracker.backupText();
              box.value = t;
              let ok = false;
              try {
                await navigator.clipboard.writeText(t);
                ok = true;
              } catch {
                try {
                  box.select();
                  ok = document.execCommand("copy");
                } catch {
                  ok = false;
                }
              }
              tracker.markBackedUp();
              say(ok ? "Copied. Paste it into a document or a note and keep it." : "Select the text in the box and press Ctrl+C.");
            })),
            h("h3", { text: "Restore" }),
            h("label", { class: "check" }, keep, " Also restore the goal and settings from the backup"),
            host.kind === "word" ? h("div", { class: "actions" }, btn("Restore from this document", () => run(() => tracker.restoreFromDocument(keep.checked ? "replace" : "keep")))) : null,
            box,
            h("div", { class: "actions" }, btn("Restore from the pasted text", () => run(() => tracker.restore(box.value, keep.checked ? "replace" : "keep")))),
            h("p", { class: "quiet", text: "Restoring adds the backup to what is here; the newer entry wins, so nothing is counted twice." })
          ];
        }),
        sec("check", "Check my setup", () => {
          const box = h("div", { class: "check-host" });
          app.check = mountCheck(box, app);
          ui.checkMounted = true;
          return box;
        }),
        sec("about", "About", () => [
          h("p", { text: "Version " + app.build + (app.latest && app.latest !== app.build ? " (a newer version is ready)" : "") }),
          h("p", { class: "quiet", text: "Your word counts are kept on this PC and are never uploaded." }),
          h("div", { class: "actions" }, btn("Reload", () => location.reload()), h("a", { class: "btn link", href: "help.html", target: "_blank", rel: "noopener", text: "Help" }))
        ]),
        status
      ];
      return out;
    }
    let pending = false;
    function render(force = false) {
      chipText();
      for (const b of tabs.children) {
        const on = b.getAttribute("data-tab") === ui.tab;
        b.setAttribute("aria-selected", String(on));
        b.tabIndex = on ? 0 : -1;
      }
      const a = document.activeElement;
      const typing = a && view.contains(a) && /^(INPUT|TEXTAREA|SELECT)$/.test(a.tagName);
      if (!force && (typing || ui.tab === "settings" && (ui.checkMounted || ui.goalDraft))) {
        pending = true;
        return;
      }
      pending = false;
      const keepFocus = a && view.contains(a) && a.id ? a.id : null;
      const body = ui.tab === "today" ? viewToday() : ui.tab === "history" ? viewHistory() : ui.tab === "sprint" ? viewSprint() : viewSettings();
      view.setAttribute("aria-labelledby", "tab-" + ui.tab);
      view.setAttribute("role", "tabpanel");
      clear(view).append(...body.filter(Boolean));
      if (keepFocus) {
        const el = document.getElementById(keepFocus);
        if (el) el.focus();
      }
      if (ui.tab !== "settings") ui.msg = "";
    }
    view.addEventListener("focusout", () => setTimeout(() => {
      if (pending) render();
    }, 50));
    let lastGoalMet = null;
    tracker.on((what) => {
      if (what === "tick" && ui.tab !== "today") return;
      render();
      const snap = data.snap(), day = today(), t = targetFor(snap, day), met = t !== null && t > 0 && dayTotal(snap, day) >= t;
      if (lastGoalMet === false && met) live.textContent = "Goal met for today.";
      lastGoalMet = met;
    });
    store.onChange((key) => {
      if (key === null || /^(d:|x:|doc:|goal|set|spl|sp$|tgt:)/.test(key)) render();
    });
    sprintTimer = setInterval(() => {
      tickSprint();
      if (ui.tab === "today") chipText();
    }, 1e3);
    setInterval(() => render(), 6e4);
    addEventListener("pagehide", () => clearInterval(sprintTimer));
    render(true);
    return { go, render, ui };
  }

  // src/js/pane-main.js
  var BUILD = true ? "1ab8b3f5f3" : "dev";
  async function start() {
    const boot = (
      /** @type {any} */
      window.__wg || {}
    );
    const root = document.getElementById("app") || document.body;
    const host = await detectHost();
    const store = new Store();
    const data = new Data(store);
    const paneId = Math.random().toString(36).slice(2, 10);
    const dark = host.isDark();
    if (dark !== null) document.documentElement.dataset.theme = dark ? "dark" : "light";
    document.documentElement.dataset.mode = host.kind;
    const tracker = new Tracker({ host, store, data, paneId });
    const app = { host, store, data, tracker, build: BUILD, paneId, latest: boot.latest || null, check: null, pane: null, total: null };
    app.pane = mountPane(root, app);
    app.total = (day) => dayTotal(data.snap(), day || tracker.today());
    window.__wgApp = app;
    if (boot.started) boot.started();
    await tracker.start();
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
