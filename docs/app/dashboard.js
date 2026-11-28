(() => {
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

  // src/js/office/host-word.js
  var dialogSide = {
    /** @param {string} text */
    tell(text) {
      try {
        Office.context.ui.messageParent(text);
        return true;
      } catch {
        return false;
      }
    },
    /** @param {(text: string) => void} fn */
    listen(fn) {
      try {
        Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, (arg) => fn(String(arg.message)));
        return true;
      } catch {
        return false;
      }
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

  // src/js/dash-main.js
  async function start() {
    const boot = (
      /** @type {any} */
      window.__wg || {}
    );
    const root = document.getElementById("app") || document.body;
    let info = null;
    try {
      info = boot.ready ? await boot.ready : null;
    } catch {
      info = null;
    }
    const inOffice = !!(info && info.host);
    const store = new Store();
    const sees = store.persistent && store.get("chk:first", null) !== null;
    const status = h("p", { class: "lede", text: sees ? "This window can read the tracker’s saved numbers." : "This window opened, but it cannot see the tracker’s saved numbers." });
    clear(root).append(h(
      "main",
      { class: "dash-check" },
      h("h1", { text: "Writing Goal" }),
      status,
      h("p", { class: "quiet", text: inOffice ? "You can close this window. The full dashboard will appear here in the next version." : "The full dashboard will appear here in the next version." }),
      inOffice ? h("button", { type: "button", class: "btn primary", text: "Close", onclick: () => dialogSide.tell(JSON.stringify({ type: "close" })) }) : null
    ));
    if (inOffice) {
      dialogSide.listen((text) => {
        try {
          if (JSON.parse(text).type === "ping") dialogSide.tell(JSON.stringify({ type: "pong" }));
        } catch {
        }
      });
      dialogSide.tell(JSON.stringify({ type: "check", sees }));
    }
    if (boot.started) boot.started();
  }
  start().catch((e) => {
    const boot = (
      /** @type {any} */
      window.__wg
    );
    if (boot && boot.fail) boot.fail(e);
  });
})();
