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

  // src/js/core/model.js
  var SCHEMA = 1;
  var defaultSettings = () => ({ dayStart: 3, floorZero: true, notes: true, marker: "ask", autoInclude: true, chime: true });
  var defaultGoal = () => ({ rev: 0, mode: "none", perDay: 500, days: [false, true, true, true, true, true, false], toGo: 0, start: null, due: null, dueDay: true });
  var emptySnapshot = () => ({ meta: { schema: SCHEMA, created: 0, backupAt: 0 }, set: defaultSettings(), goal: defaultGoal(), docs: {}, days: {}, extra: {}, targets: {}, sprints: [] });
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
  var toUTC = (key) => {
    const [y, m, d] = key.split("-").map(Number);
    return Date.UTC(y, m - 1, d);
  };
  var fromUTC = (t) => {
    const d = new Date(t);
    return d.getUTCFullYear() + "-" + pad(d.getUTCMonth() + 1) + "-" + pad(d.getUTCDate());
  };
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
  function niceDay(key, nearKey) {
    const [y, m, d] = key.split("-").map(Number);
    const base = DAYS[weekday(key)] + " " + d + " " + MONTHS[m - 1];
    return nearKey && nearKey.slice(0, 4) !== key.slice(0, 4) ? base + " " + y : base;
  }
  var monthName = (key) => MONTHS[Number(key.slice(5, 7)) - 1];
  var weekStart = (key) => addDays(key, -((weekday(key) + 6) % 7));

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
  function progressLine(actual, plan, { width = 640, height = 220, today = "" } = {}) {
    const padL = 44, padB = 20, padT = 10, padR = 70, W = width - padL - padR, H = height - padB - padT;
    const n = Math.max(actual.length, 2);
    const max = niceMax(Math.max(1, ...actual.map((p) => p.total || 0), ...plan.map((p) => p.total || 0)));
    const x = (i) => padL + i / (n - 1) * W, y = (v) => padT + H - v / max * H;
    const svg = s("svg", { class: "chart line", viewBox: `0 0 ${width} ${height}`, width: "100%", role: "img", "aria-label": "Words written so far against the plan" });
    for (const g of [0, 0.5, 1]) svg.append(s("line", { class: "grid", x1: padL, x2: width - padR, y1: y(max * g), y2: y(max * g) }), s("text", { class: "axis", x: padL - 6, y: y(max * g) + 3, "text-anchor": "end" }, fmt(max * g)));
    const path = (pts) => pts.map((p, i) => p.total === null ? null : [x(i), y(p.total)]).filter(Boolean).map((p, i) => (i ? "L" : "M") + p[0].toFixed(1) + "," + p[1].toFixed(1)).join(" ");
    if (plan.length) {
      svg.append(s("path", { class: "plan", d: path(plan), fill: "none" }));
      svg.append(s("text", { class: "label", x: x(plan.length - 1) + 6, y: y(plan[plan.length - 1].total) + 4 }, "Plan"));
    }
    const done = actual.filter((p) => p.total !== null);
    if (done.length) {
      svg.append(s("path", { class: "actual", d: path(actual), fill: "none" }));
      const last = done.length - 1;
      svg.append(s("circle", { class: "dot", cx: x(last), cy: y(done[last].total), r: 4 }));
      svg.append(s("text", { class: "label strong", x: x(last) + 8, y: y(done[last].total) + 18 }, "You: " + fmt(done[last].total)));
    }
    actual.forEach((p, i) => {
      if (i === 0 || i === n - 1 || p.day === today) svg.append(s("text", { class: "axis", x: x(i), y: height - 4, "text-anchor": i === 0 ? "start" : i === n - 1 ? "end" : "middle" }, niceDay(p.day).slice(4)));
      const text = niceDay(p.day) + ": " + (p.total === null ? "not yet" : fmt(p.total) + " words") + (plan[i] ? ", plan " + fmt(plan[i].total) : "");
      svg.append(hoverable(s("rect", { class: "hit", x: x(i) - W / n / 2, y: padT, width: W / n, height: H, fill: "transparent" }), text));
    });
    return svg;
  }
  function nameBars(rows) {
    const max = Math.max(1, ...rows.map((r) => Math.abs(r.words)));
    return h("ul", { class: "namebars" }, rows.map((r) => h(
      "li",
      null,
      h("span", { class: "nb-name", text: r.name, title: r.name }),
      h("span", { class: "nb-track" }, h("span", { class: "nb-fill", style: { width: Math.max(1, Math.abs(r.words) / max * 100) + "%" } })),
      h("span", { class: "nb-val", text: fmt(r.words) })
    )));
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
    const remaining = Math.max(0, g.toGo - done);
    const daysLeft = writingDays(g, today < g.start ? g.start : today, g.due);
    let state = "running";
    if (remaining === 0 && g.toGo > 0) state = "complete";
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
    if (average && average > 0 && remaining > 0) {
      let need = Math.ceil(remaining / average);
      let d = today;
      for (let i = 0; i < 3650 && need > 0; i++) {
        d = addDays(d, 1);
        if (g.days[weekday(d)]) need--;
      }
      finish = d;
    }
    return { toGo: g.toGo, done, remaining, daysLeft, state: (
      /** @type {any} */
      state
    ), ahead, average, finish, daysLate: Math.max(0, diffDays(g.due, today)) };
  }

  // src/js/core/streak.js
  function dayOutcome(snap, day, today) {
    const g = snap.goal;
    const total = dayTotal(snap, day);
    if (g.mode === "none") return total >= 1 ? "met" : "missed";
    const stored = snap.targets[day];
    let target;
    if (day === today || stored === void 0) {
      if (g.mode === "deadline" && g.start && day < g.start) return total >= 1 ? "met" : "rest";
      if (!isWritingDay(g, day)) return "rest";
      target = targetFor(snap, day);
    } else {
      if (stored === null) return total >= 1 ? "met" : "missed";
      if (stored.rest) return "rest";
      target = stored.t;
    }
    if (target === 0) return "met";
    return total >= target ? "met" : "missed";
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
  function cumulativeSeries(snap, from, to, today) {
    let run = 0;
    return daysBetween(from, to).map((day) => {
      if (day <= today) run += dayTotal(snap, day);
      return { day, total: day <= today ? run : null };
    });
  }

  // src/js/dash-main.js
  var params = new URLSearchParams(location.search);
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
    const violations = [];
    document.addEventListener("securitypolicyviolation", (e) => violations.push(e.violatedDirective));
    if (params.get("check")) {
      const sees = store.persistent && store.get("chk:first", null) !== null;
      clear(root).append(h(
        "main",
        { class: "dash-check" },
        h("h1", { text: "Writing Goal" }),
        h("p", { class: "lede", text: sees ? "This window can read the tracker’s saved numbers." : "This window opened, but it cannot see the tracker’s saved numbers." }),
        inOffice ? h("button", { type: "button", class: "btn primary", text: "Close", onclick: () => dialogSide.tell(JSON.stringify({ type: "close" })) }) : null
      ));
      if (inOffice) {
        dialogSide.listen((text) => {
          try {
            if (JSON.parse(text).type === "ping") dialogSide.tell(JSON.stringify({ type: "pong", violations: violations.length }));
          } catch {
          }
        });
        dialogSide.tell(JSON.stringify({ type: "check", sees, violations: violations.length }));
      }
      if (boot.started) boot.started();
      return;
    }
    const data = new Data(store);
    const ui = { range: 30, pushed: (
      /** @type {any} */
      null
    ) };
    const getSnap = () => ui.pushed ? ui.pushed.snap : data.snap();
    const getToday = () => {
      if (ui.pushed) return ui.pushed.today;
      const s2 = data.snap().set, t = Date.now();
      return dayKey(t, dayStartAt(s2, dayKey(t, s2.dayStart)));
    };
    function render() {
      const snap = getSnap(), today = getToday();
      const sum = summary(snap, today), sk = streaks(snap, today), ds = deadlineStatus(snap, today), g = snap.goal;
      const from = addDays(today, -(ui.range - 1));
      const rows = daySeries(snap, from, today, today);
      const tile = (n, label, extra) => h("div", { class: "tile" }, h("span", { class: "tile-n", text: n }), h("span", { class: "tile-l", text: label }), extra ? h("span", { class: "quiet", text: extra }) : null);
      const empty = !sum.firstDay;
      const out = [h(
        "header",
        { class: "dash-top" },
        h("div", null, h("h1", { text: "Writing Goal" }), h("p", { class: "lede", text: niceDay(today) + (g.mode === "deadline" && g.due ? " — due " + niceDay(g.due, today) : "") })),
        inOffice ? h("button", { type: "button", class: "btn", text: "Close", onclick: () => dialogSide.tell(JSON.stringify({ type: "close" })) }) : null
      )];
      if (empty) out.push(h("p", { class: "note", text: "Nothing has been counted yet. Open a document in Word, click Writing Goal and start writing; this page fills in as you go." }));
      out.push(h(
        "section",
        { class: "tiles" },
        tile(fmt(sum.today), "today"),
        tile(fmt(sum.week), "this week"),
        tile(fmt(sum.month), "this month"),
        tile(fmt(sum.all), "in all"),
        tile(String(sk.current), sk.current === 1 ? "day streak" : "day streak", "longest " + sk.longest),
        tile(fmt(sum.average), "average writing day"),
        tile(fmt(sum.best.total), "best day", sum.best.day ? niceDay(sum.best.day, today) : "")
      ));
      if (ds && g.start && g.due) {
        const span = daysBetween(g.start, g.due);
        const actual = cumulativeSeries(snap, g.start, g.due, today);
        const plan = span.map((d) => ({ day: d, total: plannedBy(g, d) }));
        out.push(h(
          "section",
          { class: "panel wide" },
          h("h2", { text: ds.state === "complete" ? "Goal reached" : fmt(ds.done) + " of " + fmt(ds.toGo) + " words" }),
          h("p", { class: "quiet", text: ds.state === "before" ? "Starts " + niceDay(g.start, today) + "." : ds.state === "late" ? fmt(ds.remaining) + " short; the due date has passed." : ds.state === "complete" ? "Well done." : (ds.ahead >= 0 ? fmt(ds.ahead) + " ahead of plan" : fmt(-ds.ahead) + " behind plan") + ", " + fmt(ds.remaining) + " left over " + ds.daysLeft + " writing days" + (ds.finish ? ". At your recent pace: " + niceDay(ds.finish, today) + "." : ".") }),
          progressLine(actual, plan, { today })
        ));
      }
      out.push(h(
        "section",
        { class: "panel wide" },
        h(
          "div",
          { class: "row" },
          h("h2", { text: "Words per day" }),
          h("div", { class: "seg", role: "group", "aria-label": "Range" }, [30, 90].map((n) => h("button", { type: "button", class: ui.range === n ? "is-on" : "", "aria-pressed": String(ui.range === n), text: n + " days", onclick: () => {
            ui.range = n;
            render();
          } })))
        ),
        dayBars(rows, { width: 900, height: 200, today }),
        h("p", { class: "quiet legend" }, h("span", { class: "key k-bar" }), " words written  ", h("span", { class: "key k-line" }), " target")
      ));
      out.push(h("section", { class: "panel wide" }, h("h2", { text: "The last year" }), h("div", { class: "scroll" }, heatmap(daySeries(snap, addDays(today, -363), today, today), { today, cell: 16 }))));
      const docs = perDocument(snap, from, today).slice(0, 10);
      out.push(h("section", { class: "panel" }, h("h2", { text: "Where the words went" }), h("p", { class: "quiet", text: "Last " + ui.range + " days" }), docs.length ? nameBars(docs) : h("p", { class: "quiet", text: "Nothing yet." })));
      const sprints = (snap.sprints || []).slice(-8).reverse();
      out.push(h("section", { class: "panel" }, h("h2", { text: "Sprints" }), sprints.length ? h(
        "table",
        { class: "table" },
        h("thead", null, h("tr", null, h("th", { text: "Day" }), h("th", { text: "Minutes" }), h("th", { text: "Words" }), h("th", { text: "A minute" }))),
        h("tbody", null, sprints.map((s2) => h("tr", null, h("td", { text: niceDay(s2.day, today) }), h("td", { text: String(Math.round(s2.ms / 6e4)) }), h("td", { text: fmt(s2.w) }), h("td", { text: String(s2.wpm) }))))
      ) : h("p", { class: "quiet", text: "No sprints yet." })));
      out.push(h(
        "section",
        { class: "panel wide" },
        h("h2", { text: "Day by day" }),
        h("p", { class: "quiet", text: "Select the table and copy it to paste into Excel." }),
        h("div", { class: "scroll tall" }, h(
          "table",
          { class: "table" },
          h("thead", null, h("tr", null, h("th", { text: "Date" }), h("th", { text: "Day" }), h("th", { text: "Words" }), h("th", { text: "Target" }), h("th", { text: "Net change" }))),
          h("tbody", null, rows.slice().reverse().map((r) => h("tr", null, h("td", { text: r.day }), h("td", { text: niceDay(r.day).slice(0, 3) }), h("td", { text: String(r.total) }), h("td", { text: r.target === null ? "" : String(r.target) }), h("td", { text: signed(dayNet(snap, r.day)) }))))
        ))
      ));
      clear(root).append(h("main", { class: "dash" }, out));
    }
    render();
    if (boot.started) boot.started();
    store.onChange((key) => {
      if (!ui.pushed && (key === null || /^(d:|x:|goal|set|spl|tgt:|doc:)/.test(key))) render();
    });
    setInterval(() => {
      if (!ui.pushed) render();
    }, 6e4);
    if (inOffice) {
      dialogSide.listen((text) => {
        try {
          const m = JSON.parse(text);
          if (m.type === "snapshot") {
            ui.pushed = m;
            render();
          }
        } catch {
        }
      });
      const snap = data.snap();
      if (!store.persistent || Object.keys(snap.days).length === 0 && store.get("meta", null) === null) dialogSide.tell(JSON.stringify({ type: "need-snapshot" }));
    }
  }
  start().catch((e) => {
    const boot = (
      /** @type {any} */
      window.__wg
    );
    if (boot && boot.fail) boot.fail(e);
  });
})();
