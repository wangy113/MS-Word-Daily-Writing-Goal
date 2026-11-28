// Stand-in for Microsoft's office.js, used only by the tests. It is served in place of the
// real library and imitates the small part of Office/Word that Writing Goal calls.
// Like the real thing it is strict: reading a value before load()+sync() throws.
// Tests steer it through window.__fake.
(function () {
  'use strict';
  var cfg = Object.assign({
    host: 'Word', platform: 'PC', version: '16.0.19127.20264', readyDelay: 0,
    sets: { WordApi: 1.9, WordApiHiddenDocument: 1.3, DialogApi: 1.2 },
    docKey: 'doc-' + Math.random().toString(36).slice(2), shared: false,
    url: 'C:\\Users\\me\\Documents\\Draft.docx', text: '', notes: '', deleted: '', deletedInBody: true,
    readOnly: false, latency: 0, dropEvents: false, settings: {}, created: Date.now() - 86400000 * 30, lastSaved: null,
    dark: false, dialogSeesStorage: true
  }, window.__fakeConfig || {});

  var SHARED = '__fakedoc:' + cfg.docKey;
  var doc = { text: cfg.text, notes: cfg.notes, deleted: cfg.deleted, url: cfg.url, saved: true, settings: Object.assign({}, cfg.settings), lastSaved: cfg.lastSaved, created: cfg.created };
  if (cfg.shared) {
    try { var prev = JSON.parse(localStorage.getItem(SHARED) || 'null'); if (prev) doc = prev; else localStorage.setItem(SHARED, JSON.stringify(doc)); } catch (e) { /* ignore */ }
    window.addEventListener('storage', function (e) {
      if (e.key !== SHARED || !e.newValue) return;
      var before = doc.text; doc = JSON.parse(e.newValue);
      if (doc.text !== before) fire('ParagraphChanged', 'Local', true);
    });
  }
  function commit() { if (cfg.shared) { try { localStorage.setItem(SHARED, JSON.stringify(doc)); } catch (e) { /* ignore */ } } }

  var handlers = { ParagraphChanged: [], ParagraphAdded: [], ParagraphDeleted: [] };
  var selectionHandlers = [];
  var failures = 0, running = 0, maxRunning = 0;
  function fire(type, source, mirrored) {
    if (cfg.dropEvents) return;
    handlers[type].slice().forEach(function (fn) { setTimeout(function () { fn({ source: source, type: type, uniqueLocalIds: [] }); }, 0); });
    if (!mirrored) selectionHandlers.slice().forEach(function (fn) { setTimeout(fn, 0); });
  }
  function words(n, w) { var a = []; for (var i = 0; i < n; i++) a.push(w || 'word'); return a.join(' '); }
  function bodyText() { return doc.text + (cfg.deletedInBody && doc.deleted ? ' ' + doc.deleted : ''); }

  function supported(name, min) {
    var have = cfg.sets[name];
    return have !== undefined && Number(have) >= Number(min || 1.1) - 1e-9;
  }
  function need(name, min) { if (!supported(name, min)) { var e = new Error('ApiNotFound: ' + name + ' ' + min); e.code = 'ApiNotFound'; throw e; } }

  // ---- Word.run ----
  function makeContext() {
    var pending = [];
    function body(read, readFinal, write) {
      var ok = false, value = '';
      return {
        load: function () { pending.push(function () { value = read(); ok = true; }); },
        get text() { if (!ok) { var e = new Error('PropertyNotLoaded: text'); e.code = 'PropertyNotLoaded'; throw e; } return value; },
        getReviewedText: function () {
          need('WordApi', 1.4);
          var r = { _ok: false, _v: '' };
          Object.defineProperty(r, 'value', { get: function () { if (!r._ok) { var e = new Error('ValueNotLoaded'); e.code = 'ValueNotLoaded'; throw e; } return r._v; } });
          pending.push(function () { r._v = readFinal(); r._ok = true; });
          return r;
        },
        insertParagraph: function (t) { pending.push(function () { write(t); }); }
      };
    }
    function events(type) {
      return { add: function (fn) { need('WordApi', 1.6); pending.push(function () { handlers[type].push(fn); }); return { context: ctx, remove: function () { var i = handlers[type].indexOf(fn); if (i >= 0) handlers[type].splice(i, 1); } }; } };
    }
    var propsOk = false, savedOk = false;
    var document_ = {
      body: body(bodyText, function () { return doc.text; }, function (t) { if (cfg.readOnly) throw new Error('AccessDenied'); doc.text += (doc.text ? '\r' : '') + t; doc.saved = false; commit(); }),
      getFootnoteBody: function () { need('WordApi', 1.5); return body(function () { if (cfg.notesFail) { var e = new Error('ItemNotFound'); e.code = 'ItemNotFound'; throw e; } return doc.notes; }, function () { return doc.notes; }, function () {}); },
      getEndnoteBody: function () { need('WordApi', 1.5); return body(function () { return ''; }, function () { return ''; }, function () {}); },
      load: function () { pending.push(function () { savedOk = true; }); },
      get saved() { if (!savedOk) throw new Error('PropertyNotLoaded: saved'); return doc.saved; },
      properties: {
        load: function () { need('WordApi', 1.3); pending.push(function () { propsOk = true; }); },
        get creationDate() { if (!propsOk) throw new Error('PropertyNotLoaded'); return new Date(doc.created); },
        get lastSaveTime() { if (!propsOk) throw new Error('PropertyNotLoaded'); return doc.lastSaved ? new Date(doc.lastSaved) : new Date(-11644473600000); }
      },
      onParagraphChanged: events('ParagraphChanged'), onParagraphAdded: events('ParagraphAdded'), onParagraphDeleted: events('ParagraphDeleted')
    };
    var ctx = {
      document: document_,
      application: {
        createDocument: function () {
          need('WordApi', 1.3);
          var paras = [];
          return { body: { insertParagraph: function (t) { need('WordApiHiddenDocument', 1.3); pending.push(function () { paras.push(t); }); } },
            open: function () { pending.push(function () { api.createdDocs.push(paras.slice()); }); } };
        }
      },
      sync: function () {
        var jobs = pending; pending = [];
        return new Promise(function (resolve, reject) {
          setTimeout(function () {
            if (failures > 0) { failures--; var e = new Error('GeneralException'); e.code = 'GeneralException'; reject(e); return; }
            try { jobs.forEach(function (j) { j(); }); resolve(); } catch (err) { reject(err); }
          }, cfg.latency);
        });
      }
    };
    return ctx;
  }
  window.Word = {
    run: function (fn) {
      running++; maxRunning = Math.max(maxRunning, running);
      return Promise.resolve().then(function () { return fn(makeContext()); }).then(function (v) { running--; return v; }, function (e) { running--; throw e; });
    }
  };

  // ---- dialog plumbing (window.open stands in for Office's pop-out) ----
  var isDialog = false;
  try { isDialog = !!(window.opener && window.opener.__fakeIsOfficeHost); } catch (e) { isDialog = false; }
  window.__fakeIsOfficeHost = true;
  var parentHandlers = [];
  window.__fakeFromParent = function (msg) { parentHandlers.forEach(function (fn) { fn({ message: msg, origin: location.origin }); }); };
  var openDialog = null;

  // ---- Office ----
  var settingsBag = function () { return doc.settings; };
  window.Office = {
    HostType: { Word: 'Word' }, PlatformType: { PC: 'PC' },
    AsyncResultStatus: { Succeeded: 'succeeded', Failed: 'failed' },
    EventType: { DocumentSelectionChanged: 'documentSelectionChanged', DialogMessageReceived: 'dialogMessageReceived', DialogEventReceived: 'dialogEventReceived', DialogParentMessageReceived: 'dialogParentMessageReceived' },
    DocumentMode: { ReadOnly: 'readOnly', ReadWrite: 'readWrite' },
    onReady: function (cb) {
      var info = { host: cfg.host, platform: cfg.host ? cfg.platform : null };
      var p = new Promise(function (resolve) { setTimeout(function () { resolve(info); }, cfg.readyDelay); });
      if (cb) p.then(cb);
      return p;
    },
    context: {
      get host() { return cfg.host; }, get platform() { return cfg.platform; },
      diagnostics: { host: cfg.host, platform: cfg.platform, version: cfg.version },
      requirements: { isSetSupported: function (name, min) { return supported(name, min); } },
      officeTheme: { isDarkTheme: !!cfg.dark, bodyBackgroundColor: cfg.dark ? '#262626' : '#FFFFFF' },
      document: {
        get url() { return doc.url; },
        get mode() { return cfg.readOnly ? 'readOnly' : 'readWrite'; },
        getFilePropertiesAsync: function (cb) { setTimeout(function () { cb({ status: 'succeeded', value: { url: doc.url } }); }, 0); },
        addHandlerAsync: function (type, fn, cb) { if (type === 'documentSelectionChanged') selectionHandlers.push(fn); if (cb) cb({ status: 'succeeded' }); },
        settings: {
          get: function (k) { var v = settingsBag()[k]; return v === undefined ? null : v; },
          set: function (k, v) { settingsBag()[k] = v; },
          remove: function (k) { delete settingsBag()[k]; },
          saveAsync: function (cb) {
            setTimeout(function () {
              if (cfg.readOnly || api.settingsFail) { if (cb) cb({ status: 'failed', error: { code: 5001, message: 'read-only' } }); return; }
              doc.saved = false; api.settingsSaves++; commit();
              if (cb) cb({ status: 'succeeded' });
            }, 0);
          },
          refreshAsync: function (cb) { if (cb) cb({ status: 'succeeded' }); }
        }
      },
      ui: {
        displayDialogAsync: function (url, opts, cb) {
          if (typeof opts === 'function') { cb = opts; opts = {}; }
          if (openDialog && !openDialog.win.closed) { cb({ status: 'failed', error: { code: 12007, message: 'already open' } }); return; }
          if (api.dialogBlocked) { cb({ status: 'failed', error: { code: 12011, message: 'blocked' } }); return; }
          var win = window.open(url, '_blank');
          var d = { win: win, handlers: {} };
          openDialog = d;
          cb({ status: 'succeeded', value: {
            addEventHandler: function (type, fn) { d.handlers[type] = fn; },
            messageChild: function (msg) { need('DialogApi', 1.2); try { win.__fakeFromParent(msg); } catch (e) { /* closed */ } },
            close: function () { try { win.close(); } catch (e) { /* ignore */ } openDialog = null; }
          } });
        },
        messageParent: function (msg) {
          if (!isDialog) throw new Error('not a dialog');
          window.opener.__fakeFromDialog(String(msg));
        },
        addHandlerAsync: function (type, fn, cb) { if (type === 'dialogParentMessageReceived') parentHandlers.push(fn); if (cb) cb({ status: 'succeeded' }); }
      }
    }
  };
  window.__fakeFromDialog = function (msg) { if (openDialog && openDialog.handlers.dialogMessageReceived) openDialog.handlers.dialogMessageReceived({ message: msg, origin: location.origin }); };
  // The real library removes these two functions; pages must not depend on them.
  try { history.pushState = null; history.replaceState = null; } catch (e) { /* ignore */ }

  // ---- what tests use ----
  var api = window.__fake = {
    cfg: cfg, createdDocs: [], settingsSaves: 0, settingsFail: false, dialogBlocked: false,
    get doc() { return doc; },
    get maxConcurrentRuns() { return maxRunning; },
    wordCount: function () { return doc.text.trim() ? doc.text.trim().split(/\s+/).length : 0; },
    /** Add words as if typed (source 'Local') or by a co-author ('Remote'). */
    type: function (n, opts) { opts = opts || {}; doc.text += (doc.text ? ' ' : '') + (typeof n === 'number' ? words(n) : n); doc.saved = false; commit(); fire('ParagraphChanged', opts.source || 'Local'); },
    paste: function (n) { api.type(n); },
    /** Remove the last n words. */
    deleteWords: function (n, opts) { opts = opts || {}; var a = doc.text.trim().split(/\s+/).filter(Boolean); a.splice(Math.max(0, a.length - n), n); doc.text = a.join(' '); doc.saved = false; commit(); fire('ParagraphDeleted', opts.source || 'Local'); },
    /** Change the text with no event at all (as if the tracker had been closed). */
    setTextSilently: function (t) { doc.text = typeof t === 'number' ? words(t) : t; commit(); },
    setNotes: function (n) { doc.notes = typeof n === 'number' ? words(n) : n; commit(); fire('ParagraphChanged', 'Local'); },
    /** Tracked deletion: the words leave the final text but may stay in body.text. */
    trackDelete: function (n) { var a = doc.text.trim().split(/\s+/).filter(Boolean); var gone = a.splice(Math.max(0, a.length - n), n); doc.text = a.join(' '); doc.deleted += (doc.deleted ? ' ' : '') + gone.join(' '); commit(); fire('ParagraphChanged', 'Local'); },
    acceptAll: function () { doc.deleted = ''; commit(); fire('ParagraphChanged', 'Local'); },
    save: function (when) { doc.saved = true; doc.lastSaved = when || Date.now(); commit(); },
    saveAs: function (url) { doc.url = url; api.save(); },
    failNext: function (n) { failures = n || 1; },
    set: function (k, v) { cfg[k] = v; }
  };
})();
