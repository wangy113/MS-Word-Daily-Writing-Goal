// Start-up for every Writing Goal page. Classic script, runs right after the Office library.
// 1. Asks Office whether we are inside Word (and keeps the answer for the app).
// 2. Finds the current version and loads exactly that version of the app.
// 3. If the app has not started after a while, says so plainly and offers Reload.
(function () {
  'use strict';
  var page = document.documentElement.getAttribute('data-page') || 'pane';
  var started = false;
  var wg = window.__wg = {
    ready: null, latest: null, error: null,
    started: function () { started = true; },
    fail: function (e) { wg.error = e; show('Writing Goal could not start.', String((e && e.message) || e)); }
  };

  try {
    if (typeof Office !== 'undefined' && Office.onReady) {
      wg.ready = Office.onReady();
    } else {
      wg.ready = Promise.resolve({ host: null, platform: null, officeMissing: true });
    }
  } catch (e) {
    wg.ready = Promise.resolve({ host: null, platform: null, officeMissing: true });
  }

  function show(title, detail) {
    var app = document.getElementById('app') || document.body;
    while (app.firstChild) app.removeChild(app.firstChild);
    var box = document.createElement('div');
    box.id = 'boot-error';
    box.style.cssText = "font:14px 'Segoe UI',system-ui,sans-serif;padding:16px;line-height:1.45";
    var h = document.createElement('p'); h.style.fontWeight = '600'; h.textContent = title;
    var d = document.createElement('p'); d.textContent = detail;
    var b = document.createElement('button'); b.type = 'button'; b.textContent = 'Reload';
    b.style.cssText = 'font:inherit;padding:6px 12px;margin-top:8px';
    b.onclick = function () { location.reload(); };
    box.appendChild(h); box.appendChild(d); box.appendChild(b); app.appendChild(box);
  }

  function load(build) {
    var q = build ? '?v=' + encodeURIComponent(build) : '';
    var css = document.createElement('link');
    css.rel = 'stylesheet'; css.href = 'app/' + page + '.css' + q;
    document.head.appendChild(css);
    var js = document.createElement('script');
    js.src = 'app/' + page + '.js' + q;
    js.onerror = function () { show('Writing Goal could not load.', 'Check your internet connection, then choose Reload.'); };
    document.head.appendChild(js);
  }

  var asked = false;
  function go(build) { if (asked) return; asked = true; wg.latest = build || null; load(build); }
  try {
    fetch('version.json', { cache: 'no-store' })
      .then(function (r) { return r.ok ? r.json() : {}; })
      .then(function (v) { go(v && v.build); })
      .catch(function () { go(''); });
  } catch (e) { go(''); }
  setTimeout(function () { go(''); }, 6000);

  setTimeout(function () {
    if (!started && !wg.error) {
      show('Writing Goal is taking a long time to start.',
        'Check your internet connection, then choose Reload. If this keeps happening, close Word and open it again.');
    }
  }, 25000);
})();
