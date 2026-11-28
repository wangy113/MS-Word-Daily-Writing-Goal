// Copy buttons on the help pages.
document.addEventListener('click', function (e) {
  var b = e.target.closest ? e.target.closest('button.copy') : null;
  if (!b) return;
  var pre = document.getElementById(b.getAttribute('data-copy'));
  if (!pre) return;
  var text = pre.textContent;
  function done(ok) { var old = b.textContent; b.textContent = ok ? 'Copied' : 'Select the text and press Ctrl+C'; setTimeout(function () { b.textContent = old; }, 2500); }
  if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(text).then(function () { done(true); }, function () { done(false); });
  else done(false);
});
