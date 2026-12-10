(function () {
  var input = document.getElementById('t');
  var list = document.getElementById('s');
  var btn = document.getElementById('go');
  var msg = document.getElementById('m');
  var SYMBOLS = [];
  var active = -1;
  var busy = false;

  fetch('data/nse_symbols.json')
    .then(function (r) { return r.ok ? r.json() : []; })
    .then(function (d) { SYMBOLS = d; })
    .catch(function () { SYMBOLS = []; });

  function say(text, kind) {
    msg.textContent = text;
    msg.className = 'msg ' + (kind || '');
    msg.style.display = text ? 'block' : 'none';
  }

  function matches(q) {
    q = q.trim().toUpperCase();
    if (!q) return [];
    var starts = [], has = [];
    for (var i = 0; i < SYMBOLS.length; i++) {
      var sym = SYMBOLS[i][0], nm = SYMBOLS[i][1] || '';
      var up = nm.toUpperCase();
      if (sym.indexOf(q) === 0 || up.indexOf(q) === 0) starts.push(SYMBOLS[i]);
      else if (sym.indexOf(q) > 0 || up.indexOf(' ' + q) > 0) has.push(SYMBOLS[i]);
      if (starts.length >= 8) break;
    }
    return starts.concat(has).slice(0, 8);
  }

  function render(q) {
    var rows = matches(q);
    list.innerHTML = '';
    active = -1;
    if (!rows.length) { close(); return; }
    rows.forEach(function (r, i) {
      var li = document.createElement('li');
      li.setAttribute('role', 'option');
      li.setAttribute('aria-selected', 'false');
      li.dataset.sym = r[0];
      li.dataset.i = i;
      var a = document.createElement('span'); a.className = 'sy'; a.textContent = r[0];
      var b = document.createElement('span'); b.className = 'nm'; b.textContent = r[1] || '';
      li.appendChild(a); li.appendChild(b);
      li.addEventListener('mousedown', function (e) {
        e.preventDefault();
        input.value = r[0];
        close();
        input.focus();
      });
      list.appendChild(li);
    });
    list.style.display = 'block';
    input.setAttribute('aria-expanded', 'true');
  }

  function close() {
    list.style.display = 'none';
    input.setAttribute('aria-expanded', 'false');
    active = -1;
  }

  function move(step) {
    var items = list.querySelectorAll('li');
    if (!items.length) return;
    if (active >= 0) items[active].setAttribute('aria-selected', 'false');
    active = (active + step + items.length) % items.length;
    items[active].setAttribute('aria-selected', 'true');
    items[active].scrollIntoView({ block: 'nearest' });
  }

  input.addEventListener('input', function () { say(''); render(input.value); });

  input.addEventListener('keydown', function (e) {
    var open = list.style.display === 'block';
    if (e.key === 'ArrowDown') { if (open) { e.preventDefault(); move(1); } }
    else if (e.key === 'ArrowUp') { if (open) { e.preventDefault(); move(-1); } }
    else if (e.key === 'Escape') { close(); }
    else if (e.key === 'Enter') {
      if (open && active >= 0) {
        e.preventDefault();
        input.value = list.querySelectorAll('li')[active].dataset.sym;
        close();
      } else {
        e.preventDefault();
        build();
      }
    }
  });

  document.addEventListener('click', function (e) {
    if (!list.contains(e.target) && e.target !== input) close();
  });

  function build() {
    if (busy) return;
    var ticker = input.value.trim().toUpperCase().replace(/\.NS$/, '');
    if (!ticker) { say('Enter an NSE ticker first.', 'err'); input.focus(); return; }
    if (!/^[A-Z0-9&-]{1,20}$/.test(ticker)) {
      say('That is not a valid NSE ticker. Letters, digits, & and - only.', 'err');
      return;
    }
    close();
    busy = true;
    btn.disabled = true;
    btn.innerHTML = '<span class="spin"></span>Building ' + ticker;
    say('Pulling five years of statements and writing the formulas.', 'ok');

    // A unique parameter per request. Without it the CDN replays a workbook
    // cached under the same key, which served a stale build for hours.
    fetch('/api/model?ticker=' + encodeURIComponent(ticker) + '&t=' + Date.now())
      .then(function (r) {
        var ct = r.headers.get('content-type') || '';
        if (!r.ok || ct.indexOf('json') >= 0) {
          return r.json().then(function (j) { throw new Error(j.error || 'Something went wrong.'); });
        }
        return r.blob();
      })
      .then(function (blob) {
        var url = URL.createObjectURL(blob);
        var a = document.createElement('a');
        a.href = url;
        a.download = ticker + '_3statement_model.xlsx';
        document.body.appendChild(a);
        a.click();
        a.remove();
        setTimeout(function () { URL.revokeObjectURL(url); }, 4000);
        say('Downloaded ' + ticker + '. Open the checks block first.', 'ok');
      })
      .catch(function (err) { say(err.message, 'err'); })
      .finally(function () {
        busy = false;
        btn.disabled = false;
        btn.textContent = 'Build model';
      });
  }

  btn.addEventListener('click', build);
})();
