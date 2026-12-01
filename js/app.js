/* UI: import, mapping, results, one-page summary, comparison, exports, rules, audit.
 * Interface text comes from js/i18n.js (ID / EN / 中文). The one-page summary and Excel pack stay in Bahasa Indonesia. */
(function () {
  'use strict';
  var E = window.TradingEngine, F = E.fmt, L = window.I18N, T = L.t;
  var $ = function (id) { return document.getElementById(id); };
  var esc = function (s) { return String(s === null || s === undefined ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); };

  var state = {
    fileName: '', sheets: {}, mainSheet: '', storeSheet: '', storeMap: {}, mapping: {},
    rules: RuleStore.current(), result: null, insights: [], hideCost: false,
    tab: 'summary', detailFilter: { band: '', store: '', status: '' }, run: null, step: 1
  };

  /* ---------- Icons (inline SVG, stroke style) ---------- */
  var ICONS = {
    chart: '<path d="M3 3v18h18"/><path d="M7 15l4-4 3 3 5-6"/>',
    user: '<circle cx="12" cy="8" r="4"/><path d="M4 21c0-4 4-6 8-6s8 2 8 6"/>',
    globe: '<circle cx="12" cy="12" r="9"/><path d="M3 12h18M12 3a14 14 0 0 1 0 18M12 3a14 14 0 0 0 0 18"/>',
    moon: '<path d="M21 12.8A9 9 0 1 1 11.2 3a7 7 0 0 0 9.8 9.8z"/>',
    sun: '<circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M2 12h2M20 12h2M4.9 19.1l1.4-1.4M17.7 6.3l1.4-1.4"/>',
    file: '<path d="M14 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9z"/><path d="M14 3v6h6M8 13h8M8 17h5"/>',
    trend: '<path d="M3 17l6-6 4 4 8-8"/><path d="M15 7h6v6"/>',
    shield: '<path d="M12 3l8 3v6c0 5-3.5 8-8 9-4.5-1-8-4-8-9V6z"/><path d="M9 12l2 2 4-4"/>',
    upload: '<path d="M12 16V4M7 9l5-5 5 5"/><path d="M4 16v3a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-3"/>',
    folder: '<path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/>',
    sparkle: '<path d="M12 3l1.8 5.2L19 10l-5.2 1.8L12 17l-1.8-5.2L5 10l5.2-1.8z"/><path d="M19 17l.7 2 2 .7-2 .7-.7 2-.7-2-2-.7 2-.7z"/>',
    check: '<path d="M20 6L9 17l-5-5"/>',
    columns: '<rect x="3" y="4" width="18" height="16" rx="2"/><path d="M9 4v16M15 4v16"/>',
    play: '<path d="M7 4l13 8-13 8z"/>',
    doc: '<path d="M14 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9z"/><path d="M14 3v6h6"/>',
    layers: '<path d="M12 3l9 5-9 5-9-5z"/><path d="M3 13l9 5 9-5"/>',
    turtle: '<circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/>',
    percent: '<path d="M19 5L5 19"/><circle cx="7" cy="7" r="2.5"/><circle cx="17" cy="17" r="2.5"/>',
    store: '<path d="M3 9l1.5-5h15L21 9"/><path d="M4 9v11h16V9"/><path d="M3 9h18M9 20v-6h6v6"/>',
    alert: '<path d="M12 3l10 18H2z"/><path d="M12 10v5M12 18h.01"/>',
    table: '<rect x="3" y="4" width="18" height="16" rx="2"/><path d="M3 10h18M3 15h18M9 4v16"/>',
    sliders: '<path d="M4 6h10M18 6h2M4 12h4M12 12h8M4 18h12M20 18h0"/><circle cx="16" cy="6" r="2"/><circle cx="10" cy="12" r="2"/><circle cx="18" cy="18" r="2"/>',
    history: '<path d="M3 12a9 9 0 1 0 3-6.7L3 8"/><path d="M3 3v5h5M12 7v5l3 2"/>',
    printer: '<path d="M6 9V3h12v6"/><rect x="3" y="9" width="18" height="8" rx="2"/><path d="M6 14h12v7H6z"/>',
    download: '<path d="M12 4v12M7 11l5 5 5-5"/><path d="M4 20h16"/>',
    eyeoff: '<path d="M3 3l18 18"/><path d="M10.6 6.1A9.7 9.7 0 0 1 12 6c5 0 9 6 9 6a17 17 0 0 1-3 3.6M6.6 6.6C4.4 8 3 12 3 12s4 6 9 6a9 9 0 0 0 4.4-1.1"/>',
    refresh: '<path d="M20 11A8 8 0 0 0 5.3 7M4 13a8 8 0 0 0 14.7 4"/><path d="M5 3v4h4M19 21v-4h-4"/>',
    back: '<path d="M19 12H5M11 6l-6 6 6 6"/>',
    info: '<circle cx="12" cy="12" r="9"/><path d="M12 11v5M12 8h.01"/>',
    money: '<rect x="2" y="6" width="20" height="12" rx="2"/><circle cx="12" cy="12" r="2.5"/><path d="M6 12h.01M18 12h.01"/>',
    box: '<path d="M21 8l-9-5-9 5 9 5z"/><path d="M3 8v8l9 5 9-5V8M12 13v8"/>',
    star: '<path d="M12 3l2.7 5.6 6.1.9-4.4 4.3 1 6.1L12 17l-5.4 2.9 1-6.1L3.2 9.5l6.1-.9z"/>',
    pen: '<path d="M4 20h4L20 8l-4-4L4 16z"/>',
    open: '<path d="M14 4h6v6M20 4l-9 9"/><path d="M18 14v5a1 1 0 0 1-1 1H5a1 1 0 0 1-1-1V7a1 1 0 0 1 1-1h5"/>'
  };
  function icon(name) { return '<svg class="i" viewBox="0 0 24 24" aria-hidden="true">' + (ICONS[name] || '') + '</svg>'; }
  function paintIcons(root) {
    Array.prototype.forEach.call((root || document).querySelectorAll('[data-icon]'), function (el) {
      if (!el.getAttribute('data-painted')) { el.insertAdjacentHTML('afterbegin', icon(el.getAttribute('data-icon'))); el.setAttribute('data-painted', '1'); }
    });
  }
  paintIcons();

  /* ---------- storage helpers (best effort) ---------- */
  function lsGet(k, d) { try { var v = localStorage.getItem(k); return v ? JSON.parse(v) : d; } catch (e) { return d; } }
  function lsSet(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) { /* ignore */ } }

  $('userName').value = lsGet('tradingPack.user', '');
  $('userName').addEventListener('change', function () { lsSet('tradingPack.user', this.value.trim()); toast(T('nameSaved')); });
  function user() { return $('userName').value.trim() || '–'; }
  function updateRuleBadge() { $('ruleBadge').textContent = T('rulesBadge', { v: state.rules.version, d: state.rules.effectiveDate }); }

  /* ---------- Language ---------- */
  function applyStatic() {
    document.documentElement.lang = L.htmlLang();
    Array.prototype.forEach.call(document.querySelectorAll('[data-i18n]'), function (el) { el.textContent = T(el.getAttribute('data-i18n')); });
    Array.prototype.forEach.call(document.querySelectorAll('[data-i18n-ph]'), function (el) { el.placeholder = T(el.getAttribute('data-i18n-ph')); });
    Array.prototype.forEach.call(document.querySelectorAll('[data-i18n-title]'), function (el) { el.title = T(el.getAttribute('data-i18n-title')); });
    updateRuleBadge();
  }
  $('langSel').innerHTML = L.langs.map(function (l) { return '<option value="' + l[0] + '"' + (l[0] === L.get() ? ' selected' : '') + ' title="' + l[2] + '">' + l[1] + '</option>'; }).join('');
  $('langSel').onchange = function () {
    L.set(this.value);
    applyStatic();
    setStep(state.step);
    if (!$('card-map').classList.contains('hidden') && state.sheets[state.mainSheet]) { renderSheetRow(); renderMappingKeepFilters(); }
    if (state.months && !$('card-trend').classList.contains('hidden')) { relabelMonths(); renderTrend(); }
    if (state.result && !$('card-results').classList.contains('hidden')) renderResults();
    toast(T('langName'));
  };
  applyStatic();

  /* ---------- Theme, toast, stepper ---------- */
  function isDark() {
    var t = document.documentElement.getAttribute('data-theme');
    return t ? t === 'dark' : window.matchMedia && window.matchMedia('(prefers-color-scheme: dark)').matches;
  }
  function paintThemeBtn() { $('themeBtn').innerHTML = icon(isDark() ? 'sun' : 'moon'); }
  paintThemeBtn();
  $('themeBtn').onclick = function () {
    var next = isDark() ? 'light' : 'dark';
    document.documentElement.setAttribute('data-theme', next); lsSet('tradingPack.theme', next); paintThemeBtn();
  };

  var toastTimer;
  function toast(text, busy) {
    var t = $('toast');
    t.innerHTML = (busy ? '<span class="spinner"></span>' : icon('check')) + '<span>' + esc(text) + '</span>';
    t.classList.add('show'); clearTimeout(toastTimer);
    if (!busy) toastTimer = setTimeout(function () { t.classList.remove('show'); }, 2600);
  }
  function setStep(n) {
    state.step = n;
    Array.prototype.forEach.call(document.querySelectorAll('#stepper .step'), function (s) {
      var k = +s.getAttribute('data-step');
      s.classList.toggle('active', k === n); s.classList.toggle('done', k < n);
      s.querySelector('.n').innerHTML = k < n ? icon('check') : String(k);
    });
  }

  /* ---------- File loading ---------- */
  var drop = $('drop'), fileInput = $('file');
  drop.addEventListener('click', function (e) { if (e.target.closest('#sampleBtn')) return; fileInput.click(); });
  drop.addEventListener('keydown', function (e) { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); fileInput.click(); } });
  $('pickBtn').addEventListener('click', function (e) { e.stopPropagation(); fileInput.click(); });
  drop.addEventListener('dragover', function (e) { e.preventDefault(); drop.classList.add('over'); });
  drop.addEventListener('dragleave', function () { drop.classList.remove('over'); });
  drop.addEventListener('drop', function (e) { e.preventDefault(); drop.classList.remove('over'); loadFiles(e.dataTransfer.files); });
  fileInput.addEventListener('change', function () { loadFiles(this.files); this.value = ''; });
  $('sampleBtn').addEventListener('click', function (e) {
    e.stopPropagation();
    var name = 'sample_ladies_fashion_2026-11.csv';
    toast(T('loadingSample'), true);
    fetch('sample/' + name).then(function (r) { if (!r.ok) throw new Error(); return r.text(); }).then(function (text) {
      loadFiles([new File([text], name, { type: 'text/csv' })]);
    }).catch(function () {
      $('toast').classList.remove('show');
      info(T('sampleFail', { f: 'sample/' + name }), 'warn');
    });
  });

  function info(html, cls) { $('loadInfo').innerHTML = '<div class="msg ' + (cls || 'ok') + '"><div>' + html + '</div></div>'; }

  function loadFiles(fileList) {
    var files = Array.prototype.slice.call(fileList || []);
    if (!files.length) return;
    toast(T('reading', { n: files.length }), true);
    Promise.all(files.map(readWorkbook)).then(function (books) {
      if (books.length === 1 && !Object.keys(books[0].sheets).length) {
        $('toast').classList.remove('show');
        info(T('noTableIn', { f: esc(books[0].fileName) }), 'err');
        return;
      }
      $('tips').classList.add('hidden');
      if (books.length === 1) { state.fileName = books[0].fileName; setSheets(books[0].sheets); toast(T('fileRead')); }
      else { compareFiles(books); toast(T('filesRead', { n: books.length })); }
    }, function (err) { $('toast').classList.remove('show'); info(esc(err.message || String(err)), 'err'); });
  }

  // → Promise<{fileName, sheets: {name: {headers, rows}}}>
  function readWorkbook(file) {
    return new Promise(function (resolve, reject) {
      var isCsv = /\.(csv|txt)$/i.test(file.name);
      var reader = new FileReader();
      reader.onerror = function () { reject(new Error(T('errRead', { f: file.name }))); };
      if (isCsv) {
        reader.onload = function () { resolve({ fileName: file.name, sheets: { CSV: tableFromArrays(parseCSV(String(reader.result))) } }); };
        reader.readAsText(file);
        return;
      }
      if (!window.XLSX) { reject(new Error(T('errXlsx'))); return; }
      reader.onload = function () {
        try {
          var wb = XLSX.read(new Uint8Array(reader.result), { type: 'array', cellDates: true });
          var sheets = {};
          wb.SheetNames.forEach(function (n) {
            var aoa = XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: null, blankrows: false });
            var t = tableFromArrays(aoa);
            if (t.headers.length) sheets[n] = t;
          });
          resolve({ fileName: file.name, sheets: sheets });
        } catch (e) { reject(new Error(T('errReadX', { f: file.name, e: e.message }))); }
      };
      reader.readAsArrayBuffer(file);
    });
  }

  function parseCSV(text) {
    text = text.replace(/^﻿/, '');
    var firstLine = text.split(/\r?\n/)[0] || '';
    var counts = { ',': 0, ';': 0, '\t': 0 };
    for (var i = 0; i < firstLine.length; i++) if (counts.hasOwnProperty(firstLine[i])) counts[firstLine[i]]++;
    var d = Object.keys(counts).sort(function (a, b) { return counts[b] - counts[a]; })[0];
    var rows = [], row = [], cell = '', q = false;
    for (var j = 0; j < text.length; j++) {
      var c = text[j];
      if (q) {
        if (c === '"') { if (text[j + 1] === '"') { cell += '"'; j++; } else q = false; }
        else cell += c;
      } else if (c === '"') q = true;
      else if (c === d) { row.push(cell); cell = ''; }
      else if (c === '\n' || c === '\r') {
        if (c === '\r' && text[j + 1] === '\n') j++;
        row.push(cell); rows.push(row); row = []; cell = '';
      } else cell += c;
    }
    if (cell !== '' || row.length) { row.push(cell); rows.push(row); }
    return rows.filter(function (r) { return r.some(function (x) { return String(x).trim() !== ''; }); });
  }

  // First row with >= 2 filled cells is the header (skips title lines above the table); rows keep their original line number.
  function tableFromArrays(aoa) {
    var h = -1;
    for (var i = 0; i < aoa.length && i < 30; i++) {
      var filled = (aoa[i] || []).filter(function (x) { return x !== null && String(x).trim() !== ''; }).length;
      if (filled >= 2) { h = i; break; }
    }
    if (h < 0) return { headers: [], rows: [] };
    // fixed (not translated) name for blank headers, so saved column mappings stay stable across languages
    var headers = aoa[h].map(function (x, k) { var s = x === null ? '' : String(x).trim(); return s || ('Kolom ' + (k + 1)); });
    var seen = {};
    headers = headers.map(function (x) { if (seen[x]) { seen[x]++; return x + ' (' + seen[x] + ')'; } seen[x] = 1; return x; });
    var rows = [];
    for (var r = h + 1; r < aoa.length; r++) {
      var a = aoa[r] || [], o = { __rowNo: r + 1 }, any = false;
      headers.forEach(function (hd, k) { var v = a[k] === undefined ? null : a[k]; o[hd] = v; if (v !== null && String(v).trim() !== '') any = true; });
      if (any) rows.push(o);
    }
    return { headers: headers, rows: rows };
  }

  // Pick the SKU sheet (most required fields auto-mapped) and a store space sheet (store + area, no SKU)
  function detectSheets(sheets) {
    var names = Object.keys(sheets);
    var best = names[0], bestScore = -1;
    names.forEach(function (n) {
      var m = E.autoMap(sheets[n].headers);
      var score = E.FIELDS.filter(function (f) { return f.required && m[f.key]; }).length * 1000 + sheets[n].rows.length / 1e6;
      if (score > bestScore) { bestScore = score; best = n; }
    });
    var d = { mainSheet: best, storeSheet: '', storeMap: {} };
    names.forEach(function (n) {
      if (n === best) return;
      var m = E.autoMap(sheets[n].headers);
      if (m.store && m.floorArea && !m.sku && !d.storeSheet) { d.storeSheet = n; d.storeMap = storeMapFrom(m); }
    });
    return d;
  }

  function fileChips(names) {
    return '<div class="file-chips">' + names.map(function (n) { return '<span class="file-chip">' + icon('check') + esc(n) + '</span>'; }).join('') + '</div>';
  }

  function setSheets(sheets) {
    state.sheets = sheets;
    var names = Object.keys(sheets);
    if (!names.length) { info(T('noTable'), 'err'); return; }
    var d = detectSheets(sheets);
    state.mainSheet = d.mainSheet; state.storeSheet = d.storeSheet; state.storeMap = d.storeMap;
    $('card-trend').classList.add('hidden');
    $('card-results').classList.add('hidden');
    info(T('loaded', { f: esc(state.fileName) }) + fileChips(names.map(function (n) { return n + ' · ' + T('rowsN', { n: sheets[n].rows.length.toLocaleString('id-ID') }); })));
    renderSheetRow();
    applyMainSheet();
    setStep(2);
  }

  function storeMapFrom(m) { return { store: m.store, floorArea: m.floorArea, salesValue: m.salesValue, category: m.category }; }

  function renderSheetRow() {
    var names = Object.keys(state.sheets);
    var opt = function (sel) { return names.map(function (n) { return '<option' + (n === sel ? ' selected' : '') + '>' + esc(n) + '</option>'; }).join(''); };
    var html = '';
    if (names.length > 1) {
      html += '<div class="field"><label>' + esc(T('shMain')) + '</label><select id="mainSheetSel">' + opt(state.mainSheet) + '</select></div>';
      html += '<div class="field"><label>' + esc(T('shStore')) + '</label><select id="storeSheetSel"><option value="">' + esc(T('shNone')) + '</option>' + opt(state.storeSheet) + '</select></div>';
      if (state.storeSheet) {
        var hs = state.sheets[state.storeSheet].headers;
        var o2 = function (sel) { return '<option value="">' + esc(T('none')) + '</option>' + hs.map(function (h) { return '<option' + (h === sel ? ' selected' : '') + '>' + esc(h) + '</option>'; }).join(''); };
        [['ssStore', 'store', 'ssStore'], ['ssArea', 'floorArea', 'ssArea'], ['ssSales', 'salesValue', 'ssSales'], ['ssCat', 'category', 'ssCat']].forEach(function (x) {
          html += '<div class="field"><label>' + esc(T(x[2])) + '</label><select id="' + x[0] + '" data-sk="' + x[1] + '">' + o2(state.storeMap[x[1]]) + '</select></div>';
        });
      }
    }
    $('sheetRow').innerHTML = html;
    if ($('mainSheetSel')) $('mainSheetSel').onchange = function () { state.mainSheet = this.value; applyMainSheet(); };
    if ($('storeSheetSel')) $('storeSheetSel').onchange = function () {
      state.storeSheet = this.value;
      if (this.value) state.storeMap = storeMapFrom(E.autoMap(state.sheets[this.value].headers));
      renderSheetRow(); renderFilters();
    };
    Array.prototype.forEach.call($('sheetRow').querySelectorAll('select[data-sk]'), function (s) {
      s.onchange = function () { state.storeMap[s.getAttribute('data-sk')] = s.value || undefined; };
    });
  }

  // "K08_S5_Data_Trading_Nov2026.xlsx" → {y: 2026, mo: 11}
  var MONTH_ABBR = { jan: 1, feb: 2, mar: 3, apr: 4, mei: 5, may: 5, jun: 6, jul: 7, agu: 8, agt: 8, aug: 8, sep: 9, okt: 10, oct: 10, nov: 11, des: 12, dec: 12 };
  function periodFromFileName(name) {
    var m = /(jan|feb|mar|apr|mei|may|jun|jul|agu|agt|aug|sep|okt|oct|nov|des|dec)[a-z]*[\s_\-]*((?:19|20)\d{2})/i.exec(name || '');
    if (!m) { m = /((?:19|20)\d{2})[\s_\-]?(\d{2})(?!\d)/.exec(name || ''); if (!m || +m[2] < 1 || +m[2] > 12) return null; return { y: +m[1], mo: +m[2] }; }
    return { y: +m[2], mo: MONTH_ABBR[m[1].toLowerCase().slice(0, 3)] };
  }

  function headerSig(headers) { return headers.map(E.normKey).join('|'); }

  function applyMainSheet() {
    var sh = state.sheets[state.mainSheet];
    var saved = lsGet('tradingPack.mapping.' + headerSig(sh.headers), null);
    state.mapping = saved || E.autoMap(sh.headers);
    renderMapping();
    $('card-map').classList.remove('hidden');
  }

  function fieldLabel(f) { return T('f_' + f.key); }

  function renderMapping() { renderMappingGrid(); renderFilters(); }
  // on language change: redraw labels but keep the user's period / category / dates
  function renderMappingKeepFilters() {
    var keep = { p: $('periodSel').value, c: $('catSel').value, a: $('asOf').value, l: $('periodLabel').value };
    renderMapping();
    if (keep.p) $('periodSel').value = keep.p;
    if (keep.c) $('catSel').value = keep.c;
    $('asOf').value = keep.a; $('periodLabel').value = keep.l;
  }

  function renderMappingGrid() {
    var sh = state.sheets[state.mainSheet];
    $('mapGrid').innerHTML = E.FIELDS.map(function (f) {
      var opts = '<option value="">' + esc(T('notInFile')) + '</option>' + sh.headers.map(function (h) {
        return '<option' + (state.mapping[f.key] === h ? ' selected' : '') + '>' + esc(h) + '</option>';
      }).join('');
      return '<div class="m' + (state.mapping[f.key] ? ' ok' : '') + '"><span class="' + (f.required ? 'req' : '') + '">' + esc(fieldLabel(f)) + '</span><select data-k="' + f.key + '">' + opts + '</select></div>';
    }).join('');
    Array.prototype.forEach.call($('mapGrid').querySelectorAll('select'), function (s) {
      s.onchange = function () {
        var k = s.getAttribute('data-k');
        if (s.value) state.mapping[k] = s.value; else delete state.mapping[k];
        s.parentNode.classList.toggle('ok', !!s.value);
        renderFilters();
      };
    });
  }

  function distinct(col) {
    var seen = {}, out = [];
    state.sheets[state.mainSheet].rows.forEach(function (r) {
      var v = r[col]; v = v instanceof Date ? v.toISOString().slice(0, 7) : (v === null ? '' : String(v).trim());
      if (!seen[v]) { seen[v] = 1; out.push(v); }
    });
    return out.sort();
  }

  function renderFilters() {
    var m = state.mapping;
    var periods = m.period ? distinct(m.period) : [];
    $('periodSel').innerHTML = periods.length
      ? periods.map(function (p, i) { return '<option' + (i === periods.length - 1 ? ' selected' : '') + '>' + esc(p) + '</option>'; }).join('') + '<option value="__all">' + esc(T('allRows')) + '</option>'
      : '<option value="__all">' + esc(T('wholeFile')) + '</option>';
    var cats = m.category ? distinct(m.category) : [];
    var lf = cats.filter(function (c) { return /ladies|wanita|women/i.test(c); })[0];
    $('catSel').innerHTML = '<option value="__all"' + (lf ? '' : ' selected') + '>' + esc(T('allRows')) + '</option>' +
      cats.map(function (c) { return '<option' + (c === lf ? ' selected' : '') + '>' + esc(c) + '</option>'; }).join('');
    $('catSel').disabled = !cats.length;
    setPeriodDefaults();
    $('periodSel').onchange = setPeriodDefaults;
    var missingReq = E.FIELDS.filter(function (f) { return f.required && !m[f.key]; }).map(fieldLabel);
    var mapped = E.FIELDS.filter(function (f) { return m[f.key]; }).length;
    $('mapSummary').innerHTML = (missingReq.length
      ? '<span class="pill bad">' + esc(T('missingReqPill', { n: missingReq.length })) + '</span>'
      : '<span class="pill good">' + icon('check') + esc(T('allReqOk')) + '</span>') +
      '<span class="muted small">' + esc(T('mappedCount', { a: mapped, b: E.FIELDS.length })) + '</span><span class="chev">' + icon('back').replace('<svg', '<svg style="transform:rotate(-90deg)"') + '</span>';
    if (missingReq.length) $('mapDetails').open = true;
    var notes = [];
    var msg = function (cls, text) { return '<div class="msg ' + cls + '"><div>' + esc(text) + '</div></div>'; };
    if (missingReq.length) notes.push(msg('err', T('missingReq', { list: missingReq.join(', ') })));
    if (!m.hpp) notes.push(msg('warn', T('noHpp')));
    if (!m.ageWeeks && !m.firstReceiptDate) notes.push(msg('warn', T('noAge')));
    if (!m.clearance) notes.push(msg('warn', T('noClr')));
    if (!m.floorArea && !state.storeSheet) notes.push(msg('warn', T('noArea')));
    $('mapMsg').innerHTML = notes.join('');
    $('runBtn').disabled = missingReq.length > 0;
  }

  // Period label is printed on the (Indonesian) meeting pack, so it uses Indonesian month names
  var MONTHS_ID = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
  function setPeriodDefaults() {
    var p = $('periodSel').value, mm = /^(\d{4})[-\/]?(\d{1,2})/.exec(p || ''), d;
    var fp = (!mm && p === '__all') ? periodFromFileName(state.fileName) : null;
    if (fp) mm = [null, fp.y, fp.mo];
    if (mm) {
      d = new Date(Date.UTC(+mm[1], +mm[2], 0));
      $('periodLabel').value = MONTHS_ID[+mm[2] - 1] + ' ' + mm[1];
    } else {
      d = new Date();
      if (!$('periodLabel').value) { var prev = new Date(d.getFullYear(), d.getMonth() - 1, 1); $('periodLabel').value = MONTHS_ID[prev.getMonth()] + ' ' + prev.getFullYear(); }
      if (p && p !== '__all') $('periodLabel').value = p;
    }
    $('asOf').value = d.toISOString().slice(0, 10);
  }

  /* ---------- Run ---------- */
  $('runBtn').addEventListener('click', function () { runAnalysis(); if (state.result) toast(T('runDone')); });

  function cellStr(v) { return v instanceof Date ? v.toISOString().slice(0, 7) : (v === null || v === undefined ? '' : String(v).trim()); }

  /* One analysis run. ctx: {fileName, sheets, mainSheet, storeSheet, storeMap, mapping, period, cat, asOf (Date), periodLabel}
   * → {result, run} or {error} */
  function computeRun(ctx, rules) {
    var sh = ctx.sheets[ctx.mainSheet], m = ctx.mapping, period = ctx.period, cat = ctx.cat;
    var rows = sh.rows.filter(function (r) {
      if (m.period && period !== '__all' && cellStr(r[m.period]) !== period) return false;
      if (m.category && cat !== '__all' && cellStr(r[m.category]) !== cat) return false;
      return true;
    });
    var storeTable = null;
    if (ctx.storeSheet && ctx.storeMap.store) {
      storeTable = E.normalizeStores(ctx.sheets[ctx.storeSheet].rows, ctx.storeMap);
      // keep only the selected category (e.g. Ladies Fashion) when the space sheet has a category column
      var catWanted = cat !== '__all' ? cat : null;
      if (ctx.storeMap.category) {
        var lf = storeTable.filter(function (t) { return catWanted ? t.category === catWanted : /ladies|wanita|women/i.test(t.category); });
        if (lf.length) storeTable = lf;
      }
    }
    var records = E.normalize(rows, m, { asOfDate: ctx.asOf });
    if (!records.length) return { error: T('noRowsMatch') };
    var result = E.run(records, rules, { storeTable: storeTable });
    result.spaceSheet = storeTable ? ctx.storeSheet : '';
    var run = {
      runId: Date.now().toString(36), time: new Date().toISOString(), user: user(), file: ctx.fileName,
      sheet: ctx.mainSheet, period: period === '__all' ? '(all)' : period, periodLabel: ctx.periodLabel,
      category: cat !== '__all' ? cat : (m.category ? '(all)' : 'sheet ' + ctx.mainSheet), ruleVersion: rules.version, ruleDate: rules.effectiveDate,
      inputHash: E.hashRecords(records, storeTable), rows: records.length,
      valid: result.totals.rowsValid, excluded: result.totals.rowsExcluded
    };
    return { result: result, run: run };
  }

  function runAnalysis() {
    var sh = state.sheets[state.mainSheet];
    lsSet('tradingPack.mapping.' + headerSig(sh.headers), state.mapping);
    state.rules = RuleStore.current(); updateRuleBadge();
    var out = computeRun({
      fileName: state.fileName, sheets: state.sheets, mainSheet: state.mainSheet, storeSheet: state.storeSheet, storeMap: state.storeMap,
      mapping: state.mapping, period: $('periodSel').value, cat: $('catSel').value,
      asOf: $('asOf').value ? new Date($('asOf').value + 'T00:00:00Z') : new Date(), periodLabel: $('periodLabel').value
    }, state.rules);
    if (out.error) { state.result = null; $('mapMsg').innerHTML = '<div class="msg err"><div>' + esc(out.error) + '</div></div>'; return; }
    state.result = out.result;
    resetDrafts();
    state.run = out.run;
    audit('run');
    state.tab = 'summary';
    $('card-results').classList.remove('hidden');
    renderResults();
    setStep(3);
    $('card-results').scrollIntoView({ behavior: 'smooth' });
  }

  /* ---------- Several files → month-on-month comparison ---------- */
  function compareFiles(books) {
    state.rules = RuleStore.current(); updateRuleBadge();
    var months = [], problems = [];
    books.forEach(function (b) {
      if (!Object.keys(b.sheets).length) { problems.push(['cmpNoTable', { f: b.fileName }]); return; }
      var d = detectSheets(b.sheets);
      var sh = b.sheets[d.mainSheet];
      var mapping = lsGet('tradingPack.mapping.' + headerSig(sh.headers), null) || E.autoMap(sh.headers);
      var missing = E.FIELDS.filter(function (f) { return f.required && !mapping[f.key]; }).map(function (f) { return f.key; });
      if (missing.length) { problems.push(['cmpMissing', { f: b.fileName, keys: missing }]); return; }
      var periods = [];
      if (mapping.period) sh.rows.forEach(function (r) { var v = cellStr(r[mapping.period]); if (v && periods.indexOf(v) < 0) periods.push(v); });
      if (periods.length > 1) { problems.push(['cmpPeriods', { f: b.fileName, n: periods.length, list: periods.join(', ') }]); return; }
      var p = periodFromFileName(b.fileName);
      if (!p && periods.length === 1) { var mm = /^(\d{4})[-\/]?(\d{1,2})/.exec(periods[0]); if (mm) p = { y: +mm[1], mo: +mm[2] }; }
      // same default as a single-file run: keep the Ladies Fashion category when the file has a category column
      var cat = '__all';
      if (mapping.category) sh.rows.some(function (r) { var v = cellStr(r[mapping.category]); if (/ladies|wanita|women/i.test(v)) { cat = v; return true; } return false; });
      var ctx = {
        fileName: b.fileName, sheets: b.sheets, mainSheet: d.mainSheet, storeSheet: d.storeSheet, storeMap: d.storeMap, mapping: mapping,
        period: '__all', cat: cat, asOf: p ? new Date(Date.UTC(p.y, p.mo, 0)) : new Date(),
        periodLabel: p ? MONTHS_ID[p.mo - 1] + ' ' + p.y : b.fileName
      };
      var out = computeRun(ctx, state.rules);
      if (out.error) { problems.push(['raw', { text: b.fileName + ': ' + out.error }]); return; }
      months.push({ p: p, sortKey: p ? p.y * 100 + p.mo : 999999, ctx: ctx, result: out.result, run: out.run, fileName: b.fileName });
    });
    months.sort(function (a, b) { return a.sortKey - b.sortKey || (a.fileName < b.fileName ? -1 : 1); });
    var seen = {};
    months.forEach(function (m) { var k = m.sortKey + '|' + (m.p ? '' : m.fileName); if (seen[k]) problems.push(['cmpDup', { mo: m.p, a: seen[k], b: m.fileName }]); seen[k] = m.fileName; });
    if (months.some(function (m) { return m.sortKey === 999999; })) problems.push(['cmpNoMonth', {}]);
    state.months = months; state.monthProblems = problems; state.booksLoaded = books.length;
    relabelMonths();
    var log = lsGet('tradingPack.audit', []);
    months.forEach(function (m) { log.push(Object.assign({}, m.run, { action: 'compare', time: new Date().toISOString(), user: user() })); });
    lsSet('tradingPack.audit', log.slice(-500));
    $('sheetRow').innerHTML = '';
    $('card-map').classList.add('hidden');
    $('card-results').classList.add('hidden');
    $('card-trend').classList.remove('hidden');
    renderTrend();
    setStep(3);
    $('card-trend').scrollIntoView({ behavior: 'smooth' });
  }

  function monthLabel(m) { return m.p ? L.month(m.p.y, m.p.mo) : m.fileName; }
  // month labels follow the interface language, so the comparison is rebuilt when the language changes
  function relabelMonths() {
    state.months.forEach(function (m) { m.label = monthLabel(m); });
    state.compare = state.months.length ? E.compareMonths(state.months) : null;
  }
  function problemText(p) {
    var k = p[0], v = p[1];
    if (k === 'raw') return v.text;
    if (k === 'cmpMissing') return T(k, { f: v.f, list: v.keys.map(function (key) { return T('f_' + key); }).join(', ') });
    if (k === 'cmpDup') return T(k, { m: v.mo ? L.month(v.mo.y, v.mo.mo) : '?', a: v.a, b: v.b });
    return T(k, v);
  }

  var BAND_COLORS = ['#2a78d6', '#eb6834', '#1baf7a', '#eda100', '#e87ba4', '#008300', '#6250d6', '#e34948'];

  function bandShareChart(C) {
    var W = 640, labelW = 84, barH = 26, gap = 12, top = 4;
    var plotW = W - labelW - 8;
    var H = top + C.labels.length * (barH + gap);
    var svg = '<svg viewBox="0 0 ' + W + ' ' + H + '" width="100%" role="img" aria-label="' + esc(T('chartAria')) + '" style="max-width:' + W + 'px;display:block">';
    C.labels.forEach(function (lab, mi) {
      var y = top + mi * (barH + gap), x = labelW;
      svg += '<text x="' + (labelW - 8) + '" y="' + (y + barH / 2 + 4) + '" text-anchor="end" font-size="12" font-weight="600" fill="var(--ink)">' + esc(lab) + '</text>';
      C.bands.forEach(function (b, bi) {
        var c = b.cells[mi]; if (!c || !c.share) return;
        var w = c.share * plotW;
        svg += '<rect class="seg" x="' + (x + 1).toFixed(1) + '" y="' + y + '" width="' + Math.max(0, w - 2).toFixed(1) + '" height="' + barH + '" rx="4" fill="' + BAND_COLORS[bi % 8] + '" data-tip="' +
          esc(lab + ' · ' + b.label + ': ' + F.pct(c.share) + ' · ' + F.rp(c.salesValue)) + '"></rect>';
        if (w >= 44) svg += '<text x="' + (x + w / 2).toFixed(1) + '" y="' + (y + barH / 2 + 4) + '" text-anchor="middle" font-size="11" font-weight="700" fill="' + (bi % 8 === 2 || bi % 8 === 3 ? '#0b0b0b' : '#fff') + '" pointer-events="none">' + F.pct(c.share, 0) + '</text>';
        x += w;
      });
    });
    svg += '</svg>';
    var legend = '<div class="legend">' + C.bands.map(function (b, bi) { return '<span><i style="background:' + BAND_COLORS[bi % 8] + '"></i>' + esc(b.label) + '</span>'; }).join('') + '</div>';
    return '<div class="chartwrap">' + legend + svg + '<div class="tip hidden" id="chartTip"></div></div>';
  }

  // lang: undefined = interface language; 'id' = Indonesian (for the Excel pack)
  function trendNotes(C, lang) {
    var prev = L.get(); if (lang) L.set(lang);
    var notes = [], n = C.labels.length, first = C.labels[0], last = C.labels[n - 1];
    try {
      var moved = C.bands.filter(function (b) { return b.shareChange !== null; }).sort(function (a, b) { return Math.abs(b.shareChange) - Math.abs(a.shareChange); })[0];
      if (moved && n > 1 && Math.abs(moved.shareChange) >= 0.0005) notes.push(T('noteShift', {
        a: first, b: last, band: moved.label, dir: T(moved.shareChange >= 0 ? 'up' : 'down'), pp: (Math.abs(moved.shareChange) * 100).toFixed(1).replace('.', ','),
        x: F.pct(moved.cells[0].share), y: F.pct(moved.cells[n - 1].share)
      }));
      else if (moved && n > 1) notes.push(T('noteSame', { a: first, b: last }));
      var repeat = C.stores.filter(function (s) { return s.monthsBelow > 1; }).sort(function (a, b) { return b.monthsBelow - a.monthsBelow; });
      if (repeat.length) notes.push(T('noteRepeat', { n: repeat.length, list: repeat.map(function (s) { return s.store + ' (' + s.monthsBelow + '×)'; }).join(', ') }));
      else if (n > 1) notes.push(T('noteNoRepeat'));
      var o = C.overview;
      notes.push(T('noteSlow', { a: o.map(function (x) { return x.label + ' ' + x.slowMovers; }).join(', '), b: o.map(function (x) { return x.label + ' ' + x.excluded; }).join(', ') }));
    } finally { if (lang) L.set(prev); }
    return notes;
  }

  function renderTrend() {
    var C = state.compare, probs = (state.monthProblems || []).map(problemText);
    var analysed = state.months.length, loaded = state.booksLoaded || analysed;
    info(esc(T('cmpLoaded', { n: loaded })) + (analysed < loaded ? esc(T('cmpSkipped', { n: loaded - analysed })) : '') +
      fileChips(state.months.map(function (m) { return m.label + ' · ' + m.fileName; })), analysed < loaded ? 'warn' : 'ok');
    var msgs = probs.map(function (p) { return '<div class="msg warn"><div>' + esc(p) + '</div></div>'; }).join('');
    if (!C) { $('trendBody').innerHTML = msgs + '<div class="msg err"><div>' + esc(T('noFileAnalysed')) + '</div></div>'; return; }
    var n = C.labels.length, last = C.overview[n - 1], prev = n > 1 ? C.overview[n - 2] : null;
    var cols = C.labels.map(function (l) { return { t: l, n: 1 }; });
    var head = '<div class="res-head"><div><h2>' + esc(T('cmpTitle')) + '</h2><div class="sub">Ladies Fashion · ' + esc(C.labels[0]) + (n > 1 ? ' – ' + esc(C.labels[n - 1]) : '') + ' · ' + esc(T('rulesV', { v: state.rules.version })) + '</div></div>' +
      '<div class="actions noprint"><label class="switch"><input type="checkbox" id="chkCostTrend"' + (state.hideCost ? ' checked' : '') + '>' + esc(T('hideMargin')) + '</label>' +
      '<button id="btnTrendPrint">' + icon('printer') + esc(T('print')) + '</button><button class="primary" id="btnTrendXlsx">' + icon('download') + esc(T('xlsx')) + '</button></div></div>';
    var delta = function (a, b) {
      if (b === null || b === undefined) return '';
      var d = a - b; if (!d) return '<span class="pill grey">' + esc(T('same')) + '</span>';
      return '<span class="pill ' + (d < 0 ? 'good' : 'bad') + '">' + (d > 0 ? '▲ ' : '▼ ') + F.num(Math.abs(d)) + '</span>';
    };
    var kp = [
      ['t-info', 'money', F.rpShort(last.salesValid), T('kSalesM', { m: C.labels[n - 1] }), ''],
      ['t-warn', 'turtle', F.num(last.slowMovers), T('slowMovers'), prev ? delta(last.slowMovers, prev.slowMovers) : ''],
      ['t-accent', 'store', F.num(last.storesBelow) + ' / ' + F.num(last.storesAssessed), T('storesBelow'), prev ? delta(last.storesBelow, prev.storesBelow) : ''],
      ['t-bad', 'alert', F.num(last.excluded), T('excludedRecords'), prev ? delta(last.excluded, prev.excluded) : '']
    ];
    var kpis = '<div class="kpis">' + kp.map(function (k) { return '<div class="kpi ' + k[0] + '"><span class="ki">' + icon(k[1]) + '</span><div><div class="v">' + k[2] + '</div><div class="l">' + esc(k[3]) + ' ' + k[4] + '</div></div></div>'; }).join('') + '</div>';
    var files = '<div class="month-btns noprint">' + state.months.map(function (m, i) {
      return '<button data-open="' + i + '" title="' + esc(m.fileName) + '">' + icon('open') + esc(T('openPack', { m: m.label })) + '</button>';
    }).join('') + '</div>';

    var ov = C.overview;
    var ovRow = function (key, fn, cls) { return '<tr class="' + (cls || '') + '">' + td(esc(T(key))) + ov.map(function (o) { return td(fn(o), 'n'); }).join('') + '</tr>'; };
    var overview = table([{ t: '' }].concat(cols), [
      ovRow('validSales', function (o) { return F.rp(o.salesValid); }),
      ovRow('skuAnalysed', function (o) { return F.num(o.skuCount); }),
      ovRow('totalMargin', function (o) { return F.pct(o.margin); }, 'cost'),
      ovRow('slowMovers', function (o) { return F.num(o.slowMovers); }),
      ovRow('slowValue', function (o) { return F.rp(o.slowStockValue); }),
      ovRow('marginReported', function (o) { return F.num(o.marginExceptions); }, 'cost'),
      ovRow('storesBelowSpace', function (o) { return F.num(o.storesBelow) + ' / ' + F.num(o.storesAssessed); }),
      ovRow('excludedRecords', function (o) { return F.num(o.excluded); })
    ]);

    var pp = function (x) { return (x > 0 ? '+' : x < 0 ? '−' : '') + (Math.abs(x) * 100).toFixed(1).replace('.', ',') + ' ' + T('pts'); };
    var bandRows = C.bands.map(function (b, bi) {
      return '<tr>' + td('<i class="sw" style="background:' + BAND_COLORS[bi % 8] + '"></i>' + esc(b.label)) +
        b.cells.map(function (c) { return td(c ? F.pct(c.share) + '<div class="sub">' + F.rpShort(c.salesValue) + '</div>' : '–', 'n'); }).join('') +
        td(b.shareChange === null ? '–' : '<span class="pill ' + (b.shareChange > 0 ? 'good' : b.shareChange < 0 ? 'bad' : 'grey') + '">' + pp(b.shareChange) + '</span>', 'n') + '</tr>';
    });
    var marginRows = C.bands.map(function (b) {
      return '<tr>' + td(esc(b.label)) + b.cells.map(function (c) { return td(c ? F.pct(c.margin) : '–', 'n'); }).join('') + '</tr>';
    });

    var stores = C.stores.slice().sort(function (a, b) { return b.streak - a.streak || b.monthsBelow - a.monthsBelow || (a.store < b.store ? -1 : 1); });
    var storeRows = stores.map(function (s) {
      return '<tr>' + td('<b>' + esc(s.store) + '</b>') + s.cells.map(function (c) {
        if (!c || c.perM2 === null) return td('–', 'n');
        return td(F.rp(c.perM2) + (c.below ? ' <span class="pill bad">' + esc(T('belowShort')) + '</span>' : ''), 'n');
      }).join('') + td(F.num(s.monthsBelow) + ' / ' + n, 'n') + td(s.streak ? '<span class="pill bad">' + esc(T('streakN', { n: s.streak })) + '</span>' : '–', 'n') + '</tr>';
    });

    var issueRows = C.issues.filter(function (i) { return !(state.hideCost && i.code === 'MARGIN_EXCEPTION'); }).map(function (i) {
      return '<tr>' + td('<span class="pill ' + (i.code === 'MARGIN_EXCEPTION' || i.code === 'ST_GT_100' || i.code.indexOf('DUPLICATE') === 0 ? 'bad' : 'warn') + '">' + esc(i.code) + '</span>') + td(esc(L.issue(i.code, i.text))) +
        i.counts.map(function (k) { return td(k ? F.num(k) : '–', 'n'); }).join('') + '</tr>';
    });

    $('trendBody').innerHTML = head + msgs + kpis +
      '<div class="explain">' + icon('info') + '<div>' + esc(T('cmpExplain', { v: state.rules.version, d: state.rules.effectiveDate })) + '</div></div>' + files +
      '<div class="sec-h">' + icon('star') + esc(T('trendNotes')) + '</div><ul class="notes">' + trendNotes(C).map(function (t) { return '<li>' + icon('trend') + '<span>' + esc(t) + '</span></li>'; }).join('') + '</ul>' +
      '<div class="sec-h">' + esc(T('perMonth')) + '</div>' + overview +
      '<div class="sec-h">' + esc(T('bandShareTitle')) + '</div>' + bandShareChart(C) +
      table([{ t: T('priceBand') }].concat(cols).concat([{ t: T('change', { a: C.labels[0], b: C.labels[n - 1] }), n: 1 }]), bandRows) +
      '<div class="cost"><div class="sec-h">' + esc(T('marginByBand')) + '</div>' + table([{ t: T('priceBand') }].concat(cols), marginRows) + '</div>' +
      '<div class="sec-h">' + esc(T('spaceByStore')) + ' <span class="count">' + esc(T('targetM2', { x: F.rp(state.rules.spaceTarget) })) + '</span></div>' +
      table([{ t: T('store') }].concat(cols).concat([{ t: T('monthsBelow'), n: 1 }, { t: T('streak'), n: 1 }]), storeRows) +
      '<div class="sec-h">' + esc(T('issuesByMonth')) + '</div>' + table([{ t: T('code') }, { t: T('issue') }].concat(cols), issueRows);
    $('card-trend').classList.toggle('hide-cost', state.hideCost);

    Array.prototype.forEach.call(document.querySelectorAll('[data-open]'), function (b) { b.onclick = function () { openMonth(+b.getAttribute('data-open')); }; });
    $('btnTrendXlsx').onclick = exportTrendExcel;
    $('btnTrendPrint').onclick = function () { window.print(); };
    $('chkCostTrend').onchange = function () { state.hideCost = this.checked; renderTrend(); };
    var tip = $('chartTip');
    Array.prototype.forEach.call(document.querySelectorAll('#trendBody rect.seg'), function (r) {
      r.addEventListener('mousemove', function (e) {
        var box = tip.parentNode.getBoundingClientRect();
        tip.textContent = r.getAttribute('data-tip'); tip.classList.remove('hidden');
        tip.style.left = (e.clientX - box.left + 12) + 'px'; tip.style.top = (e.clientY - box.top + 12) + 'px';
      });
      r.addEventListener('mouseleave', function () { tip.classList.add('hidden'); });
    });
  }

  function openMonth(i) {
    var m = state.months[i];
    state.fileName = m.fileName;
    setSheets(m.ctx.sheets);
    runAnalysis();
    $('loadInfo').insertAdjacentHTML('beforeend', '<div class="toolbar" style="margin-top:8px"><button id="backTrend">' + icon('back') + esc(T('backTrend')) + '</button></div>');
    $('backTrend').onclick = function () {
      $('card-map').classList.add('hidden'); $('card-results').classList.add('hidden'); $('sheetRow').innerHTML = '';
      $('card-trend').classList.remove('hidden'); renderTrend(); setStep(3); $('card-trend').scrollIntoView({ behavior: 'smooth' });
    };
  }

  // The Excel files are part of the Indonesian meeting pack: month labels and notes in Bahasa Indonesia
  function exportTrendExcel() {
    if (!window.XLSX) { info(esc(T('errXlsxOut')), 'err'); return; }
    var prevLang = L.get();
    L.set('id'); relabelMonths();
    var C = state.compare, hc = state.hideCost, wb = XLSX.utils.book_new();
    var notesId = trendNotes(C, 'id');
    L.set(prevLang); relabelMonths();
    function add(name, aoa, pctCols) {
      var ws = XLSX.utils.aoa_to_sheet(aoa);
      for (var r = 1; r < aoa.length; r++) for (var c = 0; c < aoa[r].length; c++) {
        var cell = ws[XLSX.utils.encode_cell({ r: r, c: c })];
        if (cell && cell.t === 'n') cell.z = (pctCols && pctCols(r, c)) ? '0.0%' : '#,##0';
      }
      ws['!cols'] = aoa[0].map(function (_, i) { return { wch: i === 0 ? 34 : 16 }; });
      XLSX.utils.book_append_sheet(wb, ws, name);
    }
    var ov = C.overview;
    var ovAoa = [['Metrik'].concat(C.labels),
      ['Penjualan valid (Rp)'].concat(ov.map(function (o) { return o.salesValid; })),
      ['SKU dianalisa'].concat(ov.map(function (o) { return o.skuCount; })),
      ['Slow movers'].concat(ov.map(function (o) { return o.slowMovers; })),
      ['Nilai sisa stok slow mover (Rp)'].concat(ov.map(function (o) { return o.slowStockValue; })),
      ['Toko di bawah target space'].concat(ov.map(function (o) { return o.storesBelow; })),
      ['Toko dinilai'].concat(ov.map(function (o) { return o.storesAssessed; })),
      ['Record dikecualikan'].concat(ov.map(function (o) { return o.excluded; }))];
    if (!hc) { ovAoa.push(['Margin total'].concat(ov.map(function (o) { return o.margin; }))); ovAoa.push(['Margin negatif dilaporkan'].concat(ov.map(function (o) { return o.marginExceptions; }))); }
    ovAoa.push([]); ovAoa.push(['Catatan tren']); notesId.forEach(function (t) { ovAoa.push([t]); });
    ovAoa.push([]); ovAoa.push(['Aturan', state.rules.version + ' (' + state.rules.effectiveDate + ')']);
    ovAoa.push(['File'].concat(state.months.map(function (m) { return m.fileName; })));
    add('Ringkasan Tren', ovAoa, function (r) { return ovAoa[r][0] === 'Margin total'; });
    var bAoa = [['Price band'].concat(C.labels.map(function (l) { return 'Share ' + l; })).concat(C.labels.map(function (l) { return 'Penjualan ' + l; })).concat(hc ? [] : C.labels.map(function (l) { return 'Margin ' + l; })).concat(['Δ share (poin)'])];
    C.bands.forEach(function (b) {
      bAoa.push([b.label].concat(b.cells.map(function (c) { return c ? c.share : null; })).concat(b.cells.map(function (c) { return c ? c.salesValue : null; }))
        .concat(hc ? [] : b.cells.map(function (c) { return c ? c.margin : null; })).concat([b.shareChange]));
    });
    var n = C.labels.length;
    add('Price Band', bAoa, function (r, c) { return (c >= 1 && c <= n) || (!hc && c > 2 * n && c <= 3 * n) || c === bAoa[0].length - 1; });
    var sAoa = [['Toko'].concat(C.labels.map(function (l) { return 'Penjualan/m² ' + l; })).concat(C.labels.map(function (l) { return 'Di bawah target ' + l; })).concat(['Bulan di bawah target', 'Berturut-turut s.d. bulan terakhir'])];
    C.stores.forEach(function (s) {
      sAoa.push([s.store].concat(s.cells.map(function (c) { return c ? c.perM2 : null; })).concat(s.cells.map(function (c) { return c && c.perM2 !== null ? (c.below ? 'Ya' : 'Tidak') : ''; })).concat([s.monthsBelow, s.streak]));
    });
    add('Toko', sAoa);
    var iAoa = [['Kode', 'Masalah'].concat(C.labels)];
    C.issues.filter(function (i) { return !(hc && i.code === 'MARGIN_EXCEPTION'); }).forEach(function (i) { iAoa.push([i.code, i.text].concat(i.counts)); });
    add('Data Issues', iAoa);
    XLSX.writeFile(wb, 'Trading Pack Ladies Fashion – Tren ' + C.labels[0] + ' sd ' + C.labels[C.labels.length - 1] + (hc ? ' (tanpa margin)' : '') + '.xlsx');
    toast(T('xlsxDone'));
  }

  // Drafted text the analyst can edit before export: opening summary, 3 insights, band notes (Template Ringkasan "Catatan")
  function resetDrafts() {
    state.insights = state.result.insights.slice();
    state.opening = state.result.opening.slice();
    state.bandNotes = Object.assign({}, state.result.bandNotes);
  }

  function audit(action, extra) {
    var log = lsGet('tradingPack.audit', []);
    log.push(Object.assign({ action: action }, state.run, { time: new Date().toISOString(), user: user() }, extra || {}));
    if (log.length > 500) log = log.slice(-500);
    lsSet('tradingPack.audit', log);
  }

  /* ---------- Results ---------- */
  var TABS = [['summary', 'doc'], ['bands', 'layers'], ['slow', 'turtle'], ['margin', 'percent'], ['space', 'store'], ['issues', 'alert'], ['detail', 'table'], ['rules', 'sliders'], ['audit', 'history']];

  function renderResults() {
    var R = state.result, run = state.run;
    var counts = { slow: R.slowMovers.length, margin: R.marginExceptions.length, space: R.storesBelow.length, issues: R.totals.rowsExcluded };
    $('resHead').innerHTML = '<div><h2>' + esc(run.periodLabel || run.period) + '</h2><div class="sub">' + esc(run.file) + ' · ' + esc(T('skuN', { n: F.num(R.totals.skuCount) })) + ' · ' + esc(T('storeN', { n: F.num(R.totals.storeCount) })) + ' · ' + esc(T('rulesV', { v: R.rules.version })) + '</div></div>' +
      '<div class="actions"><label class="switch" title="' + esc(T('hideCostTitle')) + '"><input type="checkbox" id="chkCost"' + (state.hideCost ? ' checked' : '') + '>' + esc(T('hideCost')) + '</label>' +
      '<button id="btnPrint">' + icon('printer') + esc(T('print')) + '</button><button class="primary" id="btnXlsx">' + icon('download') + esc(T('xlsx')) + '</button></div>';
    $('kpis').innerHTML = kpis();
    $('tabs').innerHTML = TABS.map(function (t) {
      var c = counts[t[0]] !== undefined ? '<span class="count' + (counts[t[0]] ? ' hot' : '') + '">' + counts[t[0]] + '</span>' : '';
      return '<button role="tab" data-t="' + t[0] + '" class="' + (state.tab === t[0] ? 'active' : '') + '">' + icon(t[1]) + esc(T('tab_' + t[0])) + c + '</button>';
    }).join('');
    Array.prototype.forEach.call($('tabs').querySelectorAll('button'), function (b) { b.onclick = function () { state.tab = b.getAttribute('data-t'); renderResults(); }; });
    Array.prototype.forEach.call($('kpis').querySelectorAll('[data-go]'), function (k) { k.onclick = function () { state.tab = k.getAttribute('data-go'); renderResults(); }; });
    $('btnPrint').onclick = function () { state.tab = 'summary'; renderResults(); audit('print'); setTimeout(function () { window.print(); }, 50); };
    $('btnXlsx').onclick = exportExcel;
    $('chkCost').onchange = function () { state.hideCost = this.checked; renderResults(); toast(T(state.hideCost ? 'costHidden' : 'costShown')); };
    var fn = { summary: renderSummary, bands: renderBands, slow: renderSlow, margin: renderMargin, space: renderSpace, issues: renderIssues, detail: renderDetail, rules: renderRules, audit: renderAudit }[state.tab];
    $('panels').innerHTML = '<div class="tab-panel" id="tab-' + state.tab + '">' + fn() + '</div>';
    $('card-results').classList.toggle('hide-cost', state.hideCost);
    bind[state.tab] && bind[state.tab]();
  }

  // head items: {t: text, n: numeric, cost: hidden with cost}
  function table(head, rows, opts) {
    opts = opts || {};
    if (!rows.length && opts.empty) return '<div class="empty">' + icon('check') + esc(opts.empty) + '</div>';
    return '<div class="tablewrap"><table><thead><tr>' + head.map(function (h) {
      return '<th class="' + (h.n ? 'n ' : '') + (h.cost ? 'cost' : '') + '">' + esc(h.t) + '</th>';
    }).join('') + '</tr></thead><tbody>' + rows.join('') + '</tbody></table></div>' + (opts.after || '');
  }
  // translated table heads: H(['key', 'n'], ...) → [{t, n, cost}]
  function H() { return Array.prototype.map.call(arguments, function (h) { h = [].concat(h); return { t: T(h[0]), n: h[1] === 'n' || h[1] === 'nc', cost: h[1] === 'nc' }; }); }
  function td(v, cls) { return '<td class="' + (cls || '') + '">' + v + '</td>'; }
  function explain(html) { return '<div class="explain">' + icon('info') + '<div>' + html + '</div></div>'; }
  function bar(x, color) { var p = Math.max(0, Math.min(1, x || 0)) * 100; return '<div class="bar"><span style="width:' + p.toFixed(1) + '%;background:' + color + '"></span></div>'; }
  function secH(key, count, vars) { return '<div class="sec-h">' + esc(T(key, vars)) + (count !== undefined ? ' <span class="count">' + count + '</span>' : '') + '</div>'; }

  function kpis() {
    var R = state.result, t = R.totals;
    var k = [
      ['t-info', 'money', F.rpShort(t.salesValid), 'validSales', 'bands'],
      ['t-good', 'box', F.num(t.skuCount), 'skuAnalysed', 'detail'],
      ['t-warn', 'turtle', F.num(R.slowMovers.length), 'slowMovers', 'slow'],
      ['t-accent', 'store', F.num(R.storesBelow.length) + ' / ' + F.num(R.stores.filter(function (s) { return s.perM2 !== null; }).length), 'storesBelow', 'space'],
      ['t-bad cost', 'percent', F.num(R.marginExceptions.length), 'negMargin', 'margin'],
      ['t-bad', 'alert', F.num(t.rowsExcluded), 'excludedRecords', 'issues']
    ];
    return k.map(function (x) { return '<div class="kpi click ' + x[0] + '" data-go="' + x[4] + '" title="' + esc(T('seeDetail')) + '"><span class="ki">' + icon(x[1]) + '</span><div><div class="v">' + x[2] + '</div><div class="l">' + esc(T(x[3])) + '</div></div></div>'; }).join('');
  }

  var SUMMARY_SLOW_MAX = 10, SUMMARY_STORE_MAX = 10;
  function rowsText(nos) { return (nos || []).join(', '); }

  // The one-page summary is the SOP deliverable: always in Bahasa Indonesia
  function renderSummary() {
    var R = state.result, r = R.rules, run = state.run;
    var hd = function (t, n, cost) { return { t: t, n: n, cost: cost }; };
    // Template Ringkasan (K08_Konteks_Master_dan_Template.xlsx): Rentang Harga | Penjualan (Rp) | Kontribusi | Jumlah SKU | Slow Mover | Margin Rata-rata | Catatan
    var bandRows = R.bands.map(function (b) {
      return '<tr>' + td(esc(b.label)) + td(F.rp(b.salesValue), 'n') + td(F.pct(b.share), 'n') + td(F.num(b.skuCount), 'n') + td(F.num(b.slowCount), 'n') + td(F.pct(b.margin), 'n cost') +
        td('<span class="ins-text note-text" contenteditable="true" data-note="' + esc(b.label) + '" title="' + esc(T('insEditTitle')) + '">' + esc(state.bandNotes[b.label] || '') + '</span>', 'wrap') + '</tr>';
    });
    var Tt = R.bandTotal;
    bandRows.push('<tr class="total">' + td('Total') + td(F.rp(Tt.salesValue), 'n') + td(F.pct(Tt.share), 'n') + td(F.num(Tt.skuCount), 'n') + td(F.num(Tt.slowCount), 'n') + td(F.pct(Tt.margin), 'n cost') + td('') + '</tr>');

    var slow = R.slowMovers.slice(0, SUMMARY_SLOW_MAX).map(function (s) {
      var d = s.description || s.subCategory;
      return '<tr>' + td(esc(s.sku) + (d ? ' <span style="color:#666">' + esc(d) + '</span>' : '')) + td(F.pct(s.sellThrough), 'n') + td(F.num(s.ageWeeks), 'n') + td(F.num(s.closingStock), 'n') + td(esc(rowsText(s.rowNos)), 'n') + '</tr>';
    });
    var stores = R.storesBelow.slice(0, SUMMARY_STORE_MAX).map(function (s) {
      return '<tr>' + td(esc(s.store)) + td(F.rp(s.perM2), 'n') + td(F.pct(s.index, 0), 'n') + td(F.rp(s.gapPerM2), 'n') + td(esc(s.rowNo), 'n') + '</tr>';
    });
    var exclByCode = {};
    R.excludedRows.forEach(function (x) { exclByCode[x.excludedCode] = (exclByCode[x.excludedCode] || 0) + 1; });
    var exclText = Object.keys(exclByCode).map(function (c) { return exclByCode[c] + ' × ' + E.ISSUE_TEXT[c].toLowerCase(); }).join('; ');

    var page =
      '<div class="page" id="summaryPage" lang="id">' +
      '<div class="ph"><div><h3>Ringkasan Trading Meeting – Ladies Fashion</h3>' +
      '<div class="meta">Periode: <strong>' + esc(run.periodLabel || run.period) + '</strong> · Dibuat ' + esc(new Date(run.time).toLocaleString('id-ID')) + ' oleh ' + esc(run.user) + '</div></div></div>' +
      '<div class="kp"><div><b>' + F.rpShort(R.totals.salesValid) + '</b><span>Penjualan valid</span></div><div><b>' + F.num(R.totals.skuCount) + '</b><span>SKU</span></div>' +
      '<div><b>' + F.num(R.slowMovers.length) + '</b><span>Slow mover</span></div><div><b>' + F.num(R.storesBelow.length) + ' / ' + F.num(R.totals.storeCount) + '</b><span>Toko di bawah target</span></div></div>' +
      '<h4>Ringkasan</h4><p class="opening">' + state.opening.map(function (t, i) {
        return '<span class="ins-text" contenteditable="true" data-o="' + i + '" title="' + esc(T('insEditTitle')) + '">' + esc(t) + '</span>';
      }).join(' ') + '</p>' +
      '<h4>3 Insight utama</h4><ol class="ins">' + state.insights.map(function (t, i) {
        return '<li><span class="ins-text" contenteditable="true" data-i="' + i + '" title="' + esc(T('insEditTitle')) + '">' + esc(t) + '</span></li>';
      }).join('') + '</ol>' +
      '<h4>Kontribusi per rentang harga</h4>' +
      table([hd('Rentang Harga'), hd('Penjualan (Rp)', 1), hd('Kontribusi', 1), hd('Jumlah SKU', 1), hd('Slow Mover', 1), hd('Margin Rata-rata', 1, 1), hd('Catatan')], bandRows) +
      '<div class="cols"><div>' +
      '<h4>Slow movers (' + R.slowMovers.length + ')</h4>' +
      (R.slowMovers.length ? table([hd('SKU'), hd('Sell-through', 1), hd('Umur (mg)', 1), hd('Sisa stok', 1), hd('Baris', 1)], slow) : '<div class="more">Tidak ada slow mover.</div>') +
      (R.slowMovers.length > SUMMARY_SLOW_MAX ? '<div class="more">+' + (R.slowMovers.length - SUMMARY_SLOW_MAX) + ' SKU lainnya – lihat lampiran Excel.</div>' : '') +
      (R.newSkus.length ? '<div class="more">' + R.newSkus.length + ' SKU baru (umur ≤ ' + r.slowMinAgeWeeks + ' minggu) belum dinilai.</div>' : '') +
      '</div><div>' +
      '<h4>Toko untuk evaluasi space (' + R.storesBelow.length + ')</h4>' +
      (R.storesBelow.length ? table([hd('Toko'), hd('Penjualan/m²', 1), hd('% target', 1), hd('Gap/m²', 1), hd('Baris', 1)], stores) : '<div class="more">Semua toko mencapai target.</div>') +
      (R.storesBelow.length > SUMMARY_STORE_MAX ? '<div class="more">+' + (R.storesBelow.length - SUMMARY_STORE_MAX) + ' toko lainnya – lihat lampiran Excel.</div>' : '') +
      '</div></div>' +
      '<h4>Catatan data</h4><div class="more" style="font-size:10px;color:#333">' +
      (R.totals.rowsExcluded ? F.num(R.totals.rowsExcluded) + ' record dikecualikan dari semua analisa (' + esc(exclText) + '), penjualan ' + F.rp(R.totals.salesExcluded) + '.' : 'Tidak ada record yang dikecualikan.') +
      (R.totals.totalRowsIgnored ? ' ' + R.totals.totalRowsIgnored + ' baris TOTAL di file diabaikan.' : '') +
      (R.spaceSheet ? ' Produktivitas ruang memakai luas dan penjualan toko dari sheet “' + esc(R.spaceSheet) + '”.' : '') +
      '<span class="cost"> ' + (R.marginExceptions.length ? R.marginExceptions.length + ' SKU margin negatif di luar batas SOP: ' + R.marginExceptions.slice(0, 6).map(function (s) { return esc(s.sku) + ' ' + F.pct(s.margin) + (s.clearance ? ' (Clearance)' : ''); }).join(', ') + (R.marginExceptions.length > 6 ? ', …' : '') + '.' : 'Tidak ada margin negatif di luar batas SOP.') + '</span>' +
      '</div>' +
      '<div class="foot">Aturan SOP K08 versi ' + esc(r.version) + ' (' + esc(r.effectiveDate) + '): band dari ' + (r.bandBasis === 'realised' ? 'harga jual realisasi (penjualan ÷ qty)' : 'Harga Jual') + ', bukan label sistem; sell-through = qty terjual ÷ (stok awal + penerimaan); slow mover = sell-through &lt; ' + F.pct(r.slowSellThrough, 0) +
      ' dan umur &gt; ' + r.slowMinAgeWeeks + ' minggu (BR-3); sell-through &gt; ' + F.pct(r.invalidSellThrough, 0) + ' = data tidak valid (BR-4); margin = (harga jual − HPP) ÷ harga jual, Clearance boleh hingga ' + F.pct(r.clearanceMarginFloor, 0) + ' (BR-5/6); target space ' + F.rp(r.spaceTarget) + '/m²/bulan (BR-7). ' +
      'Margin Rata-rata = tertimbang qty terjual. Baris = nomor baris di sheet sumber (slow mover: ' + esc(run.sheet) + (R.spaceSheet ? '; toko: ' + esc(R.spaceSheet) : '') + '). ' +
      'Sumber: ' + esc(run.file) + ' · kategori ' + esc(run.category) + ' · input #' + esc(run.inputHash) + '</div>' +
      '</div>';

    var note = T('packNote');
    return '<div class="toolbar noprint"><span class="muted small">' + icon('pen') + ' ' + esc(T('editHint')) + '</span>' +
      '<button class="ghost" id="btnResetIns">' + icon('refresh') + esc(T('resetIns')) + '</button></div>' +
      (note ? '<div class="explain noprint">' + icon('info') + '<div>' + esc(note) + '</div></div>' : '') +
      '<div class="paper-wrap">' + page + '</div>';
  }

  function renderBands() {
    var R = state.result;
    var rows = R.bands.map(function (b, i) {
      return '<tr class="click" data-band="' + esc(b.label) + '" title="' + esc(T('clickSku')) + '">' + td('<i class="sw" style="background:' + BAND_COLORS[i % 8] + '"></i><b>' + esc(b.label) + '</b>') + td(F.rp(b.min), 'n') + td(b.max === null ? '–' : F.rp(b.max), 'n') + td(F.num(b.skuCount), 'n') + td(F.rp(b.salesValue), 'n') +
        td(F.pct(b.share) + bar(b.share, BAND_COLORS[i % 8]), 'n') + td(F.num(b.qtySold), 'n') + td(F.num(b.slowCount), 'n') + td(F.pct(b.margin), 'n cost') + '</tr>';
    });
    var Tt = R.bandTotal;
    rows.push('<tr class="total">' + td(esc(T('total'))) + td('') + td('') + td(F.num(Tt.skuCount), 'n') + td(F.rp(Tt.salesValue), 'n') + td(F.pct(Tt.share), 'n') + td(F.num(Tt.qtySold), 'n') + td(F.num(Tt.slowCount), 'n') + td(F.pct(Tt.margin), 'n cost') + '</tr>');
    return explain(T('bandsExplain', { basis: esc(T(R.rules.bandBasis === 'realised' ? 'basisRealised' : 'basisSelling')) })) +
      table(H('band', ['fromIncl', 'n'], ['toExcl', 'n'], ['f_sku', 'n'], ['sales', 'n'], ['share', 'n'], ['qtySold', 'n'], ['slowMovers', 'n'], ['margin', 'nc']), rows);
  }

  function srcCell(nos, rule) { return td('<span class="pill grey">' + esc(rowsText(nos)) + '</span>', 'n') + td('<code>' + esc(rule) + '</code>'); }
  function skuRow(rule) {
    return function (s) {
      return '<tr>' + td('<b>' + esc(s.sku) + '</b>') + td(esc(s.description || s.subCategory)) + td(esc(s.band)) + td(F.rp(s.bandPrice), 'n') + td(F.num(s.qtySold), 'n') + td(F.num(s.available), 'n') +
        td(F.pct(s.sellThrough) + bar(s.sellThrough, s.sellThrough < state.rules.slowSellThrough ? 'var(--bad)' : 'var(--good)'), 'n') + td(F.num(s.ageWeeks), 'n') + td(F.num(s.closingStock), 'n') + td(F.rp(s.stockValueAtPrice), 'n') +
        td(s.clearance ? '<span class="pill warn">' + esc(T('clearance')) + '</span>' : '') + srcCell(s.rowNos, rule) + '</tr>';
    };
  }
  function skuHead() { return H('f_sku', 'desc', 'band', ['price', 'n'], ['qtySold', 'n'], ['avail', 'n'], ['st', 'n'], ['ageWk', 'n'], ['closing', 'n'], ['stockVal', 'n'], 'status', ['srcRow', 'n'], 'rule'); }

  function renderSlow() {
    var R = state.result, r = R.rules;
    return explain(T('slowExplain', { st: F.pct(r.slowSellThrough, 0), w: r.slowMinAgeWeeks }) + ' ' + esc(T('srcExplain', { s: state.run.sheet }))) +
      secH('slowTitle', R.slowMovers.length) + table(skuHead(), R.slowMovers.map(skuRow('BR-2, BR-3')), { empty: T('noSlow') }) +
      secH('newTitle', R.newSkus.length, { w: r.slowMinAgeWeeks }) + table(skuHead(), R.newSkus.map(skuRow('BR-3')), { empty: T('noNew') }) +
      (R.unknownAge.length ? secH('unknownTitle', R.unknownAge.length) + table(skuHead(), R.unknownAge.map(skuRow('BR-3'))) : '');
  }

  function renderMargin() {
    var R = state.result, r = R.rules;
    if (state.hideCost) return '<div class="empty">' + icon('eyeoff') + esc(T('costHiddenMsg')) + '</div>';
    var rows = function (list) {
      return list.map(function (s) {
        return '<tr>' + td('<b>' + esc(s.sku) + '</b>') + td(esc(s.description || s.subCategory)) + td(esc(s.band)) + td(F.rp(s.bandPrice), 'n') + td(F.rp(s.hpp), 'n') + td('<b>' + F.pct(s.margin) + '</b>', 'n') + td(s.clearance ? '<span class="pill warn">' + esc(T('clearance')) + '</span>' : '') +
          td(s.marginException ? '<span class="pill bad">' + esc(T('report')) + '</span>' : (s.margin !== null && s.margin < 0 ? '<span class="pill grey">' + esc(T('withinClr')) + '</span>' : '')) + td(F.num(s.qtySold), 'n') + td(F.rp(s.salesValue), 'n') +
          srcCell(s.rowNos, 'BR-5, BR-6') + '</tr>';
      });
    };
    var head = H('f_sku', 'desc', 'band', ['price', 'n'], ['hpp', 'n'], ['margin', 'n'], 'clearance', 'action', ['qtySold', 'n'], ['sales', 'n'], ['srcRow', 'n'], 'rule');
    var negative = R.skus.filter(function (s) { return s.margin !== null && s.margin < 0; }).sort(function (a, b) { return a.margin - b.margin; });
    return explain(T('marginExplain', { a: F.pct(r.nonClearanceMarginFloor, 0), b: F.pct(r.clearanceMarginFloor, 0) })) +
      secH('marginExcTitle', R.marginExceptions.length) + table(head, rows(R.marginExceptions), { empty: T('noMarginExc') }) +
      secH('allNegTitle', negative.length) + table(head, rows(negative), { empty: T('noNeg') });
  }

  function renderSpace() {
    var R = state.result;
    var rows = R.stores.slice().sort(function (a, b) { return (a.perM2 === null) - (b.perM2 === null) || (a.perM2 || 0) - (b.perM2 || 0); }).map(function (s) {
      var flag = s.perM2 === null ? '<span class="pill grey">' + esc(T('flagNoArea')) + '</span>' : s.below ? '<span class="pill bad">' + esc(T('flagBelow')) + '</span>' : '<span class="pill good">' + esc(T('flagOk')) + '</span>';
      return '<tr' + (R.hasStoreRows ? ' class="click" data-store="' + esc(s.store) + '"' : '') + '>' + td('<b>' + esc(s.store) + '</b>') + td(F.rp(s.salesValue), 'n') + td(s.area === null ? '–' : F.num(s.area), 'n') + td(F.rp(s.perM2), 'n') +
        td(F.pct(s.index, 0) + bar(s.index, s.below ? 'var(--bad)' : 'var(--good)'), 'n') + td(s.below ? F.rp(s.gapPerM2) : '–', 'n') + td(s.below ? F.rp(s.shortfall) : '–', 'n') + td(flag) +
        srcCell(s.rowNo ? [s.rowNo] : [], 'BR-7') + '</tr>';
    });
    var src = R.stores.some(function (s) { return s.salesSource === 'table'; }) ? T('srcTable', { s: esc(R.spaceSheet) }) : T('srcRows');
    return explain(T('spaceExplain', { t: F.rp(R.rules.spaceTarget), src: src }) + (R.hasStoreRows ? T('clickStore') : '')) +
      table(H('store', ['sales', 'n'], ['area', 'n'], ['perM2', 'n'], ['pctTarget', 'n'], ['gap', 'n'], ['shortfall', 'n'], 'status', ['srcRow', 'n'], 'rule'), rows);
  }

  function renderIssues() {
    var R = state.result;
    var ex = R.issues.filter(function (i) { return i.excluded; });
    var other = R.issues.filter(function (i) { return !i.excluded && (i.code !== 'MARGIN_EXCEPTION' || !state.hideCost); });
    var exRows = R.excludedRows.map(function (x) {
      return '<tr>' + td(esc(x.rowNo), 'n') + td('<b>' + esc(x.sku) + '</b>') + td(esc(x.store)) + td('<span class="pill bad">' + esc(x.excludedCode) + '</span>') + td(esc(L.issue(x.excludedCode, E.ISSUE_TEXT[x.excludedCode]))) +
        td(F.num(x.qtySold), 'n') + td(F.num(x.openingStock), 'n') + td(F.num(x.receipts), 'n') + td(x.available > 0 ? F.pct(x.qtySold / x.available) : '–', 'n') + td(F.rp(x.salesValue), 'n') + '</tr>';
    });
    var oRows = other.map(function (i) {
      return '<tr>' + td('<span class="pill ' + (i.code === 'MARGIN_EXCEPTION' ? 'bad' : 'warn') + '">' + esc(i.code) + '</span>') + td(esc(i.sku)) + td(esc(i.store)) + td(esc(L.issue(i.code, i.text))) + td(esc(i.detail)) + '</tr>';
    });
    return explain(esc(T('issuesExplain'))) +
      secH('exclTitle', ex.length) +
      table(H(['row', 'n'], 'f_sku', 'store', 'code', 'reason', ['qtySold', 'n'], ['opening', 'n'], ['receipts', 'n'], ['st', 'n'], ['sales', 'n']), exRows, { empty: T('noExcl') }) +
      secH('warnTitle', other.length) +
      table(H('code', 'f_sku', 'store', 'issue', 'detailCol'), oRows, { empty: T('noWarn') });
  }

  var DETAIL_MAX = 1000;
  function renderDetail() {
    var R = state.result, f = state.detailFilter;
    var statusBySku = {}; R.skus.forEach(function (s) { statusBySku[s.sku] = s; });
    var list = R.rows.filter(function (r) {
      var s = statusBySku[r.sku];
      return (!f.band || r.band === f.band) && (!f.store || r.store === f.store) &&
        (!f.status || (f.status === 'margin' ? s.marginException : s.status === f.status));
    });
    var opt = function (vals, sel) { return '<option value="">' + esc(T('all')) + '</option>' + vals.map(function (v) { return '<option' + (v === sel ? ' selected' : '') + '>' + esc(v) + '</option>'; }).join(''); };
    var stores = R.hasStoreRows ? R.stores.map(function (s) { return s.store; }) : [];
    var statuses = [['slow', T('st_slow')], ['ok', T('st_ok')], ['new', T('stf_new')], ['unknownAge', T('st_unknownAge')], ['margin', T('stf_margin')]];
    var rows = list.slice(0, DETAIL_MAX).map(function (r) {
      var s = statusBySku[r.sku];
      return '<tr>' + td(esc(r.rowNo), 'n') + td('<b>' + esc(r.sku) + '</b>') + td(esc(r.description || r.subCategory)) + td(esc(r.store)) + td(esc(r.band)) + td(esc(r.systemLabel)) + td(F.rp(r.sellingPrice), 'n') + td(F.rp(r.hpp), 'n cost') + td(F.pct(r.margin), 'n cost') +
        td(F.num(r.qtySold), 'n') + td(F.num(r.openingStock), 'n') + td(F.num(r.receipts), 'n') + td(F.pct(r.sellThrough), 'n') + td(F.num(r.ageWeeks), 'n') + td(r.clearance ? 'Y' : '') + td(F.rp(r.salesValue), 'n') +
        td('<span class="pill ' + (s.status === 'slow' ? 'warn' : s.status === 'ok' ? 'good' : 'grey') + '">' + esc(T('st_' + s.status)) + '</span>') + '</tr>';
    });
    return '<div class="toolbar">' +
      '<div class="field"><label>' + esc(T('band')) + '</label><select id="fBand">' + opt(R.bands.map(function (b) { return b.label; }), f.band) + '</select></div>' +
      (R.hasStoreRows ? '<div class="field"><label>' + esc(T('store')) + '</label><select id="fStore">' + opt(stores, f.store) + '</select></div>' : '') +
      '<div class="field"><label>' + esc(T('skuStatus')) + '</label><select id="fStatus"><option value="">' + esc(T('all')) + '</option>' + statuses.map(function (s) { return '<option value="' + s[0] + '"' + (s[0] === f.status ? ' selected' : '') + '>' + esc(s[1]) + '</option>'; }).join('') + '</select></div>' +
      '<span class="pill grey">' + esc(T('rowsN', { n: F.num(list.length) })) + (list.length > DETAIL_MAX ? esc(T('firstShown', { n: DETAIL_MAX })) : '') + '</span></div>' +
      table(H(['row', 'n'], 'f_sku', 'desc', 'store', 'band', 'sysLabel', ['price', 'n'], ['hpp', 'nc'], ['margin', 'nc'], ['qtySold', 'n'], ['opening', 'n'], ['receipts', 'n'], ['st', 'n'], ['age', 'n'], 'clr', ['sales', 'n'], 'skuStatus'), rows, { empty: T('noMatch') });
  }

  function renderRules() {
    var r = state.rules;
    var bandInputs = r.bands.map(function (b, i) {
      return '<tr>' + td('<input type="text" data-b="' + i + '" data-f="label" value="' + esc(b.label) + '">') +
        td('<input type="number" data-b="' + i + '" data-f="min" value="' + b.min + '">') +
        td(b.max === null ? '<span class="muted">' + esc(T('noUpper')) + '</span>' : '<input type="number" data-b="' + i + '" data-f="max" value="' + b.max + '">') + '</tr>';
    });
    var num = function (id, key, val, step) { return '<div class="field"><label>' + esc(T(key)) + '</label><input type="number" id="' + id + '" value="' + val + '" step="' + (step || 'any') + '"></div>'; };
    var hist = RuleStore.history().slice().reverse().map(function (h) {
      return '<tr>' + td('<b>' + esc(h.version) + '</b>') + td(esc(h.effectiveDate)) + td(esc(h.changedBy)) + td(esc(h.note)) + td(F.rp(h.spaceTarget), 'n') + td(F.pct(h.slowSellThrough, 0) + ' / ' + h.slowMinAgeWeeks + ' ' + esc(T('wk'))) + td(F.pct(h.clearanceMarginFloor, 0)) + td(esc(h.bandBasis)) + '</tr>';
    });
    return explain(esc(T('rulesExplain'))) +
      secH('bandsTitle') + table(H('label', 'fromInclRp', 'toExclRp'), bandInputs) +
      secH('limitsTitle') + '<div class="row">' +
      '<div class="field"><label>' + esc(T('basis')) + '</label><select id="rBasis"><option value="sellingPrice"' + (r.bandBasis === 'sellingPrice' ? ' selected' : '') + '>' + esc(T('basisOptSelling')) + '</option><option value="realised"' + (r.bandBasis === 'realised' ? ' selected' : '') + '>' + esc(T('basisOptRealised')) + '</option></select></div>' +
      num('rSlowST', 'rSlowST', r.slowSellThrough * 100) +
      num('rSlowAge', 'rSlowAge', r.slowMinAgeWeeks, 1) +
      num('rInvalid', 'rInvalid', r.invalidSellThrough * 100) +
      num('rNonClr', 'rNonClr', r.nonClearanceMarginFloor * 100) +
      num('rClr', 'rClr', r.clearanceMarginFloor * 100) +
      num('rSpace', 'rSpace', r.spaceTarget, 1) +
      '</div><div class="row" style="margin-top:12px"><div class="field" style="min-width:320px"><label>' + esc(T('reasonLbl')) + '</label><input type="text" id="rNote" placeholder="' + esc(T('reasonPh')) + '"></div>' +
      '<button class="primary" id="rSave">' + icon('check') + esc(T('save')) + '</button><button id="rReset">' + icon('refresh') + esc(T('resetSop')) + '</button><button id="rExport">' + icon('download') + esc(T('exportJson')) + '</button></div>' +
      '<div id="rMsg"></div>' + secH('historyTitle') +
      table(H('version', 'date', 'changedBy', 'note', ['spaceTarget', 'n'], 'slowMovers', 'clrFloor', 'basisCol'), hist);
  }

  function renderAudit() {
    var log = lsGet('tradingPack.audit', []).slice().reverse();
    return explain(esc(T('auditExplain'))) +
      table(H('time', 'actionCol', 'user', 'file', 'period', 'category', 'rules', 'input', ['row', 'n'], ['valid', 'n'], ['excludedCol', 'n']),
        log.map(function (a) {
          return '<tr>' + td(esc(new Date(a.time).toLocaleString(L.htmlLang() === 'zh-Hans' ? 'zh-CN' : L.get() === 'en' ? 'en-GB' : 'id-ID'))) + td('<span class="pill grey">' + esc(T('act_' + a.action)) + '</span>') + td(esc(a.user)) + td(esc(a.file)) + td(esc(a.periodLabel || a.period)) + td(esc(a.category)) + td(esc(a.ruleVersion)) + td('<code>' + esc(a.inputHash) + '</code>') + td(F.num(a.rows), 'n') + td(F.num(a.valid), 'n') + td(F.num(a.excluded), 'n') + '</tr>';
        }), { empty: T('noActivity') });
  }

  /* ---------- Tab event binding ---------- */
  var bind = {
    summary: function () {
      $('btnResetIns').onclick = function () { resetDrafts(); renderResults(); toast(T('insReset')); };
      Array.prototype.forEach.call(document.querySelectorAll('.ins-text'), function (el) {
        el.addEventListener('input', function () {
          var v = el.textContent.trim();
          if (el.hasAttribute('data-i')) state.insights[+el.getAttribute('data-i')] = v;
          else if (el.hasAttribute('data-o')) state.opening[+el.getAttribute('data-o')] = v;
          else if (el.hasAttribute('data-note')) state.bandNotes[el.getAttribute('data-note')] = v;
        });
      });
    },
    bands: function () { drill('band'); },
    space: function () { drill('store'); },
    detail: function () {
      $('fBand').onchange = function () { state.detailFilter.band = this.value; renderResults(); };
      if ($('fStore')) $('fStore').onchange = function () { state.detailFilter.store = this.value; renderResults(); };
      $('fStatus').onchange = function () { state.detailFilter.status = this.value; renderResults(); };
    },
    rules: function () {
      $('rSave').onclick = function () {
        var r = JSON.parse(JSON.stringify(state.rules));
        Array.prototype.forEach.call(document.querySelectorAll('[data-b]'), function (inp) {
          var i = +inp.getAttribute('data-b'), f = inp.getAttribute('data-f');
          r.bands[i][f] = f === 'label' ? inp.value.trim() : Number(inp.value);
        });
        r.bandBasis = $('rBasis').value;
        r.slowSellThrough = Number($('rSlowST').value) / 100;
        r.slowMinAgeWeeks = Number($('rSlowAge').value);
        r.invalidSellThrough = Number($('rInvalid').value) / 100;
        r.nonClearanceMarginFloor = Number($('rNonClr').value) / 100;
        r.clearanceMarginFloor = Number($('rClr').value) / 100;
        r.spaceTarget = Number($('rSpace').value);
        if (!$('rNote').value.trim()) { $('rMsg').innerHTML = '<div class="msg err"><div>' + esc(T('needReason')) + '</div></div>'; return; }
        var res = RuleStore.save(r, user(), $('rNote').value.trim());
        if (!res.ok) { $('rMsg').innerHTML = '<div class="msg err"><div>' + res.errors.map(esc).join('<br>') + '</div></div>'; return; }
        state.rules = res.rules; updateRuleBadge(); runAnalysis(); state.tab = 'rules'; renderResults();
        $('rMsg').innerHTML = '<div class="msg ok"><div>' + esc(T('savedMsg', { v: res.rules.version }) + (res.persisted ? '' : T('notPersisted'))) + '</div></div>';
        toast(T('savedToast', { v: res.rules.version }));
      };
      $('rReset').onclick = function () { var res = RuleStore.resetToDefault(user()); state.rules = res.rules; updateRuleBadge(); runAnalysis(); state.tab = 'rules'; renderResults(); toast(T('resetToast')); };
      $('rExport').onclick = function () { download('trading-rules.json', 'application/json', JSON.stringify(RuleStore.history(), null, 2)); toast(T('exportedToast')); };
    }
  };

  function drill(kind) {
    Array.prototype.forEach.call(document.querySelectorAll('tr[data-' + kind + ']'), function (tr) {
      tr.onclick = function () {
        state.detailFilter = { band: '', store: '', status: '' };
        state.detailFilter[kind] = tr.getAttribute('data-' + kind);
        state.tab = 'detail'; renderResults();
      };
    });
  }

  function download(name, type, content) {
    var a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([content], { type: type }));
    a.download = name; document.body.appendChild(a); a.click();
    setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
  }

  /* ---------- Excel export (FR-11) – part of the Indonesian meeting pack ---------- */
  var STATUS_ID = { slow: 'Slow mover', ok: 'OK', 'new': 'Baru', unknownAge: 'Umur tidak diketahui' };
  function exportExcel() {
    if (!window.XLSX) { info(esc(T('errXlsxOut')), 'err'); return; }
    var R = state.result, run = state.run, hc = state.hideCost;
    var wb = XLSX.utils.book_new();
    // cols: [header, getter, format, costOnly] ; format: 'rp' | 'pct' | 'num' | undefined
    function sheet(name, cols, rows, pre) {
      cols = cols.filter(function (c) { return !(hc && c[3]); });
      var aoa = (pre || []).concat([cols.map(function (c) { return c[0]; })]);
      rows.forEach(function (r) { aoa.push(cols.map(function (c) { var v = c[1](r); return v === undefined ? null : v; })); });
      var ws = XLSX.utils.aoa_to_sheet(aoa);
      var start = (pre || []).length + 1;
      cols.forEach(function (c, ci) {
        var z = c[2] === 'rp' ? '#,##0' : c[2] === 'pct' ? '0.0%' : c[2] === 'num' ? '#,##0' : null;
        if (!z) return;
        for (var ri = start; ri < aoa.length; ri++) {
          var cell = ws[XLSX.utils.encode_cell({ r: ri, c: ci })];
          if (cell && cell.t === 'n') cell.z = z;
        }
      });
      ws['!cols'] = cols.map(function (c) { return { wch: Math.max(10, Math.min(40, c[0].length + 4)) }; });
      XLSX.utils.book_append_sheet(wb, ws, name);
    }
    var pre = [['Ringkasan Trading Meeting – Ladies Fashion'], ['Periode', run.periodLabel || run.period], ['Aturan', run.ruleVersion + ' (' + run.ruleDate + ')'], ['Dibuat', new Date(run.time).toLocaleString('id-ID') + ' oleh ' + run.user], []];
    var summary = [['Ringkasan'], [state.opening.join(' ')], [], ['3 Insight utama']].concat(state.insights.map(function (t, i) { return [(i + 1) + '. ' + t]; })).concat([[]]);
    // Template Ringkasan layout (K08_Konteks_Master_dan_Template.xlsx)
    sheet('Ringkasan', [['Rentang Harga', function (b) { return b.label; }], ['Penjualan (Rp)', function (b) { return b.salesValue; }, 'rp'], ['Kontribusi', function (b) { return b.share; }, 'pct'], ['Jumlah SKU', function (b) { return b.skuCount; }, 'num'],
      ['Slow Mover', function (b) { return b.slowCount; }, 'num'], ['Margin Rata-rata', function (b) { return b.margin; }, 'pct', true], ['Catatan', function (b) { return b.label === 'Total' ? '' : (state.bandNotes[b.label] || ''); }]],
      R.bands.concat([R.bandTotal]), pre.concat(summary));
    var skuCols = [['SKU', function (s) { return s.sku; }], ['Deskripsi / sub-kategori', function (s) { return s.description || s.subCategory; }], ['Band', function (s) { return s.band; }], ['Harga (Rp)', function (s) { return s.bandPrice; }, 'rp'],
      ['HPP (Rp)', function (s) { return s.hpp; }, 'rp', true], ['Margin', function (s) { return s.margin; }, 'pct', true], ['Clearance', function (s) { return s.clearance ? 'Y' : 'N'; }],
      ['Umur (minggu)', function (s) { return s.ageWeeks; }, 'num'], ['Qty terjual', function (s) { return s.qtySold; }, 'num'], ['Stok awal + penerimaan', function (s) { return s.available; }, 'num'],
      ['Sell-through', function (s) { return s.sellThrough; }, 'pct'], ['Sisa stok', function (s) { return s.closingStock; }, 'num'], ['Nilai sisa stok @harga (Rp)', function (s) { return s.stockValueAtPrice; }, 'rp'], ['Penjualan (Rp)', function (s) { return s.salesValue; }, 'rp'], ['Status', function (s) { return STATUS_ID[s.status] || s.status; }],
      ['Baris sumber (' + run.sheet + ')', function (s) { return rowsText(s.rowNos); }]];
    var withRule = function (rule) { return skuCols.concat([['Aturan SOP', function () { return rule; }]]); };
    sheet('Slow Movers', withRule('BR-2, BR-3'), R.slowMovers);
    sheet('SKU Baru', withRule('BR-3'), R.newSkus);
    if (!hc) sheet('Margin Exceptions', withRule('BR-5, BR-6'), R.marginExceptions);
    sheet('Space', [['Toko', function (s) { return s.store; }], ['Baris sumber' + (R.spaceSheet ? ' (' + R.spaceSheet + ')' : ''), function (s) { return s.rowNo; }], ['Aturan SOP', function () { return 'BR-7'; }], ['Penjualan (Rp)', function (s) { return s.salesValue; }, 'rp'], ['Luas (m²)', function (s) { return s.area; }, 'num'], ['Penjualan/m² (Rp)', function (s) { return s.perM2; }, 'rp'], ['Target/m² (Rp)', function (s) { return s.target; }, 'rp'], ['% target', function (s) { return s.index; }, 'pct'], ['Gap/m² (Rp)', function (s) { return s.below ? s.gapPerM2 : null; }, 'rp'], ['Kekurangan penjualan (Rp)', function (s) { return s.below ? s.shortfall : null; }, 'rp'], ['Evaluasi space', function (s) { return s.perM2 === null ? 'Luas kosong' : s.below ? 'Ya' : 'Tidak'; }]],
      R.stores.slice().sort(function (a, b) { return (b.gapPerM2 || -Infinity) - (a.gapPerM2 || -Infinity); }));
    sheet('Data Issues', [['Kode', function (i) { return i.code; }], ['Dikecualikan', function (i) { return i.excluded ? 'Ya' : 'Tidak'; }], ['Baris', function (i) { return i.rowNo; }], ['SKU', function (i) { return i.sku; }], ['Toko', function (i) { return i.store; }], ['Masalah', function (i) { return i.text; }], ['Detail', function (i) { return i.detail; }]],
      R.issues.filter(function (i) { return !(hc && i.code === 'MARGIN_EXCEPTION'); }));
    sheet('SKU Detail', skuCols, R.skus);
    sheet('Row Detail', [['Baris', function (r) { return r.rowNo; }], ['SKU', function (r) { return r.sku; }], ['Toko', function (r) { return r.store; }], ['Band', function (r) { return r.band; }], ['Label sistem', function (r) { return r.systemLabel; }], ['Harga Jual', function (r) { return r.sellingPrice; }, 'rp'], ['HPP', function (r) { return r.hpp; }, 'rp', true],
      ['Qty terjual', function (r) { return r.qtySold; }, 'num'], ['Stok awal', function (r) { return r.openingStock; }, 'num'], ['Penerimaan', function (r) { return r.receipts; }, 'num'], ['Sell-through', function (r) { return r.sellThrough; }, 'pct'], ['Umur', function (r) { return r.ageWeeks; }, 'num'], ['Clearance', function (r) { return r.clearance ? 'Y' : 'N'; }], ['Penjualan', function (r) { return r.salesValue; }, 'rp'], ['Luas toko', function (r) { return r.floorArea; }, 'num']], R.rows);
    var ru = R.rules;
    var auditRows = [['Run ID', run.runId], ['Waktu', run.time], ['User', run.user], ['File', run.file], ['Sheet', run.sheet], ['Periode', run.period], ['Kategori', run.category], ['Input #', run.inputHash],
      ['Baris input', run.rows], ['Baris valid', run.valid], ['Baris dikecualikan', run.excluded], ['Versi aturan', ru.version + ' (' + ru.effectiveDate + ', ' + ru.changedBy + ')'],
      ['Band', ru.bands.map(function (b) { return b.label + ' [' + b.min + ', ' + (b.max === null ? '∞' : b.max) + ')'; }).join('; ')], ['Basis harga band', ru.bandBasis],
      ['Slow mover', 'sell-through < ' + ru.slowSellThrough + ' dan umur > ' + ru.slowMinAgeWeeks + ' minggu'], ['Tidak valid', 'sell-through > ' + ru.invalidSellThrough],
      ['Batas margin', 'non-Clearance < ' + ru.nonClearanceMarginFloor + '; Clearance < ' + ru.clearanceMarginFloor], ['Target space', ru.spaceTarget], ['HPP disembunyikan', hc ? 'Ya' : 'Tidak']];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Field', 'Nilai']].concat(auditRows)), 'Audit');
    var fname = 'Trading Pack Ladies Fashion ' + (run.periodLabel || run.period).replace(/[\\\/:*?"<>|]/g, '-') + (hc ? ' (tanpa HPP)' : '') + '.xlsx';
    XLSX.writeFile(wb, fname);
    audit('export-xlsx', { hideCost: hc });
    toast(T('xlsxDone'));
  }
})();
