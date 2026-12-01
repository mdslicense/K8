/* UI: import, mapping, results, one-page summary, exports, rules, audit. */
(function () {
  'use strict';
  var E = window.TradingEngine, F = E.fmt;
  var $ = function (id) { return document.getElementById(id); };
  var esc = function (s) { return String(s === null || s === undefined ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); };

  var state = {
    fileName: '', sheets: {}, mainSheet: '', storeSheet: '', storeMap: {}, mapping: {},
    rules: RuleStore.current(), result: null, insights: [], hideCost: false,
    tab: 'summary', detailFilter: { band: '', store: '', status: '' }, run: null
  };

  /* ---------- storage helpers (best effort) ---------- */
  function lsGet(k, d) { try { var v = localStorage.getItem(k); return v ? JSON.parse(v) : d; } catch (e) { return d; } }
  function lsSet(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) { /* ignore */ } }

  $('userName').value = lsGet('tradingPack.user', '');
  $('userName').addEventListener('change', function () { lsSet('tradingPack.user', this.value.trim()); });
  function user() { return $('userName').value.trim() || 'unknown'; }
  function updateRuleBadge() { $('ruleBadge').textContent = 'Rules ' + state.rules.version + ' · ' + state.rules.effectiveDate; }
  updateRuleBadge();

  /* ---------- File loading ---------- */
  var drop = $('drop'), fileInput = $('file');
  drop.addEventListener('click', function () { fileInput.click(); });
  drop.addEventListener('dragover', function (e) { e.preventDefault(); drop.classList.add('over'); });
  drop.addEventListener('dragleave', function () { drop.classList.remove('over'); });
  drop.addEventListener('drop', function (e) { e.preventDefault(); drop.classList.remove('over'); loadFiles(e.dataTransfer.files); });
  fileInput.addEventListener('change', function () { loadFiles(this.files); this.value = ''; });

  function info(html, cls) { $('loadInfo').innerHTML = '<div class="msg ' + (cls || 'ok') + '">' + html + '</div>'; }

  function loadFiles(fileList) {
    var files = Array.prototype.slice.call(fileList || []);
    if (!files.length) return;
    info('Reading ' + files.length + ' file' + (files.length > 1 ? 's' : '') + '…', 'warn');
    Promise.all(files.map(readWorkbook)).then(function (books) {
      if (books.length === 1) { state.fileName = books[0].fileName; setSheets(books[0].sheets); }
      else compareFiles(books);
    }, function (err) { info(esc(err.message || String(err)), 'err'); });
  }

  // → Promise<{fileName, sheets: {name: {headers, rows}}}>
  function readWorkbook(file) {
    return new Promise(function (resolve, reject) {
      var isCsv = /\.(csv|txt)$/i.test(file.name);
      var reader = new FileReader();
      reader.onerror = function () { reject(new Error('Could not read ' + file.name + '.')); };
      if (isCsv) {
        reader.onload = function () { resolve({ fileName: file.name, sheets: { CSV: tableFromArrays(parseCSV(String(reader.result))) } }); };
        reader.readAsText(file);
        return;
      }
      if (!window.XLSX) { reject(new Error('Excel support needs the SheetJS library, which loads from the internet and is not available right now. Save the sheet as CSV and load that instead.')); return; }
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
        } catch (e) { reject(new Error('Could not read ' + file.name + ': ' + e.message)); }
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
    var headers = aoa[h].map(function (x, k) { var s = x === null ? '' : String(x).trim(); return s || ('Column ' + (k + 1)); });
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

  function setSheets(sheets) {
    state.sheets = sheets;
    var names = Object.keys(sheets);
    if (!names.length) { info('No table found in the file.', 'err'); return; }
    var d = detectSheets(sheets);
    state.mainSheet = d.mainSheet; state.storeSheet = d.storeSheet; state.storeMap = d.storeMap;
    $('card-trend').classList.add('hidden');
    info('Loaded <strong>' + esc(state.fileName) + '</strong>: ' + names.map(function (n) { return esc(n) + ' (' + sheets[n].rows.length.toLocaleString('id-ID') + ' rows)'; }).join(', '));
    renderSheetRow();
    applyMainSheet();
  }

  function storeMapFrom(m) { return { store: m.store, floorArea: m.floorArea, salesValue: m.salesValue, category: m.category }; }

  function renderSheetRow() {
    var names = Object.keys(state.sheets);
    var opt = function (sel) { return names.map(function (n) { return '<option' + (n === sel ? ' selected' : '') + '>' + esc(n) + '</option>'; }).join(''); };
    var html = '';
    if (names.length > 1) {
      html += '<div class="field"><label>SKU data sheet</label><select id="mainSheetSel">' + opt(state.mainSheet) + '</select></div>';
      html += '<div class="field"><label>Store space sheet (floor area, store sales)</label><select id="storeSheetSel"><option value="">— none: use columns in SKU sheet —</option>' + opt(state.storeSheet) + '</select></div>';
      if (state.storeSheet) {
        var hs = state.sheets[state.storeSheet].headers;
        var o2 = function (sel) { return '<option value="">— not in sheet —</option>' + hs.map(function (h) { return '<option' + (h === sel ? ' selected' : '') + '>' + esc(h) + '</option>'; }).join(''); };
        [['ssStore', 'store', 'Store column'], ['ssArea', 'floorArea', 'Floor area (m²) column'], ['ssSales', 'salesValue', 'Store sales column (blank = sum of SKU rows)'], ['ssCat', 'category', 'Category column']].forEach(function (x) {
          html += '<div class="field"><label>' + x[2] + '</label><select id="' + x[0] + '" data-sk="' + x[1] + '">' + o2(state.storeMap[x[1]]) + '</select></div>';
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

  // "K08_S5_Data_Trading_Nov2026.xlsx" → {label: "November 2026", end: Date(2026-11-30)}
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

  function renderMapping() {
    var sh = state.sheets[state.mainSheet];
    $('mapGrid').innerHTML = E.FIELDS.map(function (f) {
      var opts = '<option value="">— not in file —</option>' + sh.headers.map(function (h) {
        return '<option' + (state.mapping[f.key] === h ? ' selected' : '') + '>' + esc(h) + '</option>';
      }).join('');
      return '<div class="m"><span class="' + (f.required ? 'req' : '') + '">' + esc(f.label) + '</span><select data-k="' + f.key + '">' + opts + '</select></div>';
    }).join('');
    Array.prototype.forEach.call($('mapGrid').querySelectorAll('select'), function (s) {
      s.onchange = function () { state.mapping[s.getAttribute('data-k')] = s.value || undefined; if (!s.value) delete state.mapping[s.getAttribute('data-k')]; renderFilters(); };
    });
    renderFilters();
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
      ? periods.map(function (p, i) { return '<option' + (i === periods.length - 1 ? ' selected' : '') + '>' + esc(p) + '</option>'; }).join('') + '<option value="__all">(all rows)</option>'
      : '<option value="__all">(whole file = one month)</option>';
    var cats = m.category ? distinct(m.category) : [];
    var lf = cats.filter(function (c) { return /ladies|wanita|women/i.test(c); })[0];
    $('catSel').innerHTML = '<option value="__all"' + (lf ? '' : ' selected') + '>(all rows)</option>' +
      cats.map(function (c) { return '<option' + (c === lf ? ' selected' : '') + '>' + esc(c) + '</option>'; }).join('');
    $('catSel').disabled = !cats.length;
    setPeriodDefaults();
    $('periodSel').onchange = setPeriodDefaults;
    var missingReq = E.FIELDS.filter(function (f) { return f.required && !m[f.key]; }).map(function (f) { return f.label; });
    var notes = [];
    if (missingReq.length) notes.push('<div class="msg err">Required columns not mapped: ' + esc(missingReq.join(', ')) + '</div>');
    if (!m.hpp) notes.push('<div class="msg warn">No HPP column: margin analysis will be skipped.</div>');
    if (!m.ageWeeks && !m.firstReceiptDate) notes.push('<div class="msg warn">No SKU age or first receipt date: slow movers cannot be assessed.</div>');
    if (!m.clearance) notes.push('<div class="msg warn">No Clearance column: all SKUs treated as non-Clearance.</div>');
    if (!m.floorArea && !state.storeSheet) notes.push('<div class="msg warn">No floor area: space productivity cannot be calculated.</div>');
    $('mapMsg').innerHTML = notes.join('');
    $('runBtn').disabled = missingReq.length > 0;
  }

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
  $('runBtn').addEventListener('click', runAnalysis);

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
    if (!records.length) return { error: 'No rows match the selected period / category.' };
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
    if (out.error) { $('mapMsg').innerHTML = '<div class="msg err">' + esc(out.error) + '</div>'; return; }
    state.result = out.result;
    state.insights = state.result.insights.slice();
    state.run = out.run;
    audit('run');
    state.tab = 'summary';
    $('card-results').classList.remove('hidden');
    renderResults();
    $('card-results').scrollIntoView({ behavior: 'smooth' });
  }

  /* ---------- Several files → month-on-month comparison ---------- */
  var MONTHS_SHORT = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];

  function compareFiles(books) {
    state.rules = RuleStore.current(); updateRuleBadge();
    var months = [], problems = [];
    books.forEach(function (b) {
      if (!Object.keys(b.sheets).length) { problems.push(b.fileName + ': no table found.'); return; }
      var d = detectSheets(b.sheets);
      var sh = b.sheets[d.mainSheet];
      var mapping = lsGet('tradingPack.mapping.' + headerSig(sh.headers), null) || E.autoMap(sh.headers);
      var missing = E.FIELDS.filter(function (f) { return f.required && !mapping[f.key]; }).map(function (f) { return f.label; });
      if (missing.length) { problems.push(b.fileName + ': required columns not recognised (' + missing.join(', ') + '). Load this file on its own to map them, then compare again.'); return; }
      var periods = [];
      if (mapping.period) sh.rows.forEach(function (r) { var v = cellStr(r[mapping.period]); if (v && periods.indexOf(v) < 0) periods.push(v); });
      if (periods.length > 1) { problems.push(b.fileName + ': contains ' + periods.length + ' periods (' + periods.join(', ') + '). Load it on its own and pick a period.'); return; }
      var p = periodFromFileName(b.fileName);
      if (!p && periods.length === 1) { var mm = /^(\d{4})[-\/]?(\d{1,2})/.exec(periods[0]); if (mm) p = { y: +mm[1], mo: +mm[2] }; }
      var ctx = {
        fileName: b.fileName, sheets: b.sheets, mainSheet: d.mainSheet, storeSheet: d.storeSheet, storeMap: d.storeMap, mapping: mapping,
        period: '__all', cat: '__all', asOf: p ? new Date(Date.UTC(p.y, p.mo, 0)) : new Date(),
        periodLabel: p ? MONTHS_ID[p.mo - 1] + ' ' + p.y : b.fileName
      };
      var out = computeRun(ctx, state.rules);
      if (out.error) { problems.push(b.fileName + ': ' + out.error); return; }
      months.push({
        label: p ? MONTHS_SHORT[p.mo - 1] + ' ' + p.y : b.fileName, sortKey: p ? p.y * 100 + p.mo : 999999,
        ctx: ctx, result: out.result, run: out.run, fileName: b.fileName
      });
    });
    months.sort(function (a, b) { return a.sortKey - b.sortKey || (a.fileName < b.fileName ? -1 : 1); });
    var seen = {};
    months.forEach(function (m) { if (seen[m.label]) problems.push('Two files for ' + m.label + ': ' + seen[m.label] + ' and ' + m.fileName + '. Both are shown; check which one is current.'); seen[m.label] = m.fileName; });
    if (months.some(function (m) { return m.sortKey === 999999; })) problems.push('No month found in some file names, so those files are placed last in upload order.');
    state.months = months; state.monthProblems = problems;
    state.compare = months.length ? E.compareMonths(months) : null;
    var log = lsGet('tradingPack.audit', []);
    months.forEach(function (m) { log.push(Object.assign({}, m.run, { action: 'compare', time: new Date().toISOString(), user: user() })); });
    lsSet('tradingPack.audit', log.slice(-500));
    info('Loaded ' + books.length + ' files for month-on-month comparison.' + (months.length < books.length ? ' ' + (books.length - months.length) + ' could not be analysed (see below).' : ''), months.length < books.length ? 'warn' : 'ok');
    $('sheetRow').innerHTML = '';
    $('card-map').classList.add('hidden');
    $('card-results').classList.add('hidden');
    $('card-trend').classList.remove('hidden');
    renderTrend();
    $('card-trend').scrollIntoView({ behavior: 'smooth' });
  }

  var BAND_COLORS = ['#2a78d6', '#eb6834', '#1baf7a', '#eda100', '#e87ba4', '#008300', '#6250d6', '#e34948'];

  function bandShareChart(C) {
    var W = 640, labelW = 78, barH = 24, gap = 12, top = 4;
    var plotW = W - labelW - 8;
    var H = top + C.labels.length * (barH + gap);
    var svg = '<svg viewBox="0 0 ' + W + ' ' + H + '" width="100%" role="img" aria-label="Kontribusi penjualan per price band per bulan" style="max-width:' + W + 'px;display:block">';
    C.labels.forEach(function (lab, mi) {
      var y = top + mi * (barH + gap), x = labelW;
      svg += '<text x="' + (labelW - 8) + '" y="' + (y + barH / 2 + 4) + '" text-anchor="end" font-size="12" fill="var(--ink)">' + esc(lab) + '</text>';
      C.bands.forEach(function (b, bi) {
        var c = b.cells[mi]; if (!c || !c.share) return;
        var w = c.share * plotW;
        svg += '<rect class="seg" x="' + (x + 1).toFixed(1) + '" y="' + y + '" width="' + Math.max(0, w - 2).toFixed(1) + '" height="' + barH + '" rx="2" fill="' + BAND_COLORS[bi % 8] + '" data-tip="' +
          esc(lab + ' · ' + b.label + ': ' + F.pct(c.share) + ' · ' + F.rp(c.salesValue)) + '"></rect>';
        if (w >= 44) svg += '<text x="' + (x + w / 2).toFixed(1) + '" y="' + (y + barH / 2 + 4) + '" text-anchor="middle" font-size="11" fill="' + (bi % 8 === 2 || bi % 8 === 3 ? '#0b0b0b' : '#fff') + '" pointer-events="none">' + F.pct(c.share, 0) + '</text>';
        x += w;
      });
    });
    svg += '</svg>';
    var legend = '<div class="legend">' + C.bands.map(function (b, bi) { return '<span><i style="background:' + BAND_COLORS[bi % 8] + '"></i>' + esc(b.label) + '</span>'; }).join('') + '</div>';
    return legend + '<div class="chartwrap">' + svg + '<div class="tip hidden" id="chartTip"></div></div>';
  }

  function trendNotes(C) {
    var notes = [], n = C.labels.length, first = C.labels[0], last = C.labels[n - 1];
    var moved = C.bands.filter(function (b) { return b.shareChange !== null; }).sort(function (a, b) { return Math.abs(b.shareChange) - Math.abs(a.shareChange); })[0];
    if (moved && n > 1) notes.push('Pergeseran band terbesar ' + first + ' → ' + last + ': ' + moved.label + ' ' + (moved.shareChange >= 0 ? 'naik ' : 'turun ') + F.pct(Math.abs(moved.shareChange)).replace('%', ' poin') +
      ' (' + F.pct(moved.cells[0].share) + ' → ' + F.pct(moved.cells[n - 1].share) + ').');
    var repeat = C.stores.filter(function (s) { return s.monthsBelow > 1; }).sort(function (a, b) { return b.monthsBelow - a.monthsBelow; });
    if (repeat.length) notes.push(repeat.length + ' toko di bawah target space lebih dari satu bulan: ' + repeat.map(function (s) { return s.store + ' (' + s.monthsBelow + '×)'; }).join(', ') + '.');
    else if (n > 1) notes.push('Tidak ada toko yang di bawah target space lebih dari satu bulan; toko di bawah target berganti setiap bulan.');
    var o = C.overview;
    notes.push('Slow mover per bulan: ' + o.map(function (x) { return x.label + ' ' + x.slowMovers; }).join(', ') + '; record dikecualikan: ' + o.map(function (x) { return x.label + ' ' + x.excluded; }).join(', ') + '.');
    return notes;
  }

  function renderTrend() {
    var C = state.compare, probs = state.monthProblems || [];
    var head = '<div class="toolbar noprint"><button class="primary" id="btnTrendXlsx">Export Excel</button><button id="btnTrendPrint">Print / Save as PDF</button>' +
      '<label class="small"><input type="checkbox" id="chkCostTrend"' + (state.hideCost ? ' checked' : '') + '> Hide margin</label></div>';
    var msgs = probs.map(function (p) { return '<div class="msg warn">' + esc(p) + '</div>'; }).join('');
    if (!C) { $('trendBody').innerHTML = msgs + '<div class="msg err">No file could be analysed.</div>'; return; }
    var cols = C.labels.map(function (l) { return { t: l, n: 1 }; });
    var files = '<div class="toolbar noprint">' + state.months.map(function (m, i) {
      return '<button data-open="' + i + '" title="' + esc(m.fileName) + '">Open ' + esc(m.label) + ' pack</button>';
    }).join('') + '</div>';

    var ov = C.overview;
    var ovRow = function (label, fn, cls) { return '<tr class="' + (cls || '') + '">' + td(esc(label)) + ov.map(function (o) { return td(fn(o), 'n'); }).join('') + '</tr>'; };
    var overview = table([{ t: '' }].concat(cols), [
      ovRow('Penjualan valid', function (o) { return F.rp(o.salesValid); }),
      ovRow('SKU dianalisa', function (o) { return F.num(o.skuCount); }),
      ovRow('Margin total', function (o) { return F.pct(o.margin); }, 'cost'),
      ovRow('Slow movers', function (o) { return F.num(o.slowMovers); }),
      ovRow('Nilai sisa stok slow mover', function (o) { return F.rp(o.slowStockValue); }),
      ovRow('Margin negatif dilaporkan', function (o) { return F.num(o.marginExceptions); }, 'cost'),
      ovRow('Toko di bawah target space', function (o) { return F.num(o.storesBelow) + ' / ' + F.num(o.storesAssessed); }),
      ovRow('Record dikecualikan', function (o) { return F.num(o.excluded); })
    ]);

    var pp = function (x) { return x === null ? '–' : (x > 0 ? '+' : x < 0 ? '−' : '') + (Math.abs(x) * 100).toFixed(1).replace('.', ',') + ' pp'; };
    var bandRows = C.bands.map(function (b, bi) {
      return '<tr>' + td('<i class="sw" style="background:' + BAND_COLORS[bi % 8] + '"></i>' + esc(b.label)) +
        b.cells.map(function (c) { return td(c ? F.pct(c.share) + '<div class="sub">' + F.rpShort(c.salesValue) + '</div>' : '–', 'n'); }).join('') +
        td(pp(b.shareChange), 'n') + '</tr>';
    });
    var marginRows = C.bands.map(function (b) {
      return '<tr>' + td(esc(b.label)) + b.cells.map(function (c) { return td(c ? F.pct(c.margin) : '–', 'n'); }).join('') + '</tr>';
    });

    var stores = C.stores.slice().sort(function (a, b) { return b.streak - a.streak || b.monthsBelow - a.monthsBelow || (a.store < b.store ? -1 : 1); });
    var storeRows = stores.map(function (s) {
      return '<tr>' + td(esc(s.store)) + s.cells.map(function (c) {
        if (!c || c.perM2 === null) return td('–', 'n');
        return td(F.rp(c.perM2) + (c.below ? ' <span class="pill bad">bawah</span>' : ''), 'n');
      }).join('') + td(F.num(s.monthsBelow) + ' / ' + C.labels.length, 'n') + td(s.streak ? s.streak + ' bln' : '–', 'n') + '</tr>';
    });

    var issueRows = C.issues.filter(function (i) { return !(state.hideCost && i.code === 'MARGIN_EXCEPTION'); }).map(function (i) {
      return '<tr>' + td('<span class="pill ' + (i.code === 'MARGIN_EXCEPTION' || i.code === 'ST_GT_100' || i.code.indexOf('DUPLICATE') === 0 ? 'bad' : 'warn') + '">' + esc(i.code) + '</span>') + td(esc(i.text)) +
        i.counts.map(function (n) { return td(n ? F.num(n) : '–', 'n'); }).join('') + '</tr>';
    });

    $('trendBody').innerHTML = head + msgs +
      '<h3 class="trend-h">Perbandingan bulanan – Ladies Fashion (' + esc(C.labels[0]) + (C.labels.length > 1 ? ' – ' + esc(C.labels[C.labels.length - 1]) : '') + ')</h3>' +
      '<p class="muted small">Semua bulan dihitung ulang dengan aturan ' + esc(state.rules.version) + ' (' + esc(state.rules.effectiveDate) + '), jadi angka antar bulan sebanding. Buka pack satu bulan untuk detail SKU dan ringkasan 1 halaman.</p>' + files +
      '<h4 class="trend-sub">Catatan tren</h4><ul class="notes">' + trendNotes(C).map(function (t) { return '<li>' + esc(t) + '</li>'; }).join('') + '</ul>' +
      '<h4 class="trend-sub">Ringkasan per bulan</h4>' + overview +
      '<h4 class="trend-sub">Kontribusi penjualan per price band</h4>' + bandShareChart(C) +
      table([{ t: 'Price band' }].concat(cols).concat([{ t: 'Δ ' + C.labels[0] + ' → ' + C.labels[C.labels.length - 1], n: 1 }]), bandRows) +
      '<div class="cost"><h4 class="trend-sub">Margin per price band</h4>' + table([{ t: 'Price band' }].concat(cols), marginRows) + '</div>' +
      '<h4 class="trend-sub">Produktivitas ruang per toko (penjualan/m², target ' + F.rp(state.rules.spaceTarget) + ')</h4>' +
      table([{ t: 'Toko' }].concat(cols).concat([{ t: 'Bulan di bawah target', n: 1 }, { t: 'Berturut-turut s.d. bulan terakhir', n: 1 }]), storeRows) +
      '<h4 class="trend-sub">Masalah data per bulan</h4>' + table([{ t: 'Kode' }, { t: 'Masalah' }].concat(cols), issueRows);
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
    $('loadInfo').innerHTML += '<div class="toolbar" style="margin-top:6px"><button id="backTrend">← Back to month comparison</button></div>';
    $('backTrend').onclick = function () {
      $('card-map').classList.add('hidden'); $('card-results').classList.add('hidden'); $('sheetRow').innerHTML = '';
      $('card-trend').classList.remove('hidden'); renderTrend(); $('card-trend').scrollIntoView({ behavior: 'smooth' });
    };
  }

  function exportTrendExcel() {
    if (!window.XLSX) { alert('Excel export needs the SheetJS library, which loads from the internet and is not available right now.'); return; }
    var C = state.compare, hc = state.hideCost, wb = XLSX.utils.book_new();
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
    ovAoa.push([]); ovAoa.push(['Catatan tren']); trendNotes(C).forEach(function (t) { ovAoa.push([t]); });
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
  }

  function audit(action, extra) {
    var log = lsGet('tradingPack.audit', []);
    log.push(Object.assign({ action: action }, state.run, { time: new Date().toISOString(), user: user() }, extra || {}));
    if (log.length > 500) log = log.slice(-500);
    lsSet('tradingPack.audit', log);
  }

  /* ---------- Results ---------- */
  var TABS = [
    ['summary', 'One-page summary'], ['bands', 'Price bands'], ['slow', 'Slow movers'], ['margin', 'Margin'],
    ['space', 'Space'], ['issues', 'Data issues'], ['detail', 'SKU detail'], ['rules', 'Rules'], ['audit', 'Audit log']
  ];

  function renderResults() {
    var R = state.result;
    var counts = { slow: R.slowMovers.length, margin: R.marginExceptions.length, space: R.storesBelow.length, issues: R.totals.rowsExcluded };
    $('tabs').innerHTML = TABS.map(function (t) {
      var c = counts[t[0]] !== undefined ? '<span class="count">' + counts[t[0]] + '</span>' : '';
      return '<button data-t="' + t[0] + '" class="' + (state.tab === t[0] ? 'active' : '') + '">' + t[1] + c + '</button>';
    }).join('');
    Array.prototype.forEach.call($('tabs').querySelectorAll('button'), function (b) { b.onclick = function () { state.tab = b.getAttribute('data-t'); renderResults(); }; });
    var fn = { summary: renderSummary, bands: renderBands, slow: renderSlow, margin: renderMargin, space: renderSpace, issues: renderIssues, detail: renderDetail, rules: renderRules, audit: renderAudit }[state.tab];
    $('panels').innerHTML = '<div class="tab-panel" id="tab-' + state.tab + '">' + fn() + '</div>';
    $('card-results').classList.toggle('hide-cost', state.hideCost);
    bind[state.tab] && bind[state.tab]();
  }

  function table(head, rows, opts) {
    opts = opts || {};
    return '<div class="tablewrap"><table><thead><tr>' + head.map(function (h) {
      return '<th class="' + (h.n ? 'n ' : '') + (h.cost ? 'cost' : '') + '">' + esc(h.t) + '</th>';
    }).join('') + '</tr></thead><tbody>' + rows.join('') + '</tbody></table></div>' + (opts.after || '');
  }
  function td(v, cls) { return '<td class="' + (cls || '') + '">' + v + '</td>'; }

  function kpis() {
    var R = state.result, t = R.totals;
    var k = [
      [F.rpShort(t.salesValid), 'Valid sales'], [F.num(t.skuCount), 'SKUs analysed'], [F.num(t.storeCount), 'Stores'],
      [F.num(R.slowMovers.length), 'Slow movers'], [F.num(R.storesBelow.length), 'Stores below space target'],
      [F.num(t.rowsExcluded), 'Records excluded']
    ];
    return '<div class="kpis">' + k.map(function (x) { return '<div class="kpi"><div class="v">' + x[0] + '</div><div class="l">' + x[1] + '</div></div>'; }).join('') + '</div>';
  }

  var SUMMARY_SLOW_MAX = 12, SUMMARY_STORE_MAX = 12;

  function renderSummary() {
    var R = state.result, r = R.rules, run = state.run;
    var bandRows = R.bands.map(function (b) {
      return '<tr>' + td(esc(b.label)) + td(F.rp(b.salesValue), 'n') + td(F.pct(b.share), 'n') + td(F.num(b.qtySold), 'n') + td(F.pct(b.margin), 'n cost') + td(F.num(b.skuCount), 'n') + '</tr>';
    });
    var T = R.bandTotal;
    bandRows.push('<tr class="total">' + td('Total') + td(F.rp(T.salesValue), 'n') + td(F.pct(T.share), 'n') + td(F.num(T.qtySold), 'n') + td(F.pct(T.margin), 'n cost') + td(F.num(T.skuCount), 'n') + '</tr>');

    var slow = R.slowMovers.slice(0, SUMMARY_SLOW_MAX).map(function (s) {
      var d = s.description || s.subCategory;
      return '<tr>' + td(esc(s.sku) + (d ? ' <span style="color:#666">' + esc(d) + '</span>' : '')) + td(F.pct(s.sellThrough), 'n') + td(F.num(s.ageWeeks), 'n') + td(F.num(s.closingStock), 'n') + '</tr>';
    });
    var stores = R.storesBelow.slice(0, SUMMARY_STORE_MAX).map(function (s) {
      return '<tr>' + td(esc(s.store)) + td(F.rp(s.perM2), 'n') + td(F.pct(s.index, 0), 'n') + td(F.rp(s.gapPerM2), 'n') + '</tr>';
    });
    var exclByCode = {};
    R.excludedRows.forEach(function (x) { exclByCode[x.excludedCode] = (exclByCode[x.excludedCode] || 0) + 1; });
    var exclText = Object.keys(exclByCode).map(function (c) { return exclByCode[c] + ' × ' + E.ISSUE_TEXT[c].toLowerCase(); }).join('; ');

    var page =
      '<div class="page" id="summaryPage">' +
      '<h3>Ringkasan Trading Meeting – Ladies Fashion</h3>' +
      '<div class="meta">Periode: <strong>' + esc(run.periodLabel || run.period) + '</strong> · ' + F.num(R.totals.skuCount) + ' SKU · ' + F.num(R.totals.storeCount) + ' toko · Penjualan valid ' + F.rp(R.totals.salesValid) +
      ' · Dibuat ' + esc(new Date(run.time).toLocaleString('id-ID')) + ' oleh ' + esc(run.user) + '</div>' +
      '<h4>3 Insight utama</h4><ol class="ins">' + state.insights.map(function (t, i) {
        return '<li><span class="ins-text" contenteditable="true" data-i="' + i + '">' + esc(t) + '</span></li>';
      }).join('') + '</ol>' +
      '<h4>Kontribusi per price band</h4>' +
      table([{ t: 'Price band' }, { t: 'Penjualan', n: 1 }, { t: '% kontribusi', n: 1 }, { t: 'Qty', n: 1 }, { t: 'Margin', n: 1, cost: 1 }, { t: 'SKU', n: 1 }], bandRows) +
      '<div class="cols"><div>' +
      '<h4>Slow movers (' + R.slowMovers.length + ')</h4>' +
      (R.slowMovers.length ? table([{ t: 'SKU' }, { t: 'Sell-through', n: 1 }, { t: 'Umur (mg)', n: 1 }, { t: 'Sisa stok', n: 1 }], slow) : '<div class="more">Tidak ada slow mover.</div>') +
      (R.slowMovers.length > SUMMARY_SLOW_MAX ? '<div class="more">+' + (R.slowMovers.length - SUMMARY_SLOW_MAX) + ' SKU lainnya – lihat lampiran Excel.</div>' : '') +
      (R.newSkus.length ? '<div class="more">' + R.newSkus.length + ' SKU baru (umur ≤ ' + r.slowMinAgeWeeks + ' minggu) belum dinilai.</div>' : '') +
      '</div><div>' +
      '<h4>Toko untuk evaluasi space (' + R.storesBelow.length + ')</h4>' +
      (R.storesBelow.length ? table([{ t: 'Toko' }, { t: 'Penjualan/m²', n: 1 }, { t: '% target', n: 1 }, { t: 'Gap/m²', n: 1 }], stores) : '<div class="more">Semua toko mencapai target.</div>') +
      (R.storesBelow.length > SUMMARY_STORE_MAX ? '<div class="more">+' + (R.storesBelow.length - SUMMARY_STORE_MAX) + ' toko lainnya – lihat lampiran Excel.</div>' : '') +
      '</div></div>' +
      '<h4>Catatan data</h4><div class="more" style="font-size:10px;color:#333">' +
      (R.totals.rowsExcluded ? F.num(R.totals.rowsExcluded) + ' record dikecualikan dari semua analisa (' + esc(exclText) + '), penjualan ' + F.rp(R.totals.salesExcluded) + '.' : 'Tidak ada record yang dikecualikan.') +
      (R.totals.totalRowsIgnored ? ' ' + R.totals.totalRowsIgnored + ' baris TOTAL di file diabaikan.' : '') +
      (R.spaceSheet ? ' Produktivitas ruang memakai luas dan penjualan toko dari sheet “' + esc(R.spaceSheet) + '”.' : '') +
      '<span class="cost"> ' + (R.marginExceptions.length ? R.marginExceptions.length + ' SKU margin negatif di luar batas SOP: ' + R.marginExceptions.slice(0, 6).map(function (s) { return esc(s.sku) + ' ' + F.pct(s.margin) + (s.clearance ? ' (Clearance)' : ''); }).join(', ') + (R.marginExceptions.length > 6 ? ', …' : '') + '.' : 'Tidak ada margin negatif di luar batas SOP.') + '</span>' +
      '</div>' +
      '<div class="foot">Aturan SOP K08 versi ' + esc(r.version) + ' (' + esc(r.effectiveDate) + '): band dari ' + (r.bandBasis === 'realised' ? 'harga jual realisasi (penjualan ÷ qty)' : 'Harga Jual') + ', bukan label sistem; sell-through = qty terjual ÷ (stok awal + penerimaan); slow mover = sell-through &lt; ' + F.pct(r.slowSellThrough, 0) +
      ' dan umur &gt; ' + r.slowMinAgeWeeks + ' minggu; sell-through &gt; ' + F.pct(r.invalidSellThrough, 0) + ' = data tidak valid; margin = (harga jual − HPP) ÷ harga jual, Clearance boleh hingga ' + F.pct(r.clearanceMarginFloor, 0) + '; target space ' + F.rp(r.spaceTarget) + '/m²/bulan. ' +
      'Sumber: ' + esc(run.file) + ' · kategori ' + esc(run.category) + ' · input #' + esc(run.inputHash) + '</div>' +
      '</div>';

    return '<div class="toolbar noprint">' +
      '<button class="primary" id="btnPrint">Print / Save as PDF</button>' +
      '<button id="btnXlsx">Export Excel</button>' +
      '<label class="small"><input type="checkbox" id="chkCost"' + (state.hideCost ? ' checked' : '') + '> Hide HPP &amp; margin (for wider sharing)</label>' +
      '<button id="btnResetIns">Reset insights to draft</button>' +
      '<span class="muted small">Click an insight to edit it before export.</span></div>' + page;
  }

  function renderBands() {
    var R = state.result;
    var rows = R.bands.map(function (b, i) {
      return '<tr class="click" data-band="' + esc(b.label) + '">' + td(esc(b.label)) + td(F.rp(b.min), 'n') + td(b.max === null ? '–' : F.rp(b.max), 'n') + td(F.num(b.skuCount), 'n') + td(F.rp(b.salesValue), 'n') + td(F.pct(b.share), 'n') + td(F.num(b.qtySold), 'n') + td(F.pct(b.margin), 'n cost') + '</tr>';
    });
    var T = R.bandTotal;
    rows.push('<tr class="total">' + td('Total') + td('') + td('') + td(F.num(T.skuCount), 'n') + td(F.rp(T.salesValue), 'n') + td(F.pct(T.share), 'n') + td(F.num(T.qtySold), 'n') + td(F.pct(T.margin), 'n cost') + '</tr>');
    return kpis() + '<p class="muted small">Band set from ' + (R.rules.bandBasis === 'realised' ? 'realised price (sales ÷ qty)' : 'the selling price (Harga Jual)') + '; lower bound inclusive, upper bound exclusive. Click a band to see its SKUs.</p>' +
      table([{ t: 'Band' }, { t: 'From (incl.)', n: 1 }, { t: 'To (excl.)', n: 1 }, { t: 'SKUs', n: 1 }, { t: 'Sales value', n: 1 }, { t: '% share', n: 1 }, { t: 'Qty sold', n: 1 }, { t: 'Margin', n: 1, cost: 1 }], rows);
  }

  function skuRow(s) {
    return '<tr>' + td(esc(s.sku)) + td(esc(s.description || s.subCategory)) + td(esc(s.band)) + td(F.rp(s.bandPrice), 'n') + td(F.num(s.qtySold), 'n') + td(F.num(s.available), 'n') +
      td(F.pct(s.sellThrough), 'n') + td(F.num(s.ageWeeks), 'n') + td(F.num(s.closingStock), 'n') + td(F.rp(s.stockValueAtPrice), 'n') + td(s.clearance ? 'Clearance' : '') + '</tr>';
  }
  var SKU_HEAD = [{ t: 'SKU' }, { t: 'Description' }, { t: 'Band' }, { t: 'Price', n: 1 }, { t: 'Qty sold', n: 1 }, { t: 'Open + receipts', n: 1 }, { t: 'Sell-through', n: 1 }, { t: 'Age (wks)', n: 1 }, { t: 'Closing stock', n: 1 }, { t: 'Stock value @ price', n: 1 }, { t: 'Status' }];

  function renderSlow() {
    var R = state.result, r = R.rules;
    return '<p class="muted small">Slow mover = sell-through &lt; ' + F.pct(r.slowSellThrough, 0) + ' and age &gt; ' + r.slowMinAgeWeeks + ' weeks (BR-3), sorted by remaining stock value. Sell-through is per SKU across all stores.</p>' +
      '<h2>Slow movers (' + R.slowMovers.length + ')</h2>' + table(SKU_HEAD, R.slowMovers.map(skuRow)) +
      '<h2 style="margin-top:18px">New, not assessed – age ≤ ' + r.slowMinAgeWeeks + ' weeks (' + R.newSkus.length + ')</h2>' + table(SKU_HEAD, R.newSkus.map(skuRow)) +
      (R.unknownAge.length ? '<h2 style="margin-top:18px">Age unknown – not assessed (' + R.unknownAge.length + ')</h2>' + table(SKU_HEAD, R.unknownAge.map(skuRow)) : '');
  }

  function renderMargin() {
    var R = state.result, r = R.rules;
    if (state.hideCost) return '<div class="msg warn">HPP and margin are hidden. Untick “Hide HPP &amp; margin” on the summary tab to view.</div>';
    var rows = function (list) {
      return list.map(function (s) {
        return '<tr>' + td(esc(s.sku)) + td(esc(s.description || s.subCategory)) + td(esc(s.band)) + td(F.rp(s.bandPrice), 'n') + td(F.rp(s.hpp), 'n') + td(F.pct(s.margin), 'n') + td(s.clearance ? '<span class="pill warn">Clearance</span>' : '') +
          td(s.marginException ? '<span class="pill bad">Report</span>' : (s.margin !== null && s.margin < 0 ? '<span class="pill grey">Within Clearance limit</span>' : '')) + td(F.num(s.qtySold), 'n') + td(F.rp(s.salesValue), 'n') + '</tr>';
      });
    };
    var head = [{ t: 'SKU' }, { t: 'Description' }, { t: 'Band' }, { t: 'Price', n: 1 }, { t: 'HPP', n: 1 }, { t: 'Margin', n: 1 }, { t: 'Clearance' }, { t: 'Flag' }, { t: 'Qty sold', n: 1 }, { t: 'Sales', n: 1 }];
    var negative = R.skus.filter(function (s) { return s.margin !== null && s.margin < 0; }).sort(function (a, b) { return a.margin - b.margin; });
    return '<p class="muted small">Margin = (selling price − HPP) ÷ selling price (BR-5). Reported: non-Clearance below ' + F.pct(r.nonClearanceMarginFloor, 0) + ', Clearance below ' + F.pct(r.clearanceMarginFloor, 0) + ' (BR-6).</p>' +
      '<h2>Margin exceptions to report (' + R.marginExceptions.length + ')</h2>' + table(head, rows(R.marginExceptions)) +
      '<h2 style="margin-top:18px">All negative-margin SKUs (' + negative.length + ')</h2>' + table(head, rows(negative));
  }

  function renderSpace() {
    var R = state.result;
    var rows = R.stores.slice().sort(function (a, b) { return (a.perM2 === null) - (b.perM2 === null) || (a.perM2 || 0) - (b.perM2 || 0); }).map(function (s) {
      var flag = s.perM2 === null ? '<span class="pill grey">No floor area</span>' : s.below ? '<span class="pill bad">Below target</span>' : '<span class="pill good">On target</span>';
      return '<tr' + (R.hasStoreRows ? ' class="click" data-store="' + esc(s.store) + '"' : '') + '>' + td(esc(s.store)) + td(F.rp(s.salesValue), 'n') + td(s.area === null ? '–' : F.num(s.area), 'n') + td(F.rp(s.perM2), 'n') + td(F.pct(s.index, 0), 'n') + td(s.below ? F.rp(s.gapPerM2) : '–', 'n') + td(s.below ? F.rp(s.shortfall) : '–', 'n') + td(flag) + '</tr>';
    });
    var src = R.stores.some(function (s) { return s.salesSource === 'table'; })
      ? 'Store sales and floor area from sheet “' + esc(R.spaceSheet) + '”.'
      : 'Store sales summed from valid SKU × store rows.';
    return '<p class="muted small">Monthly Ladies Fashion sales per m² vs target ' + F.rp(R.rules.spaceTarget) + ' (BR-7). ' + src + ' Gap/m² × floor area = sales shortfall.' + (R.hasStoreRows ? ' Click a store to see its SKUs.' : '') + '</p>' +
      table([{ t: 'Store' }, { t: 'Sales', n: 1 }, { t: 'Area m²', n: 1 }, { t: 'Sales / m²', n: 1 }, { t: '% of target', n: 1 }, { t: 'Gap / m²', n: 1 }, { t: 'Sales shortfall', n: 1 }, { t: 'Status' }], rows);
  }

  function renderIssues() {
    var R = state.result;
    var ex = R.issues.filter(function (i) { return i.excluded; });
    var other = R.issues.filter(function (i) { return !i.excluded && (i.code !== 'MARGIN_EXCEPTION' || !state.hideCost); });
    var exRows = R.excludedRows.map(function (x) {
      return '<tr>' + td(esc(x.rowNo), 'n') + td(esc(x.sku)) + td(esc(x.store)) + td('<span class="pill bad">' + esc(x.excludedCode) + '</span>') + td(esc(E.ISSUE_TEXT[x.excludedCode])) +
        td(F.num(x.qtySold), 'n') + td(F.num(x.openingStock), 'n') + td(F.num(x.receipts), 'n') + td(x.available > 0 ? F.pct(x.qtySold / x.available) : '–', 'n') + td(F.rp(x.salesValue), 'n') + '</tr>';
    });
    var oRows = other.map(function (i) {
      return '<tr>' + td('<span class="pill ' + (i.code === 'MARGIN_EXCEPTION' ? 'bad' : 'warn') + '">' + esc(i.code) + '</span>') + td(esc(i.sku)) + td(esc(i.store)) + td(esc(i.text)) + td(esc(i.detail)) + '</tr>';
    });
    return '<p class="muted small">For the data / BI owner. Excluded records are removed from every analysis (BR-4) and must be fixed at source before next month’s run.</p>' +
      '<h2>Excluded records (' + ex.length + ')</h2>' +
      table([{ t: 'Row', n: 1 }, { t: 'SKU' }, { t: 'Store' }, { t: 'Code' }, { t: 'Reason' }, { t: 'Qty sold', n: 1 }, { t: 'Opening', n: 1 }, { t: 'Receipts', n: 1 }, { t: 'Sell-through', n: 1 }, { t: 'Sales', n: 1 }], exRows) +
      '<h2 style="margin-top:18px">Warnings and exceptions (' + other.length + ')</h2>' +
      table([{ t: 'Code' }, { t: 'SKU' }, { t: 'Store' }, { t: 'Issue' }, { t: 'Detail' }], oRows);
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
    var opt = function (vals, sel) { return '<option value="">All</option>' + vals.map(function (v) { return '<option' + (v === sel ? ' selected' : '') + '>' + esc(v) + '</option>'; }).join(''); };
    var stores = R.hasStoreRows ? R.stores.map(function (s) { return s.store; }) : [];
    var statuses = [['slow', 'Slow mover'], ['ok', 'OK'], ['new', 'New, not assessed'], ['unknownAge', 'Age unknown'], ['margin', 'Margin exception']];
    var rows = list.slice(0, DETAIL_MAX).map(function (r) {
      var s = statusBySku[r.sku];
      return '<tr>' + td(esc(r.rowNo), 'n') + td(esc(r.sku)) + td(esc(r.description || r.subCategory)) + td(esc(r.store)) + td(esc(r.band)) + td(esc(r.systemLabel)) + td(F.rp(r.sellingPrice), 'n') + td(F.rp(r.hpp), 'n cost') + td(F.pct(r.margin), 'n cost') +
        td(F.num(r.qtySold), 'n') + td(F.num(r.openingStock), 'n') + td(F.num(r.receipts), 'n') + td(F.pct(r.sellThrough), 'n') + td(F.num(r.ageWeeks), 'n') + td(r.clearance ? 'Y' : '') + td(F.rp(r.salesValue), 'n') + td(esc(s.status)) + '</tr>';
    });
    return '<div class="toolbar">' +
      '<div class="field"><label>Band</label><select id="fBand">' + opt(R.bands.map(function (b) { return b.label; }), f.band) + '</select></div>' +
      (R.hasStoreRows ? '<div class="field"><label>Store</label><select id="fStore">' + opt(stores, f.store) + '</select></div>' : '') +
      '<div class="field"><label>SKU status</label><select id="fStatus"><option value="">All</option>' + statuses.map(function (s) { return '<option value="' + s[0] + '"' + (s[0] === f.status ? ' selected' : '') + '>' + s[1] + '</option>'; }).join('') + '</select></div>' +
      '<span class="muted small">' + F.num(list.length) + ' rows' + (list.length > DETAIL_MAX ? ' (first ' + DETAIL_MAX + ' shown; all rows in Excel export)' : '') + '</span></div>' +
      table([{ t: 'Row', n: 1 }, { t: 'SKU' }, { t: 'Description' }, { t: 'Store' }, { t: 'Band' }, { t: 'System label' }, { t: 'Price', n: 1 }, { t: 'HPP', n: 1, cost: 1 }, { t: 'Margin', n: 1, cost: 1 }, { t: 'Qty sold', n: 1 }, { t: 'Opening', n: 1 }, { t: 'Receipts', n: 1 }, { t: 'Sell-through', n: 1 }, { t: 'Age', n: 1 }, { t: 'Clr' }, { t: 'Sales', n: 1 }, { t: 'SKU status' }], rows);
  }

  function renderRules() {
    var r = state.rules;
    var bandInputs = r.bands.map(function (b, i) {
      return '<tr>' + td('<input type="text" data-b="' + i + '" data-f="label" value="' + esc(b.label) + '">') +
        td('<input type="number" data-b="' + i + '" data-f="min" value="' + b.min + '">') +
        td(b.max === null ? '<span class="muted">no upper bound</span>' : '<input type="number" data-b="' + i + '" data-f="max" value="' + b.max + '">') + '</tr>';
    });
    var num = function (id, label, val, step) { return '<div class="field"><label>' + label + '</label><input type="number" id="' + id + '" value="' + val + '" step="' + (step || 'any') + '"></div>'; };
    var hist = RuleStore.history().slice().reverse().map(function (h) {
      return '<tr>' + td(esc(h.version)) + td(esc(h.effectiveDate)) + td(esc(h.changedBy)) + td(esc(h.note)) + td(F.rp(h.spaceTarget), 'n') + td(F.pct(h.slowSellThrough, 0) + ' / ' + h.slowMinAgeWeeks + ' wk') + td(F.pct(h.clearanceMarginFloor, 0)) + td(esc(h.bandBasis)) + '</tr>';
    });
    return '<p class="muted small">Defaults are the SOP K08 rules. Saving creates a new dated version; each pack records the version it used (FR-12, FR-13). Rules are stored in this browser only – export them to share.</p>' +
      '<h2>Price bands (BR-1)</h2>' + table([{ t: 'Label' }, { t: 'From, inclusive (Rp)' }, { t: 'To, exclusive (Rp)' }], bandInputs) +
      '<div class="row" style="margin-top:12px">' +
      '<div class="field"><label>Band price basis</label><select id="rBasis"><option value="sellingPrice"' + (r.bandBasis === 'sellingPrice' ? ' selected' : '') + '>Selling price (Harga Jual)</option><option value="realised"' + (r.bandBasis === 'realised' ? ' selected' : '') + '>Realised (sales ÷ qty)</option></select></div>' +
      num('rSlowST', 'Slow mover: sell-through below (%)', r.slowSellThrough * 100) +
      num('rSlowAge', 'Slow mover: age above (weeks)', r.slowMinAgeWeeks, 1) +
      num('rInvalid', 'Invalid: sell-through above (%)', r.invalidSellThrough * 100) +
      num('rNonClr', 'Report non-Clearance margin below (%)', r.nonClearanceMarginFloor * 100) +
      num('rClr', 'Report Clearance margin below (%)', r.clearanceMarginFloor * 100) +
      num('rSpace', 'Space target (Rp / m² / month)', r.spaceTarget, 1) +
      '</div><div class="row" style="margin-top:12px"><div class="field" style="min-width:320px"><label>Reason for change</label><input type="text" id="rNote" placeholder="e.g. approved in trading meeting 5 Jan"></div>' +
      '<button class="primary" id="rSave">Save as new version &amp; re-run</button><button id="rReset">Reset to SOP default</button><button id="rExport">Export rules (JSON)</button></div>' +
      '<div id="rMsg"></div><h2 style="margin-top:18px">Version history</h2>' +
      table([{ t: 'Version' }, { t: 'Date' }, { t: 'Changed by' }, { t: 'Note' }, { t: 'Space target', n: 1 }, { t: 'Slow mover' }, { t: 'Clearance floor' }, { t: 'Band basis' }], hist);
  }

  function renderAudit() {
    var log = lsGet('tradingPack.audit', []).slice().reverse();
    return '<p class="muted small">Every run and export, stored in this browser (FR-13). Same input # and rule version ⇒ identical pack.</p>' +
      table([{ t: 'Time' }, { t: 'Action' }, { t: 'User' }, { t: 'File' }, { t: 'Period' }, { t: 'Category' }, { t: 'Rules' }, { t: 'Input #' }, { t: 'Rows', n: 1 }, { t: 'Valid', n: 1 }, { t: 'Excluded', n: 1 }],
        log.map(function (a) {
          return '<tr>' + td(esc(new Date(a.time).toLocaleString('id-ID'))) + td(esc(a.action)) + td(esc(a.user)) + td(esc(a.file)) + td(esc(a.periodLabel || a.period)) + td(esc(a.category)) + td(esc(a.ruleVersion)) + td(esc(a.inputHash)) + td(F.num(a.rows), 'n') + td(F.num(a.valid), 'n') + td(F.num(a.excluded), 'n') + '</tr>';
        }));
  }

  /* ---------- Tab event binding ---------- */
  var bind = {
    summary: function () {
      $('btnPrint').onclick = function () { audit('print'); window.print(); };
      $('btnXlsx').onclick = exportExcel;
      $('chkCost').onchange = function () { state.hideCost = this.checked; renderResults(); };
      $('btnResetIns').onclick = function () { state.insights = state.result.insights.slice(); renderResults(); };
      Array.prototype.forEach.call(document.querySelectorAll('.ins-text'), function (el) {
        el.addEventListener('input', function () { state.insights[+el.getAttribute('data-i')] = el.textContent.trim(); });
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
        if (!$('rNote').value.trim()) { $('rMsg').innerHTML = '<div class="msg err">Enter a reason for the change.</div>'; return; }
        var res = RuleStore.save(r, user(), $('rNote').value.trim());
        if (!res.ok) { $('rMsg').innerHTML = '<div class="msg err">' + res.errors.map(esc).join('<br>') + '</div>'; return; }
        state.rules = res.rules; updateRuleBadge(); runAnalysis(); state.tab = 'rules'; renderResults();
        $('rMsg').innerHTML = '<div class="msg ok">Saved ' + esc(res.rules.version) + ' and re-ran the analysis.' + (res.persisted ? '' : ' (Browser storage is off: this version is lost when the page closes.)') + '</div>';
      };
      $('rReset').onclick = function () { var res = RuleStore.resetToDefault(user()); state.rules = res.rules; updateRuleBadge(); runAnalysis(); state.tab = 'rules'; renderResults(); };
      $('rExport').onclick = function () { download('trading-rules.json', 'application/json', JSON.stringify(RuleStore.history(), null, 2)); };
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

  /* ---------- Excel export (FR-11) ---------- */
  function exportExcel() {
    if (!window.XLSX) { alert('Excel export needs the SheetJS library, which loads from the internet and is not available right now. Use Print / Save as PDF instead.'); return; }
    var R = state.result, run = state.run, hc = state.hideCost;
    var wb = XLSX.utils.book_new();
    // cols: [header, getter, format] ; format: 'rp' | 'pct' | 'num' | undefined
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
    var summary = [['3 Insight utama']].concat(state.insights.map(function (t, i) { return [(i + 1) + '. ' + t]; })).concat([[]]);
    sheet('Ringkasan', [['Price band', function (b) { return b.label; }], ['Penjualan (Rp)', function (b) { return b.salesValue; }, 'rp'], ['% kontribusi', function (b) { return b.share; }, 'pct'], ['Qty', function (b) { return b.qtySold; }, 'num'], ['Margin', function (b) { return b.margin; }, 'pct', true], ['SKU', function (b) { return b.skuCount; }, 'num']],
      R.bands.concat([R.bandTotal]), pre.concat(summary));
    var skuCols = [['SKU', function (s) { return s.sku; }], ['Deskripsi / sub-kategori', function (s) { return s.description || s.subCategory; }], ['Band', function (s) { return s.band; }], ['Harga (Rp)', function (s) { return s.bandPrice; }, 'rp'],
      ['HPP (Rp)', function (s) { return s.hpp; }, 'rp', true], ['Margin', function (s) { return s.margin; }, 'pct', true], ['Clearance', function (s) { return s.clearance ? 'Y' : 'N'; }],
      ['Umur (minggu)', function (s) { return s.ageWeeks; }, 'num'], ['Qty terjual', function (s) { return s.qtySold; }, 'num'], ['Stok awal + penerimaan', function (s) { return s.available; }, 'num'],
      ['Sell-through', function (s) { return s.sellThrough; }, 'pct'], ['Sisa stok', function (s) { return s.closingStock; }, 'num'], ['Nilai sisa stok @harga (Rp)', function (s) { return s.stockValueAtPrice; }, 'rp'], ['Penjualan (Rp)', function (s) { return s.salesValue; }, 'rp'], ['Status', function (s) { return s.status; }]];
    sheet('Slow Movers', skuCols, R.slowMovers);
    sheet('SKU Baru', skuCols, R.newSkus);
    if (!hc) sheet('Margin Exceptions', skuCols, R.marginExceptions);
    sheet('Space', [['Toko', function (s) { return s.store; }], ['Penjualan (Rp)', function (s) { return s.salesValue; }, 'rp'], ['Luas (m²)', function (s) { return s.area; }, 'num'], ['Penjualan/m² (Rp)', function (s) { return s.perM2; }, 'rp'], ['Target/m² (Rp)', function (s) { return s.target; }, 'rp'], ['% target', function (s) { return s.index; }, 'pct'], ['Gap/m² (Rp)', function (s) { return s.below ? s.gapPerM2 : null; }, 'rp'], ['Kekurangan penjualan (Rp)', function (s) { return s.below ? s.shortfall : null; }, 'rp'], ['Evaluasi space', function (s) { return s.perM2 === null ? 'Luas kosong' : s.below ? 'Ya' : 'Tidak'; }]],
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
  }
})();
