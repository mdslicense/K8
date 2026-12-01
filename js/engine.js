/* Calculation engine for the SOP K08 trading meeting pack.
 * Pure functions, no DOM: everything here is covered by tests.html.
 * Rule references (BR-x / FR-xx) point to the PRD. */
(function (root) {
  'use strict';

  /* ---------- Input fields (FR-01) ---------- */
  var FIELDS = [
    { key: 'sku', label: 'SKU', required: true, syn: ['sku', 'kodesku', 'skucode', 'itemcode', 'kodeitem', 'article', 'artikel', 'kodebarang', 'kodeartikel', 'barcode', 'plu'] },
    { key: 'description', label: 'Description', syn: ['description', 'deskripsi', 'namabarang', 'itemname', 'productname', 'namaproduk', 'nama', 'itemdescription'] },
    { key: 'subCategory', label: 'Sub-category', syn: ['subkategori', 'subcategory', 'subkat', 'subdept', 'kelas', 'class'] },
    { key: 'store', label: 'Store (blank = chain-level SKU data)', syn: ['store', 'toko', 'storecode', 'kodetoko', 'storename', 'namatoko', 'cabang', 'site', 'outlet', 'gerai'] },
    { key: 'period', label: 'Period / month', syn: ['period', 'periode', 'month', 'bulan', 'yearmonth', 'tahunbulan'] },
    { key: 'category', label: 'Category', syn: ['category', 'kategori', 'dept', 'department', 'departemen', 'divisi', 'division'] },
    { key: 'qtySold', label: 'Qty sold', required: true, syn: ['qtysold', 'qtyterjual', 'unitsold', 'unitssold', 'salesqty', 'qtysales', 'jumlahterjual', 'terjual', 'soldqty', 'qty'] },
    { key: 'salesValue', label: 'Sales value (Rp)', required: true, syn: ['salesvalue', 'nilaipenjualan', 'netsales', 'salesrp', 'penjualan', 'penjualanrp', 'omzet', 'omset', 'salesamount', 'sales'] },
    { key: 'sellingPrice', label: 'Selling price / Harga Jual (Rp)', required: true, syn: ['sellingprice', 'hargajual', 'retailprice', 'price', 'harga', 'hargajualrp'] },
    { key: 'hpp', label: 'HPP / COGS per unit (Rp)', syn: ['hpp', 'cogs', 'unitcost', 'costprice', 'hargapokok', 'hargapokokpenjualan', 'cost', 'hpprp'] },
    { key: 'openingStock', label: 'Opening stock', required: true, syn: ['openingstock', 'stokawal', 'stockawal', 'beginningstock', 'openstock', 'sohawal', 'saldoawal', 'opening'] },
    { key: 'receipts', label: 'Receipts', required: true, syn: ['receipts', 'receipt', 'penerimaan', 'received', 'receivedqty', 'grn', 'terima', 'qtyterima', 'barangmasuk'] },
    { key: 'ageWeeks', label: 'SKU age (weeks)', syn: ['ageweeks', 'skuage', 'umur', 'umurminggu', 'umursku', 'ageinweeks', 'weeksonfloor', 'age'] },
    { key: 'firstReceiptDate', label: 'First receipt date', syn: ['firstreceiptdate', 'firstreceipt', 'tanggalterimapertama', 'tglterimapertama', 'receiptdate', 'launchdate', 'tanggalmasuk'] },
    { key: 'clearance', label: 'Clearance status', syn: ['clearance', 'clearancestatus', 'statusclearance', 'isclearance', 'clearanceflag', 'cucigudang', 'status', 'statusbarang', 'statussku'] },
    { key: 'floorArea', label: 'Ladies Fashion floor area (m²)', syn: ['floorarea', 'luas', 'luasarea', 'luaslantai', 'area', 'm2', 'sqm', 'areasqm', 'floorm2', 'luasm2'] },
    { key: 'systemLabel', label: 'System price label (ignored)', syn: ['pricelabel', 'systemlabel', 'labelharga', 'labelrentangharga', 'rentangharga', 'pricerange', 'priceband', 'pricepoint', 'label'] }
  ];

  function normKey(s) { return String(s == null ? '' : s).toLowerCase().replace(/[^a-z0-9]/g, ''); }

  /* Guess a column for every field from the header names. Exact synonym match wins, then prefix match. */
  function autoMap(headers) {
    var map = {}, used = {};
    var nh = headers.map(normKey);
    FIELDS.forEach(function (f) {
      var syns = f.syn.map(normKey);
      var idx = -1;
      for (var s = 0; s < syns.length && idx < 0; s++) {
        for (var i = 0; i < nh.length; i++) if (!used[i] && nh[i] === syns[s]) { idx = i; break; }
      }
      for (var s2 = 0; s2 < syns.length && idx < 0; s2++) {
        if (syns[s2].length < 4) continue;
        for (var j = 0; j < nh.length; j++) if (!used[j] && nh[j].indexOf(syns[s2]) === 0) { idx = j; break; }
      }
      if (idx >= 0) { map[f.key] = headers[idx]; used[idx] = true; }
    });
    return map;
  }

  /* ---------- Parsing ---------- */
  // Accepts 150000, "150.000", "Rp 150.000", "1.234.567,89", "1,234,567.89", "12,5"
  function parseNum(v) {
    if (v === null || v === undefined) return null;
    if (typeof v === 'number') return isFinite(v) ? v : null;
    var s = String(v).trim();
    if (!s || s === '-') return null;
    var neg = false;
    if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1); }
    s = s.replace(/rp\.?/i, '').replace(/\s/g, '').replace(/%$/, '');
    if (s.charAt(0) === '-') { neg = !neg; s = s.slice(1); }
    if (!/^[0-9.,]+$/.test(s)) return null;
    var hasDot = s.indexOf('.') >= 0, hasComma = s.indexOf(',') >= 0;
    if (hasDot && hasComma) {
      if (s.lastIndexOf(',') > s.lastIndexOf('.')) s = s.replace(/\./g, '').replace(',', '.');
      else s = s.replace(/,/g, '');
    } else if (hasDot) {
      if (/^\d{1,3}(\.\d{3})+$/.test(s)) s = s.replace(/\./g, '');
    } else if (hasComma) {
      if (/^\d{1,3}(,\d{3})+$/.test(s)) s = s.replace(/,/g, '');
      else s = s.replace(',', '.');
    }
    var n = Number(s);
    if (!isFinite(n)) return null;
    return neg ? -n : n;
  }

  function parseBool(v) {
    if (v === null || v === undefined) return false;
    if (typeof v === 'boolean') return v;
    if (typeof v === 'number') return v !== 0;
    var s = String(v).trim().toLowerCase();
    return ['y', 'yes', 'ya', '1', 'true', 'clearance', 'clr', 'cuci gudang', 'x'].indexOf(s) >= 0;
  }

  // Date object, Excel serial, yyyy-mm-dd, dd/mm/yyyy or dd-mm-yyyy
  function parseDate(v) {
    if (v === null || v === undefined || v === '') return null;
    if (v instanceof Date) return isNaN(v.getTime()) ? null : v;
    if (typeof v === 'number') return new Date(Math.round((v - 25569) * 86400000));
    var s = String(v).trim(), m;
    if ((m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/))) return new Date(Date.UTC(+m[1], +m[2] - 1, +m[3]));
    if ((m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})$/))) return new Date(Date.UTC(+m[3], +m[2] - 1, +m[1]));
    return null;
  }

  function str(v) { return v === null || v === undefined ? '' : String(v).trim(); }
  var TOTAL_RE = /^(grand\s*)?total\b|^sub\s*-?\s*total\b|^jumlah\b|^total\s*keseluruhan/i;

  /* Store / space table (e.g. sheet "Ruang"): one row per store with floor area and, optionally, the
   * store's Ladies Fashion sales for the month. mapping uses the store, floorArea, salesValue and category keys. */
  function normalizeStores(rows, mapping) {
    var out = [];
    rows.forEach(function (r, i) {
      var store = str(mapping.store ? r[mapping.store] : '');
      if (!store || TOTAL_RE.test(store)) return;
      out.push({
        rowNo: r.__rowNo || (i + 2), store: store,
        category: str(mapping.category ? r[mapping.category] : ''),
        area: parseNum(mapping.floorArea ? r[mapping.floorArea] : null),
        sales: mapping.salesValue ? parseNum(r[mapping.salesValue]) : null
      });
    });
    return out;
  }

  /* Turn raw rows (objects keyed by header) into typed records.
   * opts.asOfDate (Date): used to derive age from first receipt date when age is not given.
   * opts.storeAreas ({store: m2}): floor area from a separate store sheet; overrides the row column. */
  function normalize(rows, mapping, opts) {
    opts = opts || {};
    var get = function (row, key) { var col = mapping[key]; return col ? row[col] : undefined; };
    var out = [];
    for (var i = 0; i < rows.length; i++) {
      var r = rows[i];
      var sku = str(get(r, 'sku'));
      if (!sku) continue; // blank lines
      if (TOTAL_RE.test(sku)) { // total / subtotal lines are not SKUs
        out.push({ rowNo: r.__rowNo || (i + 2), sku: sku, isTotalRow: true, salesValue: parseNum(get(r, 'salesValue')), qtySold: parseNum(get(r, 'qtySold')) });
        continue;
      }
      var age = parseNum(get(r, 'ageWeeks'));
      if (age === null && mapping.firstReceiptDate && opts.asOfDate) {
        var d = parseDate(get(r, 'firstReceiptDate'));
        if (d) age = Math.floor((opts.asOfDate.getTime() - d.getTime()) / (7 * 86400000));
      }
      var store = str(get(r, 'store'));
      var area = parseNum(get(r, 'floorArea'));
      if (opts.storeAreas && Object.prototype.hasOwnProperty.call(opts.storeAreas, store)) area = opts.storeAreas[store];
      out.push({
        rowNo: r.__rowNo || (i + 2),
        sku: sku,
        description: str(get(r, 'description')),
        subCategory: str(get(r, 'subCategory')),
        store: store,
        period: str(get(r, 'period')),
        category: str(get(r, 'category')),
        qtySold: parseNum(get(r, 'qtySold')),
        salesValue: parseNum(get(r, 'salesValue')),
        sellingPrice: parseNum(get(r, 'sellingPrice')),
        hpp: parseNum(get(r, 'hpp')),
        openingStock: parseNum(get(r, 'openingStock')),
        receipts: parseNum(get(r, 'receipts')),
        ageWeeks: age,
        clearance: parseBool(get(r, 'clearance')),
        floorArea: area,
        systemLabel: str(get(r, 'systemLabel'))
      });
    }
    return out;
  }

  /* ---------- Rules ---------- */
  // BR-1: lower bound inclusive, upper bound exclusive
  function priceBand(price, bands) {
    if (price === null || price === undefined || !isFinite(price) || price < 0) return null;
    for (var i = 0; i < bands.length; i++) {
      var b = bands[i];
      if (price >= b.min && (b.max === null || b.max === undefined || price < b.max)) return b.label;
    }
    return null;
  }

  // BR-2
  function sellThrough(qtySold, openingStock, receipts) {
    var denom = (openingStock || 0) + (receipts || 0);
    if (denom <= 0) return null;
    return qtySold / denom;
  }

  // BR-5
  function margin(price, hpp) {
    if (price === null || hpp === null || price === undefined || hpp === undefined || !(price > 0)) return null;
    return (price - hpp) / price;
  }

  // BR-3: returns 'slow' | 'ok' | 'new' | 'unknownAge'
  function moverStatus(st, ageWeeks, rules) {
    if (ageWeeks === null || ageWeeks === undefined) return 'unknownAge';
    if (!(ageWeeks > rules.slowMinAgeWeeks)) return 'new';
    return st < rules.slowSellThrough ? 'slow' : 'ok';
  }

  // BR-6: true when the margin must be reported
  function isMarginException(m, clearance, rules) {
    if (m === null || m === undefined) return false;
    return clearance ? m < rules.clearanceMarginFloor : m < rules.nonClearanceMarginFloor;
  }

  /* ---------- Run ---------- */
  var ISSUE_TEXT = {
    ST_GT_100: 'Sell-through > 100% (record tidak valid)',
    SOLD_NO_STOCK: 'Ada penjualan tetapi stok awal + penerimaan = 0',
    NO_STOCK: 'Stok awal + penerimaan = 0 (sell-through tidak dapat dihitung)',
    MISSING_FIELD: 'Field wajib kosong / tidak terbaca',
    NEGATIVE_VALUE: 'Nilai negatif pada qty / stok / harga',
    ZERO_PRICE: 'Harga jual 0',
    MISSING_HPP: 'HPP kosong – dikecualikan dari analisa margin saja',
    MISSING_AREA: 'Luas area toko kosong – dikecualikan dari analisa space saja',
    AREA_VARIES: 'Luas area toko berbeda antar baris – dipakai nilai pertama',
    AGE_MISSING: 'Umur SKU kosong – slow mover tidak dinilai',
    PRICE_VARIES: 'Harga jual SKU berbeda antar baris – band memakai harga rata-rata tertimbang',
    MARGIN_EXCEPTION: 'Margin negatif di luar batas SOP',
    DUPLICATE: 'Baris duplikat (isi sama persis dengan baris lain) – hanya satu yang dipakai',
    DUPLICATE_CONFLICT: 'SKU muncul lebih dari sekali dengan isi berbeda – semua baris dikecualikan, perlu konfirmasi',
    TOTAL_ROW: 'Baris total di file – diabaikan, bukan SKU',
    STORE_DUPLICATE: 'Toko muncul lebih dari sekali di data ruang – dipakai baris pertama'
  };

  // Fields that define a record's content, for duplicate detection (rowNo excluded)
  var SIG_FIELDS = ['sku', 'store', 'period', 'qtySold', 'salesValue', 'sellingPrice', 'hpp', 'openingStock', 'receipts', 'ageWeeks', 'clearance', 'floorArea'];
  function signature(r) { return JSON.stringify(SIG_FIELDS.map(function (k) { return r[k]; })); }

  function sum(arr, fn) { var s = 0; for (var i = 0; i < arr.length; i++) s += fn(arr[i]) || 0; return s; }
  function cmp(a, b) { return a < b ? -1 : a > b ? 1 : 0; }

  /* opts.storeTable: output of normalizeStores(); when given, space productivity uses its floor area and,
   * where present, its store sales (otherwise sales are summed from valid SKU × store rows). */
  function run(records, rules, opts) {
    opts = opts || {};
    var issues = [];
    var valid = [], excluded = [];
    function issue(code, rec, detail, excludedFlag) {
      issues.push({ code: code, text: ISSUE_TEXT[code], sku: rec ? rec.sku : '', store: rec ? rec.store : '',
        rowNo: rec ? rec.rowNo : '', detail: detail || '', excluded: !!excludedFlag });
    }

    /* 0. Data cleaning: total rows and duplicates */
    var totalRows = records.filter(function (r) { return r.isTotalRow; });
    records = records.filter(function (r) { return !r.isTotalRow; });
    var rawSales = sum(records, function (r) { return r.salesValue; });
    totalRows.forEach(function (t) {
      var d = 'Nilai di baris total ' + fmtRp(t.salesValue) + '; jumlah semua baris SKU di file ' + fmtRp(rawSales) +
        (t.salesValue !== null && Math.round(t.salesValue) !== Math.round(rawSales) ? ' – TIDAK SAMA' : ' – sama');
      issue('TOTAL_ROW', t, d, false);
    });
    var groups = {}, order = [];
    records.forEach(function (r) {
      var k = r.sku + '\u0001' + r.store + '\u0001' + r.period;
      if (!groups[k]) { groups[k] = []; order.push(k); }
      groups[k].push(r);
    });
    var kept = [];
    order.forEach(function (k) {
      var g = groups[k];
      if (g.length === 1) { kept.push(g[0]); return; }
      var sig0 = signature(g[0]);
      var same = g.every(function (r) { return signature(r) === sig0; });
      var rowsTxt = 'baris ' + g.map(function (r) { return r.rowNo; }).join(', ');
      if (same) {
        kept.push(g[0]);
        g.slice(1).forEach(function (r) {
          issue('DUPLICATE', r, 'Sama dengan baris ' + g[0].rowNo, true);
          excluded.push(Object.assign({}, r, { excludedCode: 'DUPLICATE', available: (r.openingStock || 0) + (r.receipts || 0), sellThrough: null }));
        });
      } else {
        g.forEach(function (r) {
          issue('DUPLICATE_CONFLICT', r, rowsTxt, true);
          excluded.push(Object.assign({}, r, { excludedCode: 'DUPLICATE_CONFLICT', available: (r.openingStock || 0) + (r.receipts || 0), sellThrough: null }));
        });
      }
    });
    records = kept;

    /* 1. Row validation (FR-04, FR-05, BR-4) */
    records.forEach(function (r) {
      var req = ['qtySold', 'salesValue', 'sellingPrice', 'openingStock', 'receipts'];
      var missing = req.filter(function (k) { return r[k] === null || r[k] === undefined; });
      var row = Object.assign({}, r);
      row.available = (r.openingStock || 0) + (r.receipts || 0);
      row.sellThrough = null;
      if (missing.length) { issue('MISSING_FIELD', r, missing.join(', '), true); row.excludedCode = 'MISSING_FIELD'; excluded.push(row); return; }
      if (r.qtySold < 0 || r.openingStock < 0 || r.receipts < 0 || r.sellingPrice < 0) { issue('NEGATIVE_VALUE', r, '', true); row.excludedCode = 'NEGATIVE_VALUE'; excluded.push(row); return; }
      if (r.sellingPrice === 0) { issue('ZERO_PRICE', r, '', true); row.excludedCode = 'ZERO_PRICE'; excluded.push(row); return; }
      if (row.available <= 0) {
        var code = r.qtySold > 0 ? 'SOLD_NO_STOCK' : 'NO_STOCK';
        issue(code, r, 'Qty terjual ' + r.qtySold, true); row.excludedCode = code; excluded.push(row); return;
      }
      row.sellThrough = r.qtySold / row.available;
      if (row.sellThrough > rules.invalidSellThrough) {
        issue('ST_GT_100', r, 'Sell-through ' + (row.sellThrough * 100).toFixed(1) + '% (' + r.qtySold + ' / ' + row.available + ')', true);
        row.excludedCode = 'ST_GT_100'; excluded.push(row); return;
      }
      valid.push(row);
    });

    /* 2. SKU aggregation over valid rows */
    var skuMap = {}, skuOrder = [];
    valid.forEach(function (r) {
      if (!skuMap[r.sku]) { skuMap[r.sku] = []; skuOrder.push(r.sku); }
      skuMap[r.sku].push(r);
    });
    skuOrder.sort(cmp);

    var skus = skuOrder.map(function (sku) {
      var rows = skuMap[sku];
      var qty = sum(rows, function (r) { return r.qtySold; });
      var avail = sum(rows, function (r) { return r.available; });
      var sales = sum(rows, function (r) { return r.salesValue; });
      // price weighting: by qty sold, or equally when nothing sold
      var w = qty > 0 ? function (r) { return r.qtySold; } : function () { return 1; };
      var wSum = sum(rows, w);
      var listPrice = sum(rows, function (r) { return r.sellingPrice * w(r); }) / wSum;
      var prices = {}; rows.forEach(function (r) { prices[r.sellingPrice] = true; });
      if (Object.keys(prices).length > 1) issue('PRICE_VARIES', rows[0], Object.keys(prices).join(' / '), false);
      var bandPrice = rules.bandBasis === 'realised' && qty > 0 ? sales / qty : listPrice;
      var hppRows = rows.filter(function (r) { return r.hpp !== null && r.hpp !== undefined; });
      var hpp = null;
      if (hppRows.length === rows.length) {
        hpp = sum(hppRows, function (r) { return r.hpp * w(r); }) / sum(hppRows, w);
      } else issue('MISSING_HPP', rows[0], '', false);
      var ages = rows.map(function (r) { return r.ageWeeks; }).filter(function (a) { return a !== null && a !== undefined; });
      var age = ages.length ? Math.max.apply(null, ages) : null;
      var clearance = rows.some(function (r) { return r.clearance; });
      var st = qty / avail;
      var status = moverStatus(st, age, rules);
      if (status === 'unknownAge') issue('AGE_MISSING', rows[0], '', false);
      var m = margin(bandPrice, hpp);
      var desc = '', sub = '';
      for (var i = 0; i < rows.length; i++) { desc = desc || rows[i].description; sub = sub || rows[i].subCategory; }
      return {
        sku: sku, description: desc, subCategory: sub, band: priceBand(bandPrice, rules.bands), bandPrice: bandPrice,
        hpp: hpp, margin: m, clearance: clearance, ageWeeks: age,
        qtySold: qty, available: avail, sellThrough: st, closingStock: avail - qty,
        stockValueAtPrice: (avail - qty) * bandPrice,
        salesValue: sales, storeCount: rows.length, status: status,
        rowNos: rows.map(function (r) { return r.rowNo; }),
        marginException: isMarginException(m, clearance, rules)
      };
    });
    var skuBand = {}; skus.forEach(function (s) { skuBand[s.sku] = s.band; });
    valid.forEach(function (r) { r.band = skuBand[r.sku]; r.margin = margin(r.sellingPrice, r.hpp); });

    /* 3. Price band contribution (FR-03) */
    var totalSales = sum(skus, function (s) { return s.salesValue; });
    var bands = rules.bands.map(function (b) {
      var inBand = skus.filter(function (s) { return s.band === b.label; });
      var withCost = inBand.filter(function (s) { return s.hpp !== null && s.qtySold > 0; });
      var rev = sum(withCost, function (s) { return s.qtySold * s.bandPrice; });
      var gm = sum(withCost, function (s) { return s.qtySold * (s.bandPrice - s.hpp); });
      var sales = sum(inBand, function (s) { return s.salesValue; });
      return {
        label: b.label, min: b.min, max: b.max, skuCount: inBand.length,
        slowCount: inBand.filter(function (s) { return s.status === 'slow'; }).length,
        marginExcCount: inBand.filter(function (s) { return s.marginException; }).length,
        salesValue: sales, share: totalSales > 0 ? sales / totalSales : 0,
        qtySold: sum(inBand, function (s) { return s.qtySold; }),
        margin: rev > 0 ? gm / rev : null
      };
    });
    var allCost = skus.filter(function (s) { return s.hpp !== null && s.qtySold > 0; });
    var totRev = sum(allCost, function (s) { return s.qtySold * s.bandPrice; });
    var bandTotal = {
      label: 'Total', skuCount: skus.length, salesValue: totalSales, share: totalSales > 0 ? 1 : 0,
      slowCount: skus.filter(function (s) { return s.status === 'slow'; }).length,
      marginExcCount: skus.filter(function (s) { return s.marginException; }).length,
      qtySold: sum(skus, function (s) { return s.qtySold; }),
      margin: totRev > 0 ? sum(allCost, function (s) { return s.qtySold * (s.bandPrice - s.hpp); }) / totRev : null
    };

    /* 4. Slow movers (FR-06) */
    var slowMovers = skus.filter(function (s) { return s.status === 'slow'; })
      .sort(function (a, b) { return cmp(b.stockValueAtPrice, a.stockValueAtPrice) || cmp(a.sellThrough, b.sellThrough) || cmp(a.sku, b.sku); });
    var newSkus = skus.filter(function (s) { return s.status === 'new'; });
    var unknownAge = skus.filter(function (s) { return s.status === 'unknownAge'; });

    /* 5. Margin exceptions (FR-07, FR-08) */
    var marginExceptions = skus.filter(function (s) { return s.marginException; })
      .sort(function (a, b) { return cmp(a.margin, b.margin) || cmp(a.sku, b.sku); });
    marginExceptions.forEach(function (s) {
      issues.push({ code: 'MARGIN_EXCEPTION', text: ISSUE_TEXT.MARGIN_EXCEPTION, sku: s.sku, store: '', rowNo: '',
        detail: 'Margin ' + (s.margin * 100).toFixed(1) + '%' + (s.clearance ? ' (Clearance, batas ' + (rules.clearanceMarginFloor * 100).toFixed(0) + '%)' : ''), excluded: false });
    });

    /* 6. Space productivity (FR-09, BR-7) */
    var storeMap = {}, storeOrder = [];
    var hasStoreRows = records.some(function (r) { return r.store; });
    function storeEntry(k) {
      if (!storeMap[k]) { storeMap[k] = { store: k, area: null, areaConflict: false, sales: 0, tableSales: null, skuRows: 0 }; storeOrder.push(k); }
      return storeMap[k];
    }
    var table = opts.storeTable || [];
    var seenStore = {};
    table.forEach(function (t) {
      if (seenStore[t.store]) { issue('STORE_DUPLICATE', { sku: '', store: t.store, rowNo: t.rowNo }, 'Baris ' + seenStore[t.store] + ' dan ' + t.rowNo, false); return; }
      seenStore[t.store] = t.rowNo;
      var s = storeEntry(t.store);
      s.area = t.area; s.tableSales = t.sales; s.rowNo = t.rowNo;
    });
    if (hasStoreRows) {
      records.forEach(function (r) {
        var s = storeEntry(r.store);
        if (!seenStore[r.store] && r.floorArea !== null && r.floorArea !== undefined) {
          if (s.area === null) s.area = r.floorArea;
          else if (s.area !== r.floorArea) s.areaConflict = true;
        }
      });
      valid.forEach(function (r) { storeMap[r.store].sales += r.salesValue; storeMap[r.store].skuRows += 1; });
    }
    storeOrder.sort(cmp);
    var stores = storeOrder.map(function (k) {
      var s = storeMap[k];
      if (s.tableSales !== null && s.tableSales !== undefined) { s.sales = s.tableSales; s.salesSource = 'table'; }
      else s.salesSource = 'skuRows';
      if (s.areaConflict) issue('AREA_VARIES', { sku: '', store: k, rowNo: '' }, '', false);
      var hasArea = s.area !== null && s.area > 0;
      if (!hasArea) issue('MISSING_AREA', { sku: '', store: k, rowNo: '' }, '', false);
      var perM2 = hasArea ? s.sales / s.area : null;
      var below = perM2 !== null && perM2 < rules.spaceTarget;
      return {
        store: k, rowNo: s.rowNo || '', area: hasArea ? s.area : null, salesValue: s.sales, salesSource: s.salesSource, perM2: perM2, target: rules.spaceTarget,
        below: below,
        gapPerM2: perM2 !== null ? rules.spaceTarget - perM2 : null,
        shortfall: perM2 !== null ? (rules.spaceTarget - perM2) * s.area : null,
        index: perM2 !== null ? perM2 / rules.spaceTarget : null
      };
    });
    var storesBelow = stores.filter(function (s) { return s.below; })
      .sort(function (a, b) { return cmp(b.gapPerM2, a.gapPerM2) || cmp(a.store, b.store); });

    var result = {
      rules: rules,
      hasStoreRows: hasStoreRows,
      totals: {
        rowsIn: valid.length + excluded.length, rowsValid: valid.length, rowsExcluded: excluded.length, totalRowsIgnored: totalRows.length,
        skuCount: skus.length, storeCount: stores.length,
        salesValid: totalSales, salesExcluded: sum(excluded, function (r) { return r.salesValue; }),
        qtyValid: bandTotal.qtySold
      },
      rows: valid, excludedRows: excluded, skus: skus,
      bands: bands, bandTotal: bandTotal,
      slowMovers: slowMovers, newSkus: newSkus, unknownAge: unknownAge,
      marginExceptions: marginExceptions,
      stores: stores, storesBelow: storesBelow,
      issues: issues
    };
    result.insights = draftInsights(result);
    result.opening = draftOpening(result);
    result.bandNotes = draftBandNotes(result);
    return result;
  }

  /* ---------- Formatting (Bahasa Indonesia) ---------- */
  function group(n) {
    var s = String(Math.round(Math.abs(n)));
    return s.replace(/\B(?=(\d{3})+(?!\d))/g, '.');
  }
  function fmtRp(n) { if (n === null || n === undefined || !isFinite(n)) return '–'; return (n < 0 ? '-' : '') + 'Rp' + group(n); }
  function fmtNum(n) { if (n === null || n === undefined || !isFinite(n)) return '–'; return (n < 0 ? '-' : '') + group(n); }
  function fmtPct(x, dp) {
    if (x === null || x === undefined || !isFinite(x)) return '–';
    return (x * 100).toFixed(dp === undefined ? 1 : dp).replace('.', ',') + '%';
  }
  function fmtRpShort(n) {
    if (n === null || n === undefined || !isFinite(n)) return '–';
    var a = Math.abs(n), sign = n < 0 ? '-' : '';
    if (a >= 1e9) return sign + 'Rp' + (a / 1e9).toFixed(1).replace('.', ',') + ' M';
    if (a >= 1e6) return sign + 'Rp' + (a / 1e6).toFixed(1).replace('.', ',') + ' jt';
    return fmtRp(n);
  }

  /* ---------- Draft insights (FR-10) – user edits before export ---------- */
  function draftInsights(res) {
    var out = [];
    var r = res.rules;
    var ranked = res.bands.slice().sort(function (a, b) { return b.salesValue - a.salesValue; });
    var top = ranked[0];
    if (top && res.totals.salesValid > 0) {
      var marginNote = top.margin !== null ? ' dengan margin ' + fmtPct(top.margin) : '';
      var bestMargin = res.bands.filter(function (b) { return b.margin !== null && b.salesValue > 0; })
        .sort(function (a, b) { return b.margin - a.margin; })[0];
      var extra = bestMargin && bestMargin.label !== top.label ? '; margin tertinggi ada di band ' + bestMargin.label + ' (' + fmtPct(bestMargin.margin) + ').' : '.';
      out.push('Band ' + top.label + ' menyumbang ' + fmtPct(top.share) + ' penjualan Ladies Fashion (' + fmtRpShort(top.salesValue) + ')' + marginNote + extra);
    } else out.push('Tidak ada penjualan valid pada periode ini.');

    if (res.slowMovers.length) {
      var stock = sum(res.slowMovers, function (s) { return s.closingStock; });
      var value = sum(res.slowMovers, function (s) { return s.stockValueAtPrice; });
      var worst = res.slowMovers[0];
      out.push(res.slowMovers.length + ' SKU slow mover (sell-through < ' + fmtPct(r.slowSellThrough, 0) + ', umur > ' + r.slowMinAgeWeeks +
        ' minggu) dengan sisa stok ' + fmtNum(stock) + ' pcs senilai ' + fmtRpShort(value) + ' (harga jual); terbesar ' + worst.sku +
        (worst.description || worst.subCategory ? ' ' + (worst.description || worst.subCategory) : '') + ' (sell-through ' + fmtPct(worst.sellThrough) + ').');
    } else out.push('Tidak ada SKU slow mover (sell-through < ' + fmtPct(r.slowSellThrough, 0) + ', umur > ' + r.slowMinAgeWeeks + ' minggu) pada periode ini.');

    var assessed = res.stores.filter(function (s) { return s.perM2 !== null; });
    if (res.storesBelow.length) {
      var w = res.storesBelow[0];
      out.push(res.storesBelow.length + ' dari ' + assessed.length + ' toko di bawah target ' + fmtRp(r.spaceTarget) + '/m²; gap terbesar ' + w.store +
        ' (' + fmtRp(w.perM2) + '/m², kurang ' + fmtRp(w.gapPerM2) + '/m² atau ' + fmtRpShort(w.shortfall) + ' penjualan) – perlu evaluasi space.');
    } else if (assessed.length) {
      out.push('Semua ' + assessed.length + ' toko mencapai target ' + fmtRp(r.spaceTarget) + '/m².');
    } else out.push('Produktivitas space tidak dapat dihitung: luas area toko belum tersedia.');
    return out;
  }

  /* ---------- Opening summary (Project instruction: 3–5 sentences: number of findings,
   * value affected, most urgent item) – drafted, the analyst edits ---------- */
  function draftOpening(res) {
    var out = [];
    var slowVal = sum(res.slowMovers, function (s) { return s.stockValueAtPrice; });
    var shortfall = sum(res.storesBelow, function (s) { return s.shortfall; });
    var excl = res.totals.rowsExcluded;
    var findings = res.slowMovers.length + res.marginExceptions.length + res.storesBelow.length;
    out.push(findings + ' temuan bulan ini: ' + res.slowMovers.length + ' SKU slow mover, ' + res.marginExceptions.length + ' SKU margin negatif yang wajib dilaporkan, dan ' +
      res.storesBelow.length + ' toko di bawah target produktivitas ruang' + (excl ? '; ' + excl + ' record data dikecualikan karena tidak valid.' : '.'));
    out.push('Nilai terdampak: sisa stok slow mover ' + fmtRp(slowVal) + ' (harga jual) dan kekurangan penjualan ' + fmtRp(shortfall) + ' di toko yang di bawah target.');
    // most urgent = largest rupiah exposure
    var cands = [];
    if (res.slowMovers.length) { var s0 = res.slowMovers[0]; cands.push({ v: s0.stockValueAtPrice, t: 'slow mover ' + s0.sku + (s0.description || s0.subCategory ? ' ' + (s0.description || s0.subCategory) : '') + ' dengan sisa stok ' + fmtNum(s0.closingStock) + ' pcs senilai ' + fmtRp(s0.stockValueAtPrice) + ' (sell-through ' + fmtPct(s0.sellThrough) + ')' }); }
    if (res.storesBelow.length) { var w = res.storesBelow[0]; cands.push({ v: w.shortfall, t: 'toko ' + w.store + ' yang kurang ' + fmtRp(w.gapPerM2) + '/m² dari target (kekurangan penjualan ' + fmtRp(w.shortfall) + ')' }); }
    res.marginExceptions.forEach(function (m) { var loss = m.qtySold * m.bandPrice * Math.abs(m.margin); cands.push({ v: loss, t: 'margin ' + m.sku + ' ' + fmtPct(m.margin) + (m.clearance ? ' (Clearance)' : '') + ' dengan kerugian sekitar ' + fmtRp(loss) }); });
    cands.sort(function (a, b) { return b.v - a.v; });
    out.push(cands.length ? 'Paling mendesak: ' + cands[0].t + '.' : 'Tidak ada temuan yang mendesak bulan ini.');
    return out;
  }

  /* ---------- Template Ringkasan "Catatan" per price band – drafted, the analyst edits ---------- */
  function draftBandNotes(res) {
    var withSales = res.bands.filter(function (b) { return b.salesValue > 0; });
    var top = withSales.slice().sort(function (a, b) { return b.salesValue - a.salesValue; })[0];
    var withMargin = withSales.filter(function (b) { return b.margin !== null; });
    var low = withMargin.length > 1 ? withMargin.slice().sort(function (a, b) { return a.margin - b.margin; })[0] : null;
    var notes = {};
    res.bands.forEach(function (b) {
      var n = [];
      if (!b.skuCount) n.push('Tidak ada SKU');
      if (top && b.label === top.label) n.push('Rentang terkuat');
      if (low && b.label === low.label) n.push('Margin terendah');
      if (b.slowCount) n.push(b.slowCount + ' slow mover – evaluasi stok');
      if (b.marginExcCount) n.push(b.marginExcCount + ' SKU margin negatif');
      notes[b.label] = n.join('; ');
    });
    return notes;
  }

  /* ---------- Month-on-month comparison ----------
   * months: [{label, result}] in chronological order (result = run() output). */
  function compareMonths(months) {
    var labels = months.map(function (m) { return m.label; });
    var overview = months.map(function (m) {
      var R = m.result;
      return {
        label: m.label, salesValid: R.totals.salesValid, skuCount: R.totals.skuCount,
        slowMovers: R.slowMovers.length, slowStockValue: sum(R.slowMovers, function (s) { return s.stockValueAtPrice; }),
        marginExceptions: R.marginExceptions.length, storesBelow: R.storesBelow.length,
        storesAssessed: R.stores.filter(function (s) { return s.perM2 !== null; }).length,
        excluded: R.totals.rowsExcluded, margin: R.bandTotal.margin, ruleVersion: R.rules.version
      };
    });
    // bands keyed by label, in rule order of the latest month
    var bandLabels = [];
    months.forEach(function (m) { m.result.bands.forEach(function (b) { if (bandLabels.indexOf(b.label) < 0) bandLabels.push(b.label); }); });
    var bands = bandLabels.map(function (bl) {
      var cells = months.map(function (m) {
        var b = m.result.bands.filter(function (x) { return x.label === bl; })[0];
        return b ? { salesValue: b.salesValue, share: b.share, margin: b.margin, skuCount: b.skuCount } : null;
      });
      var first = cells[0], last = cells[cells.length - 1];
      return {
        label: bl, cells: cells,
        shareChange: first && last ? last.share - first.share : null,       // first → last month, in share points
        lastChange: cells.length > 1 && cells[cells.length - 2] && last ? last.share - cells[cells.length - 2].share : null
      };
    });
    // stores: union, sorted by code
    var storeCodes = [];
    months.forEach(function (m) { m.result.stores.forEach(function (s) { if (storeCodes.indexOf(s.store) < 0) storeCodes.push(s.store); }); });
    storeCodes.sort(cmp);
    var stores = storeCodes.map(function (code) {
      var cells = months.map(function (m) {
        var s = m.result.stores.filter(function (x) { return x.store === code; })[0];
        return s ? { perM2: s.perM2, area: s.area, salesValue: s.salesValue, below: s.below, gapPerM2: s.gapPerM2 } : null;
      });
      var monthsBelow = cells.filter(function (c) { return c && c.below; }).length;
      var streak = 0; // consecutive months below target, counting back from the latest month
      for (var i = cells.length - 1; i >= 0 && cells[i] && cells[i].below; i--) streak++;
      return { store: code, cells: cells, monthsBelow: monthsBelow, streak: streak };
    });
    // data issues by code
    var codes = [];
    months.forEach(function (m) { m.result.issues.forEach(function (i) { if (codes.indexOf(i.code) < 0) codes.push(i.code); }); });
    var issues = codes.map(function (code) {
      return { code: code, text: ISSUE_TEXT[code], counts: months.map(function (m) { return m.result.issues.filter(function (i) { return i.code === code; }).length; }) };
    });
    var ruleVersions = overview.map(function (o) { return o.ruleVersion; }).filter(function (v, i, a) { return a.indexOf(v) === i; });
    return { labels: labels, overview: overview, bands: bands, stores: stores, issues: issues, ruleVersions: ruleVersions };
  }

  /* Simple deterministic hash of the input, for the audit trail / reproducibility check */
  function hashRecords(records, storeTable) {
    var s = JSON.stringify(records.map(function (r) {
      return [r.sku, r.store, r.period, r.qtySold, r.salesValue, r.sellingPrice, r.hpp, r.openingStock, r.receipts, r.ageWeeks, r.clearance, r.floorArea];
    })) + JSON.stringify((storeTable || []).map(function (t) { return [t.store, t.area, t.sales]; }));
    var h = 0x811c9dc5;
    for (var i = 0; i < s.length; i++) { h ^= s.charCodeAt(i); h = (h * 0x01000193) >>> 0; }
    return ('00000000' + h.toString(16)).slice(-8);
  }

  root.TradingEngine = {
    FIELDS: FIELDS, ISSUE_TEXT: ISSUE_TEXT,
    autoMap: autoMap, normKey: normKey, parseNum: parseNum, parseBool: parseBool, parseDate: parseDate,
    normalize: normalize, normalizeStores: normalizeStores, priceBand: priceBand, sellThrough: sellThrough, margin: margin,
    moverStatus: moverStatus, isMarginException: isMarginException,
    run: run, draftInsights: draftInsights, draftOpening: draftOpening, draftBandNotes: draftBandNotes, compareMonths: compareMonths, hashRecords: hashRecords,
    fmt: { rp: fmtRp, rpShort: fmtRpShort, num: fmtNum, pct: fmtPct }
  };
})(typeof window !== 'undefined' ? window : this);
