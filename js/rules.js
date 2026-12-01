/* Rule configuration (PRD BR-1..BR-7) with dated, versioned changes (FR-12). */
(function (root) {
  'use strict';

  var DEFAULT_RULES = {
    version: 'v1',
    effectiveDate: '2026-12-01',
    changedBy: 'SOP K08 default',
    note: 'Default rules from SOP K08 (Trading)',
    // BR-1: lower bound inclusive, upper bound exclusive; max null = no upper bound.
    // Labels exactly as in K08_Konteks_Master_dan_Template.xlsx, sheet "Rentang Harga".
    bands: [
      { label: '< Rp150rb', min: 0, max: 150000 },
      { label: 'Rp150rb - <250rb', min: 150000, max: 250000 },
      { label: 'Rp250rb - <400rb', min: 250000, max: 400000 },
      { label: '>= Rp400rb', min: 400000, max: null }
    ],
    // Which price sets the band: 'sellingPrice' (Harga Jual field) or 'realised' (sales value / qty)
    bandBasis: 'sellingPrice',
    slowSellThrough: 0.20,        // BR-3: slow if sell-through < this ...
    slowMinAgeWeeks: 8,           // ... and age > this (age <= this = new, not assessed)
    invalidSellThrough: 1.0,      // BR-4: sell-through > this = invalid record
    nonClearanceMarginFloor: 0,   // BR-6: non-Clearance flagged below this
    clearanceMarginFloor: -0.10,  // BR-6: Clearance flagged below this
    spaceTarget: 2600000          // BR-7: Rp sales per m2 per month
  };

  var KEY = 'tradingPack.rules.history';

  function clone(o) { return JSON.parse(JSON.stringify(o)); }

  // Rule versions saved before the master-data labels were adopted used these labels
  var OLD_LABELS = { '< Rp150k': '< Rp150rb', 'Rp150k – <250k': 'Rp150rb - <250rb', 'Rp250k – <400k': 'Rp250rb - <400rb', '≥ Rp400k': '>= Rp400rb' };

  function loadHistory() {
    try {
      var raw = root.localStorage && root.localStorage.getItem(KEY);
      var h = raw ? JSON.parse(raw) : null;
      if (Array.isArray(h) && h.length) {
        h.forEach(function (v) { (v.bands || []).forEach(function (b) { if (OLD_LABELS[b.label]) b.label = OLD_LABELS[b.label]; }); });
        return h;
      }
    } catch (e) { /* storage unavailable */ }
    return [clone(DEFAULT_RULES)];
  }

  function saveHistory(h) {
    try { root.localStorage.setItem(KEY, JSON.stringify(h)); return true; } catch (e) { return false; }
  }

  function validate(r) {
    var errs = [];
    if (!Array.isArray(r.bands) || !r.bands.length) errs.push('At least one price band is required.');
    else {
      for (var i = 0; i < r.bands.length; i++) {
        var b = r.bands[i];
        if (!(b.min >= 0)) errs.push('Band ' + (i + 1) + ': lower bound must be ≥ 0.');
        if (b.max !== null && !(b.max > b.min)) errs.push('Band ' + (i + 1) + ': upper bound must exceed lower bound.');
        if (i > 0 && r.bands[i - 1].max !== b.min) errs.push('Band ' + (i + 1) + ' must start where band ' + i + ' ends (no gaps/overlaps).');
        if (i === r.bands.length - 1 && b.max !== null) errs.push('Last band must have no upper bound.');
      }
      if (r.bands[0] && r.bands[0].min !== 0) errs.push('First band must start at 0.');
    }
    ['slowSellThrough', 'slowMinAgeWeeks', 'invalidSellThrough', 'spaceTarget'].forEach(function (k) {
      if (typeof r[k] !== 'number' || !isFinite(r[k]) || r[k] < 0) errs.push(k + ' must be a non-negative number.');
    });
    ['nonClearanceMarginFloor', 'clearanceMarginFloor'].forEach(function (k) {
      if (typeof r[k] !== 'number' || !isFinite(r[k])) errs.push(k + ' must be a number.');
    });
    if (r.bandBasis !== 'sellingPrice' && r.bandBasis !== 'realised') errs.push('bandBasis must be sellingPrice or realised.');
    return errs;
  }

  var RuleStore = {
    DEFAULT_RULES: clone(DEFAULT_RULES),
    history: function () { return loadHistory(); },
    current: function () { var h = loadHistory(); return clone(h[h.length - 1]); },
    validate: validate,
    /* Saves a new dated version; returns {ok, rules, errors} */
    save: function (rules, changedBy, note) {
      var errs = validate(rules);
      if (errs.length) return { ok: false, errors: errs };
      var h = loadHistory();
      var next = clone(rules);
      next.version = 'v' + (h.length + 1);
      next.effectiveDate = new Date().toISOString().slice(0, 10);
      next.changedAt = new Date().toISOString();
      next.changedBy = changedBy || 'unknown';
      next.note = note || '';
      h.push(next);
      var persisted = saveHistory(h);
      return { ok: true, rules: next, persisted: persisted };
    },
    resetToDefault: function (changedBy) {
      return RuleStore.save(clone(DEFAULT_RULES), changedBy, 'Reset to SOP default');
    }
  };

  root.RuleStore = RuleStore;
})(typeof window !== 'undefined' ? window : this);
