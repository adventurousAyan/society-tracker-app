/** Admin screens: one statement upload for maintenance, water and expenses. */

// getUi() only works inside the Sheet, so visitors to the public web page cannot call these.
function adminOnly_() { SpreadsheetApp.getUi(); }

function showUploadPdf() { showAdmin_('pdf', 'Upload statement PDF'); }
function showReview() { showAdmin_('review', 'Review pending'); }
function showAddEntry() { showAdmin_('add', 'Add cash entry'); }

function showAdmin_(mode, title) {
  const t = HtmlService.createTemplateFromFile('AdminForm');
  t.mode = mode;
  t.residents = residents_();
  const used = rows_('Expenses').map(function (r) { return String(r[2]); });
  t.categories = CATEGORIES.map(function (c) { return c[0]; }).concat(used, 'Other')
    .filter(function (c, i, all) { return c && all.indexOf(c) === i; }).sort();
  SpreadsheetApp.getUi().showModalDialog(t.evaluate().setWidth(1250).setHeight(650), title);
}

const EXTRA_TABS = {
  Review: ['Date', 'In or Out', 'Amount', 'Narration', 'Remarks', 'Key'],
  Other: ['Date', 'Type', 'Amount', 'Narration', 'Category', 'Key', 'Flat'],
  Water: ['Month received (yyyy-mm)', 'Flat', 'Amount', 'Paid on', 'Note', 'Key', 'For month (yyyy-mm)'],
  'Water charges': ['Month (yyyy-mm)', 'Amount per flat'],
  Residents: ['Flat', 'Owner', 'Tenant'],
  // months a flat stood empty: no water is charged for them
  Vacant: ['Flat', 'From month (yyyy-mm)', 'To month (blank = still vacant)']
};
const FIRST_CHARGES = [['2026-05', 383], ['2026-06', 1436], ['2026-07', 511], ['2026-08', 157]];

function ensureTabs_() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(EXTRA_TABS).forEach(function (name) {
    if (ss.getSheetByName(name)) return;
    const sh = ss.insertSheet(name);
    sh.appendRow(EXTRA_TABS[name]);
    if (name === 'Water') sh.getRange('A:A').setNumberFormat('@');
    if (name === 'Vacant') sh.getRange('B:C').setNumberFormat('@');
    if (name === 'Water charges') {
      sh.getRange('A:A').setNumberFormat('@');
      sh.getRange(2, 1, FIRST_CHARGES.length, 2).setValues(FIRST_CHARGES);
    }
    if (name === 'Residents') rows_('Flats').map(function (r) { return String(r[0]).trim(); })
      .filter(function (f, i, all) { return f && all.indexOf(f) === i; })
      .forEach(function (f) { sh.appendRow([f, '', '']); });
  });
  ss.getSheetByName('Other').getRange(1, 7).setValue('Flat');
  const water = ss.getSheetByName('Water');
  water.getRange(1, 7).setValue('For month (yyyy-mm)');
  water.getRange('G:G').setNumberFormat('@');
  ss.getSheetByName('Payments').getRange(1, 7).setValue('Key');
  ss.getSheetByName('Expenses').getRange(1, 7).setValue('Remarks');
}

function toDate_(iso) {
  const p = String(iso).split('-').map(Number);
  return new Date(p[0], p[1] - 1, p[2], 12);
}

/**
 * lines: [[{x, w, t}]] in reading order. Returns the rows of an HDFC-style statement, marked debit or credit.
 * The running balance decides debit or credit; column position is the fallback.
 */
function parseStatement(lines) {
  const money = /^-?[\d,]+\.\d{2}$/, date = /^(\d{2})\/(\d{2})\/(\d{2}|\d{4})\b/;
  const num = function (t) { return Number(t.replace(/,/g, '')); };
  const mid = function (i) { return i.x + i.w / 2; };
  const txns = [];
  let outX = null, inX = null, cur = null;
  lines.forEach(function (line) {
    const text = line.map(function (i) { return i.t; }).join(' ');
    const w = line.filter(function (i) { return /withdrawal/i.test(i.t); })[0];
    const d = line.filter(function (i) { return /deposit/i.test(i.t); })[0];
    if (w && d) { outX = mid(w); inX = mid(d); cur = null; return; }
    if (/statement summary|page no|hdfc bank limited|closing balance includes|generated on/i.test(text)) { cur = null; return; }
    const m = line.length && line[0].t.trim().match(date);
    if (m) {
      const amounts = line.filter(function (i) { return money.test(i.t.trim()); });
      if (amounts.length < 2) { cur = null; return; }
      cur = {
        date: (m[3].length === 2 ? '20' + m[3] : m[3]) + '-' + m[2] + '-' + m[1],
        amount: amounts[amounts.length - 2], balance: num(amounts[amounts.length - 1].t),
        words: line.slice(1).filter(function (i) { return !money.test(i.t.trim()) && !date.test(i.t.trim()); })
          .map(function (i) { return i.t; })
      };
      cur.words[0] = cur.words[0] || line[0].t.replace(date, '');
      txns.push(cur);
    } else if (cur) {
      cur.words.push(text);
    }
  });

  let previous = null;
  const out = [];
  txns.forEach(function (t) {
    const amount = Math.abs(num(t.amount.t));
    const change = previous === null ? null : Math.round((t.balance - previous) * 100) / 100;
    previous = t.balance;
    let debit, doubt = '';
    if (change === -amount) debit = true;
    else if (change === amount) debit = false;
    else {
      debit = outX !== null && Math.abs(mid(t.amount) - outX) < Math.abs(mid(t.amount) - inX);
      if (change !== null || outX === null) doubt = 'Balance does not add up: check amount and direction';
      if (outX === null) debit = true;
    }
    if (amount > 0) out.push({ debit: debit, balance: t.balance, date: t.date, amount: amount, narration: t.words.join(' ').replace(/\s+/g, ' ').trim(), doubt: doubt });
  });
  return out;
}

const MONTH_WORDS = /\b(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)(?:UARY|RUARY|CH|IL|E|Y|UST|T|TEMBER|OBER|EMBER)?\b/g;

function payerName_(narration) {
  return String(narration).toUpperCase().split('-').map(function (p) { return p.trim(); }).filter(function (p) {
    return /^[A-Z][A-Z .]{5,}$/.test(p) && !/^(UPI|NEFT|IMPS|TPT|RTGS|FT|NEFT CR|SUNYUGA.*)$/.test(p) &&
      !/MAINT|WATER|PAYMENT|TRANSFER|SUNYUGA/.test(p);
  })[0] || '';
}

function flatFrom_(text) {
  const t = String(text).toUpperCase();
  const found = {};
  let m;
  const before = /(^|[^A-Z0-9])([AB])[\s\-]?([1-5]0[1-3])(?![0-9])/g;
  while ((m = before.exec(t))) found[m[2] + '-' + m[3]] = true;
  const after = /(^|[^A-Z0-9])([1-5]0[1-3])\s?([AB])(?![A-Z0-9])/g;
  while ((m = after.exec(t))) found[m[3] + '-' + m[2]] = true;
  const list = Object.keys(found);
  return list.length === 1 ? list[0] : '';
}

/** Month words in the narration, each placed in the year nearest the payment date. */
function monthsNamed_(narration, date) {
  const names = ['JAN', 'FEB', 'MAR', 'APR', 'MAY', 'JUN', 'JUL', 'AUG', 'SEP', 'OCT', 'NOV', 'DEC'];
  const paid = Number(date.slice(0, 4)) * 12 + Number(date.slice(5, 7)) - 1;
  const out = [];
  let m;
  MONTH_WORDS.lastIndex = 0;
  while ((m = MONTH_WORDS.exec(String(narration).toUpperCase()))) {
    const month = names.indexOf(m[1]);
    const year = Math.round((paid - month) / 12);
    const key = year + '-' + ('0' + (month + 1)).slice(-2);
    if (out.indexOf(key) < 0) out.push(key);
  }
  return out;
}

function nextMonth_(k) {
  const y = Number(k.slice(0, 4)), m = Number(k.slice(5));
  return m === 12 ? (y + 1) + '-01' : y + '-' + ('0' + (m + 1)).slice(-2);
}

const NOT_A_NAME = /AINTEN|INTAIN|TENANCE|SUNYUGA|WELFARE|WELLFARE|ASSOC|MAINT|WATER|PAYMENT|TRANSFER|PHONE|BILL|MONTH|OTHERS|NEFT|IMPS|UPI/;
function squash_(s) { return String(s).toUpperCase().replace(/[^A-Z0-9]/g, ''); }

/** UPI ids, payer names and owner/tenant names per flat, read from the old sheet's monthly tabs. */
function parseRoster_(rows) {
  const out = [];
  let block = '', flatCol = -1;
  rows.forEach(function (row) {
    const cells = row.map(function (c) { return String(c).trim(); });
    const heading = cells.join(' ').match(/\b([AB]) Block\b/i);
    if (heading) block = heading[1].toUpperCase();
    if (cells.indexOf('Flat No') > -1) { flatCol = cells.indexOf('Flat No'); return; }
    if (flatCol < 0) return;
    const m = String(cells[flatCol]).match(/^(?:([AB])-)?(\d{3})$/);
    if (!m || !(m[1] || block)) return;
    const flat = (m[1] || block) + '-' + m[2];
    [cells[flatCol + 1], cells[flatCol + 2]].forEach(function (cell) {
      String(cell || '').split(/[\/,()+&]/).forEach(function (name) {
        if (squash_(name).length >= 5 && !/OTHERS/i.test(name)) out.push(['name', squash_(name), flat]);
      });
    });
    cells.slice(flatCol + 3).forEach(function (cell) {
      cell.toUpperCase().split(/\n\s*\n/).forEach(function (text) {
        if (!/^\s*(UPI|NEFT|IMPS|TPT|RTGS|FT|\d{8,})/.test(text)) return;
        (text.match(/[A-Z0-9._-]{4,}@[A-Z]{2,}/g) || []).forEach(function (id) {
          out.push(['upi', squash_(id.replace(/^(UPI-)?.*?-(?=[^-]*@)/, '')), flat]);
        });
        text.split(/[-()|\n:]+/).forEach(function (part) {
          const p = part.trim();
          if (/^[A-Z][A-Z .]+$/.test(p) && squash_(p).length >= 8 && !NOT_A_NAME.test(p)) out.push(['payer', squash_(p), flat]);
        });
      });
    });
  });
  return out;
}

/** Cached in the Payers tab. Edit that tab to teach it a payer: Type, Key (no spaces), Flat. */
function roster_() {
  const ss = SpreadsheetApp.getActive();
  if (ss.getSheetByName('Payers')) return rows_('Payers');
  const link = rows_('Settings').filter(function (r) { return r[0] === 'History sheet link'; })[0];
  if (!link || !link[1]) return [];
  const seen = {}, list = [];
  SpreadsheetApp.openByUrl(String(link[1]).trim()).getSheets().forEach(function (sh) {
    parseRoster_(sh.getDataRange().getDisplayValues()).forEach(function (r) {
      if (!seen[r.join('|')]) { seen[r.join('|')] = true; list.push(r); }
    });
  });
  if (!list.length) return [];
  const tab = ss.insertSheet('Payers');
  tab.appendRow(['Type', 'Key', 'Flat']);
  tab.getRange(2, 1, list.length, 3).setValues(list);
  return list;
}

/** Owner and tenant per flat, from the Residents tab that admins edit. */
function residents_() {
  if (!SpreadsheetApp.getActive().getSheetByName('Residents')) return [];
  return rows_('Residents').map(function (r) {
    return { flat: String(r[0]).trim().toUpperCase(), owner: String(r[1] || '').trim(), tenant: String(r[2] || '').trim() };
  }).filter(function (r) { return r.flat; });
}

/** Once Residents has names they replace the names read from the old sheet, so an edit takes effect. */
function withResidents_(roster, residents) {
  const names = [];
  residents.forEach(function (r) {
    [r.owner, r.tenant].forEach(function (cell) {
      cell.split(/[\/,()+&]/).forEach(function (name) {
        if (squash_(name).length >= 5 && !/OTHERS/i.test(name)) names.push(['name', squash_(name), r.flat]);
      });
    });
  });
  return names.length ? roster.filter(function (r) { return r[0] !== 'name'; }).concat(names) : roster;
}

/** Strongest evidence first. A key shared by two flats is never used on its own. */
function matchPayer_(narration, payers, roster) {
  const text = squash_(narration);
  const only = function (flats) {
    const list = Object.keys(flats);
    return list.length === 1 ? list[0] : '';
  };
  const hits = function (type) {
    const found = {};
    let key = '';
    roster.forEach(function (r) {
      if (r[0] === type && text.indexOf(r[1]) > -1) { found[r[2]] = true; key = r[1]; }
    });
    return { flat: only(found), key: key };
  };
  const upi = hits('upi');
  if (upi.flat) return { flat: upi.flat, guess: '' };
  const learned = only(payers[payerName_(narration)] || {});
  if (learned) return { flat: learned, guess: '' };
  const payer = hits('payer');
  if (payer.flat) return { flat: payer.flat, guess: '' };
  const name = hits('name');
  return { flat: name.flat, guess: name.flat ? name.key : '' };
}

/** Suggests where each bank row belongs. Writes nothing. */
function classify_(txns) {
  const flats = {};
  rows_('Flats').forEach(function (r) {
    const f = String(r[0]).trim();
    if (!f) return;
    (flats[f] = flats[f] || []).push({ fee: Number(r[1]) || 0, from: monthKey_(r[2]), to: monthKey_(r[3]) || '9999-99' });
  });
  const paid = {}, payers = {}, entered = [], spends = [], payees = {};
  rows_('Payments').forEach(function (r) {
    const flat = String(r[1]).trim(), k = flat + ' ' + monthKey_(r[0]);
    paid[k] = (paid[k] || 0) + (Number(r[2]) || 0);
    const name = payerName_(r[5]);
    if (name) { payers[name] = payers[name] || {}; payers[name][flat] = true; }
    if (r[3] && String(r[6]).indexOf('pdf:') !== 0) entered.push({ flat: flat, day: new Date(r[3]).getTime() });
  });
  rows_('Expenses').forEach(function (r) {
    const name = payerName_(r[1]);
    if (name && r[2] && r[2] !== 'Other') payees[name] = String(r[2]);
    if (r[0] && String(r[5]).indexOf('pdf:') !== 0) spends.push({ amount: Number(r[3]), day: new Date(r[0]).getTime() });
  });
  const roster = withResidents_(roster_(), residents_());
  const near = function (a, b) { return Math.abs(a - b) < 1.6 * 86400000; };

  const water = waterState_();
  // a resident who pays society costs and offsets them: Settings rows "Adjustment flat" and "Adjustment payee"
  const setting = {};
  rows_('Settings').forEach(function (r) { setting[r[0]] = String(r[1] || '').trim(); });
  const adjust = { flat: (setting['Adjustment flat'] || '').toUpperCase(), payee: setting['Adjustment payee'] || '' };
  return txns.map(function (t) {
    const row = { date: t.date, debit: t.debit, amount: t.amount, narration: t.narration, key: t.key,
      type: 'Expense', flat: '', months: '', water: 0, waterFor: '', parts: [], fee: 2500, category: '' };
    const doubts = t.doubt ? [t.doubt] : [];
    const day = toDate_(t.date).getTime();
    let info = '';

    if (t.debit) {
      const hit = CATEGORIES.filter(function (c) { return c[1].test(t.narration); })[0];
      row.category = payees[payerName_(t.narration)] || (hit ? hit[0] : '');
      if (!row.category) doubts.push('Choose a category');
      if (spends.some(function (s) { return s.amount === t.amount && near(s.day, day); })) {
        doubts.push('Possibly already entered: choose Ignore if so');
      }
      if (adjust.payee && squash_(t.narration).indexOf(squash_(adjust.payee)) > -1) {
        doubts.push('Paid to ' + adjust.payee + ': confirm purpose and the ' + adjust.flat + ' adjustment');
      }
    } else {
      let flat = flatFrom_(t.narration);
      if (!flats[flat]) flat = '';
      let guess = '';
      if (!flat) {
        const match = matchPayer_(t.narration, payers, roster);
        if (flats[match.flat]) { flat = match.flat; guess = match.guess; }
      }
      const rule = flat ? flats[flat].filter(function (x) { return t.date.slice(0, 7) <= x.to; })[0] || flats[flat][0] : null;
      const fee = rule ? rule.fee : 2500;
      const saysWater = /WATER/i.test(t.narration) && !/MAINT/i.test(t.narration);
      const whole = Math.floor(t.amount / fee);
      const waterOnly = saysWater && t.amount < fee;
      const n = waterOnly ? 0 : Math.max(whole, 1);
      row.fee = fee;
      row.flat = flat;
      row.type = waterOnly ? 'Water' : 'Maintenance';
      row.water = waterOnly ? t.amount : whole ? t.amount - whole * fee : 0;
      if (!flat) doubts.push('Choose the flat');
      if (guess) doubts.push('Flat matched on the name ' + guess + ' only: confirm');
      if (!waterOnly && !whole) doubts.push('Less than one month: part payment or water?');
      if (saysWater && !waterOnly && !row.water) doubts.push('Says water but equals maintenance: confirm');

      let months = waterOnly ? [] : monthsNamed_(t.narration, t.date);
      if (months.length && months.length !== n) doubts.push('Months named do not match the amount');
      // A payment counts from the month it was made, never for an earlier one.
      if (!months.length && flat && n) {
        const own = t.date.slice(0, 7);
        if ((paid[flat + ' ' + own] || 0) >= fee) doubts.push('This month is already paid: confirm the month');
        for (let k = own, i = 0; months.length < n && i < 120; i++, k = nextMonth_(k)) {
          if (i === 0 || (paid[flat + ' ' + k] || 0) < fee) months.push(k);
        }
        if (n > 1) doubts.push('Covers more than one month: confirm');
      }
      if (entered.some(function (e) { return e.flat === flat && near(e.day, day); })) {
        doubts.push('Possibly already entered: choose Ignore if so');
      }
      if (flat && flat === adjust.flat) doubts.push(flat + ': check the expense adjustment');
      // a row already filed is in these totals, so it must not count again
      if (!t.saved) months.forEach(function (k) { paid[flat + ' ' + k] = (paid[flat + ' ' + k] || 0) + Math.min(fee, t.amount); });
      row.months = months.join(', ');
      if (row.water && flat) {
        const due = waterDue_(water, flat);
        const owed = due.reduce(function (s, d) { return s + d.left; }, 0);
        if (!owed) doubts.push('No water due for this flat: water or contribution?');
        else if (row.water > owed) {
          const extra = row.water - owed;
          row.water = owed;
          row.parts = [{ amount: extra, category: 'Contribution', note: '' }];
          doubts.push(extra + ' more than the water due: confirm what it is for');
        }
        let left = row.water;
        const used = [];
        due.forEach(function (d) {
          if (left <= 0) return;
          const part = Math.min(d.left, left);
          left -= part;
          used.push(d.month);
          if (!t.saved) water.paid[flat][d.month] = (water.paid[flat][d.month] || 0) + part;
          if (part < d.left) doubts.push('Water is less than due for ' + d.month + ': check Water for');
        });
        row.waterFor = used.join(', ');
      }
      if (row.water && !waterOnly) info = 'Water ' + row.water + ' split from maintenance';
      if (flat && n && !months.length) doubts.push('Enter the month');
    }
    row.sure = !doubts.length;
    row.remarks = doubts.join('; ') || info;
    return row;
  });
}

function savedKeys_() {
  const keys = {};
  const ss = SpreadsheetApp.getActive();
  [['Payments', 6], ['Expenses', 5], ['Water', 5], ['Other', 5]].forEach(function (s) {
    if (ss.getSheetByName(s[0])) rows_(s[0]).forEach(function (r) { if (r[s[1]]) keys[r[s[1]]] = 'Already saved'; });
  });
  if (ss.getSheetByName('Review')) rows_('Review').forEach(function (r) { keys[r[5]] = 'Waiting in Review pending'; });
  return keys;
}

function readStatement(lines, month) {
  adminOnly_();
  ensureTabs_();
  const all = parseStatement(lines);
  if (!all.length) throw new Error('No transactions found. Is this an HDFC account statement with text (not a scan)?');
  const count = {};
  const txns = all.filter(function (t) { return t.date.slice(0, 7) === month; });
  txns.forEach(function (t) {
    const base = 'pdf:' + t.date + ':' + t.amount + ':' + t.narration.replace(/\W/g, '').slice(-30);
    count[base] = (count[base] || 0) + 1;
    t.key = base + ':' + count[base];
  });
  const keys = savedKeys_();
  txns.forEach(function (t) { t.saved = keys[t.key] || ''; });
  const rows = classify_(txns);
  const filed = filed_();
  rows.forEach(function (r) {
    r.saved = keys[r.key] || '';
    if (filed[r.key]) r.current = filed[r.key];
  });

  let summary = '';
  if (txns.length) {
    const sum = function (debit) {
      return txns.reduce(function (s, t) { return s + (t.debit === debit ? t.amount : 0); }, 0);
    };
    const first = txns[0], closing = txns[txns.length - 1].balance;
    const opening = first.balance + (first.debit ? first.amount : -first.amount);
    const gap = Math.round((opening + sum(false) - sum(true) - closing) * 100) / 100;
    summary = 'Opening ' + opening.toFixed(2) + ' + in ' + sum(false).toFixed(2) + ' - out ' + sum(true).toFixed(2) +
      ' = closing ' + closing.toFixed(2) + (gap ? '. Does NOT add up, off by ' + gap : '. Adds up.');
  }
  return { rows: rows, summary: summary };
}

/** Rows parked earlier, with suggestions worked out again from what has been saved since. */
function readReview() {
  adminOnly_();
  ensureTabs_();
  const rows = classify_(rows_('Review').map(function (r) {
    return { date: dateText_(r[0]), debit: r[1] === 'Out', amount: Number(r[2]), narration: String(r[3]), key: r[5], doubt: '' };
  }));
  rows.forEach(function (r) { r.saved = ''; r.sure = false; });
  return { rows: rows, summary: '' };
}

/** What each statement row is filed as today, in the shape of the form. */
function filed_() {
  const ss = SpreadsheetApp.getActive(), found = {};
  const take = function (name, at, use) {
    if (!ss.getSheetByName(name)) return;
    rows_(name).forEach(function (r) {
      const key = String(r[at]);
      if (key.indexOf('pdf:') !== 0) return;
      use(found[key] = found[key] || { months: [], waterFor: [], water: 0, flat: '', paid: false, lines: [] }, r);
    });
  };
  take('Payments', 6, function (f, r) { f.paid = true; f.flat = String(r[1]); f.months.push(monthKey_(r[0])); });
  take('Water', 5, function (f, r) {
    f.flat = String(r[1]);
    f.water += Number(r[2]) || 0;
    if (r[6]) f.waterFor.push(monthKey_(r[6]));
  });
  take('Other', 5, function (f, r) {
    const note = String(r[3]);
    f.lines.push({ type: r[1] === 'Ignored' ? 'Ignore' : 'Other income', amount: Number(r[2]), category: String(r[4]),
      note: note.indexOf(' | ') > -1 ? note.split(' | ')[0] : '', flat: String(r[6] || '') });
  });
  take('Expenses', 5, function (f, r) {
    f.lines.push({ type: 'Expense', amount: Number(r[3]), category: String(r[2]), note: String(r[6] || ''), flat: '' });
  });

  Object.keys(found).forEach(function (key) {
    const f = found[key];
    const out = { flat: f.flat, months: f.months.join(', '), water: f.water, waterFor: f.waterFor.join(', '), category: '' };
    let parts = f.lines;
    if (f.paid) out.type = 'Maintenance';
    else if (f.water) out.type = 'Water';
    else {
      // added lines are filed first, so the last one is the main line
      const main = parts[parts.length - 1];
      parts = parts.slice(0, -1);
      out.type = main.type;
      out.category = main.category;
      out.flat = main.flat;
      if (main.type === 'Expense') out.remarks = main.note;
    }
    out.parts = parts.map(function (p) { return { amount: p.amount, category: p.category, note: p.note }; });
    found[key] = out;
  });
  return found;
}

/** Removes everything filed from these statement rows, so that they can be filed afresh. */
function unfile_(keys) {
  const ss = SpreadsheetApp.getActive();
  [['Payments', 6], ['Expenses', 5], ['Water', 5], ['Other', 5]].forEach(function (s) {
    if (!ss.getSheetByName(s[0])) return;
    const rows = rows_(s[0]);
    for (let i = rows.length - 1; i >= 0; i--) {
      if (keys[rows[i][s[1]]]) ss.getSheetByName(s[0]).deleteRow(i + 2);
    }
  });
}

function monthList_(text) {
  return String(text).split(',').map(function (m) { return m.trim(); }).filter(String);
}

/** Ticked rows are filed; unticked rows wait in Review. Nothing is written if a ticked row is incomplete. */
function saveRows(rows) {
  adminOnly_();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    ensureTabs_();
    const ss = SpreadsheetApp.getActive();
    const valid = {};
    rows_('Flats').forEach(function (r) { valid[String(r[0]).trim()] = true; });
    const keys = savedKeys_();
    const fresh = rows.filter(function (x) {
      return (x.override && x.tick) || !keys[x.key] || keys[x.key] === 'Waiting in Review pending';
    });

    // every problem row is reported at once, each with what to change
    const errors = [];
    fresh.forEach(function (x) {
      if (!x.tick) return;
      const why = problem_(x, valid);
      if (why) errors.push({ key: x.key, message: why });
    });
    if (errors.length) return { errors: errors };

    const clean = function (s) { return String(s || '').replace(/^[\s=+\-@]+/, '').slice(0, 250); };
    const review = ss.getSheetByName('Review');
    const parked = {};
    rows_('Review').forEach(function (r, i) { parked[r[5]] = i + 2; });
    const done = [];
    let saved = 0, held = 0;
    // every ticked row has passed the checks above, so old entries can go
    const replace = {};
    fresh.forEach(function (x) { if (x.override) replace[x.key] = true; });
    const replaced = Object.keys(replace).length;
    if (replaced) unfile_(replace);
    fresh.forEach(function (x) {
      const day = toDate_(x.date);
      if (!x.tick) {
        if (!parked[x.key]) review.appendRow([day, x.debit ? 'Out' : 'In', Number(x.amount), clean(x.narration), clean(x.remarks), x.key]);
        held++;
        return;
      }
      const flat = String(x.flat).trim().toUpperCase(), note = clean(x.narration);
      const known = valid[flat] ? flat : '';
      // Added lines are filed first, each under its own category; what is left is the main line.
      const other = x.type === 'Ignore' ? 0 : partsTotal_(x);
      const rest = Math.round((Number(x.amount) - other) * 100) / 100;
      if (other) x.parts.forEach(function (p) {
        const about = clean(p.note);
        if (x.debit) ss.getSheetByName('Expenses').appendRow([day, safe_(x.narration), catName_(p.category), Number(p.amount), 'PDF', x.key, about]);
        else ss.getSheetByName('Other').appendRow([day, 'Income', Number(p.amount), about ? about + ' | ' + note : note, catName_(p.category), x.key, known]);
      });
      if (!rest) {
        // fully covered by the added lines
      } else if (x.type === 'Ignore' || x.type === 'Other income') {
        ss.getSheetByName('Other').appendRow([day, x.type === 'Ignore' ? 'Ignored' : 'Income', rest, note, catName_(x.category), x.key, known]);
      } else if (x.type === 'Expense') {
        ss.getSheetByName('Expenses').appendRow([day, safe_(x.narration), catName_(x.category), rest, 'PDF', x.key, clean(x.remarks)]);
      } else {
        const water = x.type === 'Water' ? rest : Number(x.water) || 0;
        if (water) addWater_(x.date.slice(0, 7), flat, water, day, note, x.key, monthList_(x.waterFor || ''));
        let left = rest - water;
        if (x.type === 'Maintenance') monthList_(x.months).forEach(function (m) {
          const part = Math.min(Number(x.fee), left);
          if (part <= 0) return;
          left -= part;
          ss.getSheetByName('Payments').appendRow([m, flat, part, day, 'Bank', note, x.key]);
        });
      }
      if (parked[x.key]) done.push(parked[x.key]);
      saved++;
    });
    done.sort(function (a, b) { return b - a; }).forEach(function (row) { review.deleteRow(row); });
    return saved + ' rows saved' + (replaced ? ' (' + replaced + ' overridden)' : '') + ', ' + held + ' waiting in Review pending.';
  } finally {
    lock.releaseLock();
  }
}

/** What is wrong with a ticked row and how to put it right, or '' if it can be saved. */
function problem_(x, valid) {
  try { foldLines_(x); } catch (e) { return e.message; }
  if (x.type === 'Ignore') return '';
  const rs = function (n) { return '₹' + Math.round(n * 100) / 100; };
  const parts = x.parts || [], other = partsTotal_(x), amount = Number(x.amount);
  if (!parts.every(function (p) { return Number(p.amount) > 0 && String(p.category).trim(); })) {
    return 'An added line is missing its amount or category. Fill in both, or press Remove.';
  }
  if (x.debit || x.type === 'Other income') {
    if (x.debit && x.type !== 'Expense') return 'Money paid out can only be Expense or Ignore.';
    const main = Math.round((amount - other) * 100) / 100;
    if (main < 0) return 'The added lines total ' + rs(other) + ', which is more than ' + rs(amount) + '. Lower them.';
    // nothing is left for the main line when the added lines cover it all, so it needs no category
    if (main > 0 && x.debit && !String(x.category).trim()) return 'Choose a category.';
    return '';
  }
  if (x.type !== 'Maintenance' && x.type !== 'Water') return 'Choose Maintenance, Water, Other income or Ignore.';
  if (!valid[String(x.flat).trim().toUpperCase()]) return 'Choose a flat, such as A-101.';
  const water = x.type === 'Water' ? amount - other : Number(x.water) || 0;
  if (water < 0) return x.type === 'Water' ? 'The added lines are more than ' + rs(amount) + '. Lower them.' : 'The water amount cannot be negative.';
  if (!monthList_(x.waterFor || '').every(isMonth_)) return 'Pick the months under Water for.';
  if (x.type === 'Water') {
    return water > 0 ? '' : 'The added lines use up the whole amount. Change the type to Other income, or lower them.';
  }
  const months = monthList_(x.months), maintenance = Math.round((amount - water - other) * 100) / 100;
  if (!months.length || !months.every(isMonth_)) return 'Pick the month this maintenance is for.';
  if (maintenance <= 0) {
    return 'Nothing is left for maintenance after water ' + rs(water) + ' and added lines ' + rs(other) + '. Lower them, or change the type to Water.';
  }
  const most = Number(x.fee) * months.length;
  if (maintenance > most) {
    return rs(maintenance) + ' is more than ' + months.length + ' month(s) at ' + rs(x.fee) + '. Add a month, or put the extra ' +
      rs(maintenance - most) + ' under Water ₹ or an added line.';
  }
  return '';
}

/** Added lines called Maintenance or Water belong to the main line, not to Other income. */
function foldLines_(x) {
  if (x.debit || (x.type !== 'Maintenance' && x.type !== 'Water')) return;
  const stop = function (why) { throw new Error(why + '.'); };
  let water = 0, maintenance = 0;
  x.parts = (x.parts || []).filter(function (p) {
    const name = String(p.category).trim();
    if (/^water( bill)?$/i.test(name)) water += Number(p.amount) || 0;
    else if (/^maint[a-z]*$/i.test(name)) maintenance += Number(p.amount) || 0;
    else return true;
    return false;
  });
  if (water && x.type === 'Maintenance') {
    if (Number(x.water) && Number(x.water) !== water) stop('Water is entered twice with different amounts');
    x.water = water;
  }
  const rest = Number(x.amount) - partsTotal_(x) - (x.type === 'Water' ? 0 : Number(x.water) || 0);
  if (maintenance && Math.abs(rest - maintenance) > 0.001) stop('The Maintenance line does not match what is left');
}

function partsTotal_(x) {
  return (x.parts || []).reduce(function (s, p) { return s + (Number(p.amount) || 0); }, 0);
}

function isMonth_(m) { return /^20\d\d-(0[1-9]|1[0-2])$/.test(m); }

/** Charges per month, and what each flat has paid against each. Rows with no 'For month' clear the oldest first. */
function waterState_() {
  const ss = SpreadsheetApp.getActive();
  const state = { charges: {}, paid: {}, receipts: {}, vacant: [] };
  if (ss.getSheetByName('Water charges')) rows_('Water charges').forEach(function (r) {
    if (r[0]) state.charges[monthKey_(r[0])] = Number(r[1]) || 0;
  });
  if (ss.getSheetByName('Vacant')) rows_('Vacant').forEach(function (r) {
    if (r[0] && r[1]) state.vacant.push({ flat: String(r[0]).trim().toUpperCase(), from: monthKey_(r[1]), to: monthKey_(r[2]) || '9999-99' });
  });
  const loose = [];
  const add = function (flat, month, amount, r) {
    const cash = /^Cash\b/.test(String(r[4]));
    state.receipts[flat] = state.receipts[flat] || {};
    (state.receipts[flat][month] = state.receipts[flat][month] || []).push(
      receipt_(amount, r[3], cash ? 'Cash' : String(r[5]).indexOf('pdf:') === 0 ? 'Bank' : '', r[4]));
    state.paid[flat] = state.paid[flat] || {};
    state.paid[flat][month] = (state.paid[flat][month] || 0) + amount;
  };
  if (ss.getSheetByName('Water')) rows_('Water').forEach(function (r) {
    const flat = String(r[1]).trim(), amount = Number(r[2]) || 0;
    if (r[6]) add(flat, monthKey_(r[6]), amount, r);
    else loose.push({ flat: flat, amount: amount, row: r });
  });
  loose.forEach(function (p) {
    let left = p.amount;
    waterDue_(state, p.flat).forEach(function (d) {
      const part = Math.min(d.left, left);
      if (part > 0) { add(p.flat, d.month, part, p.row); left -= part; }
    });
  });
  return state;
}

function isVacant_(state, flat, month) {
  return state.vacant.some(function (v) { return v.flat === flat && month >= v.from && month <= v.to; });
}

/** What a flat owes for a water month before any payment. */
function waterCharge_(state, flat, month) {
  return isVacant_(state, flat, month) ? 0 : state.charges[month] || 0;
}

/** Unpaid water months for a flat, oldest first. */
function waterDue_(state, flat) {
  state.paid[flat] = state.paid[flat] || {};
  return Object.keys(state.charges).sort().map(function (m) {
    return { month: m, left: waterCharge_(state, flat, m) - (state.paid[flat][m] || 0) };
  }).filter(function (d) { return d.left > 0; });
}

/** One row per water month covered. Anything beyond the charges stays with the last month. */
function addWater_(received, flat, amount, day, note, key, months) {
  const sh = SpreadsheetApp.getActive().getSheetByName('Water');
  if (!months.length) return sh.appendRow([received, flat, amount, day, note, key, '']);
  const state = waterState_();
  let left = amount;
  months.forEach(function (m, i) {
    const owed = Math.max(waterCharge_(state, flat, m) - ((state.paid[flat] || {})[m] || 0), 0);
    const part = i === months.length - 1 ? left : Math.min(owed, left);
    if (part <= 0) return;
    left -= part;
    sh.appendRow([received, flat, part, day, note, key, m]);
  });
}

/** Cash the bank never sees, and the monthly water charge. */
function saveCash(x) {
  adminOnly_();
  const amount = Number(x.amount);
  if (!(amount > 0)) throw new Error('Enter an amount above zero.');
  ensureTabs_();
  const ss = SpreadsheetApp.getActive();
  if (x.kind === 'Water charge') {
    if (!isMonth_(x.month)) throw new Error('Pick the month.');
    const sh = ss.getSheetByName('Water charges');
    const at = rows_('Water charges').map(function (r) { return monthKey_(r[0]); }).indexOf(x.month);
    if (at > -1) sh.getRange(at + 2, 2).setValue(amount);
    else sh.appendRow([x.month, amount]);
    return 'Water charge for ' + x.month + ' saved.';
  }
  if (!/^\d{4}-\d{2}-\d{2}$/.test(x.date)) throw new Error('Enter a date.');
  if (x.kind === 'Expense') {
    if (!String(x.vendor).trim() || !String(x.category).trim()) throw new Error('Enter who was paid and a category.');
    ss.getSheetByName('Expenses').appendRow([toDate_(x.date), safe_(x.vendor), catName_(x.category), amount, 'Manual', '', safe_(x.remarks)]);
    return 'Saved.';
  }
  const flat = String(x.flat).trim().toUpperCase();
  if (!rows_('Flats').some(function (r) { return String(r[0]).trim() === flat; })) throw new Error('Enter a valid flat, such as A-101.');
  if (x.kind === 'Water') {
    // blank month means the oldest unpaid
    const first = waterDue_(waterState_(), flat)[0];
    const month = x.month || (first ? first.month : '');
    addWater_(x.date.slice(0, 7), flat, amount, toDate_(x.date), 'Cash ' + safe_(x.remarks), '', month ? [month] : []);
  } else {
    if (!isMonth_(x.month)) throw new Error('Pick the month the payment is for.');
    ss.getSheetByName('Payments').appendRow([x.month, flat, amount, toDate_(x.date), 'Cash', safe_(x.remarks), '']);
  }
  return 'Saved.';
}

/** Fills blank flats in the Other tab, only where the match is firm. Run from the editor. */
function fillOtherFlats() {
  ensureTabs_();
  const sh = SpreadsheetApp.getActive().getSheetByName('Other'), rows = rows_('Other');
  if (!rows.length) return;
  const valid = {}, byKey = {}, payers = {};
  rows_('Flats').forEach(function (r) { valid[String(r[0]).trim()] = true; });
  rows_('Water').forEach(function (r) { if (r[5]) byKey[r[5]] = String(r[1]).trim(); });
  rows_('Payments').forEach(function (r) {
    const flat = String(r[1]).trim(), name = payerName_(r[5]);
    if (r[6]) byKey[r[6]] = flat;
    if (name) { payers[name] = payers[name] || {}; payers[name][flat] = true; }
  });
  const roster = withResidents_(roster_(), residents_());
  let filled = 0;
  const blank = [];
  const column = rows.map(function (r, i) {
    if (r[6] || r[1] !== 'Income') return [r[6] || ''];
    const match = matchPayer_(r[3], payers, roster);
    // a match on an owner or tenant name alone is only a guess, so it is left for you
    const flat = [byKey[r[5]], flatFrom_(r[3]), match.guess ? '' : match.flat].filter(function (f) { return valid[f]; })[0] || '';
    if (flat) filled++;
    else blank.push(i + 2);
    return [flat];
  });
  sh.getRange(2, 7, column.length, 1).setValues(column);
  Logger.log('Filled ' + filled + ' flats. Still blank, check rows: ' + (blank.join(', ') || 'none'));
}
