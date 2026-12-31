/**
 * One-time import of Dec 2025 to Aug 2026 from the old Google Sheet.
 * Put its link in Settings:  History sheet link | https://docs.google.com/...
 * Then run importHistory. Imported rows are dated before 2027, so the balance is unaffected.
 */
const HISTORY_END = '2026-08';
const MONTHS = ['jan','feb','mar','apr','may','jun','jul','aug','sep','oct','nov','dec'];

/** "August'26", "Aug-26", "Dec-25" -> "2026-08" etc. Otherwise ''. */
function headerMonth_(text) {
  const m = String(text).trim().match(/^([A-Za-z]{3,9})\s*['\-\u2019 ]\s*(\d{2})$/);
  const i = m ? MONTHS.indexOf(m[1].slice(0, 3).toLowerCase()) : -1;
  return i < 0 ? '' : '20' + m[2] + '-' + ('0' + (i + 1)).slice(-2);
}

/** Expense table: a header row with "Expenses" and month columns. */
function parseExpenseTab_(rows) {
  const out = [];
  let nameCol = -1, months = {};
  rows.forEach(function (row) {
    if (nameCol < 0) {
      const at = row.map(function (c) { return String(c).trim(); }).indexOf('Expenses');
      if (at < 0) return;
      row.forEach(function (c, i) { if (i > at && headerMonth_(c)) months[i] = headerMonth_(c); });
      if (Object.keys(months).length) nameCol = at;
      return;
    }
    const name = String(row[nameCol]).trim().replace(/\s+/g, ' ');
    if (!name || /total|balance/i.test(name)) return;
    Object.keys(months).forEach(function (i) {
      const amount = Number(String(row[i] || '').replace(/[₹,\s]/g, ''));
      if (amount > 0 && months[i] <= HISTORY_END) out.push({ month: months[i], name: name, amount: amount });
    });
  });
  return out;
}

/** Pending tracker (Dec 2025 to Jul 2026): "C" means cleared, "P" pending. */
function parseTracker_(rows) {
  const out = [];
  let flatCol = -1, months = {};
  rows.forEach(function (row) {
    const cells = row.map(function (c) { return String(c).trim(); });
    if (flatCol < 0) {
      if (cells.indexOf('Block') < 0 || cells.indexOf('Flat') < 0) return;
      cells.forEach(function (c, i) { if (headerMonth_(c)) months[i] = headerMonth_(c); });
      flatCol = cells.indexOf('Flat');
      return;
    }
    if (!/^[AB]-\d{3}$/.test(cells[flatCol])) return;
    Object.keys(months).forEach(function (i) {
      if (cells[i] === 'C' || cells[i] === 'P') out.push({ flat: cells[flatCol], month: months[i], paid: cells[i] === 'C' });
    });
  });
  return out;
}

/** August monthly tab: Flat No | Owner | Tenant | status. */
function parseMonthTab_(rows, month) {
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
    const text = String(cells[flatCol + 3] || '').toUpperCase();
    out.push({ flat: (m[1] || block) + '-' + m[2], month: month, text: text,
      paid: /^(PAID|MULTI|ADJUSTED)/.test(text) });
  });
  return out;
}

function importHistory() {
  const ss = SpreadsheetApp.getActive();
  const link = rows_('Settings').filter(function (r) { return r[0] === 'History sheet link'; })[0];
  if (!link || !link[1]) throw new Error('Add "History sheet link" and the link to the Settings tab.');
  if (rows_('Expenses').some(function (r) { return r[4] === 'History'; }) ||
      rows_('Payments').some(function (r) { return r[5] === 'History'; })) {
    throw new Error('History is already imported. Delete the History rows first to redo it.');
  }

  const old = SpreadsheetApp.openByUrl(String(link[1]).trim());
  let expenses = [], status = [], august = [];
  old.getSheets().forEach(function (sh) {
    const rows = sh.getDataRange().getDisplayValues();
    const name = sh.getName().trim();
    if (name === 'Expenses') expenses = parseExpenseTab_(rows);
    else if (name === 'August 2026') august = parseMonthTab_(rows, '2026-08');
    else if (/pending maint/i.test(name)) status = parseTracker_(rows);
  });
  status = status.concat(august);
  if (!expenses.length || !status.length || !august.length) {
    throw new Error('Nothing imported: found ' + expenses.length + ' expenses, ' + status.length +
      ' statuses, ' + august.length + ' August rows. Check the tab names.');
  }

  const fee = 2500;
  const flats = {};
  status.forEach(function (s) { flats[s.flat] = true; });
  append_(ss.getSheetByName('Flats'), Object.keys(flats).sort().map(function (f) {
    return [f, fee, '2025-12', HISTORY_END];
  }));
  append_(ss.getSheetByName('Payments'), status.filter(function (s) { return s.paid; }).map(function (s) {
    return [s.month, s.flat, fee, '', '', 'History'];
  }));
  append_(ss.getSheetByName('Expenses'), expenses.map(function (e) {
    const date = new Date(Number(e.month.slice(0, 4)), Number(e.month.slice(5)) - 1, 15);
    return [date, safe_(e.name), safe_(e.name), e.amount, 'History', ''];
  }));
  Logger.log('Imported ' + expenses.length + ' expenses and ' + status.length + ' flat-month statuses.');
}

function append_(sh, rows) {
  if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}

/**
 * One-time import of PAID rows from the water tracker (tabs named like "May 2026").
 * Put its link in Settings:  Water history link | https://docs.google.com/...
 */
function parseWaterTab_(rows) {
  const out = [];
  let cols = null;
  rows.forEach(function (row) {
    const cells = row.map(function (c) { return String(c).trim(); });
    const flatAt = cells.indexOf('Flat No');
    if (flatAt > -1) {
      cols = { flat: flatAt, status: cells.indexOf('Status'), date: cells.indexOf('Date Paid'),
        bill: cells.map(function (c) { return /^water bill/i.test(c); }).indexOf(true) };
      return;
    }
    if (!cols || !/^[AB]-\d{3}$/.test(cells[cols.flat]) || !/^paid$/i.test(cells[cols.status])) return;
    const amount = Number(cells[cols.bill].replace(/[₹,\s]/g, ''));
    if (amount > 0) out.push({ flat: cells[cols.flat], amount: amount, date: paidDate_(cells[cols.date]) });
  });
  return out;
}

/** "04-Jun-26" or "25-07-2026" -> "2026-06-04". Otherwise ''. */
function paidDate_(text) {
  const m = String(text).trim().match(/^(\d{1,2})-([A-Za-z]{3}|\d{1,2})-(\d{2}|\d{4})$/);
  if (!m) return '';
  const month = /^\d/.test(m[2]) ? Number(m[2]) : MONTHS.indexOf(m[2].toLowerCase()) + 1;
  if (month < 1 || month > 12) return '';
  return (m[3].length === 2 ? '20' + m[3] : m[3]) + '-' + ('0' + month).slice(-2) + '-' + ('0' + m[1]).slice(-2);
}

function importWaterHistory() {
  const link = rows_('Settings').filter(function (r) { return r[0] === 'Water history link'; })[0];
  if (!link || !link[1]) throw new Error('Add "Water history link" and the link to the Settings tab.');
  ensureTabs_();
  if (rows_('Water').some(function (r) { return r[4] === 'History'; })) {
    throw new Error('Water history is already imported. Delete the History rows in Water first to redo it.');
  }
  const out = [];
  SpreadsheetApp.openByUrl(String(link[1]).trim()).getSheets().forEach(function (sh) {
    const month = headerMonth_(sh.getName().trim().replace(/ 20(\d\d)$/, ' $1'));
    if (!month) return;
    parseWaterTab_(sh.getDataRange().getDisplayValues()).forEach(function (p) {
      out.push([p.date ? p.date.slice(0, 7) : month, p.flat, p.amount, p.date ? toDate_(p.date) : '', 'History', '', month]);
    });
  });
  if (!out.length) throw new Error('Nothing imported. Check the link and tab names.');
  append_(SpreadsheetApp.getActive().getSheetByName('Water'), out);
  Logger.log('Imported ' + out.length + ' water payments.');
}

/** Adds June to November 2025 maintenance from the monthly tabs, then bills every flat from June 2025. Safe to rerun. */
function import2025() {
  const ss = SpreadsheetApp.getActive();
  const link = rows_('Settings').filter(function (r) { return r[0] === 'History sheet link'; })[0];
  if (!link || !link[1]) throw new Error('Add "History sheet link" and the link to the Settings tab.');

  const found = [], tabs = {}, unmarked = [];
  SpreadsheetApp.openByUrl(String(link[1]).trim()).getSheets().forEach(function (sh) {
    const month = headerMonth_(sh.getName().trim().replace(/20(\d\d)$/, '$1'));
    if (month < '2025-06' || month > '2025-11') return;
    tabs[month] = true;
    parseMonthTab_(sh.getDataRange().getDisplayValues(), month).forEach(function (s) {
      if (s.paid) found.push(s);
    });
  });
  if (Object.keys(tabs).length !== 6) throw new Error('Expected six tabs, June-2025 to Nov-2025. Nothing changed.');

  const have = {};
  rows_('Payments').forEach(function (r) { have[String(r[1]).trim() + ' ' + monthKey_(r[0])] = true; });
  const add = found.filter(function (s) { return !have[s.flat + ' ' + s.month]; })
    .map(function (s) { return [s.month, s.flat, 2500, '', '', 'History']; });
  append_(ss.getSheetByName('Payments'), add);
  tidyFlats_('2025-06');
  Logger.log('Added ' + add.length + ' payments. Flats now billed from June 2025.');
}

/** One row per flat, keeping its latest fee. The old tab is copied to "Flats backup". */
function tidyFlats_(from) {
  const ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName('Flats');
  if (!ss.getSheetByName('Flats backup')) sh.copyTo(ss).setName('Flats backup');
  const fee = {};
  rows_('Flats').forEach(function (r) {
    const flat = String(r[0]).trim();
    if (flat) fee[flat] = Number(r[1]) || fee[flat] || 2500;
  });
  const out = Object.keys(fee).sort().map(function (f) { return [f, fee[f], from, '']; });
  sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 4).clearContent();
  sh.getRange('C:D').setNumberFormat('@');
  sh.getRange(2, 1, out.length, 4).setValues(out);
}

/** Puts imported expenses back under their item names, with one capitalisation everywhere. Safe to rerun. */
function fixCategories() {
  const ss = SpreadsheetApp.getActive();
  [['Expenses', 3], ['Other', 5]].forEach(function (t) {
    const sh = ss.getSheetByName(t[0]);
    if (!sh) return;
    const rows = rows_(t[0]);
    if (!rows.length) return;
    let changed = 0;
    const column = rows.map(function (r) {
      const now = r[t[1] - 1];
      // imported rows keep the item name under Vendor, which was also their first category
      const from = t[0] !== 'Expenses' ? now : r[4] === 'History' ? r[1] : now === 'Generator' ? 'Diesel' : now;
      const next = catName_(from);
      if (next !== now) changed++;
      return [next];
    });
    sh.getRange(2, t[1], column.length, 1).setValues(column);
    Logger.log(t[0] + ': changed ' + changed + ' categories.');
  });
}
