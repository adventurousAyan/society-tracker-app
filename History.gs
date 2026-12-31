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
