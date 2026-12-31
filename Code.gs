const LABEL = 'society-expense';
const SHEETS = {
  Flats: ['Flat', 'Monthly fee', 'From month (yyyy-mm)', 'To month (blank = current)'],
  Payments: ['Month (yyyy-mm)', 'Flat', 'Amount', 'Paid on', 'Mode', 'Note'],
  Expenses: ['Date', 'Vendor', 'Category', 'Amount', 'Source', 'Message ID', 'Remarks'],
  NeedsReview: ['Date', 'Vendor', 'Category', 'Amount', 'Subject', 'Message ID', 'Remarks'],
  Settings: ['Key', 'Value']
};
const CATEGORIES = [
  ['Watchman salary', /watchman|security|guard/i],
  ['Trash van', /trash|garbage/i],
  ['Lift', /\blift\b|elevator|knr/i],
  ['Repairs', /repair|plumb|electrician|paint|tiles|motor|pipe/i],
  ['Current bill', /electric|power|tsspdcl|tgspdcl|bescom|current bill/i],
  ['Water tanker', /tanker/i],
  ['Water bill', /water|hmwssb/i],
  ['Diesel', /diesel/i],
  ['Cleaning', /housekeeping|clean|sweep|broom|phenol|bleach/i]
];

/** Run once from the editor. Safe to run again. */
function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(SHEETS).forEach(function (name) {
    if (ss.getSheetByName(name)) return;
    const sh = ss.insertSheet(name);
    sh.appendRow(SHEETS[name]);
    sh.setFrozenRows(1);
    if (name === 'Flats') sh.getRange('C:D').setNumberFormat('@');
    if (name === 'Payments') sh.getRange('A:A').setNumberFormat('@');
    if (name === 'Flats') seedFlats_(sh);
    if (name === 'Settings') sh.appendRow(['Opening balance', 0]);
  });
  if (!GmailApp.getUserLabelByName(LABEL)) GmailApp.createLabel(LABEL);
  const exists = ScriptApp.getProjectTriggers().some(function (t) {
    return t.getHandlerFunction() === 'importExpenses';
  });
  if (!exists) ScriptApp.newTrigger('importExpenses').timeBased().everyHours(1).create();
}

/** A and B blocks, floors 1-5, three flats each. Check fee and start month. */
function seedFlats_(sh) {
  const rows = [];
  ['A', 'B'].forEach(function (b) {
    for (let floor = 1; floor <= 5; floor++) {
      for (let n = 1; n <= 3; n++) rows.push([b + '-' + floor + '0' + n, 2500, '2027-01', '']);
    }
  });
  sh.getRange(2, 1, rows.length, 4).setValues(rows);
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Society')
    .addItem('Add expense', 'showAddExpense')
    .addItem('Upload statement PDF', 'showUploadPdf')
    .addItem('Import emails now', 'importExpenses')
    .addItem('Approve selected review row', 'approveReviewRow')
    .addItem('Tidy up sheet formatting', 'formatSheets')
    .addToUi();
}

/** Hourly: looks at recent labelled mail. */
function importExpenses() { importQuery_('label:' + LABEL + ' newer_than:60d'); }

/** Run by hand once to backfill older mail. */
function importAllHistory() { importQuery_('label:' + LABEL); }

function importQuery_(query) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;
  try {
    const ss = SpreadsheetApp.getActive();
    const expenses = ss.getSheetByName('Expenses');
    const review = ss.getSheetByName('NeedsReview');
    const seen = {};
    rows_('Expenses').forEach(function (r) { seen[r[5]] = true; });
    rows_('NeedsReview').forEach(function (r) { seen[r[5]] = true; });

    for (let start = 0; ; start += 100) {
      const threads = GmailApp.search(query, start, 100);
      threads.forEach(function (thread) {
        thread.getMessages().forEach(function (m) {
          const id = 'id:' + m.getId(); // prefix stops Sheets reading it as a number
          if (seen[id]) return;
          seen[id] = true;
          const p = parseExpense(m.getSubject(), m.getPlainBody(), m.getFrom());
          if (!p.reason && rows_('Expenses').some(function (r) {
            return (r[4] === 'Manual' || r[4] === 'PDF') && Number(r[3]) === p.amount &&
              Math.abs(new Date(r[0]).getTime() - m.getDate().getTime()) < 1.6 * 86400000;
          })) p.reason = 'Possibly already entered (same amount and date)';
          if (p.reason) {
            review.appendRow([m.getDate(), p.vendor, p.category, p.amount, safe_(m.getSubject()), id, p.reason]);
          } else {
            expenses.appendRow([m.getDate(), p.vendor, p.category, p.amount, 'Gmail', id]);
          }
        });
      });
      if (threads.length < 100) break;
    }
  } finally {
    lock.releaseLock();
  }
}

/** Returns {amount, vendor, category, reason}. A non-empty reason means a human must check it. */
function parseExpense(subject, body, from) {
  const text = (subject + '\n' + body).replace(/\s+/g, ' ');
  const re = /(?:₹|\bRs\.?|\bINR)\s*([\d,]+(?:\.\d{1,2})?)/gi;
  const amounts = [];
  let m;
  while ((m = re.exec(text))) {
    const before = text.slice(Math.max(0, m.index - 25), m.index);
    if (/(bal|balance|limit)\b[^\d]*$/i.test(before)) continue;
    const v = Number(m[1].replace(/,/g, ''));
    if (v > 0 && amounts.indexOf(v) === -1) amounts.push(v);
  }
  const to = text.match(/\b(?:paid to|to|at|towards)\s+(?!your\b)(?:VPA\s+)?([A-Za-z0-9@._& -]{3,40}?)(?=\s+(?:on|via|from|ref|using|for)\b|[.,;](?:\s|$)|$)/i);
  const vendor = safe_(to ? to[1] : String(from).replace(/<.*>/, '').replace(/"/g, ''));
  const hit = CATEGORIES.filter(function (c) { return c[1].test(vendor + ' ' + text); })[0];

  let reason = '';
  if (/refund|revers|failed|declined|unsuccessful|credited to your|\bdue\b/i.test(text)) reason = 'May not be a completed spend';
  else if (!/debited|\bpaid\b|spent|payment of|receipt/i.test(text)) reason = 'No payment wording';
  else if (amounts.length === 0) reason = 'No amount found';
  else if (amounts.length > 1) reason = 'More than one amount';

  return { amount: amounts.length === 1 ? amounts[0] : '', vendor: vendor, category: hit ? hit[0] : 'Other', reason: reason };
}

/** Strips formula prefixes and long digit runs (phone or account numbers). */
function safe_(s) {
  return String(s).replace(/\d{6,}/g, 'xxxx').replace(/^[\s=+\-@]+/, '').trim().slice(0, 80);
}

/** Admin: fill in the amount on a NeedsReview row, select it, then use the menu. */
function approveReviewRow() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getActiveSheet();
  const row = sh.getActiveRange().getRow();
  if (sh.getName() !== 'NeedsReview' || row < 2) return ui.alert('Select a row in NeedsReview.');
  const r = sh.getRange(row, 1, 1, 7).getValues()[0];
  if (!(Number(r[3]) > 0)) return ui.alert('Enter the amount first.');
  ss.getSheetByName('Expenses').appendRow([r[0], r[1], r[2], Number(r[3]), 'Reviewed', r[5], r[6]]);
  sh.deleteRow(row);
}

function rows_(name) {
  return SpreadsheetApp.getActive().getSheetByName(name).getDataRange().getValues().slice(1);
}

function monthKey_(v) {
  if (v instanceof Date) {
    return Utilities.formatDate(v, SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM');
  }
  return String(v).trim();
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Society Maintenance')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Read-only data for one calendar year. */
function getData(year) {
  const now = monthKey_(new Date());
  year = /^\d{4}$/.test(year) ? year : now.slice(0, 4);
  const months = [];
  for (let i = 1; i <= 12; i++) {
    const k = year + '-' + ('0' + i).slice(-2);
    if (k <= now) months.push(k);
  }
  const last = months.length ? months[months.length - 1] : now;

  const settings = {};
  rows_('Settings').forEach(function (r) { settings[r[0]] = r[1]; });
  // Money before this month is already inside the opening balance.
  const start = settings['Balance start month'] ? monthKey_(settings['Balance start month']) : '2027-01';

  const flats = {};
  rows_('Flats').forEach(function (r) {
    const flat = String(r[0]).trim();
    if (!flat) return;
    const from = monthKey_(r[2]) || '0000-00', to = monthKey_(r[3]) || '9999-99';
    flats[flat] = flats[flat] || { flat: flat, billed: {}, paid: {} };
    months.forEach(function (k) {
      if (k >= from && k <= to) flats[flat].billed[k] = Number(r[1]) || 0;
    });
  });

  let balance = Number(settings['Opening balance']) || 0;
  let collected = 0, spent = 0;

  rows_('Payments').forEach(function (r) {
    const k = monthKey_(r[0]), amt = Number(r[2]) || 0, flat = flats[String(r[1]).trim()];
    if (!k) return;
    const received = r[3] ? monthKey_(r[3]).slice(0, 7) : k;
    if (received >= start && received <= last) balance += amt;
    if (months.indexOf(k) > -1) {
      collected += amt;
      if (flat) flat.paid[k] = (flat.paid[k] || 0) + amt;
    }
  });

  const expenses = [];
  rows_('Expenses').forEach(function (r) {
    if (!r[0]) return;
    const k = monthKey_(r[0]).slice(0, 7), amt = Number(r[3]) || 0;
    if (k >= start && k <= last) balance -= amt;
    if (months.indexOf(k) > -1) {
      spent += amt;
      expenses.push({ date: dateText_(r[0]), month: k, vendor: String(r[1]), category: String(r[2]) || 'Other', amount: amt });
    }
  });
  expenses.sort(function (a, b) { return b.date.localeCompare(a.date); });

  return {
    year: year, months: months, collected: collected, spent: spent, balance: balance,
    flats: Object.keys(flats).sort().map(function (f) { return flats[f]; }),
    expenses: expenses
  };
}

/** Header colours, column widths and rupee formats. Changes appearance only. */
function formatSheets() {
  const ss = SpreadsheetApp.getActive();
  const money = { Flats: 'B', Payments: 'C', Expenses: 'D', NeedsReview: 'D' };
  Object.keys(SHEETS).forEach(function (name) {
    const sh = ss.getSheetByName(name);
    if (!sh) return;
    const cols = SHEETS[name].length;
    sh.getRange(1, 1, 1, cols).setBackground('#1f4e5f').setFontColor('#ffffff').setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.setColumnWidths(1, cols, 150);
    sh.getBandings().forEach(function (b) { b.remove(); });
    sh.getRange(1, 1, sh.getMaxRows(), cols).applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY, true, false);
    sh.getRange(1, 1, 1, cols).setBackground('#1f4e5f');
    if (money[name]) sh.getRange(money[name] + '2:' + money[name]).setNumberFormat('₹#,##0');
    if (name === 'Expenses' || name === 'NeedsReview') sh.getRange('A2:A').setNumberFormat('dd-mmm-yyyy');
  });
}

function dateText_(v) {
  if (v instanceof Date) {
    return Utilities.formatDate(v, SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  }
  return String(v);
}
