const LABEL = 'society-expense';
const SHEETS = {
  Flats: ['Flat', 'Monthly fee', 'From month (yyyy-mm)', 'To month (blank = current)'],
  Payments: ['Month (yyyy-mm)', 'Flat', 'Amount', 'Paid on', 'Mode', 'Note'],
  Expenses: ['Date', 'Vendor', 'Category', 'Amount', 'Source', 'Message ID'],
  NeedsReview: ['Date', 'Vendor', 'Category', 'Amount', 'Subject', 'Message ID', 'Reason'],
  Settings: ['Key', 'Value']
};
const CATEGORIES = [
  ['Electricity', /electric|power|tsspdcl|tgspdcl|bescom/i],
  ['Water', /water|tanker|hmwssb/i],
  ['Security', /security|guard|watchman/i],
  ['Housekeeping', /housekeeping|clean|garbage|sweep/i],
  ['Lift', /\blift\b|elevator/i],
  ['Repairs', /repair|plumb|electrician|paint|motor/i]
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
    .addItem('Import emails now', 'importExpenses')
    .addItem('Approve selected review row', 'approveReviewRow')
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
  ss.getSheetByName('Expenses').appendRow([r[0], r[1], r[2], Number(r[3]), 'Reviewed', r[5]]);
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

/** Read-only data for one month, or a whole year when period is 'yyyy'. */
function getData(period) {
  const now = monthKey_(new Date());
  period = /^\d{4}(-(0[1-9]|1[0-2]))?$/.test(period) ? period : now;
  const first = period.length === 4 ? period + '-01' : period;
  let last = period.length === 4 ? period + '-12' : period;
  if (last > now) last = now;

  const months = [];
  for (let k = first; k <= last; ) {
    months.push(k);
    const y = Number(k.slice(0, 4)), mo = Number(k.slice(5));
    k = mo === 12 ? (y + 1) + '-01' : y + '-' + ('0' + (mo + 1)).slice(-2);
  }
  const inRange = function (k) { return k >= first && k <= last; };

  const flats = {};
  rows_('Flats').forEach(function (r) {
    const flat = String(r[0]).trim();
    if (!flat) return;
    const from = monthKey_(r[2]) || '0000-00', to = monthKey_(r[3]) || '9999-99';
    months.forEach(function (k) {
      if (k < from || k > to) return;
      flats[flat] = flats[flat] || { flat: flat, billed: 0, paid: 0 };
      flats[flat].billed += Number(r[1]) || 0;
    });
  });

  const opening = rows_('Settings').filter(function (r) { return r[0] === 'Opening balance'; })[0];
  let balance = opening ? Number(opening[1]) || 0 : 0;
  let collected = 0, spent = 0;

  rows_('Payments').forEach(function (r) {
    const k = monthKey_(r[0]), amt = Number(r[2]) || 0, flat = String(r[1]).trim();
    if (!k) return;
    if (k <= last) balance += amt;
    if (inRange(k)) {
      collected += amt;
      if (flats[flat]) flats[flat].paid += amt;
    }
  });

  const expenses = [];
  rows_('Expenses').forEach(function (r) {
    if (!r[0]) return;
    const k = monthKey_(r[0]), amt = Number(r[3]) || 0;
    if (k <= last) balance -= amt;
    if (inRange(k)) {
      spent += amt;
      expenses.push({ date: dateText_(r[0]), vendor: String(r[1]), category: String(r[2]), amount: amt });
    }
  });
  expenses.sort(function (a, b) { return b.date.localeCompare(a.date); });

  return {
    period: period, currentMonth: now, collected: collected, spent: spent, balance: balance,
    flats: Object.keys(flats).sort().map(function (f) { return flats[f]; }),
    expenses: expenses
  };
}

function dateText_(v) {
  if (v instanceof Date) {
    return Utilities.formatDate(v, SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  }
  return String(v);
}
