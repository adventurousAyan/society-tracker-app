const SHEETS = {
  Flats: ['Flat', 'Monthly fee', 'From month (yyyy-mm)', 'To month (blank = current)'],
  Payments: ['Month (yyyy-mm)', 'Flat', 'Amount', 'Paid on', 'Mode', 'Note'],
  Expenses: ['Date', 'Vendor', 'Category', 'Amount', 'Source', 'Message ID', 'Remarks'],
  Settings: ['Key', 'Value']
};
const CATEGORIES = [
  ['Watchman Salary', /watchman|security|guard/i],
  ['Trash Van', /trash|garbage/i],
  ['Lift', /\blift\b|elevator|knr/i],
  ['Repairs', /repair|plumb|electrician|paint|tiles|motor|pipe/i],
  ['Current Bill', /electric|power|tsspdcl|tgspdcl|bescom|current bill/i],
  ['Water Tanker', /tanker/i],
  ['Water Bill', /water|hmwssb/i],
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
  makeHelp_();
  turnOffGmailImport();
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
    .addItem('Upload statement PDF', 'showUploadPdf')
    .addItem('Review pending', 'showReview')
    .addItem('Add cash entry', 'showAddEntry')
    .addItem('Tidy up sheet formatting', 'formatSheets')
    .addItem('Help', 'showHelp')
    .addToUi();
}

function turnOffGmailImport() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'importExpenses') ScriptApp.deleteTrigger(t);
  });
}

/** Gmail import is off. An old hourly trigger lands here once and removes itself. */
function importExpenses() { turnOffGmailImport(); }

/** One spelling per category: "watchman  salary" -> "Watchman Salary". */
function catName_(s) {
  return safe_(s).split(/\s+/).map(function (w, i) {
    return i && /^(to|for|of|and|the)$/i.test(w) ? w.toLowerCase() : w.charAt(0).toUpperCase() + w.slice(1);
  }).join(' ');
}

/** Strips formula prefixes and long digit runs (phone or account numbers). */
function safe_(s) {
  return String(s).replace(/\d{6,}/g, 'xxxx').replace(/^[\s=+\-@]+/, '').trim().slice(0, 80);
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
    .setTitle('Sunyuga Society Maintenance')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** "UPI", "IMPS", "Cash" etc. from the Mode column and the start of the bank narration. */
function how_(mode, note) {
  mode = String(mode || '').trim();
  if (mode && mode !== 'Bank') return mode;
  const m = String(note || '').match(/\b(UPI|IMPS|NEFT|RTGS)\b/i);
  return m ? m[1].toUpperCase() : mode ? 'Bank transfer' : '';
}

/** The bank's transaction reference only. Never account or phone numbers from the narration. */
function ref_(note) {
  const s = String(note || '');
  // HDFC's Ref column: four zeros, then the 12-digit reference
  let m = s.match(/\b0000(\d{12})\b/);
  if (m) return m[1];
  if (/^NEFT/i.test(s)) m = s.match(/\b([A-Z]{2,5}\d{11,18})\b/);
  else if (/^(UPI|IMPS)\b/i.test(s)) m = s.match(/-(\d{12})(?=-|\s|$)/);
  return m ? m[1] : '';
}

function receipt_(amount, paidOn, mode, note) {
  return { amount: amount, date: paidOn ? dateText_(paidOn) : '', how: how_(mode, note), ref: ref_(note) };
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
    flats[flat] = flats[flat] || { flat: flat, billed: {}, paid: {}, receipts: {} };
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
      if (flat) {
        flat.paid[k] = (flat.paid[k] || 0) + amt;
        // date, method and reference only: the narration holds names and account numbers
        (flat.receipts[k] = flat.receipts[k] || []).push(receipt_(amt, r[3], r[4], r[5]));
      }
    }
  });

  let water = 0;
  if (SpreadsheetApp.getActive().getSheetByName('Water')) rows_('Water').forEach(function (r) {
    const k = monthKey_(r[0]), amt = Number(r[2]) || 0;
    if (k >= start && k <= last) balance += amt;
    if (months.indexOf(k) > -1) water += amt;
  });

  if (SpreadsheetApp.getActive().getSheetByName('Other')) rows_('Other').forEach(function (r) {
    const k = r[0] ? monthKey_(r[0]).slice(0, 7) : '';
    if (r[1] === 'Income' && k >= start && k <= last) balance += Number(r[2]) || 0;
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

  const state = waterState_();
  const waterMonths = Object.keys(state.charges).sort(); // every year, so old dues stay visible
  const waterFlats = Object.keys(flats).sort().map(function (f) {
    const billed = {}, vacant = {};
    waterMonths.forEach(function (m) {
      billed[m] = waterCharge_(state, f, m);
      if (isVacant_(state, f, m)) vacant[m] = true;
    });
    return { flat: f, billed: billed, vacant: vacant, paid: state.paid[f] || {}, receipts: state.receipts[f] || {} };
  });

  // the chosen year only. Narrations hold names, so they are not sent.
  const flatOf = {};
  ['Payments', 'Water'].forEach(function (name) {
    if (!SpreadsheetApp.getActive().getSheetByName(name)) return;
    const at = name === 'Payments' ? 6 : 5;
    rows_(name).forEach(function (r) { if (r[at]) flatOf[r[at]] = String(r[1]).trim(); });
  });
  const otherIncome = SpreadsheetApp.getActive().getSheetByName('Other') ? rows_('Other')
    .filter(function (r) { return r[0] && r[1] === 'Income' && dateText_(r[0]).slice(0, 4) === year; })
    .map(function (r) {
      return { date: dateText_(r[0]), category: String(r[4]) || 'Other', amount: Number(r[2]) || 0, flat: String(r[6] || flatOf[r[5]] || '') };
    })
    .sort(function (a, b) { return b.date.localeCompare(a.date); }) : [];

  return {
    otherIncome: otherIncome,
    waterMonths: waterMonths, waterCharges: state.charges, waterFlats: waterFlats, now: now,
    year: year, months: months, water: water, collected: collected, spent: spent, balance: balance,
    flats: Object.keys(flats).sort().map(function (f) { return flats[f]; }),
    expenses: expenses
  };
}

/** Header colours, column widths and rupee formats. Changes appearance only. */
function formatSheets() {
  const ss = SpreadsheetApp.getActive();
  const money = { Flats: 'B', Payments: 'C', Expenses: 'D' };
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
    if (name === 'Expenses') sh.getRange('A2:A').setNumberFormat('dd-mmm-yyyy');
  });
}

function dateText_(v) {
  if (v instanceof Date) {
    return Utilities.formatDate(v, SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  }
  return String(v);
}

const HELP = [
  ['Each month', ''],
  ['1. Download the statement', 'Download the society account statement for the month as a PDF.'],
  ['2. Water charge', 'Society > Add cash entry > Water charge: enter the amount per flat for the bill month.'],
  ['3. Upload', 'Society > Upload statement PDF: pick the month and the file, then Read PDF.'],
  ['4. Check', 'Look at the highlighted rows first: flat, type, months and category.'],
  ['5. Save', 'Save all. A row marked red says what to change. Unticked rows wait in Review pending.'],
  ['6. Cash', 'Society > Add cash entry for anything paid or received in cash.'],
  ['', ''],
  ['Fixing things', ''],
  ['A statement row was saved wrongly', 'Upload the same statement again, tick Override under that row, correct it and Save all.'],
  ['A cash entry was saved wrongly', 'Edit or delete its row in the Payments, Water or Expenses tab.'],
  ['New owner or tenant', 'Change the names in the Residents tab.'],
  ['A flat is vacant', 'Vacant tab: flat, from month, and to month (blank while still empty). Stops the water charge only.'],
  ['The monthly fee changes', 'Flats tab: put a To month on the old row and add a new row from the next month.'],
  ['', ''],
  ['Handing over to a new admin', ''],
  ['Access', 'Share this sheet with them as Editor. They need a computer: the Society menu does not work in the phone app.'],
  ['Ownership', 'Keep the sheet and the app under the society account, not a personal one.'],
  ['Passwords', 'Never write passwords or PINs in this sheet. Hand them over in person.'],
  ['Who holds the society account', ''],
  ['Resident link', ''],
  ['', ''],
  ['Updating the app', 'Replace the files in Extensions > Apps Script and save. Then Deploy > Manage deployments > Edit > New version > Deploy.'],
  ['', ''],
  ['What the tabs hold', ''],
  ['Flats', 'Monthly fee for each flat and the months it applies to.'],
  ['Payments, Water', 'Maintenance and water received.'],
  ['Water charges', 'Water amount per flat for each bill month.'],
  ['Expenses, Other', 'Money spent, and other money received.'],
  ['Review', 'Statement rows waiting for a decision.'],
  ['Settings', 'Opening balance and the month the balance starts from.']
];

/** Creates the Help tab once. It is never overwritten, so admins can add their own notes. */
function makeHelp_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('Help');
  if (sh) return sh;
  sh = ss.insertSheet('Help', 0);
  sh.getRange(1, 1, HELP.length, 2).setValues(HELP).setWrap(true).setVerticalAlignment('top');
  sh.setColumnWidth(1, 260);
  sh.setColumnWidth(2, 640);
  HELP.forEach(function (row, i) {
    if (row[0] && !row[1] && !/holds|link/.test(row[0])) {
      sh.getRange(i + 1, 1, 1, 2).setBackground('#1f4e5f').setFontColor('#ffffff').setFontWeight('bold');
    }
  });
  return sh;
}

function showHelp() {
  SpreadsheetApp.getActive().setActiveSheet(makeHelp_());
}
