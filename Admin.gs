/** Admin screens: manual expense entry and bank statement PDF upload. */

// getUi() only works inside the Sheet, so visitors to the public web page cannot call these.
function adminOnly_() { SpreadsheetApp.getUi(); }

function showAddExpense() { showAdmin_('add', 'Add expense'); }
function showUploadPdf() { showAdmin_('pdf', 'Upload statement PDF'); }

function showAdmin_(mode, title) {
  const t = HtmlService.createTemplateFromFile('AdminForm');
  t.mode = mode;
  t.categories = CATEGORIES.map(function (c) { return c[0]; }).concat('Other');
  SpreadsheetApp.getUi().showModalDialog(t.evaluate().setWidth(900).setHeight(600), title);
}

function ensureRemarks_() {
  ['Expenses', 'NeedsReview'].forEach(function (n) {
    SpreadsheetApp.getActive().getSheetByName(n).getRange(1, 7).setValue('Remarks');
  });
}

function toDate_(iso) {
  const p = String(iso).split('-').map(Number);
  return new Date(p[0], p[1] - 1, p[2], 12);
}

function saveExpense(x) {
  adminOnly_();
  const amount = Number(x.amount);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(x.date) || !(amount > 0) || !String(x.vendor).trim()) {
    throw new Error('Enter a date, who was paid and an amount above zero.');
  }
  ensureRemarks_();
  SpreadsheetApp.getActive().getSheetByName('Expenses').appendRow(
    [toDate_(x.date), safe_(x.vendor), safe_(x.category) || 'Other', amount, 'Manual', '', safe_(x.remarks)]);
  return 'Saved.';
}

/**
 * lines: [[{x, w, t}]] in reading order. Returns the money-out rows of an HDFC-style statement.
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
    if (debit && amount > 0) out.push({ date: t.date, amount: amount, narration: t.words.join(' ').replace(/\s+/g, ' ').trim(), doubt: doubt });
  });
  return out;
}

/** Turns statement rows into proposals. Nothing is written here. */
function readStatement(lines, month) {
  adminOnly_();
  const debits = parseStatement(lines);
  if (!debits.length) throw new Error('No payments found. Is this an HDFC account statement with text (not a scan)?');
  const existing = rows_('Expenses').concat(rows_('NeedsReview'));
  const keys = {};
  existing.forEach(function (r) { keys[r[5]] = true; });
  const count = {};
  return debits.filter(function (t) { return t.date.slice(0, 7) === month; }).map(function (t) {
    const base = 'pdf:' + t.date + ':' + t.amount + ':' + t.narration.replace(/\W/g, '').slice(-30);
    count[base] = (count[base] || 0) + 1;
    const key = base + ':' + count[base];
    const hit = CATEGORIES.filter(function (c) { return c[1].test(t.narration); })[0];
    const day = toDate_(t.date).getTime();
    const duplicate = rows_('Expenses').some(function (r) {
      return String(r[5]).indexOf('pdf:') !== 0 && Number(r[3]) === t.amount && r[0] &&
        Math.abs(new Date(r[0]).getTime() - day) < 1.6 * 86400000;
    });
    let remarks = '', review = false;
    if (t.doubt) { remarks = t.doubt; review = true; }
    else if (duplicate) { remarks = 'Possibly already entered (same amount and date)'; review = true; }
    else if (/ayan jana/i.test(t.narration)) { remarks = 'Paid to Ayan: confirm purpose and B-402 adjustment'; review = true; }
    else if (!hit) { remarks = 'Please confirm what this was for'; }
    return { date: t.date, vendor: safe_(t.narration), category: hit ? hit[0] : 'Other',
      amount: t.amount, remarks: remarks, review: review, key: key, saved: !!keys[key] };
  });
}

function saveStatementRows(rows) {
  adminOnly_();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    ensureRemarks_();
    const ss = SpreadsheetApp.getActive();
    const keys = {};
    rows_('Expenses').concat(rows_('NeedsReview')).forEach(function (r) { keys[r[5]] = true; });
    let added = 0, held = 0;
    rows.forEach(function (x) {
      if (keys[x.key] || !(Number(x.amount) > 0)) return;
      keys[x.key] = true;
      const row = [toDate_(x.date), safe_(x.vendor), safe_(x.category), Number(x.amount)];
      if (x.review) {
        ss.getSheetByName('NeedsReview').appendRow(row.concat('PDF statement', x.key, safe_(x.remarks)));
        held++;
      } else {
        ss.getSheetByName('Expenses').appendRow(row.concat('PDF', x.key, safe_(x.remarks)));
        added++;
      }
    });
    return added + ' added to Expenses, ' + held + ' sent to NeedsReview.';
  } finally {
    lock.releaseLock();
  }
}
