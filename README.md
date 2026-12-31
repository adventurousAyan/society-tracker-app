# Society Maintenance Tracker: setup

1. Sign in with the society Gmail account. Create a **new, blank** Google Sheet.
   Don't reuse the old .xlsx, and never store passwords or PINs in this one.
2. In the Sheet: File > Settings, set the time zone to India.
3. Extensions > Apps Script. Replace Code.gs with the supplied code.
   Add an HTML file named `Index` and paste in Index.html.
4. In the editor, run `setup` once and allow the permissions.
5. **Flats** is pre-filled with A-101 to B-503 at 2500 from 2027-01; check it.
   In **Settings**, enter the society's cash plus bank balance on 31 Dec 2026.
   Dues from 2026 are not carried over; they stay in the old sheet.
6. In Gmail, create a filter that applies the label `society-expense` to payment emails.
7. Reload the Sheet and use Society > Import emails now.
   For older mail, run `importAllHistory` in the editor.
   Expenses before the balance start month (2027-01, or a `Balance start month` row in Settings)
   show as history and do not change the balance.
   Then run Society > Tidy up sheet formatting.
8. Deploy > New deployment > Web app. Execute as **Me**, access **Anyone**. Share the link.

## Monthly use
- Admins (Sheet editors) add rows in **Payments**, e.g. 2027-01 | A-101 | 2500.
  Month = the month the payment is for.
- Cash expenses: add a row in **Expenses** with date, vendor, category and amount.
- **NeedsReview**: fix the amount, select the row, then Society > Approve selected review row.
  Leave rejected rows there; deleting one lets the email be imported again.
- Fee change: put an end month on the old Flats row and add a new row.

## Good to know
- Anyone with the link can see flat-wise dues and expenses.
- Importing runs hourly and needs email text; amounts inside PDF attachments are not read.
- After editing code, use Deploy > Manage deployments > Edit > New version.

## Admin screens (Sheet editors only)
Add `Admin.gs` (script) and `AdminForm.html` (HTML file named `AdminForm`), save and reload the Sheet.
- **Society > Add expense**: manual entry with admin-only remarks.
- **Society > Upload statement PDF**: pick a month and an HDFC statement. Money-out rows are listed
  for review; doubtful ones go to NeedsReview with a remark. The PDF password stays in the browser.

## Old history (one time)
Add `History.gs`, put `History sheet link` and the old Google Sheet's link in Settings, run `importHistory`.
