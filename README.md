# Society Maintenance Tracker

Google Sheet + Apps Script. Gmail is not read; the bank statement is the source.

## Setup
1. In a new Google Sheet, open Extensions > Apps Script.
2. Add script files `Code` and `Admin`, and HTML files `Index` and `AdminForm`.
3. Run `setup` once, check the `Flats` tab, and enter `Opening balance` in `Settings`.
4. Deploy > New deployment > Web app. Execute as **Me**, access **Anyone**.

## Each month (Society menu)
- **Upload statement PDF**: check the highlighted rows, then Save all. Unticked rows wait in Review.
- **Review pending**: finish the waiting rows.
- **Add cash entry**: cash received or spent.

Expenses and receipts before 2027-01 (or `Balance start month` in Settings) do not change the balance.

## Old history (one time)
Add `History.gs`, put `History sheet link` in Settings, run `importHistory`.

## Water
- Monthly charge per flat: **Society > Add cash entry > Water charge** (kept in the `Water charges` tab).
- A payment clears the oldest unpaid month unless the admin changes **Water for**.
- Past payments: add `Water history link` in `Settings`, then run `importWaterHistory` once.
