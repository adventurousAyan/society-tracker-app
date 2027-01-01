# Society Maintenance Tracker

A free maintenance, water and expense tracker for a housing society, built on a Google Sheet and Apps Script. Admins update it from the sheet; residents view it through a web link. The bank statement is the source (Gmail is not read).

## What residents see
- Year view of monthly maintenance, water, expenses and other income, with dues and closing balance.
- Tap a paid maintenance or water cell to see the amount, date, method and transaction reference.
- A water month is the month the bill was raised. Payment is due the following month.

The web app is open to anyone with the link. Bank narrations, which hold names and account numbers, are not shown there.

## What admins do (Society menu in the sheet)
- **Upload statement PDF**: HDFC account statement. The password stays in the browser. Check the highlighted rows, then Save all. Unticked rows wait in Review.
  - **+ Add** splits one payment into several lines, each with its own category.
  - **Override** refiles a row that was already saved: its old entries are replaced.
- **Review pending**: finish the waiting rows.
- **Add cash entry**: cash received or spent, and the monthly water charge per flat.
- **Tidy up sheet formatting**.
- **Help**: creates a tab with the monthly steps and handover notes.

**Vacant flats:** add a row in the `Vacant` tab (flat, from month, to month; leave the last blank while it is still empty). No water is charged for those months. Maintenance is unaffected.

A payment clears the oldest unpaid water month unless the admin changes **Water for**.

## Files
| File | Type in Apps Script | Purpose |
|---|---|---|
| `Code.gs` | Script | Sheet setup, menu and data for the web app |
| `Admin.gs` | Script | Statement reading, saving and cash entries |
| `History.gs` | Script | One-time imports from older sheets (optional) |
| `Index.html` | HTML | Resident view |
| `AdminForm.html` | HTML | Admin dialogs |

## Setup
1. In a new Google Sheet, open Extensions > Apps Script.
2. Add the files above, with the same names.
3. Run `setup` once, fill in the `Flats` and `Residents` tabs, and enter `Opening balance` in `Settings`.
4. Deploy > New deployment > Web app. Execute as **Me**, access **Anyone**.

## Updating the code
1. Replace the file contents and save each file.
2. For changes to the resident view (`Code.gs`, `Index.html` or anything they use): Deploy > Manage deployments > Edit > Version: **New version** > Deploy. The link stays the same.
3. Admin dialogs use the saved code; reload the sheet.

## Settings tab
| Key | Meaning |
|---|---|
| `Opening balance` | Bank balance before the start month |
| `Balance start month` | `yyyy-mm`, default `2027-01`. Earlier entries do not change the balance |
| `Adjustment flat`, `Adjustment payee` | Optional: a resident who pays society costs and offsets them |
| `History sheet link`, `Water history link` | Only for the one-time imports |

## Old history (one time)
With `History.gs` added and the links set in `Settings`, run `importHistory`, then `importWaterHistory`. `import2025` is specific to one older sheet layout.

## Privacy
Keep resident names, phone numbers, statements and payment data out of this repository. They belong in the sheet only. Share the sheet itself only with admins.
