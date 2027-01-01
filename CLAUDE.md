# Context for Claude

Maintenance tracker for one housing society (30 flats, `A-101` to `A-503` and `B-101` to `B-503`), built as a Google Sheet with bound Apps Script. See `README.md` for features and setup.

## Rules
- **This repository is public.** Never commit resident names, flat-wise payment data, phone or account numbers, bank statements, sheet links or credentials. One-off data imports stay out of the repo.
- Rules tied to a person (such as the expense adjustment) live in the `Settings` tab, not in code.
- The web app is public to anyone with the link. Never send bank narrations or names to it; only date, amount, method and reference (`ref_`, `how_` in `Code.gs`).
- Keep the web app URL: deploy as a new version of the existing deployment.
- The owner copies files into the Apps Script editor by hand. Say which files changed and whether a new deployment version is needed.

## Decisions
- The bank statement PDF is the source. Gmail import is off.
- Water is tracked separately from maintenance.
- Maintenance counts from the month it was paid, never an earlier one.
- A water payment clears the oldest unpaid month unless `For month` says otherwise.
- A water month is the bill month; payment is due the following month.
- A-block and B-block bills stay separate categories. Do not merge categories.
- Category names are in Title Case (`catName_`).
- The balance counts only from `Balance start month`; older history is for viewing.

## Data model (sheet tabs)
| Tab | Columns |
|---|---|
| `Flats` | Flat, Monthly fee, From month, To month (one row per fee period) |
| `Payments` | Month, Flat, Amount, Paid on, Mode, Note, Key |
| `Water` | Month received, Flat, Amount, Paid on, Note, Key, For month |
| `Water charges` | Month, Amount per flat |
| `Expenses` | Date, Vendor, Category, Amount, Source, Message ID or Key, Remarks |
| `Other` | Date, Type (Income or Ignored), Amount, Note, Category, Key, Flat |
| `Review` | Unticked statement rows waiting for a decision |
| `Residents` | Flat, Owner, Tenant |
| `Vacant` | Flat, From month, To month (no water charge; maintenance still applies) |
| `Settings` | Key, Value |

`Key` starts with `pdf:` for statement rows. It marks a row as already saved, and Override replaces every entry that carries it.

## Gotchas
- Not every browser has a month picker; admin forms use `monthPicker` and `monthOptions`.
- `saveRows` returns either a message or `{errors: [{key, message}]}`.
- Sheets may turn `yyyy-mm` text into dates; read months through `monthKey_`.
- Apps Script's function dropdown lists only the open file's functions.
- `tidyFlats_` (run by `import2025`) collapses `Flats` to one row per flat and would lose fee periods. Do not rerun it.
- HTML and script files cannot share a name, hence `AdminForm.html`.

## Testing
No test suite. Test locally in Node by mocking `SpreadsheetApp` and other globals, and render the HTML in Playwright with a mocked `google.script.run`.
