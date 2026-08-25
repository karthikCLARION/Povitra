# Revenue VE Audit — local version

Local, runnable version of the Clarion PMO "Revenue VE Audit" process: takes
the weekly `Revenue report_Week NN.xlsx` file, flags Full-Time-mode rate
discrepancies, reconciles invoice totals, and drafts SDM emails for anything
flagged.

## What it does

For every row where `Mode = "Full Time"`:

| Duration | Expected Amount |
|---|---|
| Weekly | `Rate` |
| BiWeekly | `Rate / 40 * 80` |
| Monthly | `Rate / 40 * 184` |
| anything else | flagged `Duration Not Covered` — never guessed |

`Status = DISCREPANCY` when `|Amount − Expected Amount| > $1` **and** `> 1%`
of the Expected Amount. Otherwise `OK`. Non-Full-Time rows are marked
`Not In Scope` for this check (but stay in the tracker).

Every line, regardless of Mode, also gets a standing **Invoice Amount
reconciliation**: how many lines share its `Inv.No`, the sum of `Amount`
across those lines, and whether that sum matches the invoice's `Invoice
Amount` column (`MATCH` / `MISMATCH`). This is informational only — a
MISMATCH by itself is **not** grounds for an SDM email, only a `DISCREPANCY`
in the Status column is.

All new columns are written as real Excel formulas (not Python-computed
literals), so the sheet recalculates if you edit an input cell.

## Setup

```bash
python -m venv venv
source venv/bin/activate      # Windows: venv\Scripts\activate
pip install -r requirements.txt
```

You also need **LibreOffice** installed locally (used headlessly just to
recalculate formulas — openpyxl never evaluates them itself):

- Windows/macOS: install LibreOffice normally.
- Linux: `sudo apt install libreoffice` (or your distro's equivalent).

If `soffice` isn't on your PATH, pass `--soffice /full/path/to/soffice` to
`run_audit.py` or `recalc.py`.

## Usage

Run the whole pipeline (build tracker → recalculate → draft emails) in one
shot:

```bash
python run_audit.py "Revenue report_Week21.xlsx" "Week21_Full_Time_Tracker.xlsx" --emails-out week21_emails.md
```

This prints a build summary, the recalc result (`status`, `total_formulas`,
`total_errors` — treat any `errors_found` as a hard stop before shipping the
file), and either writes `week21_emails.md` or prints "zero DISCREPANCY rows"
if there's nothing to escalate.

Or run each step by hand:

```bash
python audit.py "Revenue report_Week21.xlsx" "Week21_Full_Time_Tracker.xlsx"
python recalc.py "Week21_Full_Time_Tracker.xlsx"
python generate_emails.py "Week21_Full_Time_Tracker.xlsx" --out week21_emails.md
```

## Files

- `audit.py` — reads the raw report, appends the audit + invoice-reconciliation
  columns as formulas, applies Arial font and row-level conditional
  formatting by Status (DISCREPANCY red / OK green / Duration Not Covered
  yellow / Not In Scope grey).
- `recalc.py` — recalculates the workbook with a local LibreOffice install
  and reports formula-error counts.
- `generate_emails.py` — after recalc, drafts one email per SDM with at
  least one DISCREPANCY row, in the confirmed template (`To:` left blank —
  fill in recipients yourself; nothing here sends mail).
- `run_audit.py` — chains all three steps.

## Getting the weekly source file

This local version expects the raw `Revenue report_Week NN.xlsx` file
already sitting on disk — it doesn't include a SharePoint connector. Two
ways to get the file locally each week:

1. **Manual download** — grab it from `Shared Documents/New PMO/Audit
   Repository/Revenue VE Audit` in SharePoint (site `PMOTeam`) and drop it
   next to these scripts.
2. **Microsoft Graph API** — if you want this automated end-to-end, register
   an app in Entra ID with `Sites.Read.All` (or narrower, scoped to the
   PMOTeam site), then use the `msgraph-sdk` or plain `requests` against
   `https://graph.microsoft.com/v1.0/sites/{site-id}/drive/root:/{path}:/content`
   to pull the newest file before calling `run_audit.py`. That part is
   intentionally left out here since it needs your own app registration and
   credentials — happy to help wire it up if you want to go that route.

## Notes / known assumptions (carried over from the process doc)

- Only `Weekly`, `BiWeekly`, and `Monthly` are covered `Duration` values —
  anything else is flagged for manual review rather than guessed.
- The $1 / 1% tolerance band absorbs rounding noise; anything past both
  thresholds is a real discrepancy.
- A flagged `Monthly` row whose `From`/`To` span is notably shorter or
  longer than ~20–26 business days deserves a human glance before treating
  it as a true rate error (the fixed 184-hour standard will naturally look
  off against a non-standard period length). This script doesn't auto-flag
  that caveat — add it if you want it enforced in code rather than by eye.
