"""
Draft one SDM notification email per SDM that has at least one row flagged
DISCREPANCY by the official Status column (the per-resource Rate/Duration
check from audit.py) — never from the Invoice Amount reconciliation columns
on their own; a Sum-of-Invoice MISMATCH alone is not grounds for an email.

Only run this AFTER recalc.py, so the Status/Expected Amount formulas have
real cached values instead of reading back as None.

Usage:
    python generate_emails.py <tracker.xlsx> [--out drafts.md]

Recipients are left blank ("To: ") — fill those in manually before sending;
there is no send-capable step here on purpose.
"""

import argparse
import sys
from openpyxl import load_workbook

EMAIL_TEMPLATE = """Hi {sdm_first_name},

As part of the ongoing invoice audit, we reviewed the VE rates within the project and validated the billed rates against the Rate Master. During the validation, we identified discrepancies for the below resources:

{team_member_lines}

| SDM | Reporting Manager | Customer | Team Member | Emp ID | Invoice No | Description | Mode | Efforts | Rate (USD) | Amount Invoiced (USD) |
|---|---|---|---|---|---|---|---|---|---|---|
{table_rows}

Could you please help us understand the reason for this variance and confirm if this was an expected or approved deviation?
Your clarification will help us complete the audit validation.

Regards,
Povitra F
Executive – Process and Audit
"""


def load_flagged_rows(path: str):
    wb = load_workbook(path, data_only=True)
    ws = wb.active

    headers = {}
    for cell in ws[1]:
        if cell.value is not None:
            headers[str(cell.value).strip()] = cell.column - 1  # 0-based for row tuples

    required = ["SDM", "Manager", "Customer Name", "Team Member", "Emp ID", "Inv.No",
                "Description", "Mode", "Efforts", "Rate", "Amount",
                "Expected Amount (USD)", "Status"]
    missing = [h for h in required if h not in headers]
    if missing:
        raise ValueError(
            f"Tracker is missing column(s) needed for email drafting: {missing}. "
            "Did you run recalc.py on it first?"
        )

    flagged = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        status = row[headers["Status"]]
        if status == "DISCREPANCY":
            flagged.append({h: row[idx] for h, idx in headers.items()})
    return flagged


def fmt_no_decimals(value):
    try:
        return f"{float(value):,.0f}"
    except (TypeError, ValueError):
        return str(value)


def fmt_2_decimals(value):
    try:
        return f"{float(value):,.2f}"
    except (TypeError, ValueError):
        return str(value)


def draft_emails(flagged_rows) -> str:
    by_sdm = {}
    for r in flagged_rows:
        by_sdm.setdefault(r["SDM"] or "(unknown SDM)", []).append(r)

    drafts = []
    for sdm, rows in sorted(by_sdm.items()):
        sdm_first_name = str(sdm).split()[0] if sdm and sdm != "(unknown SDM)" else sdm

        team_member_lines = "\n".join(
            f"Team Member: {r['Team Member']} — Mode: Full-Time — "
            f"Rate as per Rate Master: {fmt_no_decimals(r['Expected Amount (USD)'])} — "
            f"Rate Billed in Invoice: {fmt_no_decimals(r['Amount'])}"
            for r in rows
        )

        table_rows = "\n".join(
            f"| {sdm} | {r['Manager']} | {r['Customer Name']} | {r['Team Member']} | "
            f"{r['Emp ID']} | {r['Inv.No']} | {r['Description']} | {r['Mode']} | "
            f"{r['Efforts']} | {fmt_2_decimals(r['Rate'])} | {fmt_2_decimals(r['Amount'])} |"
            for r in rows
        )

        email = EMAIL_TEMPLATE.format(
            sdm_first_name=sdm_first_name,
            team_member_lines=team_member_lines,
            table_rows=table_rows,
        )
        drafts.append(f"## To SDM: {sdm}\nTo: \n\n{email}")

    if not drafts:
        return "No DISCREPANCY rows found — no SDM emails to draft for this run.\n"

    return "\n\n---\n\n".join(drafts)


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("tracker")
    parser.add_argument("--out", default=None, help="Write drafts to this file instead of stdout")
    args = parser.parse_args()

    rows = load_flagged_rows(args.tracker)
    text = draft_emails(rows)

    if args.out:
        with open(args.out, "w", encoding="utf-8") as f:
            f.write(text)
        print(f"Wrote {len(rows)} flagged row(s) across drafts to {args.out}")
    else:
        print(text)
