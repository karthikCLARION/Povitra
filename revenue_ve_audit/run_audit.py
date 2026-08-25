"""
End-to-end runner for the Revenue VE Audit:

    1. audit.py           -> builds the tracker workbook (formulas only)
    2. recalc.py           -> recalculates it with LibreOffice, checks for
                               formula errors
    3. generate_emails.py  -> drafts one email per SDM with a DISCREPANCY row

Usage:
    python run_audit.py <input.xlsx> <output_tracker.xlsx> [--emails-out drafts.md] [--soffice /path/to/soffice]

Example:
    python run_audit.py "Revenue report_Week21.xlsx" "Week21_Full_Time_Tracker.xlsx" --emails-out week21_emails.md
"""

import argparse
import json
import sys

from audit import build_tracker
from recalc import recalculate
from generate_emails import load_flagged_rows, draft_emails


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("input_xlsx")
    parser.add_argument("output_xlsx")
    parser.add_argument("--emails-out", default=None, help="Path to write SDM email drafts (markdown)")
    parser.add_argument("--soffice", default=None, help="Explicit path to the soffice binary")
    parser.add_argument("--timeout", type=int, default=60)
    args = parser.parse_args()

    print(f"[1/3] Building tracker from {args.input_xlsx} ...")
    summary = build_tracker(args.input_xlsx, args.output_xlsx)
    print(json.dumps(summary, indent=2))

    print(f"[2/3] Recalculating {args.output_xlsx} with LibreOffice ...")
    recalc_result = recalculate(args.output_xlsx, soffice=args.soffice, timeout=args.timeout)
    print(json.dumps(recalc_result, indent=2))

    if "error" in recalc_result:
        print("Recalc could not run — fix this before trusting the tracker's numbers.", file=sys.stderr)
        sys.exit(1)
    if recalc_result.get("status") == "errors_found":
        print(
            "WARNING: recalc found formula errors — inspect error_summary above "
            "before treating this tracker as final.",
            file=sys.stderr,
        )

    print("[3/3] Drafting SDM emails for DISCREPANCY rows ...")
    flagged = load_flagged_rows(args.output_xlsx)
    text = draft_emails(flagged)

    if args.emails_out:
        with open(args.emails_out, "w", encoding="utf-8") as f:
            f.write(text)
        print(f"{len(flagged)} DISCREPANCY row(s) -> emails written to {args.emails_out}")
    else:
        print(text)

    if not flagged:
        print("Zero DISCREPANCY rows this run — nothing to escalate.")


if __name__ == "__main__":
    main()
