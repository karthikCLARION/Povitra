"""
Revenue VE Audit — Full-Time Rate/Duration Discrepancy Tracker
================================================================

Implements the Clariontech PMO Revenue VE Audit methodology:

  1. Only rows where Mode == "Full Time" are in scope for the rate check.
     All other Mode values (Part Time, Hourly, ...) are marked
     "Not In Scope" for that check, but are kept in the tracker (they're
     needed for the invoice reconciliation in step 3).

  2. Duration decides the Expected Amount formula:
        Weekly    -> Expected Amount = Rate
        BiWeekly  -> Expected Amount = Rate / 40 * 80
        Monthly   -> Expected Amount = Rate / 40 * 184
        anything else -> "Duration Not Covered" (flag for manual review,
                          never guess a formula)

     Status = DISCREPANCY if the absolute difference between Amount and
     Expected Amount is BOTH more than $1 AND more than 1% of the
     Expected Amount. Otherwise OK. This Status column is the one and
     only official discrepancy flag that should drive any follow-up
     (e.g. SDM emails — see generate_emails.py).

  3. Standing Invoice Amount reconciliation (informational only, does
     NOT drive discrepancy emails on its own): every line on the same
     Inv.No is summed and compared against the Invoice Amount column,
     since Invoice Amount is a per-invoice total shared across every
     line on that invoice, not a per-resource figure.

All computed columns are written as *live Excel formulas*, not
Python-computed literals, so the sheet recalculates if someone tweaks an
input cell. openpyxl does not evaluate formulas itself — run recalc.py
against the output file afterwards (requires LibreOffice) to populate
cached values and confirm there are zero formula errors before treating
the file as final.

Usage:
    python audit.py <input.xlsx> <output.xlsx>
"""

import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Config — column headers this script looks for in the source report, and
# the new columns it appends. Edit here if a future report renames a header.
# ---------------------------------------------------------------------------

REQUIRED_SOURCE_HEADERS = ["Mode", "Rate", "Amount", "Duration", "Inv.No", "Invoice Amount"]

NEW_HEADERS = [
    "Standard Hours Used",
    "Expected Amount (USD)",
    "Variance (USD)",
    "Variance (%)",
    "Status",
    "People/Lines on this Invoice",
    "Sum of Amount for this Invoice",
    "Invoice Total Reconciles?",
]

FONT_NAME = "Arial"

FILL_DISCREPANCY = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
FILL_OK = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
FILL_DURATION_NOT_COVERED = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
FILL_NOT_IN_SCOPE = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")


def _load_workbook_robust(input_path: str):
    """
    Some real-world weekly reports carry a malformed stylesheet (seen in
    practice: a fill entry openpyxl's strict schema rejects with
    `TypeError: expected <class 'openpyxl.styles.fills.Fill'>`) that has
    nothing to do with the data itself. If a plain load_workbook() hits
    that, round-trip the file through headless LibreOffice once — that
    normalizes the stylesheet — and load the cleaned copy instead.
    """
    try:
        return load_workbook(input_path)
    except TypeError as e:
        if "Fill" not in str(e):
            raise
        soffice = shutil.which("soffice") or shutil.which("libreoffice")
        if not soffice:
            raise RuntimeError(
                "This file has a malformed stylesheet openpyxl can't read "
                "(unrelated to the audit data). Normally re-saving it "
                "through LibreOffice fixes this, but 'soffice' isn't on "
                "PATH here — install LibreOffice, or open and re-save the "
                "file once in Excel/LibreOffice yourself, then retry."
            ) from e
        with tempfile.TemporaryDirectory() as tmpdir:
            subprocess.run(
                [soffice, "--headless", "--norestore", "--convert-to", "xlsx",
                 "--outdir", tmpdir, str(Path(input_path).resolve())],
                capture_output=True, timeout=60, check=True,
            )
            cleaned = Path(tmpdir) / Path(input_path).name
            wb = load_workbook(cleaned)
            wb._cleaned_from_malformed_stylesheet = True  # surfaced in summary
            return wb


def find_header_map(ws, header_row=1):
    """Map header text -> 1-based column index, scanning header_row."""
    headers = {}
    for cell in ws[header_row]:
        if cell.value is not None:
            headers[str(cell.value).strip()] = cell.column
    return headers


def find_last_data_row(ws, anchor_col_idx, header_row=1):
    """Last row (1-based) that has a non-empty value in the anchor column."""
    last_row = header_row
    for row in range(header_row + 1, ws.max_row + 1):
        if ws.cell(row=row, column=anchor_col_idx).value not in (None, ""):
            last_row = row
    return last_row


def build_tracker(input_path: str, output_path: str, header_row: int = 1) -> dict:
    """
    Read the raw weekly Revenue Report at input_path, append the audit
    columns as formulas, apply Arial font + status-based row fills, and
    save to output_path.

    Returns a small summary dict (does NOT reflect real Status values,
    since those only exist after recalc — see recalc.py / run_audit.py).
    """
    wb = _load_workbook_robust(input_path)
    ws = wb.active

    headers = find_header_map(ws, header_row)
    missing = [h for h in REQUIRED_SOURCE_HEADERS if h not in headers]
    if missing:
        raise ValueError(
            f"Source file is missing required column(s): {missing}. "
            f"Found headers: {list(headers.keys())}"
        )

    mode_col = get_column_letter(headers["Mode"])
    rate_col = get_column_letter(headers["Rate"])
    amount_col = get_column_letter(headers["Amount"])
    duration_col = get_column_letter(headers["Duration"])
    invno_col = get_column_letter(headers["Inv.No"])
    invamt_col = get_column_letter(headers["Invoice Amount"])

    last_row = find_last_data_row(ws, headers["Amount"], header_row)
    if last_row <= header_row:
        raise ValueError("No data rows found below the header row.")

    first_new_col = ws.max_column + 1
    new_col_letters = {}
    for i, name in enumerate(NEW_HEADERS):
        col_idx = first_new_col + i
        letter = get_column_letter(col_idx)
        new_col_letters[name] = letter
        cell = ws.cell(row=header_row, column=col_idx, value=name)
        cell.font = Font(name=FONT_NAME, bold=True)
        cell.alignment = Alignment(wrap_text=True, vertical="center")

    shu = new_col_letters["Standard Hours Used"]
    ea = new_col_letters["Expected Amount (USD)"]
    vu = new_col_letters["Variance (USD)"]
    vp = new_col_letters["Variance (%)"]
    status = new_col_letters["Status"]
    lines_on_inv = new_col_letters["People/Lines on this Invoice"]
    sum_on_inv = new_col_letters["Sum of Amount for this Invoice"]
    reconciles = new_col_letters["Invoice Total Reconciles?"]

    inv_range_no = f"${invno_col}${header_row + 1}:${invno_col}${last_row}"
    inv_range_amt = f"${amount_col}${header_row + 1}:${amount_col}${last_row}"

    for r in range(header_row + 1, last_row + 1):
        mode = f"{mode_col}{r}"
        rate = f"{rate_col}{r}"
        amount = f"{amount_col}{r}"
        duration = f"{duration_col}{r}"
        invno = f"{invno_col}{r}"
        invamt = f"{invamt_col}{r}"

        ws[f"{shu}{r}"] = (
            f'=IF({duration}="Weekly",40,IF({duration}="BiWeekly",80,'
            f'IF({duration}="Monthly",184,"")))'
        )

        ws[f"{ea}{r}"] = (
            f'=IF({mode}<>"Full Time","",'
            f'IF({duration}="Weekly",{rate},'
            f'IF({duration}="BiWeekly",{rate}/40*80,'
            f'IF({duration}="Monthly",{rate}/40*184,""))))'
        )

        ws[f"{vu}{r}"] = (
            f'=IF(OR({mode}<>"Full Time",{ea}{r}="",NOT(ISNUMBER({ea}{r}))),"",'
            f'{amount}-{ea}{r})'
        )

        ws[f"{vp}{r}"] = (
            f'=IF(OR({vu}{r}="",{ea}{r}=0),"",{vu}{r}/{ea}{r})'
        )

        ws[f"{status}{r}"] = (
            f'=IF({mode}<>"Full Time","Not In Scope",'
            f'IF(AND({duration}<>"Weekly",{duration}<>"BiWeekly",{duration}<>"Monthly"),'
            f'"Duration Not Covered",'
            f'IF(AND(ABS({vu}{r})>1,ABS({vu}{r})>0.01*{ea}{r}),"DISCREPANCY","OK")))'
        )

        ws[f"{lines_on_inv}{r}"] = f'=COUNTIF({inv_range_no},{invno})'
        ws[f"{sum_on_inv}{r}"] = f'=SUMIF({inv_range_no},{invno},{inv_range_amt})'
        ws[f"{reconciles}{r}"] = (
            f'=IF(ABS({sum_on_inv}{r}-{invamt})<0.01,"MATCH","MISMATCH")'
        )

    # Arial everywhere in the used range.
    for row in ws.iter_rows(min_row=header_row, max_row=last_row, max_col=first_new_col + len(NEW_HEADERS) - 1):
        for cell in row:
            existing = cell.font
            cell.font = Font(
                name=FONT_NAME,
                bold=existing.bold if existing else False,
                size=existing.size if existing and existing.size else 10,
            )

    ws.freeze_panes = ws.cell(row=header_row + 1, column=1).coordinate

    # Row-level conditional formatting keyed off the Status column.
    last_col_letter = get_column_letter(first_new_col + len(NEW_HEADERS) - 1)
    full_row_range = f"A{header_row + 1}:{last_col_letter}{last_row}"

    ws.conditional_formatting.add(
        full_row_range,
        FormulaRule(formula=[f'${status}{header_row + 1}="DISCREPANCY"'], fill=FILL_DISCREPANCY),
    )
    ws.conditional_formatting.add(
        full_row_range,
        FormulaRule(formula=[f'${status}{header_row + 1}="OK"'], fill=FILL_OK),
    )
    ws.conditional_formatting.add(
        full_row_range,
        FormulaRule(formula=[f'${status}{header_row + 1}="Duration Not Covered"'], fill=FILL_DURATION_NOT_COVERED),
    )
    ws.conditional_formatting.add(
        full_row_range,
        FormulaRule(formula=[f'${status}{header_row + 1}="Not In Scope"'], fill=FILL_NOT_IN_SCOPE),
    )

    # Reasonable column widths for the new columns only (leave originals alone).
    for name, letter in new_col_letters.items():
        ws.column_dimensions[letter].width = max(14, min(28, len(name) + 2))

    wb.save(output_path)

    return {
        "input": input_path,
        "output": output_path,
        "header_row": header_row,
        "last_data_row": last_row,
        "rows_processed": last_row - header_row,
        "new_columns": {name: letter for name, letter in new_col_letters.items()},
        "note": "Status values are formulas only until you run recalc.py on the output file.",
    }


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("Usage: python audit.py <input.xlsx> <output.xlsx>")
        sys.exit(1)
    summary = build_tracker(sys.argv[1], sys.argv[2])
    print(summary)
