"""
Recalculate every formula in an .xlsx file using a local LibreOffice
install, so the cached values (and any #REF!/#VALUE!/etc. errors) are
written into the file. openpyxl never evaluates formulas itself, so any
workbook built by audit.py needs this step before you trust its numbers.

Requires LibreOffice ("soffice") installed and on PATH:
  - Windows: install LibreOffice, then either add its "program" folder
    to PATH or call this script with --soffice "C:\\Program Files\\
    LibreOffice\\program\\soffice.exe"
  - macOS:   brew install --cask libreoffice
             (binary lives at /Applications/LibreOffice.app/Contents/MacOS/soffice)
  - Linux:   sudo apt install libreoffice   (or your distro's equivalent)

Usage:
    python recalc.py output.xlsx [--soffice /path/to/soffice] [--timeout 60]

Exits non-zero only if soffice could not be run at all. A workbook that
recalculates cleanly but contains formula errors still exits 0 — check
the printed JSON's "status" field ("success" vs "errors_found").
"""

import argparse
import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from openpyxl import load_workbook

ERROR_VALUES = {"#REF!", "#VALUE!", "#DIV/0!", "#NAME?", "#N/A", "#NULL!", "#NUM!"}


def find_soffice(explicit: str | None) -> str:
    if explicit:
        return explicit
    for candidate in ("soffice", "libreoffice"):
        found = shutil.which(candidate)
        if found:
            return found
    mac_default = "/Applications/LibreOffice.app/Contents/MacOS/soffice"
    if Path(mac_default).exists():
        return mac_default
    raise FileNotFoundError(
        "Could not find 'soffice' on PATH. Install LibreOffice or pass "
        "--soffice /full/path/to/soffice"
    )


def recalculate(path: str, soffice: str | None = None, timeout: int = 60) -> dict:
    soffice_bin = find_soffice(soffice)
    path = Path(path).resolve()
    if not path.exists():
        return {"error": f"File not found: {path}"}

    with tempfile.TemporaryDirectory() as tmpdir:
        # Converting to xlsx via headless LibreOffice forces a full
        # recalculation of every formula and writes cached values.
        cmd = [
            soffice_bin,
            "--headless",
            "--norestore",
            "--convert-to",
            "xlsx",
            "--outdir",
            tmpdir,
            str(path),
        ]
        try:
            subprocess.run(cmd, capture_output=True, timeout=timeout, check=True)
        except subprocess.CalledProcessError as e:
            return {"error": f"soffice failed: {e.stderr.decode(errors='replace')[:2000]}"}
        except subprocess.TimeoutExpired:
            return {"error": f"soffice timed out after {timeout}s"}

        converted = Path(tmpdir) / path.name
        if not converted.exists():
            return {"error": "soffice did not produce an output file"}
        shutil.copy(converted, path)

    wb = load_workbook(path, data_only=True)
    total_formulas = 0
    total_errors = 0
    error_summary = {}

    wb_formulas = load_workbook(path, data_only=False)
    for sheet_name in wb.sheetnames:
        ws_values = wb[sheet_name]
        ws_formulas = wb_formulas[sheet_name]
        for row in ws_formulas.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    total_formulas += 1
                    value_cell = ws_values.cell(row=cell.row, column=cell.column)
                    val = value_cell.value
                    if isinstance(val, str) and val in ERROR_VALUES:
                        total_errors += 1
                        error_summary.setdefault(val, []).append(
                            f"{sheet_name}!{cell.coordinate}"
                        )

    return {
        "status": "errors_found" if total_errors else "success",
        "total_formulas": total_formulas,
        "total_errors": total_errors,
        "error_summary": {k: v[:100] for k, v in error_summary.items()},
    }


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("path")
    parser.add_argument("--soffice", default=None)
    parser.add_argument("--timeout", type=int, default=60)
    args = parser.parse_args()

    try:
        result = recalculate(args.path, args.soffice, args.timeout)
    except FileNotFoundError as e:
        result = {"error": str(e)}

    print(json.dumps(result, indent=2))
    sys.exit(1 if "error" in result else 0)
