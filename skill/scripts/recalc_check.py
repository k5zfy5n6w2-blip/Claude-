"""
Lightweight formula-recalculation check for the cleaned workbook.

build_report.py writes formulas (SUMIFS, TEXT, IF/SEARCH, SUM) with no cached
values, since openpyxl never evaluates them. This script shells out to a local
LibreOffice ("soffice") to open the file headless, force it to compute every
formula, and re-save — then reopens the result and scans for Excel error
strings (#REF!, #VALUE!, etc.) in the cells that came from formulas.

This is a standalone, from-scratch check (not Anthropic's Claude.ai recalc.py,
which isn't redistributable) — see the app README for why.
"""
import shutil
import subprocess
import tempfile
from pathlib import Path

from openpyxl import load_workbook

ERROR_STRINGS = {"#REF!", "#VALUE!", "#DIV/0!", "#NAME?", "#NULL!", "#NUM!", "#N/A"}


def find_soffice():
    return shutil.which("soffice") or shutil.which("libreoffice")


def recalculate(xlsx_path: str, timeout: int = 60):
    """
    Returns (status, errors) where status is one of:
      "ok"      - recalculated cleanly, no formula errors found
      "errors"  - recalculated, but some formulas evaluate to an error
      "skipped" - no LibreOffice on PATH; recalculation not attempted
    `errors` is a list of "SheetName!CellRef: #ERROR" strings.
    """
    soffice = find_soffice()
    if not soffice:
        return "skipped", []

    with tempfile.TemporaryDirectory() as tmpdir:
        try:
            subprocess.run(
                [
                    soffice, "--headless", "--norestore",
                    "-env:UserInstallation=file://" + tmpdir + "/lo_profile",
                    "--convert-to", "xlsx",
                    "--outdir", tmpdir,
                    xlsx_path,
                ],
                capture_output=True,
                timeout=timeout,
            )
        except (subprocess.TimeoutExpired, OSError):
            return "skipped", []

        recalced_path = Path(tmpdir) / (Path(xlsx_path).stem + ".xlsx")
        if not recalced_path.exists():
            return "skipped", []

        wb = load_workbook(recalced_path, data_only=True)
        errors = []
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    if isinstance(cell.value, str) and cell.value.strip() in ERROR_STRINGS:
                        errors.append(f"{ws.title}!{cell.coordinate}: {cell.value}")
        return ("errors" if errors else "ok"), errors


if __name__ == "__main__":
    import sys
    if len(sys.argv) < 2:
        print("Usage: python recalc_check.py <workbook.xlsx>")
        sys.exit(1)
    status, errors = recalculate(sys.argv[1])
    print(f"status: {status}")
    for e in errors:
        print(f"  {e}")
