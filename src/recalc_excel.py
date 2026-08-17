"""
openpyxl writes formulas as strings with no cached values, so anything
reading the file with data_only=True (or just opening it in a fast
previewer) sees blanks until a real spreadsheet engine has calculated it.
LibreOffice isn't available in this environment, so this uses the actual
Excel install via COM automation instead: open the workbook, force a full
recalculation, check every sheet for #REF!/#VALUE!/#N/A-style errors, then
save in place so the cached values are baked into the file.

Usage: python recalc_excel.py <path-to-xlsx>
"""

import sys
from pathlib import Path

import win32com.client

ERROR_PREFIXES = ("#REF!", "#VALUE!", "#N/A", "#NAME?", "#DIV/0!", "#NULL!", "#NUM!")


def recalc(path: Path) -> None:
    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        wb = excel.Workbooks.Open(str(path))
        excel.CalculateFullRebuild()
        excel.CalculateUntilAsyncQueriesDone()

        errors = []
        for sheet in wb.Worksheets:
            used = sheet.UsedRange
            values = used.Value
            if values is None:
                continue
            rows = values if isinstance(values[0], tuple) else (values,)
            for r_idx, row in enumerate(rows, start=1):
                for c_idx, cell in enumerate(row, start=1):
                    if isinstance(cell, str) and cell.startswith(ERROR_PREFIXES):
                        errors.append(f"{sheet.Name}!R{r_idx}C{c_idx} = {cell}")

        wb.Save()
        wb.Close()
    finally:
        excel.Quit()

    if errors:
        print(f"errors_found: {len(errors)}")
        for e in errors[:20]:
            print(" ", e)
        sys.exit(1)
    print("success: recalculated with no formula errors,", path)


if __name__ == "__main__":
    recalc(Path(sys.argv[1]).resolve())
