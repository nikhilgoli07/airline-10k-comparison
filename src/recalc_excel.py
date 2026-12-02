"""Open the workbook in desktop Excel (Windows COM), recalculate, and save.

openpyxl writes formulas without cached results; this step makes Excel compute
them so the file opens with values everywhere (and so tests can read them).
Skips quietly if Excel / pywin32 isn't available.
"""

import sys
from pathlib import Path


def recalc(path: Path) -> bool:
    try:
        import win32com.client  # type: ignore
    except ImportError:
        print("pywin32 not installed; skipping Excel recalculation.")
        return False
    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        wb = excel.Workbooks.Open(str(Path(path).resolve()))
        excel.CalculateFull()
        wb.Save()
        wb.Close(SaveChanges=False)
    finally:
        excel.Quit()
    return True


if __name__ == "__main__":
    recalc(Path(sys.argv[1]))
