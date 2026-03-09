"""Force-recalculate an xlsx file using Excel COM automation (Windows only)."""

import argparse
import os
import sys


def recalc(filepath: str):
    try:
        import win32com.client
    except ImportError:
        # pywin32 not installed, skip silently
        sys.exit(1)

    abs_path = os.path.abspath(filepath)
    if not os.path.exists(abs_path):
        print(f"File not found: {abs_path}")
        sys.exit(1)

    excel = None
    try:
        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        wb = excel.Workbooks.Open(abs_path)
        wb.RefreshAll()
        excel.Calculate()
        wb.Save()
        wb.Close()
        print(f"Recalculated: {abs_path}")
    except Exception as e:
        print(f"Recalc failed: {e}")
        sys.exit(1)
    finally:
        if excel:
            try:
                excel.Quit()
            except Exception:
                pass


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Recalculate Excel formulas")
    parser.add_argument("filepath", help="Path to the xlsx file")
    args = parser.parse_args()
    recalc(args.filepath)
