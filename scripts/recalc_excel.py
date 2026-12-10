"""Recalculate the workbook in Microsoft Excel so that every formula stores its value.

openpyxl writes formulas without results. Excel must open the file, run a full calculation and save
it before results can be exported or the workbook is shared.

- macOS: this script drives Excel through AppleScript. Excel for Mac is sandboxed, so the workbook is
  copied to a working folder Excel may access (default: a new folder under /private/tmp), recalculated
  there and copied back. scripts/clean_metadata.py then removes the author name and local folder
  that Excel writes into the file.
- Windows or manual use: open workbook/bank_telemarketing_decision_model.xlsx in Excel, press
  Ctrl+Alt+F9 (full recalculation), save, close, then run scripts/clean_metadata.py.

Usage: python scripts/recalc_excel.py [--workdir DIR]
"""
import argparse
import platform
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

import clean_metadata
import common as C

APPLESCRIPT = '''
tell application "Microsoft Excel"
  set display alerts to false
  open POSIX file "{path}"
  set wb to active workbook
  calculate full
  save wb
  close wb saving no
end tell
'''


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--workdir", default=None, help="folder Excel can read and write (macOS sandbox)")
    args = ap.parse_args()
    if platform.system() != "Darwin":
        sys.exit("Automatic recalculation is implemented for Excel on macOS only. "
                 "Open the workbook in Excel, press Ctrl+Alt+F9, save, then run export_results.py.")
    base = Path(args.workdir) if args.workdir else Path("/private/tmp")
    work = Path(tempfile.mkdtemp(prefix="bank_model_", dir=base))
    copy = work / C.WORKBOOK.name
    shutil.copy2(C.WORKBOOK, copy)
    try:
        result = subprocess.run(["osascript", "-e", APPLESCRIPT.format(path=copy)],
                                capture_output=True, text=True, timeout=900)
        if result.returncode != 0:
            sys.exit(f"Excel recalculation failed: {result.stderr.strip()}")
        shutil.copy2(copy, C.WORKBOOK)
        clean_metadata.clean(C.WORKBOOK)  # Excel stores the account name and local folder on save
    finally:
        shutil.rmtree(work, ignore_errors=True)
    print(f"recalc_excel: recalculated and saved {C.WORKBOOK.relative_to(C.ROOT)}")


if __name__ == "__main__":
    main()
