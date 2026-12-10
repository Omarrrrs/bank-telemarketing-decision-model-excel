"""Rebuild everything from data/raw/bank-full.csv with one command.

    python run_all.py                    # all steps (macOS with Microsoft Excel installed)
    python run_all.py --list             # show the steps
    python run_all.py --to build         # stop after building the workbook (no Excel needed)
    python run_all.py --from export      # continue after the workbook was recalculated in Excel

Steps
  prepare   scripts/prepare_data.py          profile, data-quality rules, cleaning audit, prepared CSV
  build     scripts/build_workbook.py        write the formula-driven Excel model (openpyxl)
  recalc    scripts/recalc_excel.py          recalculate and save in Excel, remove personal metadata
  export    scripts/export_results.py        Excel-calculated output tables -> results/*.csv
  validate  scripts/validate_with_pandas.py  independent pandas/SciPy re-computation vs the workbook
  charts    scripts/make_charts.py           report and README charts -> visuals/
  test      pytest                           data-quality, workbook and cross-check tests

Windows, or without Excel automation: run `--to build`, open the workbook in Excel, press
Ctrl+Alt+F9, save and close, run `python scripts/clean_metadata.py`, then `--from export`.
The Excel sheet screenshots in visuals/excel_*.png are a manual step (see scripts/render_screenshots.py).
"""
import argparse
import os
import subprocess
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent
STEPS = [
    ("prepare", ["scripts/prepare_data.py"]),
    ("build", ["scripts/build_workbook.py"]),
    ("recalc", ["scripts/recalc_excel.py"]),
    ("export", ["scripts/export_results.py"]),
    ("validate", ["scripts/validate_with_pandas.py"]),
    ("charts", ["scripts/make_charts.py"]),
    ("test", ["-m", "pytest", "-q", "-p", "no:cacheprovider"]),
]
NAMES = [name for name, _ in STEPS]


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--from", dest="start", choices=NAMES, default=NAMES[0], help="first step to run")
    ap.add_argument("--to", dest="stop", choices=NAMES, default=NAMES[-1], help="last step to run")
    ap.add_argument("--list", action="store_true", help="list the steps and exit")
    args = ap.parse_args()
    if args.list:
        for name, cmd in STEPS:
            print(f"{name:9s} {' '.join(cmd)}")
        return
    first, last = NAMES.index(args.start), NAMES.index(args.stop)
    if first > last:
        sys.exit("--from must not come after --to")
    env = {**os.environ, "PYTHONDONTWRITEBYTECODE": "1"}  # keep __pycache__ out of the repository
    for name, cmd in STEPS[first:last + 1]:
        print(f"\n=== {name}: {' '.join(cmd)}", flush=True)
        t0 = time.time()
        result = subprocess.run([sys.executable, *cmd], cwd=ROOT, env=env)
        if result.returncode != 0:
            sys.exit(f"Step '{name}' failed (exit code {result.returncode}).")
        print(f"--- {name} finished in {time.time() - t0:.0f} s", flush=True)
    print("\nrun_all: done.")


if __name__ == "__main__":
    main()
