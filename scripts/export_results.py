"""Export every output table of the recalculated workbook to results/*.csv.

Each defined name starting with `out_` (for example out_segments) becomes results/segments.csv.
The CSV files contain the values Excel calculated; they back every number quoted in the README and
the report. Run after scripts/recalc_excel.py.
"""
import sys

import common as C
import workbook_io as X


def main() -> None:
    wb = X.open_values()
    if X.cell(wb, "N_Clients") is None:
        sys.exit("The workbook has no cached values: recalculate it in Excel first (scripts/recalc_excel.py).")
    C.RESULTS.mkdir(exist_ok=True)
    names = X.output_names(wb)
    for name in names:
        X.table(wb, name).to_csv(C.RESULTS / f"{name[4:]}.csv", index=False)
    wb.close()
    print(f"export_results: {len(names)} tables -> results/")


if __name__ == "__main__":
    main()
