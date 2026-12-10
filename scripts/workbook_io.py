"""Read cached (Excel-calculated) values from the workbook by defined name.

openpyxl cannot calculate formulas. These helpers only read the values that Excel stored when the
workbook was last recalculated and saved (see scripts/recalc_excel.py).
"""
from openpyxl import load_workbook
from openpyxl.utils import range_boundaries

import pandas as pd

import common as C

# Named ranges whose first row is data, not a header (label in the first column, value further right).
NO_HEADER = {"out_gains_summary", "out_gains_temporal_summary", "out_grid_summary"}


def open_values(path=C.WORKBOOK):
    """Workbook opened read-only with cached values (no formulas)."""
    return load_workbook(path, data_only=True, read_only=True)


def _bounds(wb, name):
    dn = wb.defined_names[name]
    (sheet, ref), = list(dn.destinations)
    min_col, min_row, max_col, max_row = range_boundaries(ref.replace("$", ""))
    return sheet, min_col, min_row, max_col, max_row


def cell(wb, name):
    """Value of a single-cell defined name."""
    sheet, c0, r0, _, _ = _bounds(wb, name)
    row = next(wb[sheet].iter_rows(min_row=r0, max_row=r0, min_col=c0, max_col=c0, values_only=True))
    return row[0]


def rows(wb, name):
    sheet, c0, r0, c1, r1 = _bounds(wb, name)
    return [list(r) for r in wb[sheet].iter_rows(min_row=r0, max_row=r1, min_col=c0, max_col=c1, values_only=True)]


def table(wb, name) -> pd.DataFrame:
    """A named range as a DataFrame. Columns that are empty in every row are dropped."""
    data = rows(wb, name)
    if name in NO_HEADER:
        body = data
        keep = [j for j in range(len(body[0])) if any(r[j] is not None for r in body)]
        df = pd.DataFrame([[r[j] for j in keep] for r in body])
        df.columns = ["metric", "value"][: len(keep)] + [f"col{j}" for j in range(2, len(keep))]
        return df
    header, body = data[0], data[1:]
    keep = [j for j in range(len(header)) if header[j] not in (None, "") or any(r[j] is not None for r in body)]
    cols = [str(header[j]) if header[j] not in (None, "") else f"col{j}" for j in keep]
    return pd.DataFrame([[r[j] for j in keep] for r in body], columns=cols)


def output_names(wb):
    return sorted(n for n in wb.defined_names if n.startswith("out_") and not n.endswith("_data"))
