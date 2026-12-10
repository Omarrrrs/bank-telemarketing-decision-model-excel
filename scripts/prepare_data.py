"""Phase 3-4: verify, profile and prepare bank-full.csv for the workbook.

Outputs
- results/profile_columns.csv       one row per source column (type, missing, 'unknown', range)
- results/profile_categories.csv    value counts for every categorical column
- results/profile_numeric.csv       percentiles, IQR fences and outlier counts for numeric columns
- results/data_quality_checks.csv   rule-based checks (duplicates, sentinels, date sequence ...)
- results/cleaning_audit.csv        every preparation step with rows before / after / affected
- data/processed/bank_clean.csv     source columns unchanged + row_id + inferred_year
- data/sample/bank_clean_sample.csv every 45th row (about 1,000 rows) for a quick look

No source value is altered and no row is removed: see docs/cleaning_log.md for the reasoning.
"""
import calendar
import hashlib
import sys

import numpy as np
import pandas as pd

from common import (FIRST_YEAR, MONTHS, PROCESSED_CSV, RAW_CSV, RAW_CSV_SHA256, RAW_ROWS,
                    RESULTS, SAMPLE_CSV)

NUMERIC = ["age", "balance", "day", "duration", "campaign", "pdays", "previous"]
CATEGORICAL = ["job", "marital", "education", "default", "housing", "loan", "contact", "month",
               "poutcome", "y"]


def sha256(path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def infer_year(month: pd.Series) -> pd.Series:
    """The file is ordered by date from May 2008 to November 2010 but has no year column.
    Each time the month number falls (e.g. dec -> jan) a new calendar year has started."""
    num = month.map({m: i for i, m in enumerate(MONTHS, 1)})
    wraps = (num < num.shift()).fillna(False).astype(int).cumsum()
    return FIRST_YEAR + wraps


def profile(df: pd.DataFrame) -> None:
    rows = []
    for c in df.columns:
        s = df[c]
        is_num = c in NUMERIC
        rows.append({
            "column": c,
            "dtype": str(s.dtype),
            "kind": "numeric" if is_num else "categorical",
            "rows": len(s),
            "null_or_blank": int(s.isna().sum() + (s.astype(str).str.strip() == "").sum()),
            "unknown_label": 0 if is_num else int((s == "unknown").sum()),
            "distinct_values": int(s.nunique()),
            "min": s.min() if is_num else "",
            "median": s.median() if is_num else "",
            "mean": round(s.mean(), 3) if is_num else "",
            "max": s.max() if is_num else "",
            "example_values": "; ".join(map(str, s.drop_duplicates().head(4).tolist())),
        })
    pd.DataFrame(rows).to_csv(RESULTS / "profile_columns.csv", index=False)

    cats = []
    for c in CATEGORICAL:
        vc = df[c].value_counts()
        for v, n in vc.items():
            cats.append({"column": c, "value": v, "count": int(n), "share": round(n / len(df), 6)})
    pd.DataFrame(cats).to_csv(RESULTS / "profile_categories.csv", index=False)

    nums = []
    for c in NUMERIC:
        s = df[c]
        q1, q3 = s.quantile([0.25, 0.75])
        iqr = q3 - q1
        lo, hi = q1 - 1.5 * iqr, q3 + 1.5 * iqr
        nums.append({
            "column": c, "min": s.min(), "p01": s.quantile(0.01), "p25": q1, "median": s.median(),
            "p75": q3, "p99": s.quantile(0.99), "max": s.max(), "iqr_low_fence": lo, "iqr_high_fence": hi,
            "count_below_fence": int((s < lo).sum()), "count_above_fence": int((s > hi).sum()),
            "count_negative": int((s < 0).sum()), "count_zero": int((s == 0).sum()),
        })
    pd.DataFrame(nums).to_csv(RESULTS / "profile_numeric.csv", index=False)


def quality_checks(df: pd.DataFrame, year: pd.Series) -> pd.DataFrame:
    num = df["month"].map({m: i for i, m in enumerate(MONTHS, 1)})
    period = year * 100 + num
    run = (period != period.shift()).cumsum()
    day_drops = int(df.groupby(run)["day"].apply(lambda s: (s.diff() < 0).sum()).sum())
    invalid_dates = int(sum(d > calendar.monthrange(y, m)[1] for y, m, d in zip(year, num, df["day"])))
    dates = pd.to_datetime(pd.DataFrame({"year": year, "month": num, "day": df["day"]}))
    weekend = int(dates.dt.dayofweek.isin([5, 6]).sum())
    checks = [
        ("raw_sha256_matches", sha256(RAW_CSV) == RAW_CSV_SHA256, sha256(RAW_CSV)),
        ("row_count", len(df) == RAW_ROWS, len(df)),
        ("column_count", df.shape[1] == 17, df.shape[1]),
        ("null_or_blank_cells", int(df.isna().sum().sum()) == 0, int(df.isna().sum().sum())),
        ("exact_duplicate_rows", True, int(df.duplicated().sum())),
        ("duplicate_rows_ignoring_y", True, int(df.drop(columns="y").duplicated().sum())),
        ("y_values_yes_no_only", set(df["y"]) == {"yes", "no"}, "|".join(sorted(set(df["y"])))),
        ("subscribed_yes", True, int((df["y"] == "yes").sum())),
        ("pdays_minus1_rows", True, int((df["pdays"] == -1).sum())),
        ("pdays_minus1_iff_previous_0",
         bool(((df["pdays"] == -1) == (df["previous"] == 0)).all()),
         int(((df["pdays"] == -1) != (df["previous"] == 0)).sum())),
        ("pdays_zero_rows", True, int((df["pdays"] == 0).sum())),
        ("poutcome_unknown_but_previously_contacted", True,
         int(((df["poutcome"] == "unknown") & (df["pdays"] != -1)).sum())),
        ("poutcome_known_but_not_previously_contacted",
         int(((df["poutcome"] != "unknown") & (df["pdays"] == -1)).sum()) == 0,
         int(((df["poutcome"] != "unknown") & (df["pdays"] == -1)).sum())),
        ("campaign_min_is_1", df["campaign"].min() >= 1, int(df["campaign"].min())),
        ("duration_zero_rows", True, int((df["duration"] == 0).sum())),
        ("duration_zero_rows_all_no", bool((df.loc[df["duration"] == 0, "y"] == "no").all()),
         int((df.loc[df["duration"] == 0, "y"] == "yes").sum())),
        ("negative_balance_rows", True, int((df["balance"] < 0).sum())),
        ("age_range_18_95", bool(df["age"].between(18, 95).all()), f"{df['age'].min()}-{df['age'].max()}"),
        ("day_range_1_31", bool(df["day"].between(1, 31).all()), f"{df['day'].min()}-{df['day'].max()}"),
        ("month_wraps_in_file_order", int((num < num.shift()).sum()) == 2, int((num < num.shift()).sum())),
        ("first_period", period.iloc[0] == 200805, int(period.iloc[0])),
        ("last_period", period.iloc[-1] == 201011, int(period.iloc[-1])),
        ("distinct_year_month_periods", True, int(period.nunique())),
        ("day_decreases_within_month_runs", day_drops == 0, day_drops),
        ("invalid_calendar_dates", invalid_dates == 0, invalid_dates),
        ("weekend_dates_with_inferred_year", True, weekend),
        ("weekday_share_with_inferred_year", weekend / len(df) < 0.01, round(1 - weekend / len(df), 6)),
    ]
    out = pd.DataFrame(checks, columns=["check", "passed", "value"])
    out.to_csv(RESULTS / "data_quality_checks.csv", index=False)
    return out


def main() -> None:
    RESULTS.mkdir(exist_ok=True)
    PROCESSED_CSV.parent.mkdir(parents=True, exist_ok=True)
    SAMPLE_CSV.parent.mkdir(parents=True, exist_ok=True)

    raw = pd.read_csv(RAW_CSV, sep=";")
    audit = [("1. Load bank-full.csv (';'-separated, header row)", "Read as-is", RAW_ROWS, len(raw), 0)]

    profile(raw)
    year = infer_year(raw["month"])
    checks = quality_checks(raw, year)
    failed = checks[~checks["passed"].astype(bool)]
    if not failed.empty:
        print(failed.to_string())
        sys.exit("Data-quality rule failed: see results/data_quality_checks.csv")

    clean = raw.copy()
    clean.insert(0, "row_id", np.arange(1, len(clean) + 1))
    audit.append(("2. Add row_id = file position (1..45,211)",
                  "Preserves the documented date order; used for the train/test split", len(raw), len(clean), len(clean)))
    clean.insert(1, "inferred_year", year.values)
    audit.append(("3. Add inferred_year from month sequence in file order",
                  "Year is not in the source; inferred (see data_quality_checks.csv)", len(raw), len(clean), len(clean)))
    audit.append(("4. Exact duplicate rows", "Checked: none found; nothing removed", len(clean), len(clean),
                  int(raw.duplicated().sum())))
    audit.append(("5. 'unknown' category labels (job, education, contact, poutcome)",
                  "Kept as an explicit category; not imputed or dropped", len(clean), len(clean),
                  int((raw[["job", "education", "contact", "poutcome"]] == "unknown").any(axis=1).sum())))
    audit.append(("6. pdays = -1 sentinel (not previously contacted)",
                  "Kept; workbook derives contacted_before and prev_outcome flags", len(clean), len(clean),
                  int((raw["pdays"] == -1).sum())))
    audit.append(("7. poutcome 'unknown' but pdays >= 0",
                  "Kept; grouped as 'No success' (contacted before, no recorded success)", len(clean), len(clean),
                  int(((raw["poutcome"] == "unknown") & (raw["pdays"] != -1)).sum())))
    audit.append(("8. Extreme values (balance, campaign, previous, duration)",
                  "Kept (plausible, see data_quality_report.md); analysed in bands", len(clean), len(clean), 0))
    audit.append(("9. duration (post-call information)",
                  "Kept for the leakage check only; excluded from every targeting calculation", len(clean), len(clean),
                  len(clean)))
    pd.DataFrame(audit, columns=["step", "treatment", "rows_before", "rows_after", "records_affected"]).to_csv(
        RESULTS / "cleaning_audit.csv", index=False)

    clean.to_csv(PROCESSED_CSV, index=False)
    clean.iloc[::45].to_csv(SAMPLE_CSV, index=False)
    print(f"prepare_data: {len(clean):,} rows -> {PROCESSED_CSV.relative_to(PROCESSED_CSV.parents[2])}; "
          f"{int(checks['passed'].sum())}/{len(checks)} checks passed")


if __name__ == "__main__":
    main()
