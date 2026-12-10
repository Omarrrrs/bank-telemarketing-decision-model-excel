# Cleaning log

Principle: the raw file is never edited. `data/processed/bank_clean.csv` keeps every source value unchanged and adds two columns (`row_id`, `inferred_year`). No row is removed, no value is imputed. Each decision below follows from the evidence in `docs/data_quality_report.md`. Cleaning is reproducible with `scripts/prepare_data.py`, which writes `results/cleaning_audit.csv` and `results/data_quality_checks.csv`.

## Cleaning plan

| Issue | Evidence | Business impact | Treatment | Justification | Validation |
|---|---|---|---|---|---|
| Missing information coded as `unknown` (job 288, education 1,857, contact 13,020, poutcome 36,959) | `results/profile_categories.csv` | Dropping rows would remove 37,369 records (82.7%) and distort segments; imputing would invent client attributes | Keep `unknown` as an explicit category | Imputation options (mode, model) add unverifiable information; deletion biases the sample. `contact` and the demographic fields are not targeting inputs, and `poutcome` is structural | Row count unchanged at 45,211; segment blocks sum to the total (`results/dq_checks.csv`) |
| `pdays = -1` sentinel | 36,954 rows; none have `previous > 0`; none with `pdays >= 0` have `previous = 0` | Averaging -1 as days would give a meaningless figure of 40.2 and mislead any timing statement | Keep the value; derive `contacted_before` and `prev_outcome` flags and never summarise `pdays` numerically | The sentinel agrees exactly with `previous`, so the flag is a lossless recoding | Consistency checks in `results/data_quality_checks.csv` all pass |
| `poutcome = unknown` for clients contacted before | 5 rows | Negligible; ambiguous outcome | Keep; group with "No success" | No recorded success, so treating them as success would be unsupported | Count of 5 reproduced in two checks |
| Exact duplicates | 0 exact duplicates; 0 ignoring `y` | None | None needed; nothing removed | Checked, not assumed | `exact_duplicate_rows = 0` |
| No year column | Month sequence wraps twice in file order; 30 year-month periods; 99.9% weekday dates | Without a year, campaigns from 2008, 2009 and 2010 are mixed and conversion differs sharply by year | Add `inferred_year` from the month sequence | Documented file order by date makes this the only available reconstruction; labelled inferred everywhere | First period 200805, last 201011; 0 invalid dates; 50 weekend rows |
| No row identifier | No client ID in the source | Needed for a reproducible split | Add `row_id` = file position | File is date-ordered, so the position is meaningful and stable | `split` gives 31,648 Train rows (`row_id` mod 10 < 7) |
| Extreme values (balance, campaign, previous, duration) | `results/profile_numeric.csv`: max balance 102,127; max campaign 63; max previous 275; max duration 4,918 | Means would be pulled by a few clients; removal would hide real behaviour | Keep; analyse in bands and by call number | All values are possible; none contradicts documentation | 0 rows removed; bands cover every row (18 targeting cells cover 45,211 rows) |
| Negative balances | 3,766 rows | Could be mistaken for errors | Keep | Overdrawn accounts are plausible | Flagged as a band ("Negative") |
| `duration` is post-call information (leakage) | Known only after the call; 3 zero-second calls, all `y = no` | A targeting rule using it would be unusable at decision time and would overstate performance | Keep for the leakage demonstration only; exclude from all targeting | UCI documentation advises discarding it for realistic prediction | `results/dq_profile.csv` "Used for targeting?" column |

## Audit trail

Counts are copied from `results/cleaning_audit.csv`.

| Step | Treatment | Rows before | Rows after | Records affected |
|---|---|---:|---:|---:|
| 1. Load `bank-full.csv` (`;`-separated, header row) | Read as-is | 45,211 | 45,211 | 0 |
| 2. Add `row_id` = file position | Preserves the documented date order; used for the train/test split | 45,211 | 45,211 | 45,211 |
| 3. Add `inferred_year` from month sequence | Year is not in the source; inferred | 45,211 | 45,211 | 45,211 |
| 4. Exact duplicate rows | Checked; none found; nothing removed | 45,211 | 45,211 | 0 |
| 5. `unknown` labels (job, education, contact, poutcome) | Kept as an explicit category | 45,211 | 45,211 | 37,369 |
| 6. `pdays = -1` sentinel | Kept; `contacted_before` and `prev_outcome` derived | 45,211 | 45,211 | 36,954 |
| 7. `poutcome` unknown but `pdays >= 0` | Kept; grouped as "No success" | 45,211 | 45,211 | 5 |
| 8. Extreme values | Kept; analysed in bands | 45,211 | 45,211 | 0 |
| 9. `duration` (post-call) | Kept for the leakage check only; excluded from targeting | 45,211 | 45,211 | 45,211 |

## Before and after

| Measure | Raw `bank-full.csv` | `bank_clean.csv` |
|---|---:|---:|
| Rows | 45,211 | 45,211 |
| Columns | 17 | 19 |
| Subscriptions (`y = yes`) | 5,289 | 5,289 |
| Source values altered | - | 0 |
| Rows removed | - | 0 |

Rows with `unknown` or the `pdays` sentinel are flagged, not changed. The 37,369 in step 5 is the number of rows with at least one `unknown` label in job, education, contact or poutcome (as reported in `results/cleaning_audit.csv`).
