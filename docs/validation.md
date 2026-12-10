# Validation

This document records how the results were checked before being accepted, and what the automated tests assert. The business scenario is independently formulated on a public dataset; all money figures are hypothetical.

## 1. Validation checklist

All items below were run on the shipped data and workbook. "Source" names the file where the evidence can be re-read.

| Area | Check | Result | Source |
|---|---|---|---|
| Row counts | `bank-full.csv` has 45,211 rows and 17 columns; the SHA-256 matches the documented UCI file | Pass | `results/data_quality_checks.csv` |
| Row counts | The prepared file has the same 45,211 rows; no step of the cleaning audit changes the row count (9 steps, 45,211 before and after each) | Pass | `results/cleaning_audit.csv` |
| Row counts | Every row falls in exactly one of the 18 targeting cells (cell total 45,211); every client makes call 1 (45,211 reach call 1) | Pass | `results/dq_checks.csv` |
| Row counts | Train split has 31,648 rows (`row_id` mod 10 < 7) and the hold-out has the remaining 13,563 | Pass | `results/dq_checks.csv`, `results/policy_holdout.csv` |
| Aggregated totals | Subscriptions 5,289 = the 5,289 successes reported by Moro, Laureano and Cortez (2011); subscriptions across call numbers 1-20 plus later calls total 5,289; segment blocks each sum to the total | Pass | `results/dq_checks.csv` |
| Aggregated totals | Recorded calls 124,956; calls per subscription 23.63 (124,956 / 5,289); success per call 4.23% | Pass | `results/kpis.csv` |
| Duplicates | 0 exact duplicate rows; 0 duplicates when the outcome column is ignored | Pass | `results/data_quality_checks.csv` |
| Missing values | 0 blank or null cells. `unknown` labels (37,369 cells across job, education, contact and poutcome) are valid categories, kept explicitly and not imputed | Pass | `results/data_quality_checks.csv`, `results/cleaning_audit.csv` |
| Sentinel values | `pdays = -1` in 36,954 rows, always together with `previous = 0` (0 contradictions); `poutcome` is never recorded when `pdays = -1`; 5 rows have `poutcome = unknown` despite earlier contact and are grouped as "No success" | Pass | `results/dq_checks.csv` |
| Impossible values | Age range 18-95; day of month 1-31; `campaign` at least 1; 3 rows with `duration = 0`, all `y = no`, as documented; 3,766 negative balances kept as plausible overdrafts | Pass | `results/data_quality_checks.csv` |
| Metric definitions | Conversion = subscriptions / clients; success rate of call k = subscribed on call k / clients reaching call k; break-even = cost / (value x multiplier); each defined in `results/kpis.csv` and on the workbook sheets | Pass | `results/kpis.csv` |
| Date boundaries | Inferred periods run from 2008-05 to 2010-11, 30 distinct year-month periods; day of month never decreases within a month run; 0 invalid calendar dates; 99.89% of rows fall on weekdays (50 weekend dates under the inferred years) | Pass, with caveat: the year is inferred | `results/data_quality_checks.csv` |
| Filters | The workbook applies no row filters: every analysis uses all 45,211 rows, with the train/test flag defined by a fixed formula. Segment tables partition the rows by exhaustive bands | Pass | `scripts/build_workbook.py` |
| Denominators | Rates use the stated denominator: clients (conversion), clients reaching call k (call success), all other clients (segment z-test), share of hold-out subscriptions (gains). The call-number cross-check recomputes all 20 values of each of these | Pass | `results/validation_crosscheck.csv` |
| Statistical assumptions | Chi-square expected counts are at least 5 in every cell for all 13 tested variables (smallest 25.03, for month). Wilson intervals are used for single proportions; Wald intervals for differences are accurate here because the compared groups are large | Pass | `results/chi_square.csv` |
| Statistical assumptions | Independence of clients cannot be verified (no client identifier in the data); p-values are descriptive, with a Bonferroni flag for the 57 segment tests | Limitation | `docs/methodology.md` |
| Leakage | `duration` is not used in any targeting, gains, call-cap or sensitivity calculation; it appears only in the descriptive leakage table | Pass | `results/leakage_duration.csv` |
| Out-of-sample | Cell ranking checked on 30% hold-out rows (AUC 0.696) and on 2010 rows scored on 2008-09 (AUC 0.650); within-year hold-out AUC 0.541 (2008), 0.670 (2009), 0.649 (2010) | Pass (above 0.5), with variation by year | `results/kpis.csv` |
| Formula integrity | 457,520 formulas, every formula has a cached value, 0 formula errors, no dynamic-array functions, workbook metadata free of author names and local paths | Pass | `tests/test_workbook.py` |
| Reproducibility | Pinned dependencies, SHA-256 identified raw file, deterministic split, scripted build; the numbers in the test files are re-read from the shipped workbook | Pass | `requirements.txt`, `run_all.py` |
| Workbook rule checks | 27 of 27 profiling and workbook rule checks passed | Pass | `results/data_quality_checks.csv` |

## 2. Cross-tool validation

The workbook computes everything with Excel formulas. `scripts/validate_with_pandas.py` starts again from `data/raw/bank-full.csv`, re-derives the bands, flags and cells from the specification in `scripts/common.py` (not from the workbook's formulas), recomputes each table with pandas, SciPy, statsmodels and scikit-learn, and compares the results with the values Excel cached in the workbook (read with openpyxl).

Total: **281 comparisons, 281 passed, 0 failed.** The largest scaled difference over all comparisons is about 1.9e-15. Many comparisons cover a whole column of values (for example, all 57 segment rates, all 20 call numbers), reported as the largest difference in the column. The metrics labelled "(n values)" cover 1,682 individual numbers in total.

Tolerances: 1e-9 for counts and exact ratios; 1e-7 for statistics computed by different algorithms (1e-6 for extreme p-values). The scaled difference is the absolute difference for values below 1 and the relative difference for larger values.

| Area | Comparisons | What is compared |
|---|---|---|
| Inputs | 3 | Active cost per call, value per subscription, critical z |
| Q1 baseline | 9 | Clients, subscriptions, conversion, recorded calls, calls per client, success per call, calls per subscription, Wilson interval |
| Q1 call number | 15 | Clients reaching call k, subscriptions on call k, success rate and Wilson bounds for k = 1-20, by year and for the targeted list, cumulative share of subscriptions, expected value of call k |
| Q1 call cap | 9 | Break-even rate, suggested and cautious caps, calls and subscriptions kept under the cap |
| Q1 net value by cap | 3 | Net value per 1,000 listed clients by cap, whole list and targeted list |
| Q2 segments | 10 | Clients, subscriptions, rate, Wilson bounds, lift, rate of other clients, z, p-value, Bonferroni flag for all 57 segments |
| Q2 chi-square | 65 | Statistic, df, p-value, Cramér's V and smallest expected count for each of 13 variables |
| Q2 pairwise | 50 | Counts, rates, difference, Wald CI, z, p-value and rate ratio for each contrast |
| Q2 Mantel-Haenszel | 20 | Crude and year-adjusted odds ratios, adjustment, rate gaps by year, direction flags |
| Timing | 12 | Conversion and calls by inferred year and year-month |
| Q3 targeting cells | 23 | Cell counts, train/test conversion, expected values, decisions, ranks |
| Q3 ranking | 8 | AUC, gains, lift, temporal AUC, within-year AUC, timing flags |
| Q3 policies | 7 | Clients called, calls, subscriptions and net value of policies A, B, C, and hold-out net values |
| Q4 scenarios | 30 | Break-even, caps, cells worth calling and net values under Base, Optimistic and Pessimistic |
| Q4 grids | 7 | Four two-way grids and their summary counts |
| Q4 one-way | 1 | Conversion-multiplier sensitivity table |
| Data quality | 8 | Row, duplicate, missing and sentinel counts |
| Leakage | 1 | Conversion by duration band |
| **Total** | **281** | |

Independent implementations differ by method: Wilson intervals by `statsmodels.proportion_confint`; the two-proportion z-test by `proportions_ztest`; the Wald difference interval by `confint_proportions_2indep`; chi-square tests by SciPy; the Mantel-Haenszel pooled odds ratio by `statsmodels` `StratifiedTable`; AUC by `sklearn.metrics.roc_auc_score`.

## 3. Automated tests

Run with `pytest tests/` (the tests read the shipped workbook and `results/`; recalculating the workbook needs Excel but running the tests does not).

### `tests/test_data_quality.py`

| Test | What it asserts |
|---|---|
| `test_raw_file_is_the_documented_uci_file` | The SHA-256 of `bank-full.csv` equals the documented checksum |
| `test_shape_and_outcome` | 45,211 x 17; no missing cells; `y` is yes/no only; 5,289 yes |
| `test_no_exact_duplicate_rows` | No exact duplicate rows |
| `test_pdays_sentinel_is_consistent` | `pdays = -1` exactly when `previous = 0` (36,954 rows); `poutcome` is `unknown` for every never-contacted client |
| `test_value_ranges` | Age 18-95, day 1-31, `campaign` at least 1, valid month names |
| `test_duration_zero_means_no_subscription` | Every `duration = 0` row has `y = no` |
| `test_prepared_file_keeps_every_source_value` | The prepared file has the same rows and the original 17 columns are identical to the raw file |
| `test_row_id_and_inferred_year` | `row_id` runs 1 to 45,211; inferred year is non-decreasing, covers 2008-2010, starts at May 2008 and ends at November 2010 |
| `test_all_profiling_rules_passed` | Every rule in `data_quality_checks.csv` passed |
| `test_cleaning_audit_removes_nothing` | Row count is 45,211 after every cleaning step |

### `tests/test_workbook.py`

| Test | What it asserts |
|---|---|
| `test_workbook_has_many_formulas` | More than 400,000 formulas (the model is formula-driven) |
| `test_every_formula_has_a_cached_value` | Every formula has an Excel-calculated value stored |
| `test_no_formula_errors` | No `#DIV/0!`, `#N/A` or other error value anywhere |
| `test_no_dynamic_array_functions` | No XLOOKUP, FILTER, UNIQUE, SORT, LET, LAMBDA and similar |
| `test_headline_numbers` | Clients 45,211; subscriptions 5,289; conversion; calls 124,956; calls per subscription |
| `test_internal_checks_pass` | Segment sums pass; all data-quality checks pass; targeting cells total 45,211; call-1 reach 45,211; subscriptions by call number total 5,289 |
| `test_ranking_beats_random` | Hold-out AUC and 2010 AUC exceed 0.5; the gains at the top share exceed the share called |
| `test_reported_cells_are_formulas` | Twelve key reported cells (for example `OverallRate`, `HoldoutAUC`, `BreakEvenPerCall`) hold formulas, not pasted values |
| `test_inputs_are_the_documented_defaults` | Scenario, call cap and top share are at their documented defaults |
| `test_metadata_has_no_names_or_local_paths` | Workbook properties carry no creator or last-modified-by value, no tool name, no company, and no local file paths |

### `tests/test_crosscheck.py`

| Test | What it asserts |
|---|---|
| `test_cross_check_passes` | Every row of the pandas/SciPy comparison table has `passed = True` |
| `test_cross_check_covers_every_question` | The comparison covers Q1, Q2, Q3, Q4, data quality, leakage and timing, with at least 250 comparisons |
| `test_exported_results_match_the_workbook` | The exported `results/kpis.csv` values agree with the named workbook cells (clients, net value of the targeted policy, hold-out AUC) |

## 4. What validation does not establish

- The tests show that the workbook computes what it says it computes, and that two independent implementations agree. They do not show that the hypothetical cost and value inputs match any real bank.
- The hold-out and temporal checks show that the cell ranking is better than random in later and unseen rows of the same file. They do not show that it would perform the same in a future campaign, in another bank or without the original calling practice.
- The inferred year is a reasoned reconstruction from file order, supported by calendar-date checks, not a recorded field.

## References

Moro, S., Rita, P. and Cortez, P. (2014) *Bank Marketing* [Dataset]. UCI Machine Learning Repository. Available at: https://doi.org/10.24432/C5K306 (Accessed: 10 December 2026).

Moro, S., Laureano, R. and Cortez, P. (2011) 'Using data mining for bank direct marketing: an application of the CRISP-DM methodology', in *Proceedings of the European Simulation and Modelling Conference (ESM'2011)*, pp. 117-121.
