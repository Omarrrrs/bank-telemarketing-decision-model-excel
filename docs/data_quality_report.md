# Data quality report

Scope: `bank-full.csv` (45,211 rows, 17 columns). The raw file's SHA-256 matches the checksum recorded when it was downloaded (`results/data_quality_checks.csv`, `raw_sha256_matches`). Evidence comes from `results/dq_profile.csv`, `results/dq_checks.csv`, `results/data_quality_checks.csv`, `results/profile_columns.csv`, `results/profile_numeric.csv` and `results/profile_categories.csv`. The dataset is public and the scenario is independently formulated; no organisation commissioned this analysis.

## Summary

All 16 workbook checks in `results/dq_checks.csv` and all 25 pipeline checks in `results/data_quality_checks.csv` pass. Passing means the file is internally consistent. It does not mean the file is free of limitations, which are listed at the end.

## 1. Completeness

| Check | Result |
|---|---|
| Rows | 45,211, matching the UCI page and `bank-names.txt` |
| Columns | 17 |
| Blank or null cells | 0 |
| `unknown` labels | job 288, education 1,857, contact 13,020, poutcome 36,959 |

There are no nulls, but missing information is encoded as text or a sentinel. A null-count alone would wrongly report the file as complete.

**Anomaly or error?** `contact = unknown` (28.8%) is a recording gap in the source, not a client behaviour. `poutcome = unknown` is mostly structural: 36,954 of its 36,959 rows are clients never contacted before, for whom no previous outcome can exist. Only 5 rows are contacted-before clients with an unknown outcome.

## 2. Uniqueness

- Exact duplicate rows: 0.
- Duplicate rows ignoring `y`: 0.

There is no client identifier, so the same client appearing in several campaigns cannot be tested. That is documented as unknown rather than assumed absent.

## 3. Validity and consistency

| Check | Result | Reading |
|---|---|---|
| `y` values | yes and no only; 5,289 yes | Matches the 5,289 successes reported for this file by Moro, Laureano and Cortez (2011) |
| Age range | 18 to 95 | Plausible adult range |
| Day range | 1 to 31 | Valid |
| `campaign` minimum | 1 | Consistent: the count includes the last contact |
| `pdays = -1` | 36,954 rows | Sentinel for never contacted |
| `pdays = -1` and `previous > 0` | 0 | Sentinel agrees with `previous` |
| `pdays >= 0` and `previous = 0` | 0 | Agrees |
| `pdays = 0` | 0 rows | No same-day re-contact in the file |
| `poutcome` known but never contacted | 0 | Agrees |
| `poutcome = unknown` but contacted before | 5 | Kept; grouped as "No success" |

## 4. Dates

The file has no year, only `day` and `month`, in date order.

- The month sequence wraps twice in file order (`month_wraps_in_file_order = 2`), which gives three campaign years: 2008, 2009, 2010.
- First period 200805, last period 201011, 30 distinct year-month periods, matching the documented May 2008 to November 2010 span.
- Day never decreases within a month run (0 violations); invalid calendar dates: 0.
- 50 rows land on a weekend under the inferred year; 99.9% fall on weekdays. A wrong year assignment would be expected to put about two in seven rows on weekends, so this supports the inference. It remains an inference and is labelled as such everywhere (`inferred_year`).
- Clients per inferred year: 2008, 27,729; 2009, 14,862; 2010, 2,620 (`results/timing_year.csv`). The conversion rate rises from 5.1% to 17.1% to 51.6% over these years, while calls per client fall. That is a change in campaign mix and selection over time, not a client trend, and it is why the analysis controls for year.

## 5. Outliers: anomaly or error?

From `results/profile_numeric.csv` (IQR fences):

| Column | Observation | Judgement |
|---|---|---|
| `balance` | Min -8,019; max 102,127; 3,766 negative; 3,514 zero; 4,712 above the upper fence | Business anomaly. Overdrafts and large savers are real. Kept and analysed in four bands, so extremes cannot dominate means |
| `duration` | Max 4,918 seconds; 3 rows equal 0; 3,235 above the fence | Long calls are real. The 3 zero-second rows all have `y = no`, consistent with no conversation taking place. Kept |
| `campaign` | Max 63; 3,064 above the fence | Real persistence by the contact centre, and central to the call-cap question. Kept; analysed by call number |
| `previous` | Max 275; 8,257 above the fence | The fence is 0 because 82% of rows are 0, so "outliers" here simply means any previous contact. The value 275 is extreme and is not corrected or removed. It is handled by the `contacted_before` flag and bands |
| `pdays` | -1 sentinel in 36,954 rows | Data representation issue, not an outlier. Excluded from any numeric summary of days |
| `age` | 487 above 70.5; max 95 | Plausible retirees |

Reasoning used throughout: a value is treated as a data error only if it is impossible, internally contradictory, or contradicts documentation. Extreme but possible values are business anomalies and are kept, and their effect is checked by banding.

## 6. Leakage

`duration` is known only after the call and determines the outcome in edge cases (3 zero-second calls, all no). The UCI documentation says it should be discarded for realistic prediction. It is kept in the file only for the leakage demonstration (`results/leakage_duration.csv`) and is excluded from every targeting calculation (see the "Used for targeting?" column in `results/dq_profile.csv`).

## 7. Coverage, representativeness and limitations

- One unnamed Portuguese retail bank, 2008 to 2010, covering the financial crisis. Results may not transfer to other banks, countries or rate environments.
- Selection: the raw campaign data held 79,354 contacts; only conclusive outcomes with complete records (45,211) are in the file, and the success rate in this file is 11.7% against 8% across all contacts (Moro, Laureano and Cortez, 2011). Cost per success is therefore understated.
- Call direction (inbound or outbound), interest rate offered and agent experience are not in the file. Segment conversion rates mix client-initiated and bank-initiated contacts, and a targeting policy can only control the latter.
- The documentation does not explain why `unknown` categories remain in a file whose 2011 description says rows with missing values were dropped. `unknown` may have been a recorded category rather than a null; this is not documented.
- The window over which `balance` was averaged is undocumented.
- The year is inferred, not recorded (section 4).

## References

Moro, S., Laureano, R. and Cortez, P. (2011) 'Using data mining for bank direct marketing: an application of the CRISP-DM methodology', in Proceedings of the European Simulation and Modelling Conference - ESM'2011. Guimarães, Portugal, October 2011. EUROSIS-ETI, pp. 117-121. Available at: https://hdl.handle.net/1822/14838 (Accessed: 10 December 2026).

Moro, S., Rita, P. and Cortez, P. (2014) Bank Marketing [Dataset]. UCI Machine Learning Repository. Available at: https://doi.org/10.24432/C5K306 (Accessed: 10 December 2026).
