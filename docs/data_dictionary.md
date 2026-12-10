# Data dictionary

Source file: `bank-full.csv` from the Bank Marketing dataset (UCI Machine Learning Repository, id 222; Moro, Rita and Cortez, 2014; DOI 10.24432/C5K306; licence CC BY 4.0). The file is semicolon-separated with a header row. The business scenario in this repository is independently formulated on a public dataset; no organisation commissioned it.

## Grain and keys

- **Grain:** one row is one client contact record from a telemarketing campaign run by a Portuguese retail bank (the bank is not named in the documentation). `campaign` records how many contacts were made to that client in the campaign, including the last one, so a row is a client-campaign record rather than a single call.
- **Primary key:** none in the source file. There is no client identifier, so repeat clients across campaigns cannot be identified. The pipeline adds `row_id` (position in the file, 1 to 45,211), which is a surrogate key and also encodes the documented date order.
- **Foreign keys:** none. The file is a single flat table.
- **Size:** 45,211 rows and 17 source columns (19 in `data/processed/bank_clean.csv`).
- **Coverage:** ordered by date, May 2008 to November 2010. The file has no year column.

## Source columns

Missing values: there are no blank or null cells in any column (`results/dq_profile.csv`). Missingness is encoded inside the values, as the `unknown` label or the `pdays = -1` sentinel, as noted below.

| Column | Business meaning | Type | Unit / allowed values | Missing representation | Examples | Analytical relevance | Quality concerns |
|---|---|---|---|---|---|---|---|
| `age` | Client age | Integer | Years; observed 18 to 95 | None | 58, 44, 33 | Used to build `age_band` and `life_stage` for targeting | 487 values above the IQR fence (70.5); plausible, kept |
| `job` | Client occupation category | Categorical | 12 values, e.g. blue-collar, management, technician, admin., retired, student | `unknown` (288 rows, 0.6%) | management, technician | Segment description | `unknown` is a recorded category; small share |
| `marital` | Marital status | Categorical | married, single, divorced | None | married | Segment description | None found |
| `education` | Education level | Categorical | primary, secondary, tertiary, unknown | `unknown` (1,857 rows, 4.1%) | tertiary | Segment description | Kept as its own category |
| `default` | Has credit in default | Binary categorical | yes / no | None | no | Segment description | Highly imbalanced (815 yes, 1.8%) |
| `balance` | Average yearly balance | Integer | Euros; observed -8,019 to 102,127 | None | 2143, 29 | Used to build `balance_band` | 3,766 negative values (overdrawn, plausible); 4,712 above the IQR fence; reference window for the average is not documented |
| `housing` | Has a housing loan | Binary categorical | yes / no | None | yes | One of the three targeting dimensions | None found |
| `loan` | Has a personal loan | Binary categorical | yes / no | None | no | Segment description | None found |
| `contact` | Contact communication type | Categorical | cellular, telephone, unknown | `unknown` (13,020 rows, 28.8%) | unknown, cellular | Not used for targeting (the bank's channel choice) | Large `unknown` share; cannot be recovered |
| `day` | Day of month of the last contact | Integer | 1 to 31 | None | 5, 6 | Used with `month` to check date order | Day only; no year |
| `month` | Month of the last contact | Categorical | jan to dec (lower case, 3 letters) | None | may, jun | Timing; used to infer `inferred_year` | Heavily concentrated in May (13,766 rows, 30.4%); month reflects campaign scheduling, not client preference |
| `duration` | Length of the last call | Integer | Seconds; observed 0 to 4,918 | None | 261, 151 | **Excluded from all targeting.** Used only in the leakage check | Known only after the call ends; 3 rows are 0 seconds (all `y = no`); 3,235 values above the IQR fence |
| `campaign` | Number of contacts in this campaign for this client, including the last | Integer | Count; observed 1 to 63 | None | 1, 2, 3 | Drives the call-cap analysis (calls per success) | Long right tail (3,064 above the IQR fence); kept and analysed by call number |
| `pdays` | Days since the client was last contacted in a previous campaign | Integer | Days; -1 means not previously contacted | `-1` (36,954 rows, 81.7%) | -1, 151, 166 | Defines `contacted_before` | **-1 is a sentinel, not a number of days.** Averaging it would be wrong |
| `previous` | Contacts before this campaign | Integer | Count; observed 0 to 275 | 0 means none | 0, 3, 1 | Segment description | Extreme maximum (275) is kept and analysed in bands |
| `poutcome` | Outcome of the previous campaign | Categorical | success, failure, other, unknown | `unknown` (36,959 rows, 81.7%) | unknown, failure | Defines `prev_outcome` | `unknown` mixes "not contacted before" (36,954) with 5 rows contacted before |
| `y` | Target: client subscribed to a term deposit | Binary categorical | yes / no | None | no | Outcome. 5,289 yes (11.7%) | Conversion rate is conditional on conclusive outcomes and complete records, so it is higher than the rate across all contacts |

## Derived columns in `data/processed/bank_clean.csv`

Source values are not altered. Two columns are added at the front.

| Column | Meaning | Rule | Type |
|---|---|---|---|
| `row_id` | Position in the file, 1 to 45,211 | Row order in `bank-full.csv` | Integer |
| `inferred_year` | Campaign year (2008, 2009 or 2010) | Inferred from the month sequence in file order, since the file is date-ordered and has no year column (see `docs/data_quality_report.md`). Clients per year: 27,729, 14,862, 2,620 | Integer |

## Derived helper columns in the workbook `Data` sheet

The `Data` sheet holds the 19 columns above plus these formula columns, so every figure in the workbook traces to a visible rule.

| Column | Meaning | Rule |
|---|---|---|
| `converted` | 1 if subscribed | `y = "yes"` |
| `age_band` | Five age bands | 18-29, 30-39, 40-49, 50-59, 60+ |
| `life_stage` | Three life stages used for targeting | 18-29, 30-59, 60+ |
| `balance_band` | Balance in euros | Negative, 0-999, 1,000-4,999, 5,000+ |
| `contacted_before` | Previously contacted | `pdays = -1` gives No, otherwise Yes |
| `prev_outcome` | Previous-campaign outcome, three levels | Success; No success (contacted before, no recorded success); Not contacted |
| `target_cell` | Targeting cell (18 in total) | prev_outcome, housing-loan flag and life_stage joined with " \| " |
| `split` | Train or Test | `row_id` mod 10 < 7 is Train (31,648 rows), otherwise Test. Deterministic: no random draw, so the split is reproducible |
| `calls_within_cap` | Calls counted under the call cap | `MIN(campaign, CallCap)` |
| `converted_within_cap` | Subscription counted under the call cap | 1 if converted and `campaign <= CallCap` |

## Sensitive information

The file has no names, identifiers or contact details. Age, job, marital status, balance and default status are personal attributes; they are used only to describe or group clients and are not used to infer anything about an individual.

## References

Moro, S., Rita, P. and Cortez, P. (2014) Bank Marketing [Dataset]. UCI Machine Learning Repository. Available at: https://doi.org/10.24432/C5K306 (Accessed: 10 December 2026).

Moro, S., Laureano, R. and Cortez, P. (2011) 'Using data mining for bank direct marketing: an application of the CRISP-DM methodology', in Proceedings of the European Simulation and Modelling Conference - ESM'2011. Guimarães, Portugal, October 2011. EUROSIS-ETI, pp. 117-121. Available at: https://hdl.handle.net/1822/14838 (Accessed: 10 December 2026).
