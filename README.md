# Bank Telemarketing: Who to Call and How Many Times (Excel Decision Model)

A formula-driven Excel workbook that turns 45,211 real bank telemarketing contacts into a targeting and call-cap policy, with adjustable cost and value assumptions, and an independent Python cross-check of every key figure.

> **Scenario note.** The business scenario is independently formulated on a public dataset. No organisation commissioned this work. All money figures (cost per call, value of a subscription) are hypothetical placeholders chosen by the author, because the dataset contains no cost or revenue data.

![Excel dashboard](visuals/excel_dashboard.png)

## At a glance

| | |
|---|---|
| **Business problem** | A retail bank plans its next term-deposit telemarketing campaign. Whom should it call, and how many times before it stops? |
| **Deliverable** | `workbook/bank_telemarketing_decision_model.xlsx`: 12 sheets, live formulas, scenario switch, sensitivity grids |
| **Tools** | Microsoft Excel (COUNTIFS, SUMPRODUCT, INDEX/MATCH, NORM.S.INV, CHISQ.DIST.RT, data validation, charts); Python (pandas, SciPy, statsmodels, openpyxl) for build and independent validation |
| **Dataset** | UCI Bank Marketing, `bank-full.csv`: 45,211 clients of a Portuguese retail bank, May 2008 to November 2010 (CC BY 4.0) |

**Key findings** (all from `results/*.csv`; money values hypothetical, base scenario: 5 EUR per call, 100 EUR per subscription)

1. Overall conversion is 11.7% of clients (5,289 of 45,211), but it takes 23.6 recorded calls per subscription (124,956 calls) and only 4.2% of calls succeed.
2. Returns fall with each additional call: the success rate is 5.7% on call 1, 3.3% on call 4 and 2.3% on call 5. A cap of 5 calls keeps 95.2% of subscriptions while removing 21,156 calls (17% of all recorded calls).
3. The strongest segment signal is the previous-campaign outcome: 64.7% conversion after a previous success against 9.2% for clients not previously contacted. Housing-loan holders convert at 7.7% against 16.7% for those without.
4. Calling only the 14 of 18 client cells with positive expected value reaches 15.6% of the list, keeps 42.6% of subscriptions and moves net value from -2,121 to +3,459 EUR per 1,000 listed clients (hypothetical). On rows held out from cell selection the pattern holds: -2,365 versus +3,223 EUR per 1,000.
5. Much of the apparent segment effect is entangled with timing: conversion rises from 5.1% (inferred 2008) to 17.1% (2009) and 51.6% (2010), so the ranking is moderately stable only (hold-out AUC 0.70; 0.65 when scored forward in time).

**Top recommendation.** Cap contacts at 5 calls per client and concentrate calls on client cells with positive expected value (strongest: previous-campaign success), then replace the placeholder cost and value inputs with the bank's own figures before acting on the money numbers. In 77 of 81 cost/value combinations tested, the targeted policy is worth at least as much as calling everyone.

## Business problem and objectives

Calling every client on a list, repeatedly, is expensive and most calls fail. Moro, Cortez and Rita (2014) report that the bank in this data did not filter clients and that costs were hard to quantify. The project asks what a campaign manager could do differently, using only information known before a call is placed.

Stakeholders (simulated): campaign/marketing manager, contact-centre manager, finance (budget owner).

Objectives:
- Establish baseline campaign economics and the point at which extra calls stop paying.
- Identify client segments that convert significantly better, with confidence intervals and tests.
- Build an adjustable expected-value targeting policy and measure what share of subscriptions the top X% of the list captures.
- Test how robust the policy is to the cost and value assumptions.

## Business questions

1. **Baseline economics.** What are the conversion rate and calls per success, and how does success change with the number of contacts (is there a sensible call cap)?
2. **Segment differences.** Which segments (age, job, balance, previous outcome, channel, loans, timing) convert better, and are the differences statistically meaningful?
3. **Targeting policy.** Under stated assumptions, which segments clear break-even, and how much of the conversion is captured by calling the top X% of the list?
4. **Sensitivity.** How robust is the policy to cost and value assumptions (break-even rate, two-way grids, base/optimistic/pessimistic scenarios)?

## The workbook

File: `workbook/bank_telemarketing_decision_model.xlsx` (about 457,000 formulas, 0 formula errors after recalculation in Excel).

| Sheet | Purpose |
|---|---|
| About | Purpose, scenario disclaimer, sheet map, data source, licence and citation |
| Dashboard | KPI cards, charts and findings text that updates with the assumptions |
| Assumptions | All inputs and the scenario selector (blue = input, yellow = key decision input) |
| Contact Frequency | Success rate, calls and expected value by call number; call-cap logic |
| Segments | Conversion by segment with 95% intervals and tests against all other clients |
| Statistical Tests | Chi-square tests, Cramer's V, year-adjusted (Mantel-Haenszel) odds ratios |
| Timing | Conversion by month and inferred year |
| Targeting | Expected value by client cell, ranking, cumulative gains, hold-out evaluation, policy comparison |
| Sensitivity | Two-way cost/value grids built from formulas (not Excel Data Tables) |
| Cell Calls | Call-by-call results within client cells |
| Data Quality | Profile and cleaning audit |
| Data | Cleaned data as an Excel Table with helper columns as formulas |

**Changing the assumptions.** Open the **Assumptions** sheet. Pick Base, Optimistic or Pessimistic in the drop-down, or overwrite the blue cells for cost per call, value of a subscription and conversion multiplier. The call cap, share of clients to call and confidence level are also inputs. Every sheet and the dashboard recalculate.

![Assumptions sheet](visuals/excel_assumptions.png)

## Data and source

- **Dataset:** Bank Marketing, UCI Machine Learning Repository (dataset 222), file `bank-full.csv`. Real campaign records from one Portuguese retail bank (the bank is not named in the documentation). Creators: S. Moro, P. Rita and P. Cortez. DOI: https://doi.org/10.24432/C5K306.
- **Why this version:** its 45,211 rows and 11.7% success rate match the final modelling dataset described by Moro, Laureano and Cortez (2011), and it includes the account balance. The `bank-additional` version has macro-economic indicators but no balance.
- **Licence:** Creative Commons Attribution 4.0 International (CC BY 4.0). Redistribution is permitted with attribution, so `data/raw/bank-full.csv` is included. Changes made here: derived helper columns and an inferred-year column were added; no source values were altered.
- **Re-acquiring the data:** `python scripts/download_data.py` downloads the archive from UCI and verifies checksums. See `data/README.md` and `docs/data_provenance.md`.

## Methodology (short)

1. **Prepare** (`scripts/prepare_data.py`): profiling, 27 data-quality checks, cleaning audit. Nothing is deleted: "unknown" stays an explicit category, `pdays = -1` is treated as "not previously contacted", and no exact duplicates were found.
2. **Build** (`scripts/build_workbook.py`): the workbook is generated reproducibly, with every reported number a live formula over the Data sheet.
3. **Analyse in Excel:** Wilson confidence intervals, two-proportion z-tests with Bonferroni correction, chi-square tests with Cramer's V, Mantel-Haenszel adjustment by inferred year.
4. **Targeting:** 18 cells (previous outcome x housing loan x age group). Cells are scored on 70% of rows (training) and evaluated on the other 30% (hold-out); expected value per client = expected subscriptions x value minus calls x cost.
5. **Validate** (`scripts/validate_with_pandas.py`): independent pandas/SciPy recomputation of the workbook figures; all 281 comparisons pass (`results/validation_crosscheck.csv`). 23 automated tests in `tests/`.

Details: `docs/methodology.md` and `docs/validation.md`.

## Key findings in charts

**Success rate falls with each extra call, and the call cap follows from break-even.**

![Success rate by call number](visuals/fig02_call_success_rate.png)

**Net value by call cap (hypothetical assumptions).**

![Net value by cap](visuals/fig03_net_value_by_cap.png)

**Cumulative gains of the client-cell ranking on hold-out rows.** The top 30% of the list captures 55.1% of hold-out subscriptions (lift 1.84; AUC 0.70).

![Cumulative gains](visuals/fig06_cumulative_gains.png)

**Policy comparison under the base scenario (hypothetical money values).**

![Policy comparison](visuals/fig08_policy_comparison.png)

**Sensitivity of the value added by targeting to cost and value assumptions.**

![Sensitivity](visuals/fig09_sensitivity_value_added.png)

**Why `duration` is excluded.** Conversion rises from 0.2% for calls under a minute to 48.3% for calls of ten minutes or more, but call length is only known after the call, so it cannot be used to choose whom to call (see the UCI variable description).

![Duration leakage](visuals/fig10_duration_leakage.png)

## Recommendations

Money figures below depend on hypothetical inputs (5 EUR per call, 100 EUR per subscription in the base scenario) and must be replaced with the bank's own numbers.

| Horizon | Recommendation | Evidence |
|---|---|---|
| Short term | Cap calls per client at 5 (the cautious cap whose 95% lower bound clears break-even in the targeted list). Under the base scenario, success of calls above the cap is 1.2%, below the 5.0% break-even. | `results/call_cap.csv` |
| Short term | Prioritise clients with a previous-campaign success and clients without a housing loan; deprioritise cells with negative expected value. | `results/segments.csv`, `results/targeting_cells.csv` |
| Medium term | Run a controlled pilot (randomly hold back part of the list) to measure the true effect of targeting and of the cap, since this data is observational. | `docs/methodology.md` |
| Medium term | Record call direction (inbound/outbound), cost per call and value per subscription, so the model can use real economics. | Limitations below |
| Longer term | Re-score cells every campaign and monitor stability, given the timing effects found. | `results/gains_temporal_summary.csv` |

## Limitations

- **Hypothetical economics.** Cost per call and value per subscription are placeholders. Break-even results change materially across scenarios (suggested whole-list call cap is 2 in the base scenario, 5 optimistic, 0 pessimistic).
- **Observational data.** Segment differences are associations, not causal effects. Call direction (inbound versus outbound), the interest rate offered and agent experience are not in the file, and the ranking mixes client-initiated and bank-initiated contacts.
- **Filtered data.** `bank-full.csv` keeps only conclusive outcomes and complete records (45,211 of 79,354 contacts; 11.7% success against 8% in the raw campaign data), so calls per success is likely understated.
- **Old data, one bank.** Records cover May 2008 to November 2010, during the financial crisis, for one Portuguese bank. External validity is limited.
- **No year column.** Year is inferred from the file's date order; month reflects campaign scheduling, not client preference. Six cells change decision once year is adjusted for, and the ranking is only moderately discriminating (hold-out AUC 0.70).
- **Duration leakage.** `duration` is excluded from all targeting calculations because it is known only after a call.
- **No client identifier.** Repeat clients across campaigns cannot be identified.
- **Recalculation.** Cached values come from Microsoft Excel; Excel is not required to read the results (committed in `results/`), only to recalculate.

## Repository structure

```text
.
├── README.md
├── LICENSE
├── requirements.txt
├── run_all.py            one-command rebuild
├── data/
│   ├── raw/              bank-full.csv, bank-names.txt (CC BY 4.0)
│   ├── processed/        generated by prepare_data.py (git-ignored)
│   ├── sample/           small sample of the cleaned data
│   └── README.md
├── docs/                 business understanding, provenance, data dictionary, data quality,
│                         cleaning log, methodology, validation
├── reports/              final_report.pdf
├── results/              37 CSV tables exported from the recalculated workbook
├── scripts/              prepare, build, recalc, export, validate, charts, download
├── tests/                23 pytest tests
├── visuals/              Excel screenshots and report charts
└── workbook/             bank_telemarketing_decision_model.xlsx
```

## How to reproduce

Requires Python 3.12. Recalculating the workbook requires Microsoft Excel (macOS automation in `scripts/recalc_excel.py`).

```bash
python3.12 -m venv .venv
source .venv/bin/activate            # Windows: .venv\Scripts\activate
pip install -r requirements.txt
python scripts/download_data.py      # optional: raw data is already committed
python run_all.py                    # prepare, build, recalc, export, validate, charts, test
```

Useful variants:

```bash
python run_all.py --list             # show the steps
python run_all.py --to build         # stop after building the workbook (no Excel needed)
python run_all.py --from export      # continue after the workbook was recalculated
```

**About Excel and cached values.** openpyxl writes formulas without results, so the committed workbook was opened and recalculated in Excel to store cached values, and the export and validation steps read those values. Without Excel (or on Windows), run `python run_all.py --to build`, open the workbook in Excel, press Ctrl+Alt+F9, save, close, run `python scripts/clean_metadata.py`, then `python run_all.py --from export`. The committed `results/*.csv` let you inspect every figure without Excel. The dashboard screenshots in `visuals/excel_*.png` are produced separately by `scripts/render_screenshots.py`.

## Documentation and report

- Report: [reports/final_report.pdf](reports/final_report.pdf)
- [docs/business_understanding.md](docs/business_understanding.md)
- [docs/data_provenance.md](docs/data_provenance.md)
- [docs/data_dictionary.md](docs/data_dictionary.md)
- [docs/data_quality_report.md](docs/data_quality_report.md)
- [docs/cleaning_log.md](docs/cleaning_log.md)
- [docs/methodology.md](docs/methodology.md)
- [docs/validation.md](docs/validation.md)
- [data/README.md](data/README.md)

## References and acknowledgements

Data: Moro, S., Rita, P. and Cortez, P. (2014) Bank Marketing [Dataset]. UCI Machine Learning Repository. Available at: https://doi.org/10.24432/C5K306 (Accessed: 10 December 2026). Licensed under CC BY 4.0 (https://creativecommons.org/licenses/by/4.0/). Changes: derived helper columns added; no source values altered.

- Moro, S., Cortez, P. and Rita, P. (2014) 'A data-driven approach to predict the success of bank telemarketing', *Decision Support Systems*, 62, pp. 22-31. doi:10.1016/j.dss.2014.03.001.
- Moro, S., Laureano, R. and Cortez, P. (2011) 'Using data mining for bank direct marketing: an application of the CRISP-DM methodology', in *Proceedings of the European Simulation and Modelling Conference - ESM'2011*. Guimaraes, Portugal, October 2011. EUROSIS-ETI, pp. 117-121. Available at: https://hdl.handle.net/1822/14838 (Accessed: 10 December 2026).

The dataset was created and donated by the authors above and hosted by the UCI Machine Learning Repository. Code is released under the MIT licence (see `LICENSE`); the data remain under CC BY 4.0.

Author: Omarrrrs
