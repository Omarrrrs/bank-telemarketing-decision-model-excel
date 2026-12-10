# Methodology

This document describes how the workbook is built, which statistical methods it uses, and the assumptions and limitations of each method. The business scenario is independently formulated on a public dataset (UCI Bank Marketing, `bank-full.csv`); no organisation commissioned this work. All cost and value figures are hypothetical placeholders.

## 1. Approach in one paragraph

The deliverable is a formula-driven Excel decision model. The cleaned data sits in one sheet (`Data`, 45,211 rows). Every number reported on the other sheets is a live Excel formula over that sheet or over other formula cells (COUNTIFS, SUMIFS, SUMPRODUCT, INDEX/MATCH, NORM.S.INV, CHISQ.DIST.RT and similar). Nothing is pasted as a value. The workbook is generated reproducibly by `scripts/build_workbook.py` (openpyxl), recalculated in Microsoft Excel so that cached values are stored, and then checked independently in Python (`scripts/validate_with_pandas.py`, see `docs/validation.md`). The shipped workbook contains 457,520 formulas, none of which returns an error (test `tests/test_workbook.py`).

No dynamic-array functions (XLOOKUP, FILTER, UNIQUE, SORT, LET, LAMBDA) and no Data Table feature are used, so the file recalculates in older Excel versions and the sensitivity grids stay transparent.

## 2. Pipeline

| Step | Script | What it does |
|---|---|---|
| 1 | `scripts/download_data.py` | Fetches the UCI archive and verifies SHA-256 checksums |
| 2 | `scripts/prepare_data.py` | Profiles `data/raw/bank-full.csv`, runs the data-quality rules, adds `row_id` and `inferred_year`, writes `data/processed/bank_clean.csv` and the audit tables |
| 3 | `scripts/build_workbook.py` | Writes the formula-driven workbook |
| 4 | `scripts/recalc_excel.py`, `scripts/clean_metadata.py` | Recalculates in Excel, removes author metadata |
| 5 | `scripts/export_results.py` | Exports named workbook ranges (`out_*`) to `results/*.csv` |
| 6 | `scripts/validate_with_pandas.py` | Independent re-computation and comparison |
| 7 | `scripts/make_charts.py`, `scripts/render_screenshots.py` | Report figures and workbook screenshots |

`run_all.py` chains these steps; recalculation needs Microsoft Excel on macOS.

## 3. Workbook architecture and sheet map

The workbook (`workbook/bank_telemarketing_decision_model.xlsx`) has 12 sheets. About holds the purpose, scenario disclaimer, sheet map and data citation. The remaining sheets are:

| Sheet | Role | Business question |
|---|---|---|
| Dashboard | KPI cards, charts and findings text built with `TEXT()` from live cells | Summary of Q1-Q4 |
| Assumptions | All inputs: scenario selector, cost per call, value per subscription, conversion multiplier, call cap, top-share, confidence level, alpha | Drives Q3 and Q4 |
| Contact Frequency | Success rate of call number k with Wilson intervals, cumulative share of subscriptions, net value by call cap, whole list and targeted list | Q1 |
| Segments | Conversion by age band, job, balance band, previous outcome, channel, loans, and others, with Wilson intervals, lift and a z-test against all other clients (57 segment tests) | Q2 |
| Statistical Tests | Chi-square per variable, pairwise two-proportion comparisons with CIs, same comparisons by inferred year, Mantel-Haenszel crude vs adjusted odds ratios | Q2 |
| Timing | Conversion, calls and previous-campaign successes by inferred year and by year-month | Q2 (confounding) |
| Targeting | 18-cell expected-value table, ranking, cumulative gains and lift, hold-out and temporal checks, policy comparison | Q3 |
| Cell Calls | Clients reaching call k and subscriptions on call k for each of the 18 cells | Q1, Q3 (feeds the cap analysis) |
| Sensitivity | Scenario table, one-way multiplier table, two-way grids (81 cost/value combinations each) | Q4 |
| Data Quality | Column profile, 27 rule checks, cleaning log | Phase 3-4 |
| Data | The cleaned Excel Table, 29 columns, with helper columns written as formulas | Source for all formulas |

Readability conventions: each Data column has a workbook-level defined name (`d_<column>`), and key inputs and results have names (`CostPerCall`, `CallCap`, `OverallRate`, `HoldoutAUC` and so on; 163 defined names in total). Blue text marks editable inputs, yellow fill marks key decision cells, black text marks formulas, green text marks links to other sheets. Ranges exported to `results/` carry names starting `out_`.

## 4. Data preparation and definitions

- **Grain.** One row is one client contacted in the bank's term-deposit campaigns (45,211 rows, 5,289 subscriptions). `campaign` counts the calls in the current campaign, including the last one, so one row can represent several calls (provenance: UCI documentation).
- **Added columns.** `row_id` is the file position (1 to 45,211). `inferred_year` is derived from the order of months in the date-ordered file (see Limitations). The Data sheet adds formula-based helper columns: age band, life stage, balance band, contacted-before flag, previous-outcome group, converted flag, train/test flag and the 18-cell key.
- **No row is removed or altered.** The cleaning audit (`results/cleaning_audit.csv`) shows 45,211 rows before and after every step. Rules and decisions are in `docs/data_quality_report.md` and `docs/cleaning_log.md`.
- **`pdays = -1`** is a sentinel meaning "not previously contacted". It is converted to a categorical previous-outcome group, never treated as a number of days.
- **`unknown` labels** are kept as an explicit category rather than imputed.

## 5. Methods by business question

### Q1. Baseline economics and the call cap

**Method.** Overall conversion = subscriptions / clients (5,289 / 45,211 = 11.70%, Wilson 95% interval 11.41% to 12.00%). Calls per subscription = recorded calls / subscriptions (124,956 / 5,289 = 23.63). For the call-number analysis, the table counts, for each k from 1 to 20, the clients who reached call k (`campaign >= k`) and those whose subscription happened on call k (`campaign = k` and `y = yes`). The success rate of call k is the second divided by the first, with a Wilson interval.

**Call cap rule.** A call is worth making when its success probability exceeds the break-even rate, cost per call / (value per subscription x conversion multiplier). The suggested cap is the last call number for which every call from 1 to the cap clears break-even. A more cautious cap requires the lower bound of the 95% interval to clear break-even. In the Base scenario the break-even rate is 5.00%, the whole-list suggested cap is 2, the targeted-list suggested cap is 7 and the cautious targeted-list cap is 5 (the default `CallCap` input).

**Assumptions.** A client who subscribed on call k is treated as having made exactly k calls. Calls after a subscription are not observed and the recorded `campaign` for non-subscribers is treated as their total number of calls.

**Limitations.** `campaign` records the calls made, not the calls a different policy would have made. Clients who were called many times were selected by the bank's own call-centre rules (for example, persistent follow-up on reluctant clients), so the decline in success rate per call is a combination of true diminishing returns and selection. The cap analysis describes this historical pattern; it does not prove that stopping at the cap would lose only the subscriptions after the cap.

### Q2. Segment differences and statistical tests

**Segment tables.** For each level of each segment variable the workbook reports clients, subscriptions, conversion, a Wilson score interval (Newcombe, 1998), lift versus the overall rate, and a two-proportion z-test of that segment against all other clients. A Bonferroni flag compares each p-value with alpha divided by the number of segment tests (57).

**Chi-square test of independence.** For each variable the workbook builds the observed table by COUNTIFS, the expected counts (row total x column total / n), the statistic sum((O-E)^2/E), degrees of freedom (levels - 1 for a two-column table), and the p-value with `CHISQ.DIST.RT`. Because 45,211 rows make almost any difference significant, the workbook also reports Cramér's V as an effect size and the smallest expected count as an assumption check (the rule of thumb is at least 5 in every cell; the smallest expected count over all 13 tested variables is 25.0, for month). Cramér's V thresholds of 0.1 / 0.3 / 0.5 are a convention, not a law.

**Pairwise two-proportion comparisons.** For named contrasts (for example previous success vs not previously contacted, no housing loan vs housing loan) the workbook computes the rate difference with a Wald confidence interval using the unpooled standard error, and the z statistic and two-sided p-value using the pooled proportion (`NORM.S.INV` for the critical value, `NORM.S.DIST` for the p-value). The Wald interval is simple and transparent; it is less accurate for rates near 0 or 1 or for small groups, so Wilson intervals are used for single rates.

**Mantel-Haenszel adjustment by year.** Conversion differs strongly between inferred years (2010 vs 2008-2009: 51.6% vs 9.2%) and the client mix changed too, so year is a plausible confounder. For each contrast the workbook repeats the 2x2 table within each of the three years, computes the Mantel-Haenszel pooled odds ratio (sum of a*d/n over strata divided by sum of b*c/n) and compares it with the crude odds ratio. For example the odds ratio for previous success vs not contacted falls from 18.20 (crude) to 4.90 (year-adjusted). The adjusted ratio shows how much of an association survives after holding the inferred year fixed; contrasts whose direction differs between years are flagged.

**Assumptions and limitations.**
- Clients are assumed independent. The file may contain repeated contacts with the same client across campaigns; the documentation says each row is a client contacted in a campaign context but does not give a client identifier, so independence cannot be verified.
- Segment tests are many and overlapping; the Bonferroni flag is conservative and the p-values are descriptive.
- Month reflects campaign timing and volume, not customer preference, so it is reported as timing rather than as a client trait. Contact channel is chosen by the bank and is mixed with timing.
- Mantel-Haenszel adjusts only for the inferred year. Other confounders (for example age and previous outcome in each other) remain; the tests describe association, not cause.
- The year is inferred, not recorded (see Section 8).

### Q3. Expected-value targeting

**Cells.** To keep the policy usable in a spreadsheet and robust, clients are grouped into 18 cells: previous-campaign outcome (success / no success / not contacted) x housing loan (yes / no) x life stage (18-29 / 30-59 / 60+). All three attributes are known before a call is made.

**Expected value.** For each cell, expected subscriptions per client = conversion x conversion multiplier, expected calls per client = recorded calls (capped at `CallCap`) / clients, and

expected value per client = expected subscriptions x value per subscription - expected calls x cost per call.

A cell is marked "Call" when this is positive (equivalently, when its success per call exceeds the break-even rate). The cost per call (Base: 5.00), value per subscription (Base: 100.00) and conversion multiplier (Base: 1.00) are **hypothetical** placeholders. The dataset contains no cost or revenue data, and no real figure should be inferred from the euro results; they illustrate how the decision changes with the assumptions.

**Policies compared.** A: call everyone, no cap. B: call everyone with the cap. C: call only the "Call" cells, with the cap. In the Base scenario, C calls 7,061 clients (15.6% of the list), makes 13,799 calls and captures an expected 2,254 subscriptions (42.6% of all subscriptions); the net values per 1,000 listed clients are -2,120.72 (A), -340.63 (B) and 3,459.45 (C), in hypothetical euros.

**Ranking, gains and lift.** Cells are ranked by their training conversion. The cumulative-gains table lists clients from the best-ranked cell downwards and accumulates the share of hold-out subscriptions captured against the share of clients called. Within a cell, clients are assumed equally likely (linear interpolation). Lift = share of subscriptions captured / share of clients called. At the default top 30% the hold-out ranking captures 55.1% of subscriptions, a lift of 1.84.

**Holdout validation.** A fixed rule assigns a row to the training set when `MOD(row_id, 10) < 7` (70%) and to the hold-out set otherwise (30%); the split interleaves rows through the date-ordered file. Cell scores and the call/no-call decisions are computed on training rows only, and gains, AUC and net value are then measured on hold-out rows. Hold-out AUC of the cell ranking is 0.696 (0.5 is random). In the hold-out rows, calling everyone gives -2,365.26 per 1,000 listed clients versus 3,223.11 for cells chosen on training rows.

**Temporal validation.** The holdout is random across time, so it can overstate how the policy would perform in a later campaign. A second check scores the cells on 2008-2009 rows only and evaluates on 2010 rows. The AUC on 2010 rows is 0.650, and the top-30% captures 44.0% of 2010 subscriptions. Within-year hold-out AUC is 0.541 for 2008, 0.670 for 2009 and 0.649 for 2010; the weak 2008 value means ranking quality is not uniform over time. Six cell decisions are flagged as timing-sensitive because the year-adjusted lift points the other way.

**AUC computation.** The AUC is computed with Excel formulas from the cell counts using the rank-sum (Mann-Whitney) definition: for each cell, test subscribers x test non-subscribers in lower-scored cells, plus half of those in equally scored cells, divided by total subscribers x non-subscribers. Ties between clients in the same cell count as one half.

**Assumptions and limitations.**
- Conversion in the data is treated as the conversion expected in the next campaign (scaled by the multiplier). In reality the conversion varied sharply between periods.
- Cell conversion is estimated on a modest number of clients in some cells (the smallest has 21 clients), so some decisions are uncertain; intervals are shown per cell.
- The model does not estimate causal uplift: it ranks who converted historically when the bank called them, not who would convert only because they were called.
- Only 18 coarse cells are used. A richer model could rank better but is harder to explain and audit in a spreadsheet, and the cells already show where information is concentrated.

### Exclusion of `duration` (leakage)

`duration` (length of the last call in seconds) is known only after the call has ended, and the dataset documentation says it should not be used in a realistic predictive model. The workbook uses duration only in a single descriptive table (`results/leakage_duration.csv`): conversion is 0.19% for calls under 1 minute and 48.32% for calls of 10 minutes or more. This shows why the variable looks powerful and why it is excluded: a long call is a consequence of a client engaging with the offer, not something a campaign planner can select in advance. No targeting, gains, call-cap or sensitivity calculation uses it.

### Q4. Sensitivity and scenarios

- **Break-even rate** = cost per call / (value per subscription x multiplier), shown for each scenario.
- **Scenarios.** The Assumptions sheet holds Base, Optimistic and Pessimistic input sets and a drop-down selector. All dependent sheets read the active value through `INDEX/MATCH`. The scenario table on Sensitivity recomputes the key outcomes for all three scenarios side by side without changing the selector, so results do not depend on which scenario is active. Break-even rates are 5.00% (Base), 2.13% (Optimistic) and 10.67% (Pessimistic).
- **One-way sensitivity.** The conversion multiplier is varied from 0.5 to 1.5 (for example, policy C is worth 1,025.52 per 1,000 listed clients at 0.5 and 6,471.10 at 1.5, while calling everyone turns positive from a multiplier of 1.25).
- **Two-way grids.** Nine cost values by nine value-per-subscription values (81 combinations) are filled with ordinary formulas: net value of policy C, share of clients worth calling, suggested call cap, and value added by policy C versus calling everyone. Policy C is worth at least as much as calling everyone in 77 of the 81 combinations. Because the grids use formulas rather than Excel's Data Table feature, they update with the data and are visible to auditors.

**Limitations.** The grid varies cost and value jointly but holds the observed conversion pattern fixed (apart from the multiplier). The ranges are chosen for illustration; they are not estimates of the bank's real cost or value.

## 6. Validation approach

Every key result is re-computed independently in pandas, SciPy and statsmodels from the raw CSV, using band definitions written separately in `scripts/common.py`, and compared with the values Excel cached in the workbook (281 comparisons, all passed). The full checklist and results are in `docs/validation.md`.

## 7. Reproducibility

- Python 3.12 with pinned dependencies (`requirements.txt`).
- The raw file is identified by its SHA-256 checksum, verified in `scripts/prepare_data.py` and `tests/test_data_quality.py`.
- The workbook builder uses no random numbers, and the train/test split is a deterministic function of `row_id`.
- Recalculation requires Microsoft Excel; the shipped workbook already contains Excel-calculated values, and the tests read them with openpyxl.

## 8. Limitations of the data that affect the methods

- **Year is inferred.** The public file has no year column. The data are documented as date-ordered from May 2008 to November 2010, so the year is inferred from the sequence of months in file order (30 distinct year-month periods, first 2008-05, last 2010-11). A check that the inferred dates are mostly weekdays supports the inference (99.89% of rows fall on weekdays, 50 on weekends), but it remains an inference.
- **Selection.** The file keeps only contacts with a conclusive outcome and complete records (79,354 contacts reduced to 45,211 in the original study). The population is the clients of one Portuguese retail bank who were contacted, not all customers or the general public.
- **Observational data.** The bank chose whom to call and how often. Associations in this file do not show how a client would respond under a different calling policy.
- **Hypothetical economics.** No real costs or values exist in the data. All monetary results are scenario illustrations.
- **Period.** The data cover 2008-2010 during a financial crisis and do not necessarily describe a future campaign.

## References

Moro, S., Rita, P. and Cortez, P. (2014) *Bank Marketing* [Dataset]. UCI Machine Learning Repository. Available at: https://doi.org/10.24432/C5K306 (Accessed: 10 December 2026).

Moro, S., Cortez, P. and Rita, P. (2014) 'A data-driven approach to predict the success of bank telemarketing', *Decision Support Systems*, 62, pp. 22-31. doi:10.1016/j.dss.2014.03.001.

Moro, S., Laureano, R. and Cortez, P. (2011) 'Using data mining for bank direct marketing: an application of the CRISP-DM methodology', *Proceedings of the European Simulation and Modelling Conference (ESM'2011)*, pp. 117-121.

Newcombe, R.G. (1998) 'Two-sided confidence intervals for the single proportion: comparison of seven methods', *Statistics in Medicine*, 17(8), pp. 857-872.

Elkan, C. (2001) 'The foundations of cost-sensitive learning', in *Proceedings of the Seventeenth International Joint Conference on Artificial Intelligence (IJCAI-01)*, pp. 973-977. Available at: https://www.ijcai.org/proceedings/2001/133 (Accessed: 10 December 2026).
