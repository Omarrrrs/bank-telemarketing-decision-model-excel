# Business understanding

> **Scenario status.** The business scenario below is independently formulated on a public dataset.
> No organisation commissioned this project, and no bank, campaign manager or finance team took part.
> The stakeholders are hypothetical roles. Every monetary figure in the decision model (cost per call,
> value of a subscription) is a labelled hypothetical assumption that the user can change.

## 1. Context

Retail banks use outbound telephone campaigns to sell term deposits. A call costs agent time and
telephony. Most calls do not lead to a subscription, and many clients are called several times in a
single campaign. In this dataset 45,211 clients were contacted, 5,289 subscribed (11.7%), and the
campaign column records 124,956 calls in total, about 23.6 calls per subscription
(`results/baseline.csv`).

The data come from one Portuguese retail bank (May 2008 to November 2010). See
`docs/data_provenance.md` for what is verified and what is unknown.

## 2. Business problem

The campaign manager of a retail bank is planning the next term-deposit telemarketing campaign. Calling
every client on the list as many times as it takes is expensive. The manager must decide **whom to call
and how many times to call them**, so that calling effort is spent where a call is expected to pay for
itself.

This is a business problem. The business questions in section 5 break it into answerable parts.
Technical tasks (building COUNTIFS tables, computing confidence intervals) and analytical findings
(for example "clients with a previous success convert far more often") are separate things and are
reported in the workbook and report.

## 3. Objectives

1. Quantify baseline campaign economics: conversion, calls per subscription and the effect of repeated
   contacts.
2. Identify which client segments convert better, with uncertainty and significance tests.
3. Build an expected-value targeting policy (who to call, call cap) from adjustable assumptions.
4. Test how robust the policy is to the cost and value assumptions.
5. Deliver the analysis as a formula-driven Excel decision model that a non-technical stakeholder can
   adjust, cross-checked independently in Python.

## 4. Stakeholders and decisions supported

| Stakeholder (hypothetical role) | Decision the analysis supports |
|---|---|
| Campaign / marketing manager | Which client groups to include on the call list; the maximum number of calls per client |
| Contact-centre manager | How many calls to plan for (workload) and how to prioritise the list |
| Finance (budget) | Whether the campaign is worth running at the assumed cost per call and value per subscription; how sensitive that is to the assumptions |

## 5. Business questions

| # | Question | Why it matters | Who needs it | Decision | KPI | Data | Method | Answerable from the data? |
|---|---|---|---|---|---|---|---|---|
| 1 | What are the baseline conversion rate and calls per subscription, and how does conversion change with the number of contacts? | Shows whether later calls still pay for themselves; basis for a call cap | Campaign manager, contact-centre manager | Maximum calls per client | Conversion rate, calls per subscription, success rate by call number | `y`, `campaign` | COUNTIFS tables, Wilson confidence intervals | Yes, with a caveat: the file keeps only conclusive outcomes, so the cost per subscription is understated (see limitations) |
| 2 | Which client segments convert better (age band, job, balance band, previous outcome, contact channel, loans, month)? | Targets the list; shows which differences are statistically meaningful | Campaign manager | Which segments to prioritise | Conversion rate by segment with 95% interval; chi-square p-value and Cramér's V | Client attributes, `y` | Two-proportion z-tests, chi-square, Mantel-Haenszel adjustment for inferred year | Associations only. Month reflects campaign timing and volume, not customer preference. Call direction (inbound vs outbound) is not recorded |
| 3 | With explicit, hypothetical cost and value assumptions, which segments clear break-even, and what share of subscriptions is captured by calling only part of the list? | Turns segment rates into a call/no-call rule | Campaign manager, finance | Who to call; call cap | Expected value per call, break-even success rate, cumulative gains, lift, hold-out AUC | Pre-call attributes (not `duration`), `y`, `campaign` | Expected-value rule per segment cell, cumulative gains table, train/test hold-out | Partly. The ranking can be tested on held-out rows; the monetary value cannot be observed and is assumed |
| 4 | How robust is the recommended policy to the assumptions? | Cost and value are uncertain | Finance, campaign manager | Whether to commit budget; which assumptions need better estimates | Break-even success rate, net value per 1,000 listed clients under base / optimistic / pessimistic scenarios, two-way grids | Outputs of Q3 plus the assumption ranges | Formula-built sensitivity grids and a scenario selector (no Data Table feature) | Yes, within the stated assumption ranges. The ranges themselves are not evidence-based |

## 6. Hypotheses

These are tested against the data, not assumed.

- H1. Conversion falls as the number of contacts in a campaign rises (diminishing returns), so a call cap exists
  beyond which calls do not pay for themselves.
- H2. Clients with a previously successful campaign outcome convert at a higher rate than clients never
  contacted before.
- H3. A ranking built from pre-call information alone ranks held-out clients better than chance
  (AUC above 0.5).
- H4. The recommended policy is sensitive to the assumed cost per call and value per subscription, so the
  break-even rate matters more than the point estimate.

## 7. Key performance indicators

| KPI | Definition |
|---|---|
| Conversion rate | Subscriptions divided by clients contacted |
| Calls per subscription | Recorded calls (sum of `campaign`) divided by subscriptions |
| Success rate per call | Subscriptions divided by recorded calls; also by call number |
| Break-even success rate | Cost per call divided by (value per subscription x conversion multiplier) |
| Expected value per call / per client | Expected subscriptions x value minus expected calls x cost (hypothetical) |
| Share of subscriptions captured / lift | Subscriptions in the called group divided by all subscriptions; captured share divided by called share |
| Hold-out AUC | Area under the ROC curve of the segment ranking, on rows not used to choose the segments |
| Net value per 1,000 listed clients | Hypothetical, per scenario and policy |

## 8. Definition of success

The project succeeds if:

- each business question has an answer the data can support, or an explicit statement of why it cannot be answered;
- the workbook recalculates with zero formula errors and its results agree with the independent Python
  cross-check (`docs/validation.md`);
- the targeting policy is evaluated on held-out rows, not only on the rows used to build it;
- every monetary figure is labelled hypothetical and its sensitivity is shown;
- limitations (selection filtering, missing call direction, no year column, no client ID) are stated next to the findings they affect.

It does not succeed by reporting a high accuracy or an impressive lift number without these checks.

## 9. Scope and exclusions

**In scope:** descriptive economics, segment comparison with statistical tests, an expected-value
targeting rule, a call cap, scenario and sensitivity analysis, all in a formula-driven Excel workbook.

**Out of scope:**

- Machine-learning models. A transparent segment-cell ranking is used; the reason is interpretability and
  fit to an Excel deliverable, not an assumption that models would perform worse.
- Using `duration` for targeting. It is only known after a call ends, so it is excluded from every targeting
  calculation and used only in a leakage check (`results/leakage_duration.csv`).
- Causal claims. The data are observational with no control group.
- Real cost or revenue figures. The source has no cost or deposit-amount data.
- Macro-economic drivers (the 2014 file version carries them; the version used here does not).

## 10. Deliverables

- Excel decision model: `workbook/bank_telemarketing_decision_model.xlsx`
- Analytical report in `reports/`
- Documentation in `docs/` (data provenance, data dictionary, data-quality report, cleaning log, methodology, validation)
- Reproducible scripts in `scripts/`, results tables in `results/`, figures and dashboard screenshots in `visuals/`
- Automated tests in `tests/`
