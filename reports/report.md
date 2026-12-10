# Who to Call, and How Many Times? A Spreadsheet Decision Model for Bank Term-Deposit Telemarketing

**Subtitle:** Contact-frequency and targeting analysis of 45,211 campaign contacts, built as a formula-driven Excel workbook

**Author:** Omarrrrs  |  **Date:** December 2026

*Independent portfolio project - simulated business scenario on public data. No organisation commissioned this work; the business scenario is independently formulated on a public dataset.*

---

## Executive summary

A retail bank that sells term deposits by telephone has to decide two things for every campaign: which clients to call, and how many times to call each of them. This project builds an Excel decision model on the public UCI Bank Marketing dataset (45,211 clients contacted by a Portuguese retail bank, 2008-2010) to inform both decisions. The bank in the scenario is hypothetical; the data are real, and the costs and values used for the economics are labelled assumptions, not bank figures.

**Key findings**

- **Calling is inefficient on average.** 5,289 of 45,211 clients subscribed (11.7%, 95% Wilson interval 11.4% to 12.0%). The 124,956 recorded calls give 23.6 calls per subscription and a success rate of 4.2% per call.
- **Later calls convert less.** The success rate of call 1 is 5.7% across the whole list and 3.3% for call 4. With an assumed cost of EUR 5 per call and value of EUR 100 per subscription (break-even 5.0% per call), calls 3 and 4 on the whole list fall below break-even.
- **A cap saves calls and loses few subscriptions.** A cap of 5 calls keeps 83.1% of recorded calls and 95.2% of subscriptions on the whole list (21,156 calls saved; the calls above the cap succeeded at 1.2%). This assumes later calls would not be replaced by other contacts.
- **A small set of clients is worth calling.** Grouping clients into 18 cells (previous-campaign outcome x housing loan x age band), 14 cells clear break-even. Calling only those cells under a cap of 5 reaches 15.6% of clients and 42.6% of subscriptions, at 6.1 calls per subscription instead of 23.6.
- **Under the base assumptions** the net value per 1,000 listed clients is EUR -2,121 (call everyone, no cap), EUR -341 (call everyone with the cap) and EUR 3,459 (targeted cells with the cap). These are scenario results, not observed profit.
- **The ranking holds out of sample, with limits.** Cells chosen on 70% of rows and evaluated on the other 30% give an AUC of 0.696 and, with the top 30% of clients called, capture 55.1% of subscriptions (lift 1.84). The ranking is weaker within 2008 (AUC 0.541) than in 2009 (0.670) or 2010 (0.649).
- **Much of the apparent segment effect is timing.** Conversion rose from 5.1% (2008) to 17.1% (2009) to 51.6% (2010, 2,620 clients). The year is inferred from file order. After adjusting for it, the odds ratio for a previous-campaign success falls from 18.2 to 4.9.
- **Call duration must not be used.** Conversion is 0.2% for calls under one minute and 48.3% for calls of ten minutes or more, but duration is only known after the call.

**Top recommendations** (details in Chapter 8): (1) test a call cap on a randomised sample before rolling it out; (2) trial targeting by previous outcome, housing loan and age band against a randomly selected control group; (3) record call direction, campaign and year so that inbound calls and timing can be separated; (4) replace the assumed cost and value with the bank's own figures and re-run the model.

---

## Table of contents

1. Introduction
2. Background and context
3. Data description and acquisition
4. Methodology
5. Exploratory data analysis
6. Business analysis and results
7. Discussion
8. Recommendations
9. Conclusion
- References
- Appendix A: Data dictionary summary
- Appendix B: Cleaning audit
- Appendix C: Validation summary

---

## 1. Introduction

### 1.1 Business background

Banks sell term deposits through contact-centre campaigns. Each call has a cost in agent time and telephone charges, and each client can be called several times in one campaign. When a call list is large and most clients decline, the main business lever is not how well an agent speaks but who is on the list and when the bank stops calling.

### 1.2 Problem statement

The scenario is simulated. An analyst at a retail bank is asked how the telemarketing team should spend a fixed calling budget. The team currently calls clients without filtering the list and has no rule for the number of calls per client. The question is whether a simple, transparent rule for list selection and call limits would improve returns, and how sure the bank can be.

This is a business problem. The business questions below are narrower questions that data can answer. The technical tasks (building workbook sheets, tests) and the analytical findings (Chapter 6) are kept separate from both.

### 1.3 Aim and objectives

**Aim:** to give campaign managers an auditable spreadsheet model for choosing the call list and the call cap, with the uncertainty shown.

**Objectives:**

1. Profile and validate the data and document every cleaning decision.
2. Measure baseline performance and how success changes with call number.
3. Identify client segments that differ in conversion, and test whether differences survive adjustment for time.
4. Convert the evidence into a call-or-skip rule and a call cap, using editable cost and value assumptions.
5. Test the rule on rows not used to build it, and test how sensitive the conclusions are to the assumptions.
6. Verify the headline results with an independent calculation in Python.

### 1.4 Business questions

| # | Question | Stakeholder | Decision informed |
|---|---|---|---|
| Q1 | What is the baseline performance of the campaigns, and how does the success rate change with the call number? | Campaign manager | Whether a call cap is justified |
| Q2 | Which client segments convert at different rates, and are the differences robust to timing? | Marketing analyst | Where to focus the list |
| Q3 | Which clients are worth calling under stated cost and value assumptions, and how does a targeted policy compare with calling everyone? | Head of retail marketing | List selection |
| Q4 | How sensitive are the call cap and the list to the cost and value assumptions? | Finance partner | How much to trust the model |
| Q5 | Can call duration be used to select clients? | Data science lead | Which variables are allowed in a selection rule |

### 1.5 Scope

In scope: the public bank-full.csv file, a formula-driven Excel workbook, an independent pandas cross-check, and this report. Out of scope: predictive machine-learning models, causal inference, inbound versus outbound analysis (the variable is not in the file), and any claim about the real bank's profit.

---

## 2. Background and context

**Industry context.** The data come from a Portuguese retail bank whose campaigns were run by its own contact centre, mainly by telephone with a human agent (Moro, Laureano and Cortez, 2011). In the introductory paper for the dataset, the authors state that the bank used a standard process that does not filter clients, so all clients in the database were called, and that it is difficult to quantify costs financially (Moro, Cortez and Rita, 2014). The stated purpose of the original study was to increase the efficiency of directed campaigns by reducing the number of contacts (Moro, Laureano and Cortez, 2011).

**Analytical framework.** Direct-marketing response rates are usually low, so accuracy is a poor metric and ranking tools such as lift and gains tables are used instead; the profit from contacting a given share of the list depends on contact cost, profit per sale and the lift curve (Ling and Li, 1998). The decision rule follows the expected-value logic of cost-sensitive decision making: act when the expected benefit exceeds the cost, which for a call means a success probability above cost divided by value (Elkan, 2001). Moro, Cortez and Rita (2014) report that contacting the best-scored half of clients would reach about 79% of subscribers; this project uses a much simpler, spreadsheet-based ranking and does not reproduce their models.

**Business significance.** Fewer wasted calls free agent time and reduce the nuisance to clients who are unlikely to subscribe. Any claim of money saved in this report is a scenario under stated assumptions.

---

## 3. Data description and acquisition

### 3.1 Source and collection

| Item | Detail |
|---|---|
| Dataset | Bank Marketing, UCI Machine Learning Repository (dataset 222), file `bank-full.csv` |
| Creators | S. Moro, P. Rita and P. Cortez (UCI listing) |
| Real or synthetic | Real data from one Portuguese retail bank; the bank is not named |
| Period | Ordered by date, May 2008 to November 2010; 17 campaigns (Moro, Laureano and Cortez, 2011) |
| Licence | CC BY 4.0; redistribution with attribution is allowed, so the 4.6 MB file is included in the repository |
| Collection | Operational campaign records enriched with client attributes from the bank's databases; not a survey |

The file was derived from 79,354 contacts. Inconclusive outcomes were removed (55,817 left), then records with missing values (45,211 left, of which 5,289 were successes, 11.7%) (Moro, Laureano and Cortez, 2011). Across all 79,354 contacts the success rate was 8%, so the conversion rate used here is higher than the unfiltered rate.

### 3.2 Characteristics

Each row is one client contacted in a campaign; a row may summarise several calls (`campaign` counts the calls in the current campaign, including the last). There are 16 input columns and the outcome `y`. There is no client identifier, so repeat clients across campaigns cannot be identified, and no year column, so the year is inferred from the file order (Appendix A and B).

### 3.3 Representativeness, ethics and limitations

- The population is the bank's clients who were contacted and reached a conclusive outcome. It is not the general public or all bank customers.
- Single bank, single country, 2008-2010 (the financial-crisis period). Findings may not transfer to other banks or interest-rate conditions.
- Call direction (inbound or outbound), interest rate offered and agent experience are not in the public file. Moro, Cortez and Rita (2014) found call direction to be influential, so segment rates mix client-initiated and outbound contacts and a targeting rule can only act on outbound calls.
- The file holds no money amounts. Cost per call and value per subscription are assumptions in the Assumptions sheet.
- The data are observational with no randomised control group; differences between segments are associations.
- The records are anonymised and the project uses no direct identifiers. Age, job and balance are personal attributes, so any real use of a targeting rule would need a fairness and data-protection review (for example, an age-based rule affects older clients).

---

## 4. Methodology

### 4.1 Approach and tools

The analysis is an Excel workbook in which every reported figure is a live formula over a Data sheet, so the reader can change an assumption and see the answer change. The workbook has 12 sheets: About, Dashboard, Assumptions, Contact Frequency, Segments, Statistical Tests, Timing, Targeting, Sensitivity, Cell Calls, Data Quality and Data. Python (pandas, SciPy, statsmodels, matplotlib) prepares the data, produces the figures and independently recomputes the headline numbers. A pytest suite of 23 tests asserts the data-quality rules, the workbook structure and the cross-check.

### 4.2 Data cleaning strategy

Profiling was done before any change. The cleaning plan and audit (Appendix B) record, for each issue, the evidence, treatment and records affected. In short: no rows were removed. There are no exact duplicates. 'unknown' labels (37,369 values across four columns) are kept as an explicit category, because they are informative (for example, unknown contact channel converts at 4.1%) and imputing them would invent data. `pdays = -1` (36,954 rows) is a sentinel meaning not previously contacted and is converted to a flag. Extreme values of balance, campaign and previous are plausible and kept; they are analysed in bands. `duration` is retained only for the leakage check in Q5 and excluded from every targeting calculation.

### 4.3 Transformation and modelling

Derived fields: `row_id` (file position), `inferred_year` (from the month sequence in file order), a previous-outcome group (Success, No success, Not contacted), age bands, balance bands, and a target cell (previous outcome x housing loan x age band, 18 cells covering every row once). The grain of the Data sheet is one row per client contact. The Cell Calls sheet expands rows to one count per call number, so call-level rates are computed from clients reaching each call (Section 6.1).

### 4.4 Statistical methods

- Wilson 95% confidence intervals for proportions.
- Two-proportion z-tests with a Bonferroni correction for the segment comparisons.
- Chi-square tests of independence with Cramer's V as the effect size (all expected counts at least 5).
- Mantel-Haenszel year-adjusted odds ratios, stratifying by inferred year, to check whether a segment difference survives adjustment for timing.
- Cumulative gains, lift and AUC for the cell ranking; the cell score is the conversion rate on training rows only.
- Hold-out evaluation: rows with `row_id mod 10 < 7` form the training split (31,648 rows); the remaining 30% are the test rows. A temporal check scores 2010 rows using 2008-2009 conversion only.

### 4.5 Assumptions

Base assumptions (editable on the Assumptions sheet, all hypothetical): cost per call EUR 5, value per subscription EUR 100, so break-even is 5.0% success per call; a conversion multiplier of 1.0; a call cap of 5; and a share of clients called of 30% for the gains figure. The model assumes that clients not called, or not called again, would not subscribe through another route, and that dropped calls are not replaced; both are untested.

### 4.6 Validation strategy

Headline numbers were recomputed in pandas and compared with the workbook (tolerance 1e-7 or tighter). Row counts, totals, denominators and date ordering were checked (Appendix C). The workbook was recalculated in Excel with zero formula errors.

---

## 5. Exploratory data analysis

### 5.1 Overview

The file has 45,211 rows. 11.7% subscribed. Clients received 2.76 recorded calls on average. Conversion differs strongly by previous-campaign outcome and by period, as the chi-square tests show.

| Variable | Chi-square | df | Cramer's V | Effect (rule of thumb) |
|---|---|---|---|---|
| Inferred year | 5,638.6 | 2 | 0.353 | Medium |
| Previous-campaign outcome | 4,371.3 | 2 | 0.311 | Medium |
| Month of last contact | 3,061.8 | 11 | 0.260 | Small |
| Contacted in a previous campaign | 1,264.9 | 1 | 0.167 | Small |
| Age band | 1,151.2 | 4 | 0.160 | Small |
| Contact channel | 1,035.7 | 2 | 0.151 | Small |
| Housing loan | 875.7 | 1 | 0.139 | Small |
| Job | 836.1 | 11 | 0.136 | Small |
| Marital status | 196.5 | 2 | 0.066 | Negligible |

With 45,211 rows, almost every test is statistically significant; the effect size is the useful column.

### 5.2 Temporal pattern

![Conversion rate over time (inferred year-month)](../visuals/fig01_conversion_over_time.png)

*Figure 1. Monthly conversion and client volume. Months are in file order; the year is inferred, not recorded.*

The share of clients is 61.3% in 2008, 32.9% in 2009 and 5.8% in 2010, while conversion is 5.1%, 17.1% and 51.6%. May alone holds 13,766 rows and converts at 6.7%, while March (477 rows, 52.0%), September, October and December (all under 740 rows, 43.8% to 46.7%) convert far higher. The monthly pattern therefore reflects campaign scheduling and volume mix, not client preference.

### 5.3 Segments

![Conversion by segment](../visuals/fig04_segment_conversion.png)

*Figure 2. Conversion by client segment with the overall rate for reference.*

Clients aged 60 or over convert at 33.6% (1,784 clients) and those aged 18-29 at 17.6%, against 9.1% to 10.6% for ages 30-59. Clients without a housing loan convert at 16.7% against 7.7% with one. A previous-campaign success converts at 64.7% (1,511 clients), against 9.2% for clients not previously contacted. An unknown contact channel (13,020 clients) converts at 4.1%. Negative balances convert at 5.6% against 15.4% to 15.5% for balances above EUR 1,000. Students (28.7%) and retired clients (22.8%) lead on job; blue-collar clients are lowest at 7.3%. Differences by job such as admin. against the overall rate are not significant after Bonferroni correction.

### 5.4 Initial findings

Previous outcome, housing loan and age band are the most useful and the easiest to operate in a spreadsheet; they form the target cells. Timing is a confounder that has to be handled before reading any segment effect causally.

---

## 6. Business analysis and results

### 6.1 Q1 - Baseline and the effect of the call number

**Rationale.** A call cap is justified only if later calls are much less productive than early ones. **Data.** Clients reaching call k and subscriptions on call k, from `campaign` and `y`. **Approach.** Success rate of call k = subscribed on call k divided by clients reaching call k, with Wilson intervals; compared with break-even. **Assumptions.** The recorded `campaign` count is the number of calls made; a subscription is credited to the last call. This is an assumption of the data, as the file records only the total.

**Results.** Baseline: 45,211 clients, 5,289 subscriptions, 124,956 calls, 23.6 calls per subscription, 4.2% success per call. The whole-list success rate of call 1 is 5.7%, call 2 is 5.1% and call 3 is 4.1%, below the 5.0% break-even; call 4 is 3.3%.

![Success rate by call number](../visuals/fig02_call_success_rate.png)

*Figure 3. Success rate of call k against the break-even rate (assumed EUR 5 cost, EUR 100 value).*

On the targeted list the success rate is 17.8% on call 1 and 9.9% on call 4, so every call up to a cap of 7 clears break-even, and a cautious cap of 5 clears it even at the 95% lower bound. The whole-list suggested cap is 2. With the cap in use (5) on the whole list, 83.1% of calls and 95.2% of subscriptions are kept; the 21,156 calls above the cap succeeded at 1.2%.

![Net value by call cap](../visuals/fig03_net_value_by_cap.png)

*Figure 4. Net value per 1,000 listed clients by call cap (hypothetical, under the stated assumptions).*

**Interpretation.** Success rates fall with the call number. A client reaching call 4 is a different, more reluctant group than one who subscribes on call 1, so the fall is not proof that an extra call causes a lower chance; it is evidence about who is still being called. **Validation.** All 20 call-number rates and intervals match the pandas recomputation. **Implication and action.** A cap is supported under the assumptions. Pilot it with a randomised holdout (Chapter 8).

### 6.2 Q2 - Segments and robustness to timing

**Rationale.** Segment differences are only useful if they are not just a reflection of when the segment was called. **Approach.** Pairwise two-proportion tests with Bonferroni correction, then Mantel-Haenszel odds ratios stratified by inferred year.

**Results.** The crude odds ratio for a previous success against not previously contacted is 18.2; adjusted for year it is 4.9. Age 60+ against 30-59 falls from 4.6 to 1.9, housing loan (no against yes) from 2.4 to 2.0, and personal loan (no against yes) from 2.0 to 1.5.

![Year-adjusted odds ratios](../visuals/fig05_year_adjusted_odds_ratios.png)

*Figure 5. Crude and year-adjusted odds ratios.*

Direction is the same in every year for previous outcome, housing loan, personal loan, age and balance comparisons. It is not the same for credit default (adjusted odds ratio 1.17) or for cellular against telephone contact (1.24), so those two should not be used for targeting. After adjustment, 'No success' in a previous campaign converts below clients not previously contacted after adjustment (adjusted odds ratio 0.61).

**Interpretation.** Segment effects shrink but mostly keep their direction once timing is allowed for. The inferred year is itself an approximation, so adjustment is imperfect. **Implication.** Use previous outcome, housing loan and age as targeting variables; treat the size of the effects with caution. No causal claim is made.

### 6.3 Q3 - Which clients are worth calling

**Rationale.** The manager needs a call-or-skip rule that can be read in a spreadsheet. **Approach.** For each of 18 cells, expected value per client = expected subscriptions times value minus expected calls times cost, with calls capped at 5. A cell is marked Call when this is not negative. Training conversion is the score; test rows evaluate it.

**Results.** 14 of 18 cells are worth calling under the base assumptions. All six previous-success cells have expected value from EUR 40.5 to EUR 83.3 per client. The cells not worth calling include the two largest cells (not previously contacted, age 30-59, with and without housing loan; 17,243 and 14,173 clients), which hold most of the list.

![Expected value by cell](../visuals/fig07_cell_expected_value.png)

*Figure 6. Expected value per client by cell (hypothetical, under the stated assumptions).*

![Cumulative gains](../visuals/fig06_cumulative_gains.png)

*Figure 7. Cumulative gains on test rows. The diagonal is random calling.*

| Policy | Clients called | Calls | Share of subscriptions | Calls per subscription | Net value per 1,000 listed clients (EUR, hypothetical) |
|---|---|---|---|---|---|
| A. Call everyone, no cap | 45,211 | 124,956 | 100.0% | 23.6 | -2,121 |
| B. Call everyone, cap of 5 | 45,211 | 103,800 | 95.2% | 20.6 | -341 |
| C. Targeted cells, cap of 5 | 7,061 | 13,799 | 42.6% | 6.1 | 3,459 |

![Policy comparison](../visuals/fig08_policy_comparison.png)

*Figure 8. Policy comparison (hypothetical net value).*

On test rows only, with cells chosen on training rows, policy C calls 15.4% of clients, captures 41.1% of subscriptions and gives EUR 3,223 per 1,000 listed clients against EUR -2,365 for calling everyone. The ranking has an AUC of 0.696; calling the top 30% captures 55.1% of test subscriptions (lift 1.84). When 2010 rows are scored using 2008-2009 data only, AUC is 0.650 and 44.0% of 2010 subscriptions are captured by the top 30%. Six cell decisions are sensitive to the timing check.

**Interpretation.** The rule is modest as a ranking tool (AUC about 0.70, compared with an AUC of 0.8 reported for the neural network in Moro, Cortez and Rita, 2014) but it is transparent. Policy C gives up 57.4% of subscriptions; whether that is acceptable depends on a campaign's volume target, which the bank has to decide. **Validation.** Policy totals and the 17 data-quality checks match pandas. **Action.** Trial the rule against a random control group.

### 6.4 Q4 - Sensitivity to assumptions

**Approach.** Two grids (9 costs x 9 values, 81 combinations), three scenarios and a conversion-multiplier test.

**Results.**

| Scenario (hypothetical) | Cost / value | Cells worth calling (of 18) | Net per 1,000: call everyone, no cap (EUR) | Net per 1,000: policy C (EUR) |
|---|---|---|---|---|
| Base | EUR 5 / EUR 100 | 14 | -2,121 | 3,459 |
| Optimistic | EUR 4 / EUR 150, multiplier 1.25 | 18 | 10,879 | 11,702 |
| Pessimistic | EUR 6 / EUR 75, multiplier 0.75 | 11 | -10,003 | 1,051 |

![Sensitivity of value added](../visuals/fig09_sensitivity_value_added.png)

*Figure 9. Value added by targeting over calling everyone across cost and value combinations (hypothetical).*

Policy C is worth at least as much as calling everyone in 77 of 81 cost and value combinations. The share of clients worth calling ranges from 3.3% to 100%. The whole-list cap ranges from 0 (pessimistic) to 5 (optimistic). In the optimistic case calling everyone is almost as good as targeting (value added EUR 822.5 per 1,000), so targeting matters most when margins are thin. **Implication.** The call-or-skip decision depends strongly on the bank's real cost and value; these must be replaced with real figures before use.

### 6.5 Q5 - Can call duration be used?

![Duration and conversion](../visuals/fig10_duration_leakage.png)

*Figure 10. Conversion by call-duration band.*

Conversion is 0.2% for calls under one minute (4,659 clients), 3.9% for 1-3 minutes, 10.8% for 3-5 minutes, 19.1% for 5-10 minutes and 48.3% for 10 minutes or more. The duration is known only after the call, and the dataset documentation itself says the attribute should be discarded for a realistic predictive model (UCI, n.d.). **Implication.** Duration is excluded from every targeting figure. It could be used after the call, for example to monitor agent conversations, but not to decide whom to call.

### 6.6 The workbook as a deliverable

![Excel dashboard](../visuals/excel_dashboard.png)

*Figure 11. Dashboard sheet of the Excel workbook (recalculated in Excel; 457,520 formulas, no errors).*

The Dashboard sheet shows the headline results and updates when the assumptions change.

---

## 7. Discussion

**Implications.** Under the stated assumptions the data support two practical rules: stop calling after a small number of calls, and concentrate on clients with a previous success, no housing loan, or older or younger ages. Both rules would cut calls sharply (6.1 against 23.6 calls per subscription for the targeted policy).

**Alternative explanations.** Higher conversion in 2009 and 2010 may reflect smaller, better-selected campaigns, interest-rate offers or inbound calls, none of which are in the file. The fall in success by call number may reflect who remains on the list. Month patterns reflect campaign scheduling (Moro, Laureano and Cortez, 2011, found month confounded with scheduling in their analysis).

**Limitations and bias.** The dataset keeps only conclusive outcomes and complete records, which raises the conversion rate (11.7% against 8% for all contacts), so the real cost per subscription is likely understated here. Clients are not identified across rows, so tests may overstate certainty. The year is inferred. Cell scores come from rows where only 18 cells are used and several cells are small (for example, 21 clients in one previous-success cell), so their rates are imprecise; the hold-out check partly reflects this. The temporal check shows weaker discrimination in 2008 (AUC 0.541).

**Uncertainty.** Wilson intervals are shown for all key rates. Money figures are scenarios and carry far more uncertainty than the rates.

**Comparison with research.** The finding that a targeted subset can capture a large share of subscriptions agrees in direction with Moro, Cortez and Rita (2014); this project does not attempt to replicate their size of effect, as it has fewer variables and no macroeconomic data.

---

## 8. Recommendations

| # | Recommendation | Evidence | Action | Expected benefit (no money claims) | Difficulty | Risks | Stakeholders | Priority | Success measure |
|---|---|---|---|---|---|---|---|---|---|
| **Short term** | | | | | | | | | |
| 1 | Pilot a call cap | Call 3 and 4 success of 4.1% and 3.3% vs 5.0% break-even; 95.2% of subscriptions on or before call 5 | Cap calls at a trial value for a random half of clients; compare with the other half | Fewer calls per subscription | Low | Lost late conversions; pilot noise | Campaign manager, contact-centre lead | High | Calls per subscription and subscriptions per 1,000 listed clients, with intervals |
| 2 | Replace assumed cost and value with real figures | 77 of 81 grid cells favour targeting, but the optimistic scenario shows little gain | Enter the bank's cost per call and value per subscription on the Assumptions sheet | A decision rule grounded in actual economics | Low | Values hard to define (Moro, Cortez and Rita, 2014) | Finance partner | High | Model re-run with approved inputs |
| 3 | Exclude duration from selection | Conversion by duration is leakage | Keep duration out of any selection or scoring rule | Avoids a rule that cannot be used in advance | Low | None | Data science lead | High | Selection rules reviewed and documented |
| **Medium term** | | | | | | | | | |
| 4 | Trial targeting by previous outcome, housing loan and age band | 14 of 18 cells worth calling; hold-out AUC 0.696 | Call the Call cells for a random subset, a random sample of the rest as control | Better use of calls | Medium | Missed subscriptions (policy C keeps 42.6%); fairness for age-based rules | Head of retail marketing, compliance | High | Subscriptions per call in the trial and control groups |
| 5 | Record call direction, campaign ID, year and client ID | Inbound calls mixed with outbound; year inferred; no client ID | Add these fields to campaign records | Separate timing and call direction from segment effects | Medium | Data-capture effort | Data engineering, contact centre | Medium | Fields populated in at least the next campaign extract |
| **Long term** | | | | | | | | | |
| 6 | Move from fixed cells to a validated scoring model with a monitoring routine | Modest AUC (0.696; 0.541 in 2008); changing conversion by year | Build and compare models after step 5, with a randomised holdout | Higher discrimination if the data allow | High | Overfitting; drift; the model must stay explainable | Data science lead, marketing | Medium | Out-of-time AUC and lift against the cell rule |

Values in the Expected benefit column are not monetised on purpose: no financial saving is claimed because the cost and value inputs are assumptions.

---

## 9. Conclusion

**Summary.** On this dataset, calling every client until success is poor value per call; the success rate falls with each call and a small set of previous-outcome, housing-loan and age cells accounts for most of the value. Under the stated assumptions, a targeted rule with a cap of 5 calls reaches 15.6% of clients, 42.6% of subscriptions and 6.1 calls per subscription, and it keeps its advantage on held-out rows (AUC 0.696).

**Achievement of objectives.** All six objectives were met: the data were profiled (17 of 17 checks passed), cleaning was documented and no rows were removed, call-number and segment analyses were completed, the call-or-skip rule was tested on held-out rows and under 81 cost and value combinations, and the headline numbers were reproduced in pandas.

**Final conclusions.** The pattern is real in this data but mixed with timing, call direction and selection effects that the file cannot separate. The model is a decision aid, to be re-run with real costs and tested in a controlled pilot, not evidence that a rule will deliver a given profit.

**Future work.** Add call direction and campaign identifiers, use the 2014 version of the dataset with macroeconomic indicators (bank-additional-full.csv), compare against a logistic regression, and run a randomised pilot.

---

## References

Elkan, C. (2001) 'The foundations of cost-sensitive learning', in *Proceedings of the Seventeenth International Joint Conference on Artificial Intelligence (IJCAI-01)*, pp. 973-977. Available at: https://www.ijcai.org/proceedings/2001/133 (Accessed: 10 December 2026).

Ling, C.X. and Li, C. (1998) 'Data mining for direct marketing: problems and solutions', in *Proceedings of the Fourth International Conference on Knowledge Discovery and Data Mining (KDD-98)*. AAAI Press, pp. 73-79. Available at: https://cdn.aaai.org/KDD/1998/KDD98-011.pdf (Accessed: 10 December 2026).

Moro, S., Cortez, P. and Rita, P. (2014) 'A data-driven approach to predict the success of bank telemarketing', *Decision Support Systems*, 62, pp. 22-31. doi:10.1016/j.dss.2014.03.001.

Moro, S., Laureano, R. and Cortez, P. (2011) 'Using data mining for bank direct marketing: an application of the CRISP-DM methodology', in *Proceedings of the European Simulation and Modelling Conference - ESM'2011*. Guimaraes, Portugal, October 2011. EUROSIS-ETI, pp. 117-121. Available at: https://hdl.handle.net/1822/14838 (Accessed: 10 December 2026).

Moro, S., Rita, P. and Cortez, P. (2014) *Bank Marketing* [Dataset]. UCI Machine Learning Repository. Available at: https://doi.org/10.24432/C5K306 (Accessed: 10 December 2026). Licensed under CC BY 4.0 (https://creativecommons.org/licenses/by/4.0/). Changes: derived helper columns added; no source values altered.

UCI Machine Learning Repository (n.d.) *Bank Marketing*, variable description for `duration`. Available at: https://archive.ics.uci.edu/dataset/222/bank+marketing (Accessed: 10 December 2026).

---

## Appendix A: Data dictionary summary

| Column | Meaning | Type | Quality notes |
|---|---|---|---|
| age | Client age in years | Integer | 18-95 range plausible |
| job | Occupation category | Categorical (12) | 288 'unknown' |
| marital | Marital status | Categorical (3) | None |
| education | Education level | Categorical (4) | 1,857 'unknown' |
| default | Has credit in default | Yes/no | Rare 'yes' (815 clients) |
| balance | Average yearly balance, euros | Integer | 3,766 negative; reference window undocumented |
| housing / loan | Housing loan / personal loan | Yes/no | None |
| contact | Contact channel | Categorical (3) | 13,020 'unknown' |
| day, month | Day and month of last contact | Integer / text | No year in source |
| duration | Last-contact duration, seconds | Integer | Post-call; leakage; excluded from targeting |
| campaign | Contacts in this campaign, incl. the last | Integer | Used as the number of calls |
| pdays | Days since previous-campaign contact; -1 = never | Integer | Sentinel in 36,954 rows |
| previous | Contacts before this campaign | Integer | Consistent with pdays |
| poutcome | Outcome of previous campaign | Categorical (4) | 'unknown' kept as category |
| y | Subscribed a term deposit | Yes/no | Target; 5,289 yes |

Derived: row_id, inferred_year, previous-outcome group, age band, balance band, target cell.

## Appendix B: Cleaning audit

| Step | Treatment | Rows before | Rows after | Records affected |
|---|---|---|---|---|
| 1. Load bank-full.csv | Read as-is | 45,211 | 45,211 | 0 |
| 2. Add row_id | Preserves date order; used for the split | 45,211 | 45,211 | 45,211 |
| 3. Add inferred_year | Inferred from month sequence in file order | 45,211 | 45,211 | 45,211 |
| 4. Exact duplicates | None found; nothing removed | 45,211 | 45,211 | 0 |
| 5. 'unknown' labels | Kept as an explicit category | 45,211 | 45,211 | 37,369 |
| 6. pdays = -1 sentinel | Kept; flags derived | 45,211 | 45,211 | 36,954 |
| 7. poutcome 'unknown' with pdays >= 0 | Grouped as 'No success' | 45,211 | 45,211 | 5 |
| 8. Extreme values | Kept; analysed in bands | 45,211 | 45,211 | 0 |
| 9. duration | Kept for leakage check only | 45,211 | 45,211 | 45,211 |

## Appendix C: Validation summary

| Check | Result |
|---|---|
| Data-quality checks (row count, successes, sentinels, edge cases, split, cell coverage) | 17 of 17 passed |
| Workbook against independent pandas recomputation (baseline, call-number rates and intervals, inputs) | All compared values within tolerance (1e-9 to 1e-7) |
| Row count and successes against source documentation | 45,211 rows; 5,289 successes, as documented |
| Workbook recalculation in Excel | 457,520 formulas, 0 errors |
| Automated tests | 23 pytest tests |
| Cells cover every row exactly once | 45,211 of 45,211 rows |
| Reproducibility | Pipeline scripts in `scripts/`; `run_all.py` rebuilds results |
