# Data provenance

Information below is split into **verified** (read in a primary source or checked locally),
**reasonable assumptions** (inferences made for this project) and **unknown** (not documented anywhere
checked). Nothing here describes how the data were collected beyond what the sources state.

## 1. Source summary

| Item | Detail |
|---|---|
| Dataset | Bank Marketing, UCI Machine Learning Repository, dataset 222 |
| Creators (UCI listing) | S. Moro, P. Rita, P. Cortez |
| Publisher | UCI Machine Learning Repository (University of California, Irvine) |
| Landing page | https://archive.ics.uci.edu/dataset/222/bank+marketing |
| DOI | https://doi.org/10.24432/C5K306 |
| Licence | Creative Commons Attribution 4.0 International (CC BY 4.0) |
| Real or synthetic | Real data from a Portuguese retail bank, filtered (see section 3) |
| File used | `bank-full.csv` (45,211 rows, `;` separated) with `bank-names.txt` |
| Accessed | 10 December 2026 |

## 2. Verified

**Origin and purpose**

- UCI describes the data as relating to "direct marketing campaigns (phone calls) of a Portuguese banking
  institution", with the classification goal of predicting whether a client subscribes a term deposit (variable `y`).
  It adds that more than one contact to the same client was often required.
- The bank is never named in the documentation.
- The study that produced `bank-full.csv` is Moro, Laureano and Cortez (2011). It stated the business goal as
  increasing the efficiency of directed deposit campaigns by reducing the number of contacts.

**Collection method (Moro, Laureano and Cortez, 2011)**

- The bank used its own contact centre for directed marketing. A human agent on the telephone was the main
  channel, sometimes supported by online banking. Contact attributes and outcomes were stored in campaign
  reports; client attributes were added from the bank's internal databases (59 attributes in total).
- 17 campaigns, May 2008 to November 2010, 79,354 contacts, 6,499 successes (8%).
- Inconclusive outcomes (not answered, abandoned, scheduled and so on) were discarded, leaving 55,817 contacts.
  Records with missing values were then discarded, leaving **45,211 instances, 5,289 successful (11.7%)**.
  This matches `bank-full.csv` exactly (checked locally: 45,211 rows, 5,289 `yes`).
- Attributes were reduced from 59 to 29 for modelling, and the public file has 16 inputs plus the outcome.
  Information on intermediate contacts beyond two calls is lost.

**Coverage**

- Period: the file is "ordered by date (from May 2008 to November 2010)" according to UCI and `bank-names.txt`.
  It has no year column, only `day` and `month`.
- Geography: one Portuguese retail bank.
- Population: clients of that bank who were contacted in its term-deposit campaigns. Not the general public and
  not all of the bank's customers.
- Unit of observation: one row is a client contacted in a campaign context. One row can cover several calls:
  `campaign` is the number of contacts in the current campaign, including the last one.

**Variable definitions** (UCI and `bank-names.txt`)

- `balance` is the average yearly balance in euros. `pdays = -1` means the client was not previously contacted
  (a sentinel, not a number). `previous` is the number of contacts before this campaign. `poutcome` is
  unknown / other / failure / success. `duration` is the last contact duration in seconds.

**The `duration` warning.** UCI's variable description says `duration` highly affects the target (if duration is 0
then `y` is "no"), that it is not known before a call is performed, and that "this input should only be included
for benchmark purposes and should be discarded if the intention is to have a realistic predictive model".
The same warning appears in `bank-additional-names.txt`. It is **not** repeated in `bank-names.txt`, the file that
ships with `bank-full.csv`, so this project cites the UCI page. Moro, Laureano and Cortez (2011) also note that their
best model cannot be used directly for contact selection because some inputs relate to runtime contact execution.
In this project `duration` is excluded from all targeting calculations; the leakage check in
`results/leakage_duration.csv` shows conversion rising from 0.2% for calls under one minute to 48.3% for calls of ten
minutes or more.

**Licence and redistribution.** UCI states the dataset is licensed under CC BY 4.0, which allows sharing and
adaptation for any purpose provided appropriate credit is given. Redistribution in this repository is therefore
permitted with attribution, a link to the licence and an indication of changes. The older `bank-names.txt` says the
data are "public available for research" and asks users to cite Moro et al. (2011); both citations are given below.

**Integrity (local checks).** The downloaded archive is 1,023,843 bytes, the size UCI lists. `scripts/download_data.py`
verifies SHA-256 checksums of the archive and of the extracted files. `results/data_quality_checks.csv` records that
`bank-full.csv` has 45,211 rows, 17 columns, no blank cells, no exact duplicate rows, and spans May 2008 to November 2010.

## 3. Which file version was used, and why

UCI publishes two versions: `bank-full.csv` (2012 version, 16 inputs) and `bank-additional-full.csv` (2014
version, 41,188 rows, 20 inputs including five Banco de Portugal macro-economic indicators). Each also has a 10%
sample file that is not used.

`bank-full.csv` was chosen (and `scripts/prepare_data.py` loads only this file) because:

1. Its 45,211 rows and 5,289 subscriptions match the final dataset of Moro, Laureano and Cortez (2011), so the chain from
   79,354 raw contacts to the public file is documented.
2. It contains `balance`, needed for the balance-band segmentation, and `day` of month. The additional version drops `balance`.
3. It uses `pdays = -1` as the "not previously contacted" sentinel (the additional version uses 999).
4. Local checks found no exact duplicate rows. The additional version has 12 exact duplicates, no January or February
   records, and codes `unknown` in `default`, `housing` and `loan`.

The trade-off is that the macro-economic variables are not available. The 2014 paper found the three-month Euribor
rate to be the most relevant attribute, so economic conditions are an uncontrolled influence here.

## 4. Reasonable assumptions

| Assumption | Basis |
|---|---|
| A year can be inferred for each row: a new calendar year starts each time the month number falls in file order (2008, 2009, 2010). | The file is documented as ordered by date and spans May 2008 to November 2010; `month_wraps_in_file_order = 2` in the data checks. The inferred year is a derived helper column, not source data. |
| `unknown` is a legitimate category, not an unrecorded null. | Documentation says there are no missing values; `unknown` appears in `job`, `education`, `contact` and `poutcome`. Kept as a category, not imputed. |
| `poutcome = unknown` together with `pdays >= 0` (5 rows) means "contacted before, no recorded success". | Inferred from the variable definitions; grouped as "No success". |
| Each row is treated as one independent client. | There is no client identifier, so independence cannot be checked. Significance tests may be somewhat optimistic if clients repeat across campaigns. |
| Cost per call and value per subscription are hypothetical (base: EUR 5 per call and EUR 100 per subscription, with optimistic and pessimistic variants). | Not from the data. The authors of the study state that costs are difficult to quantify financially. |

## 5. Unknown

- The identity of the bank.
- How clients were selected for each of the 17 campaigns. A later paper (Moro, Cortez and Rita, 2014) says the bank at
  that time did not filter clients and called everyone in its database; this is not confirmed for 2008-2010.
- Whether the same client appears in more than one row.
- Which campaign and which year each row belongs to (only month and day are given).
- Why `unknown` categories remain although records with missing values were reportedly discarded.
- Whether `bank-full.csv` and `bank-additional-full.csv` come from the same underlying records. Their relationship is undocumented.
- The time window and reference date of the average yearly `balance`.
- An update schedule. The dataset appears to be a static snapshot with no documented updates.

## 6. Limitations and biases

1. **Selection filtering inflates conversion.** The raw campaigns had an 8% success rate over 79,354 contacts. The public
   file keeps only conclusive outcomes and complete records, giving 11.7%. Calls per subscription and break-even results
   from this file therefore understate the true cost per subscription.
2. **Leakage.** `duration` is only known after a call; it is excluded from targeting.
3. **Missing drivers.** Call direction (inbound vs outbound), interest rate offered and agent experience are not in the file.
   The 2014 paper found inbound calls raised the probability of success by about 25 percentage points. Segment rates
   mix client-initiated and outbound contacts, but a targeting policy can only control outbound calls.
4. **No year column; strong timing effects.** The file is concentrated in some months (13,766 of 45,211 rows are in May).
   Month reflects campaign scheduling and volume, not customer preference. The workbook includes a year-adjusted check
   (Mantel-Haenszel) for this reason.
5. **Single bank, 2008-2010.** This covers a period of global financial crisis. Results may not transfer to other banks,
   countries or rate environments.
6. **No client identifier.** Repeat clients cannot be identified, so rows may not be independent.
7. **No monetary outcome.** Only yes/no was retained, not the deposit amount.
8. **Observational data.** There is no randomised control group, so segment differences are associations, not causal effects.
9. **Reduced attributes.** Attributes were reduced for modelling and privacy.
10. **Documentation inconsistencies.** The UCI variables table mixes the additional-version schema with `bank-full` counts
    and flags missing values although the page says there are none. The dataset's DataCite record has malformed creator
    metadata; the UCI creator list is used here.

## 7. Ethical and privacy notes

The file contains no names or identifiers, but it does hold personal attributes (age, job, marital status, education,
balance, loans). It is public and licensed for reuse. Targeting rules built from such attributes can systematically
exclude groups such as older clients, so any real use should include a fairness and regulatory review (for example
data-protection rules on profiling) that this project has not performed.

## 8. References

- Moro, S., Rita, P. and Cortez, P. (2014) Bank Marketing [Dataset]. UCI Machine Learning Repository. Available at: https://doi.org/10.24432/C5K306 (Accessed: 10 December 2026).
- Moro, S., Cortez, P. and Rita, P. (2014) 'A data-driven approach to predict the success of bank telemarketing', *Decision Support Systems*, 62, pp. 22-31. doi:10.1016/j.dss.2014.03.001.
- Moro, S., Laureano, R. and Cortez, P. (2011) 'Using data mining for bank direct marketing: an application of the CRISP-DM methodology', in *Proceedings of the European Simulation and Modelling Conference - ESM'2011*. Guimarães, Portugal, October 2011. EUROSIS-ETI, pp. 117-121. Available at: https://hdl.handle.net/1822/14838 (Accessed: 10 December 2026).
- Kelly, M., Longjohn, R. and Nottingham, K. (n.d.) *The UCI Machine Learning Repository*. Available at: https://archive.ics.uci.edu (Accessed: 10 December 2026).

Note: the 2014 paper's content was read in the open-access author manuscript; the published version may differ slightly in wording.
Author order differs between the dataset citation (Moro, Rita, Cortez) and the paper (Moro, Cortez, Rita); each is given as published.
