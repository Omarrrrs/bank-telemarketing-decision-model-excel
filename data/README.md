# Data

## Source

**Bank Marketing**, UCI Machine Learning Repository (dataset 222). Real telemarketing records from one
Portuguese retail bank, May 2008 to November 2010. The file used is `bank-full.csv`
(45,211 rows, 17 columns, `;` separated). Details, limitations and the reason this version was chosen are in
[`../docs/data_provenance.md`](../docs/data_provenance.md).

- Landing page: https://archive.ics.uci.edu/dataset/222/bank+marketing
- DOI: https://doi.org/10.24432/C5K306

## Licence and attribution

The dataset is licensed under [Creative Commons Attribution 4.0 International (CC BY 4.0)](https://creativecommons.org/licenses/by/4.0/),
which permits redistribution and adaptation with appropriate credit.

> Bank Marketing dataset by S. Moro, P. Rita and P. Cortez, UCI Machine Learning Repository (2014),
> https://doi.org/10.24432/C5K306, licensed under CC BY 4.0 (https://creativecommons.org/licenses/by/4.0/).
> **Changes:** `data/processed/` and `data/sample/` add the columns `row_id` and `inferred_year`; no source value
> is altered and no row is removed. The workbook adds further derived helper columns (for example age band).
> The licensor does not endorse this project.

Citation (Harvard):

- Moro, S., Rita, P. and Cortez, P. (2014) Bank Marketing [Dataset]. UCI Machine Learning Repository. Available at: https://doi.org/10.24432/C5K306 (Accessed: 10 December 2026).
- Moro, S., Laureano, R. and Cortez, P. (2011) 'Using data mining for bank direct marketing: an application of the CRISP-DM methodology', in *Proceedings of the European Simulation and Modelling Conference - ESM'2011*. EUROSIS-ETI, pp. 117-121. Available at: https://hdl.handle.net/1822/14838

## Files

| Path | What it is | In Git? |
|---|---|---|
| `raw/bank-full.csv` | Original UCI file, unmodified. 45,211 clients, 16 inputs plus `y` (subscribed yes/no) | Yes (about 4.6 MB, redistribution permitted by CC BY 4.0) |
| `raw/bank-names.txt` | Original UCI documentation shipped with the file | Yes |
| `processed/bank_clean.csv` | Output of `scripts/prepare_data.py`: the source columns unchanged plus `row_id` (position in the date-ordered file) and `inferred_year` (derived from the month sequence). Loaded into the workbook's Data sheet | No, ignored; regenerate it |
| `sample/bank_clean_sample.csv` | Every 45th row of the processed file (about 1,000 rows) for a quick look without running the pipeline | Yes |

Column meanings are in `../docs/data_dictionary.md`. Note that `pdays = -1` means "not previously contacted"
(a sentinel, not a number) and `duration` is post-call information that is excluded from targeting.

## Obtaining or re-creating the data

The raw files are already in `raw/`. To re-create them from the original source (about 1 MB download) and verify
SHA-256 checksums:

```bash
python scripts/download_data.py                # download from UCI, verify, extract into data/raw/
python scripts/download_data.py --zip FILE     # use an archive downloaded by hand
python scripts/download_data.py --force        # replace existing files
```

Then generate the processed file and sample:

```bash
python scripts/prepare_data.py
```

or run the whole pipeline with `python run_all.py`.
