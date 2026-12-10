"""Independent re-computation of the workbook's results with pandas, SciPy, statsmodels and scikit-learn.

The workbook computes everything with Excel formulas over its Data sheet. This script starts again
from data/raw/bank-full.csv, re-derives the bands, flags and cells from the written specification in
common.py (not from the workbook's formulas), recomputes every table, and compares the results with
the values Excel cached in the workbook (read with openpyxl, data_only=True).

Output: results/validation_crosscheck.csv (one row per comparison; `passed` must be True everywhere).
scaled_difference = |workbook - pandas| / max(1, |pandas|): an absolute difference for values below 1
(rates, p-values) and a relative difference for larger values (counts, euros). For a list of values
the largest scaled difference is reported.
Exit code 1 if any comparison fails.
"""
import sys

import numpy as np
import pandas as pd
from scipy import stats
from sklearn.metrics import roc_auc_score
from statsmodels.stats.contingency_tables import StratifiedTable
from statsmodels.stats.proportion import (confint_proportions_2indep, proportion_confint,
                                          proportions_ztest)

import common as C
import workbook_io as X

TOL_COUNT = 1e-9      # counts and exact ratios
TOL_FLOAT = 1e-7      # statistics computed by different algorithms
CHECKS = []


# ----------------------------------------------------------------------------- recording helpers
def add(area, metric, wb_value, pd_value, tol=TOL_FLOAT):
    if isinstance(pd_value, str) or isinstance(wb_value, str):
        ok = str(wb_value) == str(pd_value)
        diff = 0.0 if ok else np.nan
    else:
        diff = abs(float(wb_value) - float(pd_value)) / max(1.0, abs(float(pd_value)))
        ok = diff <= tol
    CHECKS.append({"area": area, "metric": metric, "workbook": wb_value, "pandas": pd_value,
                   "scaled_difference": diff, "tolerance": tol, "passed": bool(ok)})


def add_many(area, metric, wb_values, pd_values, tol=TOL_FLOAT):
    """Compare two equal-length sequences; record the largest difference (or the first text mismatch)."""
    wb_values, pd_values = list(wb_values), list(pd_values)
    if len(wb_values) != len(pd_values):
        add(area, f"{metric} (length)", len(wb_values), len(pd_values), 0)
        return
    worst, worst_i, text_bad = 0.0, None, None
    for i, (a, b) in enumerate(zip(wb_values, pd_values)):
        if isinstance(a, str) or isinstance(b, str):
            if str(a) != str(b) and text_bad is None:
                text_bad = (a, b)
            continue
        d = abs(float(a) - float(b)) / max(1.0, abs(float(b)))
        if d > worst:
            worst, worst_i = d, i
    if text_bad is not None:
        add(area, metric, text_bad[0], text_bad[1])
    elif worst_i is None:
        CHECKS.append({"area": area, "metric": f"{metric} ({len(pd_values)} values)", "workbook": "all equal",
                       "pandas": "all equal", "scaled_difference": 0.0, "tolerance": tol, "passed": True})
    else:
        CHECKS.append({"area": area, "metric": f"{metric} ({len(pd_values)} values; largest relative difference)",
                       "workbook": wb_values[worst_i], "pandas": pd_values[worst_i], "scaled_difference": worst,
                       "tolerance": tol, "passed": bool(worst <= tol)})


def wilson(s, n, conf):
    if n == 0:
        return 0.0, 0.0
    return proportion_confint(s, n, alpha=1 - conf, method="wilson")


def first_failing_cap(rates, threshold):
    """Number of leading calls whose value clears the threshold (rates indexed by call 1..20)."""
    for k, r in enumerate(rates, 1):
        if r < threshold:
            return k - 1
    return C.MAX_CALL_ROWS


# ----------------------------------------------------------------------------- data, re-derived from the spec
def load() -> pd.DataFrame:
    d = pd.read_csv(C.RAW_CSV, sep=";")
    month_no = d["month"].map({m: i for i, m in enumerate(C.MONTHS, 1)})
    d["year"] = C.FIRST_YEAR + (month_no.diff() < 0).cumsum()
    d["row_id"] = np.arange(1, len(d) + 1)
    d["conv"] = (d["y"] == "yes").astype(int)
    d["age_band"] = d["age"].map(C.age_band)
    d["life_stage"] = d["age"].map(lambda a: C.age_band(a, C.LIFE_STAGES))
    d["balance_band"] = d["balance"].map(C.balance_band)
    d["prev_outcome"] = np.select([d["poutcome"] == "success", d["pdays"] == -1],
                                  ["Success", "Not contacted"], "No success")
    d["contacted_before"] = np.where(d["pdays"] == -1, "No", "Yes")
    d["housing_label"] = np.where(d["housing"] == "yes", "Housing loan", "No housing loan")
    d["cell"] = d["prev_outcome"] + " | " + d["housing_label"] + " | " + d["life_stage"]
    d["split"] = np.where(d["row_id"] % 10 < 7, "Train", "Test")
    return d


CELLS = [f"{p} | {h} | {a}" for p in C.PREV_OUTCOMES for h in C.HOUSING for _, _, a in C.LIFE_STAGES]


def cell_stats(d, cap):
    """Per-cell counts with a call cap (in the order of the Targeting sheet)."""
    d = d.assign(calls_cap=np.minimum(d["campaign"], cap),
                 conv_cap=((d["conv"] == 1) & (d["campaign"] <= cap)).astype(int))
    g = d.groupby("cell").agg(n=("conv", "size"), subs=("conv", "sum"), calls_cap=("calls_cap", "sum"),
                              subs_cap=("conv_cap", "sum"), calls_all=("campaign", "sum"))
    return g.reindex(CELLS).fillna(0)


def decisions(g, cost, value, mult):
    ev = g["subs_cap"] * mult * value - g["calls_cap"] * cost
    return ev > 0, ev


def hazard(sub):
    reach = np.array([(sub["campaign"] >= k).sum() for k in range(1, C.MAX_CALL_ROWS + 1)])
    subs = np.array([((sub["campaign"] == k) & (sub["conv"] == 1)).sum() for k in range(1, C.MAX_CALL_ROWS + 1)])
    rate = np.where(reach > 0, subs / np.maximum(reach, 1), 0.0)
    return reach, subs, rate


# ----------------------------------------------------------------------------- comparisons
def main() -> None:
    d = load()
    wb = X.open_values()
    if X.cell(wb, "N_Clients") is None:
        sys.exit("The workbook has no cached values: recalculate it in Excel first.")
    scen = C.SCENARIOS[X.cell(wb, "Scenario")]
    cost, value, mult = scen["cost_per_call"], scen["value_per_subscription"], scen["conversion_multiplier"]
    cap = int(X.cell(wb, "CallCap"))
    conf = float(X.cell(wb, "ConfLevel"))
    alpha = float(X.cell(wb, "Alpha"))
    top = float(X.cell(wb, "TopShare"))
    z = stats.norm.ppf(1 - (1 - conf) / 2)
    add("Inputs", "Active cost per call", X.cell(wb, "CostPerCall"), cost)
    add("Inputs", "Active value per subscription", X.cell(wb, "ValuePerSub"), value)
    add("Inputs", "Critical value z", X.cell(wb, "Zcrit"), z)
    N, S, calls = len(d), int(d["conv"].sum()), int(d["campaign"].sum())
    rate = S / N
    break_even = cost / (value * mult)

    # --- Q1 baseline
    base = X.table(wb, "out_baseline").set_index("Baseline metric")["Value"]
    lo, hi = wilson(S, N, conf)
    for label, v in [("Clients contacted (rows)", N), ("Subscriptions", S), ("Conversion rate (per client)", rate),
                     ("Recorded calls", calls), ("Calls per client", calls / N), ("Success rate per call", S / calls),
                     ("Calls per subscription", calls / S), ("Conversion rate CI low", lo),
                     ("Conversion rate CI high", hi)]:
        add("Q1 baseline", label, base[label], v, TOL_COUNT if "CI" not in label else TOL_FLOAT)

    # --- targeting cells (needed for the targeted call tables)
    g = cell_stats(d, cap)
    call_mask, ev = decisions(g, cost, value, mult)
    targeted = d[d["cell"].isin(g.index[call_mask])]

    # --- Q1 call-number table
    cf = X.table(wb, "out_contact_frequency")
    reach, subs, r_all = hazard(d)
    lo_hi = [wilson(s, n, conf) for s, n in zip(subs, reach)]
    exact = np.array([(d["campaign"] == k).sum() for k in range(1, C.MAX_CALL_ROWS + 1)])
    add_many("Q1 call number", "Clients reaching call k", cf["Clients reaching call k"], reach, TOL_COUNT)
    add_many("Q1 call number", "Subscribed on call k", cf["Subscribed on call k"], subs, TOL_COUNT)
    add_many("Q1 call number", "Success rate of call k", cf["Success rate of call k"], r_all, TOL_COUNT)
    add_many("Q1 call number", "Wilson CI low", cf["CI low"], [x[0] for x in lo_hi])
    add_many("Q1 call number", "Wilson CI high", cf["CI high"], [x[1] for x in lo_hi])
    add_many("Q1 call number", "Clients with exactly k calls", cf["Clients with exactly k calls"], exact, TOL_COUNT)
    add_many("Q1 call number", "Cumulative share of subscriptions", cf["Cumulative share of subscriptions"],
             np.cumsum(subs) / S, TOL_COUNT)
    for yr, col in zip((2008, 2009, 2010), ("Success rate of call k: 2008", "2009", "2010")):
        dy = d[d["year"] == yr]
        ry, sy, rate_y = hazard(dy)
        add_many("Q1 call number", f"Success rate of call k in {yr}", cf[col],
                 [rate_y[i] if ry[i] > 0 else "n/a" for i in range(len(ry))], TOL_COUNT)
    add_many("Q1 call number", "Expected value of call k (€)", cf["Expected value of call k (€)"],
             r_all * mult * value - cost, TOL_COUNT)
    t_reach, t_subs, t_rate = hazard(targeted)
    t_lo = np.array([wilson(s, n, conf)[0] for s, n in zip(t_subs, t_reach)])
    add_many("Q1 call number", "Targeted: clients reaching call k", cf["Targeted: clients reaching call k"],
             t_reach, TOL_COUNT)
    add_many("Q1 call number", "Targeted: subscribed on call k", cf["Targeted: subscribed on call k"], t_subs, TOL_COUNT)
    add_many("Q1 call number", "Targeted: success rate of call k", cf["Targeted: success rate of call k"], t_rate,
             TOL_COUNT)
    add_many("Q1 call number", "Targeted: Wilson CI low", cf["Targeted: CI low"], t_lo)

    capt = X.table(wb, "out_call_cap").set_index("Call-cap result (active scenario)")["Value"]
    capped_calls = int(np.minimum(d["campaign"], cap).sum())
    capped_subs = int(((d["conv"] == 1) & (d["campaign"] <= cap)).sum())
    for label, v in [("Break-even success rate per call", break_even),
                     ("Suggested call cap: whole list", first_failing_cap(r_all * mult * value - cost, 0)),
                     ("Suggested call cap: targeted list", first_failing_cap(t_rate * mult * value - cost, 0)),
                     ("Cautious call cap: targeted list", first_failing_cap(t_lo * mult * value, cost)),
                     ("Call cap in use (Assumptions)", cap),
                     ("Calls made under the cap (whole list)", capped_calls),
                     ("Share of recorded calls kept", capped_calls / calls),
                     ("Subscriptions kept (on or before the cap)", capped_subs),
                     ("Share of subscriptions kept", capped_subs / S)]:
        add("Q1 call cap", label, capt[label], v, TOL_COUNT)

    nv = X.table(wb, "out_net_value_by_cap")
    capped = nv[nv["Call cap (c)"] != "No cap"]
    whole_nv = (np.cumsum(subs) * mult * value - np.cumsum(reach) * cost) / N * 1000
    targ_nv = (np.cumsum(t_subs) * mult * value - np.cumsum(t_reach) * cost) / N * 1000
    add_many("Q1 net value by cap", "Whole list € per 1,000", capped["Whole list: net value per 1,000 listed clients (€)"],
             whole_nv, TOL_COUNT)
    add_many("Q1 net value by cap", "Targeted list € per 1,000",
             capped["Targeted list: net value per 1,000 listed clients (€)"], targ_nv, TOL_COUNT)
    nocap = nv[nv["Call cap (c)"] == "No cap"].iloc[0]
    add("Q1 net value by cap", "Targeted list, no cap: calls", nocap["Targeted list: calls"],
        targeted["campaign"].sum(), TOL_COUNT)

    # --- Q2 segments
    seg = X.table(wb, "out_segments")
    var_col = {"Age band": "age_band", "Job": "job", "Marital status": "marital", "Education": "education",
               "Credit in default": "default", "Average yearly balance (€)": "balance_band", "Housing loan": "housing",
               "Personal loan": "loan", "Contact channel": "contact", "Previous-campaign outcome": "prev_outcome",
               "Contacted in a previous campaign": "contacted_before", "Month of last contact (timing)": "month",
               "Inferred year (timing)": "year"}
    n_tests = len(seg)
    rows = []
    for _, r in seg.iterrows():
        col = var_col[r["Variable"]]
        mask = d[col].astype(str) == str(r["Segment"])
        n, s = int(mask.sum()), int(d.loc[mask, "conv"].sum())
        zstat, p = proportions_ztest([s, S - s], [n, N - n])
        l, h = wilson(s, n, conf)
        rows.append((n, s, s / n, l, h, (s / n) / rate, (S - s) / (N - n), zstat, p,
                     "Yes" if p < alpha / n_tests else "No"))
    rows = list(zip(*rows))
    for i, colname in enumerate(["Clients", "Subscribed", "Conversion rate", "CI low", "CI high", "Lift vs overall",
                                 "Conversion of all other clients", "z (vs others)", "p-value",
                                 "Significant after Bonferroni"]):
        tol = TOL_COUNT if i in (0, 1, 2, 5, 6) else TOL_FLOAT
        add_many("Q2 segments", colname, seg[colname], rows[i], tol)

    # --- Q2 chi-square
    chi = X.table(wb, "out_chi_square").set_index("Variable")
    for label, col in var_col.items():
        tab = pd.crosstab(d[col], d["conv"])
        c2, p, dof, expected = stats.chi2_contingency(tab.values, correction=False)
        add("Q2 chi-square", f"{label}: chi-square", chi.loc[label, "Chi-square"], c2)
        add("Q2 chi-square", f"{label}: df", chi.loc[label, "df"], dof, TOL_COUNT)
        add("Q2 chi-square", f"{label}: p-value", chi.loc[label, "p-value"], p, 1e-6)
        add("Q2 chi-square", f"{label}: Cramér's V", chi.loc[label, "Cramér's V"], np.sqrt(c2 / N))
        add("Q2 chi-square", f"{label}: smallest expected count", chi.loc[label, "Smallest expected count"],
            expected.min())

    # --- Q2 pairwise and Mantel-Haenszel
    contr = {"Previous outcome: Success vs Not contacted": ("prev_outcome", "Success", "Not contacted"),
             "Previous outcome: No success vs Not contacted": ("prev_outcome", "No success", "Not contacted"),
             "Housing loan: no vs yes": ("housing", "no", "yes"), "Personal loan: no vs yes": ("loan", "no", "yes"),
             "Age: 60+ vs 30-59": ("life_stage", "60+", "30-59"), "Age: 18-29 vs 30-59": ("life_stage", "18-29", "30-59"),
             "Balance: 1,000-4,999 vs 0-999": ("balance_band", "1,000-4,999", "0-999"),
             "Balance: Negative vs 0-999": ("balance_band", "Negative", "0-999"),
             "Credit default: no vs yes": ("default", "no", "yes"),
             "Contact channel: cellular vs telephone": ("contact", "cellular", "telephone")}
    pw = X.table(wb, "out_pairwise_tests").set_index("Comparison")
    mh = X.table(wb, "out_mantel_haenszel").set_index("Comparison")
    for label, (col, a, b) in contr.items():
        A, B = d[d[col] == a], d[d[col] == b]
        na, sa, nb, sb = len(A), int(A["conv"].sum()), len(B), int(B["conv"].sum())
        zstat, p = proportions_ztest([sa, sb], [na, nb])
        cl, ch = confint_proportions_2indep(sa, na, sb, nb, method="wald", compare="diff", alpha=1 - conf)
        add("Q2 pairwise", f"{label}: difference", pw.loc[label, "Difference A - B (pp)"], sa / na - sb / nb, TOL_COUNT)
        add("Q2 pairwise", f"{label}: CI low", pw.loc[label, "CI low (pp)"], cl)
        add("Q2 pairwise", f"{label}: CI high", pw.loc[label, "CI high (pp)"], ch)
        add("Q2 pairwise", f"{label}: z", pw.loc[label, "z"], zstat)
        add("Q2 pairwise", f"{label}: p-value", pw.loc[label, "p-value"], p, 1e-6)
        tables = []
        for yr in (2008, 2009, 2010):
            ya, yb = A[A["year"] == yr], B[B["year"] == yr]
            tables.append(np.array([[ya["conv"].sum(), len(ya) - ya["conv"].sum()],
                                    [yb["conv"].sum(), len(yb) - yb["conv"].sum()]], dtype=float))
        crude = (sa * (nb - sb)) / ((na - sa) * sb)
        pooled = StratifiedTable(np.dstack(tables)).oddsratio_pooled
        add("Q2 Mantel-Haenszel", f"{label}: crude odds ratio", mh.loc[label, "Crude odds ratio"], crude)
        add("Q2 Mantel-Haenszel", f"{label}: year-adjusted odds ratio", mh.loc[label, "Year-adjusted odds ratio (MH)"],
            pooled)

    # --- timing
    ty = X.table(wb, "out_timing_year").set_index("Inferred year")
    for yr in (2008, 2009, 2010):
        dy = d[d["year"] == yr]
        add("Timing", f"{yr}: clients", ty.loc[yr, "Clients"], len(dy), TOL_COUNT)
        add("Timing", f"{yr}: conversion", ty.loc[yr, "Conversion rate"], dy["conv"].mean(), TOL_COUNT)
        add("Timing", f"{yr}: calls per client", ty.loc[yr, "Calls per client"], dy["campaign"].mean(), TOL_COUNT)
    ym = X.table(wb, "out_timing_year_month")
    per = d.groupby(["year", "month"], sort=False).agg(n=("conv", "size"), r=("conv", "mean")).reset_index()
    add_many("Timing", "Year-month clients", ym["Clients"], per["n"], TOL_COUNT)
    add_many("Timing", "Year-month conversion", ym["Conversion rate"], per["r"], TOL_COUNT)
    add("Timing", "Correlation ln(clients) vs conversion", X.cell(wb, "CorrLogVolumeRate"),
        np.corrcoef(np.log(per["n"]), per["r"])[0, 1])

    # --- Q3 targeting cells
    tc = X.table(wb, "out_targeting_cells")
    tr, te = d[d["split"] == "Train"], d[d["split"] == "Test"]
    g_tr, g_te = cell_stats(tr, cap), cell_stats(te, cap)
    train_score = (g_tr["subs"] / g_tr["n"]).fillna(0)
    early_lab, late_lab = f"{C.FIRST_YEAR}-{C.EARLY_LAST_YEAR}", f"{C.EARLY_LAST_YEAR + 1}"
    g_early = cell_stats(d[d["year"] <= C.EARLY_LAST_YEAR], cap)
    g_late = cell_stats(d[d["year"] > C.EARLY_LAST_YEAR], cap)
    early_score = (g_early["subs"] / g_early["n"]).fillna(0)
    ev_client = ev / g["n"]
    train_ev = (g_tr["subs_cap"] * mult * value - g_tr["calls_cap"] * cost) / g_tr["n"]
    checks = [("Clients", g["n"]), ("Subscribed", g["subs"]), ("Conversion", g["subs"] / g["n"]),
              ("Train clients", g_tr["n"]), ("Train conversion (score)", train_score), ("Test clients", g_te["n"]),
              ("Test subscribed", g_te["subs"]), ("Calls within cap", g["calls_cap"]),
              ("Subscriptions within cap", g["subs_cap"]), ("Expected value per client (€)", ev_client),
              ("Decision", np.where(call_mask, "Call", "Do not call")),
              ("Rank by train score", train_score.rank(method="first", ascending=False)),
              ("Recorded calls (no cap)", g["calls_all"]), ("Train expected value per client (€)", train_ev),
              ("Decision from train rows", np.where(train_ev > 0, "Call", "Do not call")),
              (f"Clients {early_lab}", g_early["n"]), (f"Conversion {early_lab} (score)", early_score),
              (f"Clients {late_lab}", g_late["n"]), (f"Subscribed {late_lab}", g_late["subs"])]
    for colname, vals in checks:
        add_many("Q3 targeting cells", colname, tc[colname], list(vals), TOL_COUNT)
    add("Q3 targeting cells", "Wilson CI low, cell 1", tc["CI low"].iloc[0], wilson(g["subs"].iloc[0], g["n"].iloc[0], conf)[0])

    # --- Q3 ranking quality: AUC with scikit-learn (Mann-Whitney), gains by own interpolation
    def gains_at(score, n_eval, s_eval, share):
        order = score.reset_index(drop=True).sort_values(ascending=False, kind="stable").index
        n = n_eval.reset_index(drop=True)[order].to_numpy()
        s = s_eval.reset_index(drop=True)[order].to_numpy()
        x = np.concatenate([[0], np.cumsum(n) / n.sum()])
        y = np.concatenate([[0], np.cumsum(s) / s.sum()])
        return float(np.interp(share, x, y))

    add("Q3 ranking", "Hold-out AUC", X.cell(wb, "HoldoutAUC"), roc_auc_score(te["conv"], te["cell"].map(train_score)))
    add("Q3 ranking", "Hold-out share of subscriptions in top X%", X.cell(wb, "GainsAtTopShare"),
        gains_at(train_score, g_te["n"], g_te["subs"], top))
    add("Q3 ranking", "Hold-out AUC: rank-sum formula equals trapezoid", X.cell(wb, "AUC_RankSum_All"),
        roc_auc_score(te["conv"], te["cell"].map(train_score)))
    for yr in (2008, 2009, 2010):
        ty_ = te[te["year"] == yr]
        add("Q3 ranking", f"Within-year hold-out AUC {yr}", X.cell(wb, f"WithinYearAUC{yr}"),
            roc_auc_score(ty_["conv"], ty_["cell"].map(train_score)))
    year_rate = d.groupby("year")["conv"].mean()
    expected = d.assign(e=d["year"].map(year_rate)).groupby("cell")["e"].sum().reindex(CELLS)
    adj_lift = g["subs"] / expected
    add_many("Q3 targeting cells", "Year-adjusted lift", tc["Year-adjusted lift"], adj_lift, TOL_COUNT)
    sensitive = ((call_mask & (adj_lift < 1)) | (~call_mask & (adj_lift > 1)))
    add_many("Q3 targeting cells", "Timing check", tc["Timing check"],
             np.where(sensitive, "Timing-sensitive", "Consistent"))
    add("Q3 targeting cells", "Timing-sensitive cells", X.cell(wb, "TimingSensitiveCells"), int(sensitive.sum()),
        TOL_COUNT)
    late = d[d["year"] > C.EARLY_LAST_YEAR]
    add("Q3 ranking", "AUC on later period", X.cell(wb, "TemporalAUC"),
        roc_auc_score(late["conv"], late["cell"].map(early_score).fillna(0)))
    add("Q3 ranking", "Later-period share of subscriptions in top X%", X.cell(wb, "TemporalGainsAtTopShare"),
        gains_at(early_score, g_late["n"], g_late["subs"], top))

    # --- Q3 policies
    pol = X.table(wb, "out_policy_comparison").set_index("Policy")
    nv_a = (S * mult * value - calls * cost) / N * 1000
    nv_b = (capped_subs * mult * value - capped_calls * cost) / N * 1000
    nv_c = (g.loc[call_mask, "subs_cap"].sum() * mult * value - g.loc[call_mask, "calls_cap"].sum() * cost) / N * 1000
    add("Q3 policies", "A. net value per 1,000", pol.loc["A. Call everyone, no cap", "Net value per 1,000 listed clients (€)"], nv_a, TOL_COUNT)
    add("Q3 policies", "B. net value per 1,000", pol.loc["B. Call everyone, with cap", "Net value per 1,000 listed clients (€)"], nv_b, TOL_COUNT)
    add("Q3 policies", "C. net value per 1,000", pol.loc["C. Targeted cells, with cap", "Net value per 1,000 listed clients (€)"], nv_c, TOL_COUNT)
    add("Q3 policies", "C. share of clients called", pol.loc["C. Targeted cells, with cap", "Share of clients"],
        g.loc[call_mask, "n"].sum() / N, TOL_COUNT)
    add("Q3 policies", "C. share of subscriptions kept", pol.loc["C. Targeted cells, with cap", "Share of subscriptions"],
        g.loc[call_mask, "subs_cap"].sum() / S, TOL_COUNT)
    tm = train_ev > 0
    nt, st, ct = len(te), int(te["conv"].sum()), int(te["campaign"].sum())
    add("Q3 policies", "Hold-out A. net value per 1,000", X.cell(wb, "HoldoutA_NV1000"),
        (st * mult * value - ct * cost) / nt * 1000, TOL_COUNT)
    add("Q3 policies", "Hold-out C. net value per 1,000", X.cell(wb, "HoldoutC_NV1000"),
        (g_te.loc[tm, "subs_cap"].sum() * mult * value - g_te.loc[tm, "calls_cap"].sum() * cost) / nt * 1000, TOL_COUNT)

    # --- Q4 sensitivity: scenarios, grids, one-way table
    sc = X.table(wb, "out_scenarios").set_index("Measure")
    for name, p in C.SCENARIOS.items():
        c_, v_, m_ = p["cost_per_call"], p["value_per_subscription"], p["conversion_multiplier"]
        mask, ev_s = decisions(g, c_, v_, m_)
        tg = d[d["cell"].isin(g.index[mask])]
        sr, ss, srate = hazard(tg)
        slo = np.array([wilson(s_, n_, conf)[0] for s_, n_ in zip(ss, sr)])
        exp = {"Break-even success rate per call": c_ / (v_ * m_),
               "Suggested call cap: whole list": first_failing_cap(r_all * m_ * v_, c_),
               "Suggested call cap: targeted list": first_failing_cap(srate * m_ * v_, c_),
               "Cautious call cap: targeted list": first_failing_cap(slo * m_ * v_, c_),
               "Cells worth calling (of 18)": int(mask.sum()),
               "Share of clients called (policy C)": g.loc[mask, "n"].sum() / N,
               "Share of subscriptions kept (policy C)": g.loc[mask, "subs_cap"].sum() / S,
               "Net value per 1,000 clients: call everyone, no cap (€)": (S * m_ * v_ - calls * c_) / N * 1000,
               "Net value per 1,000 clients: policy C (€)": ev_s[mask].sum() / N * 1000}
        exp["Value added by policy C per 1,000 clients (€)"] = (exp["Net value per 1,000 clients: policy C (€)"]
                                                               - exp["Net value per 1,000 clients: call everyone, no cap (€)"])
        for label, v in exp.items():
            add("Q4 scenarios", f"{name}: {label}", sc.loc[label, name], v, TOL_COUNT)

    def grid_check(name, fn):
        wbg = X.table(wb, name)
        wb_vals, pd_vals = [], []
        for _, row in wbg.iterrows():
            c_ = float(row.iloc[0])
            for v_ in C.GRID_VALUES:
                wb_vals.append(row[str(v_)] if str(v_) in row.index else row[v_])
                pd_vals.append(fn(c_, v_))
        add_many("Q4 grids", name[4:], wb_vals, pd_vals, TOL_COUNT)
        return pd_vals

    def nv_c_at(c_, v_):
        mask, ev_s = decisions(g, c_, v_, mult)
        return ev_s[mask].sum() / N * 1000

    grid_check("out_grid_net_value", nv_c_at)
    shares = grid_check("out_grid_share_called", lambda c_, v_: g.loc[decisions(g, c_, v_, mult)[0], "n"].sum() / N)
    grid_check("out_grid_call_cap", lambda c_, v_: first_failing_cap(r_all * mult * v_, c_))
    added = grid_check("out_grid_value_added",
                       lambda c_, v_: nv_c_at(c_, v_) - (S * mult * v_ - calls * c_) / N * 1000)
    add("Q4 grids", "Combinations where policy C >= call everyone", X.cell(wb, "GridCWins"),
        int(sum(a >= 0 for a in added)), TOL_COUNT)
    add("Q4 grids", "Lowest share worth calling", X.cell(wb, "GridShareMin"), min(shares), TOL_COUNT)
    add("Q4 grids", "Highest share worth calling", X.cell(wb, "GridShareMax"), max(shares), TOL_COUNT)
    ms = X.table(wb, "out_multiplier_sensitivity")
    add_many("Q4 one-way", "Net value per 1,000 under policy C by multiplier",
             ms["Net value per 1,000 clients: policy C (€)"],
             [decisions(g, cost, value, m_)[1].clip(lower=0).sum() / N * 1000 for m_ in ms["Conversion multiplier"]],
             TOL_COUNT)

    # --- data quality and leakage
    dq = X.table(wb, "out_dq_checks").set_index("Check")
    exp_dq = {"Rows in Data": N, "Subscriptions (y = yes)": S, "pdays = -1 (never contacted before)": int((d["pdays"] == -1).sum()),
              "poutcome 'unknown' but contacted before": int(((d["pdays"] >= 0) & (d["poutcome"] == "unknown")).sum()),
              "duration = 0 seconds": int((d["duration"] == 0).sum()),
              "Negative average balance": int((d["balance"] < 0).sum()),
              "Rows in Train split": int((d["split"] == "Train").sum())}
    for label, v in exp_dq.items():
        add("Data quality", label, dq.loc[label, "Result"], v, TOL_COUNT)
    add("Data quality", "All workbook rule checks pass", str((dq["Status"] == "Pass").all()), "True")
    lk = X.table(wb, "out_leakage_duration")
    bands = [(0, 59), (60, 179), (180, 299), (300, 599), (600, 99999)]
    add_many("Leakage", "Conversion by call-duration band", lk["Conversion rate"],
             [d.loc[d["duration"].between(a, b), "conv"].mean() for a, b in bands], TOL_COUNT)
    wb.close()

    out = pd.DataFrame(CHECKS)
    out.to_csv(C.RESULTS / "validation_crosscheck.csv", index=False)
    failed = out[~out["passed"]]
    print(f"validate_with_pandas: {len(out) - len(failed)}/{len(out)} comparisons passed")
    if not failed.empty:
        print(failed.to_string())
        sys.exit(1)


if __name__ == "__main__":
    main()
