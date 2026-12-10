"""Static charts for the README and the report, drawn from results/*.csv (the workbook's own results).

Every title states the takeaway and is built from the numbers it shows, so a rebuild keeps titles and
data in step. Colour-blind-safe palette; zero-based bar axes; 150 dpi.
"""
import textwrap

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import numpy as np  # noqa: E402
import pandas as pd  # noqa: E402
from matplotlib.colors import TwoSlopeNorm  # noqa: E402
from matplotlib.ticker import FuncFormatter, MultipleLocator, PercentFormatter  # noqa: E402

import common as C  # noqa: E402

NAVY, TEAL, ORANGE, GREY, LIGHT = "#1f3a5f", "#2a9d8f", "#e76f51", "#8d99ae", "#d9dee5"
SOURCE = "Source: UCI Bank Marketing, bank-full.csv (Moro, Rita and Cortez, 2014); results from the Excel model."
SOURCE_EUR = SOURCE + " € values use HYPOTHETICAL Base-scenario assumptions."
plt.rcParams.update({
    "font.family": "DejaVu Sans", "font.size": 10, "axes.titlesize": 12.5, "axes.titleweight": "bold",
    "axes.titlelocation": "left", "axes.spines.top": False, "axes.spines.right": False,
    "axes.edgecolor": "#52606d", "axes.labelcolor": "#1f2933", "xtick.color": "#334e68", "ytick.color": "#334e68",
    "axes.grid": True, "grid.color": "#e4e7eb", "grid.linewidth": 0.8, "legend.frameon": False,
    "figure.dpi": 150, "savefig.dpi": 150, "axes.axisbelow": True,
})
EURO = FuncFormatter(lambda v, _: f"-€{abs(v):,.0f}" if v < 0 else f"€{v:,.0f}")


def res(name):
    return pd.read_csv(C.RESULTS / f"{name}.csv")


def kpi(label):
    k = res("kpis").set_index("KPI")["Value"]
    v = k[label]
    try:
        return float(v)
    except ValueError:
        return v


def headline(fig, text, width=92):
    """Takeaway title across the full figure width (left-aligned, wrapped to two lines if long)."""
    fig.suptitle(textwrap.fill(text, width), x=0.01, ha="left", fontsize=12.5, fontweight="bold")


def finish(fig, name, source=SOURCE):
    fig.text(0.01, 0.01, source, fontsize=7.5, color="#52606d", ha="left", va="bottom")
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    fig.savefig(C.VISUALS / name, facecolor="white")
    plt.close(fig)


def pct(v, digits=0):
    return f"{v * 100:.{digits}f}%"


# ----------------------------------------------------------------------------- charts
def conversion_over_time():
    ym = res("timing_year_month")
    ty = res("timing_year").set_index("Inferred year")
    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(10, 5.5), sharex=True, gridspec_kw={"height_ratios": [1, 1.2]})
    x = np.arange(len(ym))
    ax1.bar(x, ym["Clients"], color=GREY, width=0.75)
    ax1.set_ylabel("Clients contacted")
    ax1.yaxis.set_major_formatter(FuncFormatter(lambda v, _: f"{v:,.0f}"))
    headline(fig, f"Conversion rose from {pct(ty.loc[2008, 'Conversion rate'])} (2008) to "
                  f"{pct(ty.loc[2010, 'Conversion rate'])} (2010) while monthly call volume fell")
    ax2.plot(x, ym["Conversion rate"], color=NAVY, marker="o", ms=3.5, lw=1.8)
    ax2.set_ylabel("Conversion rate")
    ax2.yaxis.set_major_formatter(PercentFormatter(1.0, decimals=0))
    ax2.set_ylim(0, 1)
    ax2.set_xticks(x[::2])
    ax2.set_xticklabels(ym["Period"].iloc[::2], rotation=45, ha="right", fontsize=8)
    ax2.set_xlabel("Inferred year-month of last contact (the file has no rows for September 2008)")
    finish(fig, "fig01_conversion_over_time.png")


def call_success_rate():
    cf = res("contact_frequency").head(10)
    cap = res("call_cap").set_index("Call-cap result (active scenario)")["Value"]
    be = cap["Break-even success rate per call"]
    k = cf["Call number (k)"].to_numpy()
    fig, ax = plt.subplots(figsize=(10, 5.5))
    w = 0.38
    for off, col, lab, rate, lo, hi in [
            (-w / 2, GREY, "Whole list", "Success rate of call k", "CI low", "CI high"),
            (w / 2, NAVY, "Targeted list (cells marked 'Call')", "Targeted: success rate of call k",
             "Targeted: CI low", "Targeted: CI high")]:
        r = cf[rate].to_numpy()
        ax.bar(k + off, r, width=w, color=col, label=lab)
        ax.errorbar(k + off, r, yerr=[r - cf[lo], cf[hi] - r], fmt="none", ecolor="#1f2933", lw=0.8, capsize=2)
    ax.axhline(be, color=ORANGE, lw=2, label=f"Break-even success rate ({pct(be, 1)})")
    ax.set_xticks(k)
    ax.set_xlabel("Call number within the campaign (k)")
    ax.set_ylabel("Success rate of call k (95% Wilson interval)")
    ax.yaxis.set_major_formatter(PercentFormatter(1.0, decimals=0))
    ax.yaxis.set_major_locator(MultipleLocator(0.04))
    headline(fig, f"Targeted clients stay above break-even up to call {int(cap['Suggested call cap: targeted list'])} "
                 f"(cautiously {int(cap['Cautious call cap: targeted list'])}); the whole list only to call "
                 f"{int(cap['Suggested call cap: whole list'])}")
    ax.legend(loc="upper right")
    ax.set_ylim(0, None)
    finish(fig, "fig02_call_success_rate.png", SOURCE_EUR)


def net_value_by_cap():
    nv = res("net_value_by_cap")
    nv = nv[nv["Call cap (c)"] != "No cap"].head(15).copy()
    nv["cap"] = nv["Call cap (c)"].astype(int)
    t = nv["Targeted list: net value per 1,000 listed clients (€)"]
    w = nv["Whole list: net value per 1,000 listed clients (€)"]
    cap_in_use = int(kpi("Call cap in use"))
    fig, ax = plt.subplots(figsize=(10, 5.5))
    ax.plot(nv["cap"], t, color=NAVY, marker="o", ms=4, lw=2, label="Call the targeted list")
    ax.plot(nv["cap"], w, color=GREY, marker="o", ms=4, lw=2, label="Call the whole list")
    ax.axhline(0, color="#52606d", lw=0.8)
    ax.axvline(cap_in_use, color=ORANGE, lw=1.5, ls="--", label=f"Cap in use ({cap_in_use} calls)")
    ax.set_xticks(nv["cap"])
    ax.set_xlabel("Call cap (maximum calls per client in a campaign)")
    ax.set_ylabel("Net value per 1,000 listed clients (€, hypothetical)")
    ax.yaxis.set_major_formatter(EURO)
    first_loss = int(nv.loc[w < 0, "cap"].min())
    headline(fig, f"Hypothetical Base case: a {cap_in_use}-call cap on the targeted list nets "
                  f"{EURO(t[nv['cap'] == cap_in_use].iloc[0], None)} per 1,000 clients (peak {EURO(t.max(), None)}); "
                  f"the whole list turns negative from a cap of {first_loss}")
    ax.legend(loc="center right")
    finish(fig, "fig03_net_value_by_cap.png", SOURCE_EUR)


def segment_conversion():
    seg = res("segments")
    keep = ["Previous-campaign outcome", "Age band", "Housing loan", "Personal loan", "Average yearly balance (€)",
            "Contact channel"]
    seg = seg[seg["Variable"].isin(keep)].copy()
    overall = kpi("Conversion rate")
    seg["label"] = seg["Variable"] + ": " + seg["Segment"].astype(str)
    seg = seg.iloc[::-1]
    fig, ax = plt.subplots(figsize=(10, 6.2))
    y = np.arange(len(seg))
    in_cells = {"Previous-campaign outcome", "Age band", "Housing loan"}  # variables that define the targeting cells
    colours = [NAVY if v in in_cells else GREY for v in seg["Variable"]]
    ax.hlines(y, seg["CI low"], seg["CI high"], color="#52606d", lw=1.2)
    ax.scatter(seg["Conversion rate"], y, color=colours, s=36, zorder=3)
    ax.axvline(overall, color=ORANGE, lw=1.5, ls="--", label=f"All clients ({pct(overall, 1)})")
    ax.scatter([], [], color=NAVY, s=36, label="Variable used in the targeting cells")
    ax.scatter([], [], color=GREY, s=36, label="Description only")
    ax.set_yticks(y)
    ax.set_yticklabels(seg["label"], fontsize=8.5)
    ax.xaxis.set_major_formatter(PercentFormatter(1.0, decimals=0))
    ax.set_xlim(0, 0.75)
    ax.set_xlabel("Conversion rate with 95% Wilson interval")
    s = seg.set_index("label")
    headline(fig, f"Past campaign success ({pct(s.loc['Previous-campaign outcome: Success', 'Conversion rate'])}) "
                  f"and age 60+ ({pct(s.loc['Age band: 60+', 'Conversion rate'])}) convert far above the "
                  f"{pct(overall, 1)} average; clients with a housing loan convert at "
                  f"{pct(s.loc['Housing loan: yes', 'Conversion rate'], 1)} vs "
                  f"{pct(s.loc['Housing loan: no', 'Conversion rate'], 1)} without")
    ax.legend(loc="center right")
    ax.grid(axis="y", visible=False)
    finish(fig, "fig04_segment_conversion.png")


def year_adjustment():
    mh = res("mantel_haenszel").iloc[::-1]
    fig, ax = plt.subplots(figsize=(10, 5.5))
    y = np.arange(len(mh))
    ax.hlines(y, mh["Crude odds ratio"], mh["Year-adjusted odds ratio (MH)"], color=LIGHT, lw=3)
    ax.scatter(mh["Crude odds ratio"], y, color=GREY, s=40, zorder=3, label="Crude (all years pooled)")
    ax.scatter(mh["Year-adjusted odds ratio (MH)"], y, color=NAVY, s=40, zorder=3,
               label="Adjusted for inferred year (Mantel-Haenszel)")
    ax.axvline(1, color=ORANGE, lw=1.5, ls="--")
    ax.set_xscale("log")
    ax.set_xticks([0.5, 1, 2, 5, 10, 20])
    ax.set_xticklabels(["0.5", "1", "2", "5", "10", "20"])
    ax.set_yticks(y)
    ax.set_yticklabels(mh["Comparison"], fontsize=8.5)
    ax.set_xlabel("Odds ratio of subscribing, group A vs group B (log scale; 1 = no difference)")
    row = res("mantel_haenszel").set_index("Comparison").loc["Previous outcome: No success vs Not contacted"]
    headline(fig, f"Adjusting for campaign year shrinks most gaps; 'contacted before, no success' reverses "
                  f"(odds ratio {row['Crude odds ratio']:.2f} to {row['Year-adjusted odds ratio (MH)']:.2f})")
    ax.legend(loc="lower right")
    ax.grid(axis="y", visible=False)
    finish(fig, "fig05_year_adjusted_odds_ratios.png")


def gains():
    gh, gt = res("gains_holdout"), res("gains_temporal")
    top = kpi("Share of hold-out subscriptions in top X%")
    fig, ax = plt.subplots(figsize=(10, 5.5))
    ax.plot(gh["Cumulative share of clients"], gh["Cumulative share of subscriptions"], color=NAVY, lw=2.2,
            label=f"Hold-out rows, 30% (AUC {kpi('Hold-out AUC'):.2f})")
    ax.plot(gt["Cumulative share of clients"], gt["Cumulative share of subscriptions"], color=TEAL, lw=2,
            label=f"2010 rows, cells scored on 2008-09 (AUC {kpi('AUC on 2010 rows (scored on 2008-09)'):.2f})")
    ax.plot([0, 1], [0, 1], color=GREY, lw=1.5, ls="--", label="Random calling")
    ax.scatter([C.TOP_SHARE], [top], color=ORANGE, zorder=4, s=50)
    ax.annotate(f"Top {pct(C.TOP_SHARE)} of the list -> {pct(top)} of subscribers",
                (C.TOP_SHARE, top), xytext=(0.03, 0.86), fontsize=9.5, arrowprops={"arrowstyle": "->", "color": "#52606d"})
    ax.xaxis.set_major_formatter(PercentFormatter(1.0, decimals=0))
    ax.yaxis.set_major_formatter(PercentFormatter(1.0, decimals=0))
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.set_xlabel("Share of clients called (best-ranked cells first)")
    ax.set_ylabel("Share of subscriptions captured")
    headline(fig, f"Calling the top {pct(C.TOP_SHARE)} of the ranked list reaches {pct(top)} of hold-out subscribers "
                 f"(lift {kpi('Lift at top X%'):.1f})")
    ax.legend(loc="lower right")
    finish(fig, "fig06_cumulative_gains.png")


def cell_value():
    tc = res("targeting_cells").sort_values("Expected value per client (€)")
    fig, ax = plt.subplots(figsize=(10, 6.2))
    y = np.arange(len(tc))
    colours = [NAVY if d == "Call" else ORANGE for d in tc["Decision"]]
    bars = ax.barh(y, tc["Expected value per client (€)"], color=colours)
    for b, chk in zip(bars, tc["Timing check"]):
        if chk == "Timing-sensitive":
            b.set_hatch("///")
            b.set_edgecolor("white")
    ax.axvline(0, color="#52606d", lw=0.8)
    ax.set_yticks(y)
    ax.set_yticklabels([f"{k}  (n={n:,})" for k, n in zip(tc["Cell key"], tc["Clients"])], fontsize=8)
    ax.xaxis.set_major_formatter(EURO)
    ax.set_xlabel(f"Expected value per listed client (€, hypothetical; up to {int(kpi('Call cap in use'))} calls)")
    ax.set_ylabel("Cell: previous-campaign outcome | housing loan | age group")
    n_call = int((tc["Decision"] == "Call").sum())
    headline(fig, f"{n_call} of 18 client cells are worth calling under hypothetical Base assumptions; the two largest "
                  f"never-contacted cells are not")
    from matplotlib.patches import Patch
    ax.legend(handles=[Patch(color=NAVY, label="Call"), Patch(color=ORANGE, label="Do not call"),
                       Patch(facecolor="white", edgecolor="#52606d", hatch="///",
                             label="Timing-sensitive (year-adjusted lift points the other way)")],
              loc="lower right", fontsize=8.5)
    ax.grid(axis="y", visible=False)
    finish(fig, "fig07_cell_expected_value.png", SOURCE_EUR)


def policy_comparison():
    pc = res("policy_comparison")
    cap = int(kpi("Call cap in use"))
    labels = ["A. Call everyone,\nno cap", f"B. Call everyone,\n{cap}-call cap", f"C. Targeted cells,\n{cap}-call cap"]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10, 5.5), gridspec_kw={"width_ratios": [1.5, 1]})
    x = np.arange(3)
    w = 0.26
    for i, (col, lab, c) in enumerate([("Share of clients", "Clients called", GREY),
                                       ("Share of recorded calls", "Calls made", TEAL),
                                       ("Share of subscriptions", "Subscriptions kept", NAVY)]):
        b = ax1.bar(x + (i - 1) * w, pc[col], width=w, color=c, label=lab)
        ax1.bar_label(b, labels=[pct(v) for v in pc[col]], fontsize=7.5, padding=1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(labels, fontsize=8.5)
    ax1.yaxis.set_major_formatter(PercentFormatter(1.0, decimals=0))
    ax1.set_ylim(0, 1.12)
    ax1.set_ylabel("Share of the recorded campaign")
    ax1.legend(loc="upper center", ncol=3, fontsize=8, bbox_to_anchor=(0.5, 1.02))
    nv = pc["Net value per 1,000 listed clients (€)"]
    b = ax2.bar(x, nv, color=[ORANGE if v < 0 else NAVY for v in nv], width=0.6)
    ax2.bar_label(b, labels=[EURO(v, None) for v in nv], fontsize=8.5, padding=2)
    ax2.axhline(0, color="#52606d", lw=0.8)
    ax2.set_xticks(x)
    ax2.set_xticklabels(labels, fontsize=8.5)
    ax2.yaxis.set_major_formatter(EURO)
    ax2.set_ylabel("Net value per 1,000 listed clients (€, hypothetical)")
    ax2.set_ylim(min(nv.min() * 1.3, 0), nv.max() * 1.2)
    c = pc.iloc[2]
    fig.suptitle(f"Targeting {pct(c['Share of clients'])} of clients keeps {pct(c['Share of subscriptions'])} of "
                 f"subscriptions with {pct(c['Share of recorded calls'])} of the calls", x=0.01, ha="left",
                 fontsize=12.5, fontweight="bold")
    finish(fig, "fig08_policy_comparison.png", SOURCE_EUR)


def sensitivity_heatmap():
    g = res("grid_value_added")
    costs = g.iloc[:, 0].astype(float).to_numpy()
    values = [int(float(v)) for v in g.columns[1:]]
    z = g.iloc[:, 1:].to_numpy(dtype=float)
    summ = res("grid_summary").set_index("metric")["value"]
    wins = int(summ.filter(like="at least as much").iloc[0])
    total = int(summ.filter(like="combinations in each").iloc[0])
    fig, ax = plt.subplots(figsize=(10, 5.5))
    norm = TwoSlopeNorm(vmin=min(z.min(), -1), vcenter=0, vmax=max(z.max(), 1))
    im = ax.imshow(z, cmap="PuOr_r", norm=norm, aspect="auto")
    for i in range(z.shape[0]):
        for j in range(z.shape[1]):
            v = z[i, j]
            ax.text(j, i, EURO(v, None), ha="center", va="center", fontsize=7,
                    color="white" if (v > norm.vmax * 0.55 or v < norm.vmin * 0.55) else "#1f2933")
    ax.set_xticks(range(len(values)))
    ax.set_xticklabels([f"€{v}" for v in values])
    ax.set_yticks(range(len(costs)))
    ax.set_yticklabels([f"€{c:.0f}" for c in costs])
    ax.set_xlabel("Value of one new term-deposit subscription (hypothetical)")
    ax.set_ylabel("Cost per call (hypothetical)")
    ax.grid(False)
    cb = fig.colorbar(im, ax=ax, format=EURO, shrink=0.85)
    step = 5000 if z.max() > 10000 else 1000
    cb.set_ticks(sorted({float(z.min()), 0.0, *np.arange(step, z.max() + 1, step)}))
    cb.set_label("Value added by targeting vs calling everyone\n(€ per 1,000 listed clients)", fontsize=8.5)
    neg = [(costs[i], values[j]) for i in range(z.shape[0]) for j in range(z.shape[1]) if z[i, j] < 0]
    neg_costs = sorted({c for c, _ in neg})
    if not neg:
        where = "it never loses in this grid"
    elif len(neg_costs) == 1:
        where = (f"it loses only when calls cost €{neg_costs[0]:.0f} and deposits are worth "
                 f"€{min(v for _, v in neg)}+")
    else:
        where = f"it loses in {len(neg)} combinations with cheap calls and valuable deposits"
    headline(fig, f"Targeting beats calling everyone in {wins} of {total} cost/value combinations; {where}")
    finish(fig, "fig09_sensitivity_value_added.png",
           SOURCE + f" Grid E of the Sensitivity sheet, call cap {int(kpi('Call cap in use'))}, "
           f"conversion multiplier {C.SCENARIOS[C.ACTIVE_SCENARIO]['conversion_multiplier']:.2f}.")


def duration_leakage():
    lk = res("leakage_duration")
    fig, ax = plt.subplots(figsize=(10, 5.5))
    b = ax.bar(lk["Duration of last call"], lk["Conversion rate"], color=GREY, width=0.6)
    ax.bar_label(b, labels=[pct(v, 1) for v in lk["Conversion rate"]], fontsize=9, padding=2)
    ax.yaxis.set_major_formatter(PercentFormatter(1.0, decimals=0))
    ax.set_ylim(0, lk["Conversion rate"].max() * 1.15)
    ax.set_xlabel("Duration of the last call")
    ax.set_ylabel("Conversion rate")
    headline(fig, f"Conversion climbs from {pct(lk['Conversion rate'].iloc[0], 1)} to "
                 f"{pct(lk['Conversion rate'].iloc[-1])} with call length, but duration is known only after the "
                 f"call, so it is excluded from targeting")
    finish(fig, "fig10_duration_leakage.png")


def main() -> None:
    C.VISUALS.mkdir(exist_ok=True)
    for fn in (conversion_over_time, call_success_rate, net_value_by_cap, segment_conversion, year_adjustment,
               gains, cell_value, policy_comparison, sensitivity_heatmap, duration_leakage):
        fn()
    print("make_charts: 10 charts -> visuals/")


if __name__ == "__main__":
    main()
