"""Build the formula-driven Excel decision model from data/processed/bank_clean.csv.

Every reported number in the workbook is a live formula over the Data sheet (or over other
formula cells). openpyxl writes formulas without cached values: run scripts/recalc_excel.py
(or open the file in Excel and save) before exporting results.

Readability: each Data column has a workbook-level defined name (d_<column>), and each key
input or KPI has a name (CostPerCall, CallCap, OverallRate ...). Tables exported to results/
have names starting with out_.
"""
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference, ScatterChart, Series
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.data_source import NumFmt
from openpyxl.chart.marker import Marker
from openpyxl.chart.series import SeriesLabel
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.indexed_list import IndexedList
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

import common as C

# ----------------------------------------------------------------------------- styles
NAVY, TEAL, ORANGE, GREY, LIGHT = "1F3A5F", "2A9D8F", "E76F51", "8D99AE", "F5F7FA"
ARIAL = "Arial"
F_BASE = Font(name=ARIAL, size=10)
F_BOLD = Font(name=ARIAL, size=10, bold=True)
F_TITLE = Font(name=ARIAL, size=16, bold=True, color=NAVY)
F_H2 = Font(name=ARIAL, size=12, bold=True, color=NAVY)
F_NOTE = Font(name=ARIAL, size=9, italic=True, color="52606D")
F_HEAD = Font(name=ARIAL, size=10, bold=True, color="FFFFFF")
F_INPUT = Font(name=ARIAL, size=10, color="0000FF")
F_INPUT_B = Font(name=ARIAL, size=10, color="0000FF", bold=True)
F_LINK = Font(name=ARIAL, size=10, color="008000")
F_KPI = Font(name=ARIAL, size=20, bold=True, color=NAVY)
F_KPI_LABEL = Font(name=ARIAL, size=9, bold=True, color="FFFFFF")
F_KPI_SUB = Font(name=ARIAL, size=8, color="52606D")
FILL_HEAD = PatternFill("solid", fgColor=NAVY)
FILL_KEY = PatternFill("solid", fgColor="FFFF00")
FILL_CARD = PatternFill("solid", fgColor="EAF4F4")
FILL_BAND = PatternFill("solid", fgColor=LIGHT)
THIN = Side(style="thin", color="CBD2D9")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
VCENTER = Alignment(vertical="center", wrap_text=True)

PCT, PCT2, INT, DEC1, DEC2, DEC3 = "0.0%", "0.00%", "#,##0", "0.0", "0.00", "0.000"
EUR = '"€"#,##0;("€"#,##0);"-"'
EUR2 = '"€"#,##0.00;("€"#,##0.00);"-"'
EUR_SIGNED = '"€"#,##0;-"€"#,##0;"€"0'
PP = '+0.0%;-0.0%;0.0%'
PVAL = '[<0.0001]"<0.0001";0.0000'

N_ROWS = None  # set in main
FIRST, LAST = 2, None


def q(ws_title: str) -> str:
    return f"'{ws_title}'" if " " in ws_title else ws_title


def absref(ws, cell: str) -> str:
    col = "".join(ch for ch in cell if ch.isalpha())
    row = "".join(ch for ch in cell if ch.isdigit())
    return f"{q(ws.title)}!${col}${row}"


def absrange(ws, c1: str, c2: str) -> str:
    return f"{absref(ws, c1)}:{absref(ws, c2).split('!')[1]}"


class Book:
    def __init__(self):
        self.wb = Workbook()
        # Arial as the workbook default font
        self.wb._fonts = IndexedList([Font(name=ARIAL, size=10, family=2)])
        self.wb._named_styles["Normal"].font = Font(name=ARIAL, size=10, family=2)
        self.ws = {}

    def sheet(self, title):
        if not self.ws:
            ws = self.wb.active
            ws.title = title
        else:
            ws = self.wb.create_sheet(title)
        ws.sheet_view.showGridLines = False
        self.ws[title] = ws
        return ws

    def name(self, name, ref):
        self.wb.defined_names[name] = DefinedName(name, attr_text=ref)


def put(ws, cell, value, font=F_BASE, fmt=None, fill=None, align=None, border=None):
    c = ws[cell]
    c.value = value
    c.font = font
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if align:
        c.alignment = align
    if border:
        c.border = border
    return c


def header_row(ws, row, col0, labels, height=30):
    for i, lab in enumerate(labels):
        put(ws, f"{get_column_letter(col0 + i)}{row}", lab, F_HEAD, fill=FILL_HEAD, align=CENTER, border=BOX)
    ws.row_dimensions[row].height = height


def title(ws, text, sub=None, note=None):
    put(ws, "A1", text, F_TITLE)
    ws.row_dimensions[1].height = 24
    if sub:
        put(ws, "A2", sub, F_BASE)
    if note:
        put(ws, "A3", note, F_NOTE)


def widths(ws, mapping):
    for col, w in mapping.items():
        ws.column_dimensions[col].width = w


def wilson(p, n, sign):
    """Wilson score interval bound (Newcombe, 1998) using the named critical value Zcrit."""
    return (f"=IF({n}=0,0,({p}+Zcrit^2/(2*{n}){sign}Zcrit*SQRT({p}*(1-{p})/{n}+Zcrit^2/(4*{n}^2)))"
            f"/(1+Zcrit^2/{n}))")


def style_chart(ch, title_text, x_title=None, y_title=None, y_fmt=None, y_max=None, legend=True):
    ch.title = title_text
    ch.roundedCorners = False
    ch.style = 2
    if ch.title is not None:
        ch.title.overlay = False
    if legend:
        ch.legend.position = "b"
        ch.legend.overlay = False
    else:
        ch.legend = None
    if hasattr(ch, "x_axis"):
        ch.x_axis.delete = False
        ch.y_axis.delete = False
        if x_title:
            ch.x_axis.title = x_title
            ch.x_axis.title.overlay = False
        if y_title:
            ch.y_axis.title = y_title
            ch.y_axis.title.overlay = False
        if y_fmt:
            ch.y_axis.numFmt = NumFmt(formatCode=y_fmt, sourceLinked=False)
        ch.y_axis.scaling.min = 0
        if y_max is not None:
            ch.y_axis.scaling.max = y_max
    return ch


def colour_series(s, colour, line=False):
    if line:
        s.graphicalProperties.line.solidFill = colour
        s.graphicalProperties.line.width = 28575
        s.smooth = False
    else:
        s.graphicalProperties.solidFill = colour
        s.graphicalProperties.line.solidFill = colour


# ----------------------------------------------------------------------------- Data
DATA_COLS = ["row_id", "inferred_year", "age", "job", "marital", "education", "default", "balance",
             "housing", "loan", "contact", "day", "month", "duration", "campaign", "pdays", "previous",
             "poutcome", "y"]
HELPERS = [  # (name, formula template using {r} for the row, number format)
    ("converted", '=IF(S{r}="yes",1,0)', "0"),
    ("age_band", '=IF(C{r}<30,"18-29",IF(C{r}<40,"30-39",IF(C{r}<50,"40-49",IF(C{r}<60,"50-59","60+"))))', None),
    ("life_stage", '=IF(C{r}<30,"18-29",IF(C{r}<60,"30-59","60+"))', None),
    ("balance_band", '=IF(H{r}<0,"Negative",IF(H{r}<1000,"0-999",IF(H{r}<5000,"1,000-4,999","5,000+")))', None),
    ("contacted_before", '=IF(P{r}=-1,"No","Yes")', None),
    ("prev_outcome", '=IF(R{r}="success","Success",IF(P{r}=-1,"Not contacted","No success"))', None),
    ("target_cell", '=Y{r}&" | "&IF(I{r}="yes","Housing loan","No housing loan")&" | "&V{r}', None),
    ("split", '=IF(MOD(A{r},10)<7,"Train","Test")', None),
    ("calls_within_cap", "=MIN(O{r},CallCap)", "0"),
    ("converted_within_cap", "=IF(AND(T{r}=1,O{r}<=CallCap),1,0)", "0"),
]


def build_data(bk: Book, df: pd.DataFrame):
    ws = bk.ws["Data"]
    ws.sheet_view.showGridLines = True
    cols = DATA_COLS + [h[0] for h in HELPERS]
    assert [get_column_letter(i + 1) for i in range(len(cols))][19] == "T"
    ws.append(cols)
    values = df[DATA_COLS].itertuples(index=False, name=None)
    for i, row in enumerate(values):
        r = i + 2
        ws.append(list(row) + [h[1].format(r=r) for h in HELPERS])
    last = len(df) + 1
    tab = Table(displayName="tblData", ref=f"A1:{get_column_letter(len(cols))}{last}")
    tab.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
    ws.add_table(tab)
    ws.freeze_panes = "B2"
    for i, c in enumerate(cols, 1):
        ws.column_dimensions[get_column_letter(i)].width = max(9, min(26, len(c) + 3))
        bk.name(f"d_{c}", f"Data!${get_column_letter(i)}$2:${get_column_letter(i)}${last}")
    return last


# ----------------------------------------------------------------------------- Assumptions
def build_assumptions(bk: Book):
    ws = bk.ws["Assumptions"]
    title(ws, "Assumptions and scenario inputs",
          "Blue = editable input. Yellow fill = key decision input. Black = formula. Green = link to another sheet.",
          "All money values are HYPOTHETICAL placeholders: the dataset contains no cost or revenue data. "
          "Replace them with the bank's own figures before using the results.")
    put(ws, "A5", "Active scenario", F_BOLD)
    put(ws, "C5", C.ACTIVE_SCENARIO, F_INPUT_B, fill=FILL_KEY, border=BOX, align=CENTER)
    dv = DataValidation(type="list", formula1='"Base,Optimistic,Pessimistic"', allow_blank=False)
    dv.error, dv.errorTitle = "Choose Base, Optimistic or Pessimistic", "Scenario"
    ws.add_data_validation(dv)
    dv.add("C5")
    put(ws, "D5", "<- choose Base / Optimistic / Pessimistic (drop-down)", F_NOTE)
    bk.name("Scenario", "Assumptions!$C$5")

    header_row(ws, 7, 1, ["Assumption", "Unit", "Base", "Optimistic", "Pessimistic", "Active value", "Why this matters / source"])
    rows = [
        ("Cost per call", "€ per call", "cost_per_call", "CostPerCall", EUR2,
         "Hypothetical fully loaded cost of one outbound call (agent time, telephony). Moro, Cortez and Rita (2014) "
         "note that campaign costs are difficult to quantify; no figure is published with the data."),
        ("Value of one new term-deposit subscription", "€ per subscription", "value_per_subscription", "ValuePerSub", EUR2,
         "Hypothetical net contribution of one new deposit. The dataset records only yes/no, not the amount deposited."),
        ("Conversion multiplier", "× observed rates", "conversion_multiplier", "ConvMultiplier", DEC2,
         "Scales every observed conversion rate. 1.00 = next campaign converts like the 2008-2010 pooled data. "
         "Conversion varied strongly by period (see Timing), so this is a major uncertainty."),
    ]
    for i, (lab, unit, key, nm, fmt, why) in enumerate(rows):
        r = 8 + i
        put(ws, f"A{r}", lab, F_BOLD, border=BOX, align=VCENTER)
        put(ws, f"B{r}", unit, border=BOX, align=VCENTER)
        for j, scen in enumerate(["Base", "Optimistic", "Pessimistic"]):
            put(ws, f"{'CDE'[j]}{r}", C.SCENARIOS[scen][key], F_INPUT, fmt, border=BOX, align=VCENTER)
        put(ws, f"F{r}", f"=INDEX(C{r}:E{r},MATCH(Scenario,$C$7:$E$7,0))", F_BOLD, fmt, FILL_KEY, border=BOX,
            align=VCENTER)
        put(ws, f"G{r}", why, F_NOTE, align=WRAP, border=BOX)
        ws.row_dimensions[r].height = 36
        bk.name(nm, f"Assumptions!$F${r}")
    r = 11
    put(ws, f"A{r}", "Break-even success rate per call", F_BOLD, border=BOX, align=VCENTER)
    put(ws, f"B{r}", "% of calls", border=BOX, align=VCENTER)
    for col in "CDEF":
        put(ws, f"{col}{r}", f"={col}8/({col}9*{col}10)", F_BOLD if col == "F" else F_BASE, PCT2, border=BOX,
            align=VCENTER)
    put(ws, f"G{r}", "A call is worth making when its chance of producing a subscription exceeds "
                     "cost per call ÷ (value per subscription × multiplier) (expected-value rule; Elkan, 2001).",
        F_NOTE, align=WRAP, border=BOX)
    ws.row_dimensions[r].height = 40
    bk.name("BreakEvenPerCall", "Assumptions!$F$11")

    header_row(ws, 13, 1, ["Policy and analysis setting", "Unit", "Value", "", "", "", "Notes"])
    settings = [
        (14, "Call cap (maximum calls per client in a campaign)", "calls", C.CALL_CAP, "CallCap", "0", True,
         "Decision input used by the Targeting and Sensitivity sheets. Default 5 = cautious cap for the targeted list "
         "in the Base scenario. Compare with the suggested caps below."),
        (15, "Cautious call cap for the targeted list (active scenario)", "calls", "=CautiousCapTargeted", None, "0",
         False, "Last call number whose success rate in the targeted cells clears break-even even at the 95 % lower "
                "bound (Contact Frequency sheet). Whole-list cap: see Contact Frequency."),
        (16, "Share of clients to call (gains look-up)", "% of list", C.TOP_SHARE, "TopShare", "0%", False,
         "Used to read the cumulative-gains curve: share of subscriptions captured by calling the best-ranked X%."),
        (17, "Confidence level for intervals", "%", C.CONF_LEVEL, "ConfLevel", "0%", False,
         "Wilson score intervals for proportions (Newcombe, 1998)."),
        (18, "Critical value z", "z", "=_xlfn.NORM.S.INV(1-(1-ConfLevel)/2)", "Zcrit", DEC3, False, "Derived from the confidence level."),
        (19, "Significance level (alpha)", "%", C.ALPHA, "Alpha", "0%", False,
         "Segment tests also report a Bonferroni-adjusted flag (alpha ÷ number of segment tests)."),
    ]
    for r, lab, unit, val, nm, fmt, key, note in settings:
        put(ws, f"A{r}", lab, F_BOLD, border=BOX, align=VCENTER)
        put(ws, f"B{r}", unit, border=BOX, align=VCENTER)
        is_formula = isinstance(val, str) and val.startswith("=")
        font = (F_LINK if val == "=CautiousCapTargeted" else F_BASE) if is_formula else (F_INPUT_B if key else F_INPUT)
        put(ws, f"C{r}", val, font, fmt, FILL_KEY if key else None, border=BOX, align=VCENTER)
        put(ws, f"G{r}", note, F_NOTE, align=WRAP, border=BOX)
        ws.row_dimensions[r].height = 30
        if nm:
            bk.name(nm, f"Assumptions!$C${r}")
    put(ws, "A21", "Hold-out rule (fixed)", F_BOLD)
    put(ws, "C21", "Train if MOD(row_id,10) < 7, else Test (70 % / 30 %, interleaved through the date-ordered file)", F_BASE)
    put(ws, "A23", "Colour legend", F_H2)
    put(ws, "A24", "Blue text", F_INPUT)
    put(ws, "C24", "hard-coded input you may change")
    put(ws, "A25", "Yellow fill", F_BASE, fill=FILL_KEY)
    put(ws, "C25", "key decision input / key result")
    put(ws, "A26", "Black text", F_BASE)
    put(ws, "C26", "formula - do not overwrite")
    put(ws, "A27", "Green text", F_LINK)
    put(ws, "C27", "link to a value on another sheet")
    widths(ws, {"A": 46, "B": 18, "C": 14, "D": 14, "E": 14, "F": 14, "G": 80})
    ws.freeze_panes = "A8"
    ws.print_area = "A1:G27"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ----------------------------------------------------------------------------- Contact frequency (Q1)
HZ_HEAD = 20                      # header row of the call-number table
HZ0, HZ1 = HZ_HEAD + 1, HZ_HEAD + C.MAX_CALL_ROWS
NV_HEAD = HZ1 + 5                 # header row of the net-value-by-cap table
NV0, NV1 = NV_HEAD + 1, NV_HEAD + C.MAX_CALL_ROWS


def build_contact(bk: Book):
    ws = bk.ws["Contact Frequency"]
    title(ws, "Q1 Baseline economics and contact frequency",
          "How often do calls succeed, and does each additional call to the same client still pay for itself?",
          "Success rate of call k = clients who subscribed on call k ÷ clients whose campaign reached call k "
          "(a discrete-time hazard). 'campaign' counts calls in the current campaign including the last one.")
    header_row(ws, 5, 1, ["Baseline metric", "Value", "Definition"])
    base = [
        ("Clients contacted (rows)", "=ROWS(d_row_id)", INT, "N_Clients", "One row = one client contacted in a campaign"),
        ("Subscriptions", "=SUM(d_converted)", INT, "N_Subscribed", "Rows with y = yes"),
        ("Conversion rate (per client)", "=N_Subscribed/N_Clients", PCT2, "OverallRate", "Subscriptions ÷ clients"),
        ("Recorded calls", "=SUM(d_campaign)", INT, "TotalCalls", "Sum of 'campaign' (calls in this campaign)"),
        ("Calls per client", "=TotalCalls/N_Clients", DEC2, "CallsPerClient", "Recorded calls ÷ clients"),
        ("Success rate per call", "=N_Subscribed/TotalCalls", PCT2, "SuccessPerCall", "Subscriptions ÷ recorded calls"),
        ("Calls per subscription", "=TotalCalls/N_Subscribed", DEC1, "CallsPerSub", "Recorded calls ÷ subscriptions"),
        ("Conversion rate CI low", wilson("OverallRate", "N_Clients", "-"), PCT2, "OverallRateLo", "Wilson interval"),
        ("Conversion rate CI high", wilson("OverallRate", "N_Clients", "+"), PCT2, "OverallRateHi", "Wilson interval"),
    ]
    for i, (lab, f, fmt, nm, d) in enumerate(base):
        r = 6 + i
        put(ws, f"A{r}", lab, F_BOLD, border=BOX)
        put(ws, f"B{r}", f, F_BASE, fmt, border=BOX)
        put(ws, f"C{r}", d, F_NOTE, border=BOX)
        bk.name(nm, f"'Contact Frequency'!$B${r}")
    bk.name("out_baseline", "'Contact Frequency'!$A$5:$C$14")

    # call-cap summary
    header_row(ws, 5, 5, ["Call-cap result (active scenario)", "Value", "Definition"])
    first_fail = "IFERROR(MATCH(TRUE,INDEX({cond},0),0)-1,{mx})"
    capres = [
        ("Break-even success rate per call", "=BreakEvenPerCall", PCT2, None,
         "Cost ÷ (value × multiplier)"),
        ("Suggested call cap: whole list", "=" + first_fail.format(cond=f"$P${HZ0}:$P${HZ1}<0", mx=C.MAX_CALL_ROWS),
         "0", "SuggestedCap", "Calls 1..cap all have expected value ≥ 0 (all clients)"),
        ("Suggested call cap: targeted list", "=" + first_fail.format(cond=f"$W${HZ0}:$W${HZ1}<0", mx=C.MAX_CALL_ROWS),
         "0", "SuggestedCapTargeted", "Same rule, clients in cells marked 'Call' (Targeting)"),
        ("Cautious call cap: targeted list",
         "=" + first_fail.format(cond=f"$U${HZ0}:$U${HZ1}*ConvMultiplier*ValuePerSub<CostPerCall", mx=C.MAX_CALL_ROWS),
         "0", "CautiousCapTargeted", "Calls 1..cap clear break-even even at the 95% lower bound"),
        ("Call cap in use (Assumptions)", "=CallCap", "0", None, "Decision input"),
        ("Calls made under the cap (whole list)", "=SUM(d_calls_within_cap)", INT, "CappedCalls", "Σ min(campaign, cap)"),
        ("Share of recorded calls kept", "=CappedCalls/TotalCalls", PCT, "CappedCallsShare", "Calls under cap ÷ all calls"),
        ("Subscriptions kept (on or before the cap)", "=SUM(d_converted_within_cap)", INT, "CappedSubs",
         "y = yes and campaign ≤ cap"),
        ("Share of subscriptions kept", "=CappedSubs/N_Subscribed", PCT, "CappedSubsShare",
         "Assumes later calls would not be replaced"),
        ("Calls saved", "=TotalCalls-CappedCalls", INT, "CallsSaved", "Recorded calls above the cap"),
        ("Success rate of calls above the cap", "=IF(CallsSaved=0,0,(N_Subscribed-CappedSubs)/CallsSaved)", PCT2,
         "SuccessAboveCap", "Subscriptions lost ÷ calls saved"),
    ]
    for i, (lab, f, fmt, nm, d) in enumerate(capres):
        r = 6 + i
        put(ws, f"E{r}", lab, F_BOLD, border=BOX)
        link = f in ("=BreakEvenPerCall", "=CallCap")
        key = nm in ("SuggestedCapTargeted", "CautiousCapTargeted")
        put(ws, f"F{r}", f, F_LINK if link else F_BASE, fmt, FILL_KEY if key else None, border=BOX)
        put(ws, f"G{r}", d, F_NOTE, border=BOX)
        if nm:
            bk.name(nm, f"'Contact Frequency'!$F${r}")
    bk.name("out_call_cap", f"'Contact Frequency'!$E$5:$G${5 + len(capres)}")

    put(ws, f"A{HZ_HEAD - 2}", "Success rate by call number: whole list and targeted list", F_H2)
    put(ws, f"A{HZ_HEAD - 1}", "Rows 1-20 shown; recorded calls go up to 63 per client. Yearly columns use the inferred "
                               "year (see Timing); 'n/a' = no client reached that call in that year. Targeted list = "
                               "clients in the cells marked 'Call' on the Targeting sheet (from the Cell Calls sheet).",
        F_NOTE)
    hdr = ["Call number (k)", "Clients reaching call k", "Subscribed on call k", "Success rate of call k",
           "CI low", "CI high", "Clients with exactly k calls", "Conversion of clients with exactly k calls",
           "Cumulative calls (1..k)", "Cumulative share of calls", "Cumulative share of subscriptions",
           "Success rate of call k: 2008", "2009", "2010", "Break-even success rate", "Expected value of call k (€)",
           "Worth making?", "Targeted: clients reaching call k", "Targeted: subscribed on call k",
           "Targeted: success rate of call k", "Targeted: CI low", "Targeted: CI high",
           "Targeted: expected value of call k (€)", "Targeted: worth making?"]
    header_row(ws, HZ_HEAD, 1, hdr, height=66)
    for k in range(1, C.MAX_CALL_ROWS + 1):
        r = HZ_HEAD + k
        put(ws, f"A{r}", k, F_BOLD, "0", border=BOX)
        put(ws, f"B{r}", f'=COUNTIFS(d_campaign,">="&A{r})', fmt=INT, border=BOX)
        put(ws, f"C{r}", f"=COUNTIFS(d_campaign,A{r},d_converted,1)", fmt=INT, border=BOX)
        put(ws, f"D{r}", f"=IF(B{r}=0,0,C{r}/B{r})", F_BOLD, PCT2, border=BOX)
        put(ws, f"E{r}", wilson(f"D{r}", f"B{r}", "-"), fmt=PCT2, border=BOX)
        put(ws, f"F{r}", wilson(f"D{r}", f"B{r}", "+"), fmt=PCT2, border=BOX)
        put(ws, f"G{r}", f"=COUNTIFS(d_campaign,A{r})", fmt=INT, border=BOX)
        put(ws, f"H{r}", f"=IF(G{r}=0,0,C{r}/G{r})", fmt=PCT2, border=BOX)
        put(ws, f"I{r}", f"=SUM($B${HZ0}:B{r})", fmt=INT, border=BOX)
        put(ws, f"J{r}", f"=I{r}/TotalCalls", fmt=PCT, border=BOX)
        put(ws, f"K{r}", f"=SUM($C${HZ0}:C{r})/N_Subscribed", fmt=PCT, border=BOX)
        for col, yr in zip("LMN", (2008, 2009, 2010)):
            put(ws, f"{col}{r}", f'=IF(COUNTIFS(d_campaign,">="&$A{r},d_inferred_year,{yr})=0,"n/a",'
                                 f'COUNTIFS(d_campaign,$A{r},d_converted,1,d_inferred_year,{yr})/'
                                 f'COUNTIFS(d_campaign,">="&$A{r},d_inferred_year,{yr}))', fmt=PCT2, border=BOX)
        put(ws, f"O{r}", "=BreakEvenPerCall", F_LINK, PCT2, border=BOX)
        put(ws, f"P{r}", f"=D{r}*ConvMultiplier*ValuePerSub-CostPerCall", fmt=EUR2, border=BOX)
        put(ws, f"Q{r}", f'=IF(P{r}>=0,"Yes","No")', align=CENTER, border=BOX)
        put(ws, f"R{r}", f'=SUMPRODUCT(--(t_decision="Call"),INDEX(cc_reach,0,$A{r}))', fmt=INT, border=BOX)
        put(ws, f"S{r}", f'=SUMPRODUCT(--(t_decision="Call"),INDEX(cc_subs,0,$A{r}))', fmt=INT, border=BOX)
        put(ws, f"T{r}", f"=IF(R{r}=0,0,S{r}/R{r})", F_BOLD, PCT2, border=BOX)
        put(ws, f"U{r}", wilson(f"T{r}", f"R{r}", "-"), fmt=PCT2, border=BOX)
        put(ws, f"V{r}", wilson(f"T{r}", f"R{r}", "+"), fmt=PCT2, border=BOX)
        put(ws, f"W{r}", f"=T{r}*ConvMultiplier*ValuePerSub-CostPerCall", fmt=EUR2, border=BOX)
        put(ws, f"X{r}", f'=IF(W{r}>=0,"Yes","No")', align=CENTER, border=BOX)
    bk.name("out_contact_frequency", f"'Contact Frequency'!$A${HZ_HEAD}:$X${HZ1}")
    bk.name("cf_rate", f"'Contact Frequency'!$D${HZ0}:$D${HZ1}")
    bk.name("cf_rate_t", f"'Contact Frequency'!$T${HZ0}:$T${HZ1}")

    # net value by cap
    put(ws, f"A{NV_HEAD - 2}", "Net value by call cap (active scenario, € per 1,000 listed clients, HYPOTHETICAL)", F_H2)
    put(ws, f"A{NV_HEAD - 1}", "Net value of stopping after call c = Σ over calls 1..c of (subscriptions × multiplier × "
                               "value − calls × cost). The targeted list is held fixed at the cells chosen with the "
                               "cap in use. Assumes subscriptions after the cap are lost and nothing else changes.", F_NOTE)
    header_row(ws, NV_HEAD, 1, ["Call cap (c)", "Whole list: calls", "Whole list: expected subscriptions",
                                "Whole list: net value per 1,000 listed clients (€)", "Targeted list: calls",
                                "Targeted list: expected subscriptions",
                                "Targeted list: net value per 1,000 listed clients (€)",
                                "Targeted list: share of its subscriptions kept"], height=54)
    for c in range(1, C.MAX_CALL_ROWS + 1):
        r = NV_HEAD + c
        h = HZ_HEAD + c
        put(ws, f"A{r}", c, F_BOLD, "0", border=BOX)
        put(ws, f"B{r}", f"=SUM($B${HZ0}:B{h})", fmt=INT, border=BOX)
        put(ws, f"C{r}", f"=SUM($C${HZ0}:C{h})*ConvMultiplier", fmt=INT, border=BOX)
        put(ws, f"D{r}", f"=(C{r}*ValuePerSub-B{r}*CostPerCall)/N_Clients*1000", F_BOLD, EUR, border=BOX)
        put(ws, f"E{r}", f"=SUM($R${HZ0}:R{h})", fmt=INT, border=BOX)
        put(ws, f"F{r}", f"=SUM($S${HZ0}:S{h})*ConvMultiplier", fmt=INT, border=BOX)
        put(ws, f"G{r}", f"=(F{r}*ValuePerSub-E{r}*CostPerCall)/N_Clients*1000", F_BOLD, EUR, border=BOX)
        put(ws, f"H{r}", f'=IF(SUMIFS(t_subs_all,t_decision,"Call")=0,0,'
                         f'F{r}/(SUMIFS(t_subs_all,t_decision,"Call")*ConvMultiplier))', fmt=PCT, border=BOX)
    r = NV1 + 1
    put(ws, f"A{r}", "No cap", F_BOLD, border=BOX)
    put(ws, f"B{r}", "=TotalCalls", fmt=INT, border=BOX)
    put(ws, f"C{r}", "=N_Subscribed*ConvMultiplier", fmt=INT, border=BOX)
    put(ws, f"D{r}", f"=(C{r}*ValuePerSub-B{r}*CostPerCall)/N_Clients*1000", F_BOLD, EUR, border=BOX)
    put(ws, f"E{r}", '=SUMIFS(t_calls_all,t_decision,"Call")', fmt=INT, border=BOX)
    put(ws, f"F{r}", '=SUMIFS(t_subs_all,t_decision,"Call")*ConvMultiplier', fmt=INT, border=BOX)
    put(ws, f"G{r}", f"=(F{r}*ValuePerSub-E{r}*CostPerCall)/N_Clients*1000", F_BOLD, EUR, border=BOX)
    put(ws, f"H{r}", f"=IF(F{r}=0,0,1)", fmt=PCT, border=BOX)
    bk.name("out_net_value_by_cap", f"'Contact Frequency'!$A${NV_HEAD}:$H${r}")
    put(ws, f"A{r + 1}", "Cap with the highest net value: whole list", F_BOLD)
    put(ws, f"D{r + 1}", f"=INDEX($A${NV0}:$A${NV1},MATCH(MAX($D${NV0}:$D${NV1}),$D${NV0}:$D${NV1},0))", F_BOLD, "0")
    put(ws, f"A{r + 2}", "Cap with the highest net value: targeted list", F_BOLD)
    put(ws, f"G{r + 2}", f"=INDEX($A${NV0}:$A${NV1},MATCH(MAX($G${NV0}:$G${NV1}),$G${NV0}:$G${NV1},0))", F_BOLD, "0")
    bk.name("BestCapWhole", f"'Contact Frequency'!$D${r + 1}")
    bk.name("BestCapTargeted", f"'Contact Frequency'!$G${r + 2}")
    widths(ws, {"A": 40, "B": 14, "C": 34, "D": 14, "E": 40, "F": 12, "G": 40, "H": 14, "I": 13, "J": 12,
                "K": 13, "L": 12, "M": 10, "N": 10, "O": 12, "P": 13, "Q": 10, "R": 13, "S": 13, "T": 13,
                "U": 11, "V": 11, "W": 13, "X": 10})
    ws.freeze_panes = f"B{HZ0}"


# ----------------------------------------------------------------------------- Cell Calls (helper)
def build_cell_calls(bk: Book, tg_rows):
    """Clients reaching call k and subscriptions on call k, for each of the 18 targeting cells.
    Lets the workbook compute the call-number table for any set of targeted cells with SUMPRODUCT."""
    ws = bk.ws["Cell Calls"]
    r0, r1 = tg_rows
    title(ws, "Helper: calls by targeting cell",
          "Rows = the 18 cells of the Targeting sheet (same order). Left block: clients whose campaign reached call k. "
          "Right block: clients who subscribed on call k.",
          "Used by Contact Frequency (targeted list) and Sensitivity (call caps by scenario). Do not edit.")
    kcols = [get_column_letter(3 + i) for i in range(C.MAX_CALL_ROWS)]
    scols = [get_column_letter(4 + C.MAX_CALL_ROWS + i) for i in range(C.MAX_CALL_ROWS)]
    put(ws, "C4", "Clients reaching call k", F_H2)
    put(ws, f"{scols[0]}4", "Subscribed on call k", F_H2)
    header_row(ws, 5, 1, ["Cell #", "Cell key"], height=24)
    for k, (kc, sc) in enumerate(zip(kcols, scols), 1):
        put(ws, f"{kc}5", k, F_HEAD, "0", FILL_HEAD, CENTER, BOX)
        put(ws, f"{sc}5", k, F_HEAD, "0", FILL_HEAD, CENTER, BOX)
    n = r1 - r0 + 1
    for i in range(n):
        r = 6 + i
        put(ws, f"A{r}", i + 1, F_BOLD, "0", border=BOX)
        put(ws, f"B{r}", f"=Targeting!$E${r0 + i}", F_LINK, border=BOX)
        for kc, sc in zip(kcols, scols):
            put(ws, f"{kc}{r}", f'=COUNTIFS(d_target_cell,$B{r},d_campaign,">="&{kc}$5)', fmt=INT, border=BOX)
            put(ws, f"{sc}{r}", f"=COUNTIFS(d_target_cell,$B{r},d_campaign,{sc}$5,d_converted,1)", fmt=INT, border=BOX)
    last = 6 + n - 1
    bk.name("cc_reach", f"'Cell Calls'!${kcols[0]}$6:${kcols[-1]}${last}")
    bk.name("cc_subs", f"'Cell Calls'!${scols[0]}$6:${scols[-1]}${last}")
    put(ws, f"B{last + 2}", "Check: call-1 column sums to all clients", F_BOLD)
    put(ws, f"{kcols[0]}{last + 2}", f"=SUM({kcols[0]}6:{kcols[0]}{last})", F_BOLD, INT)
    bk.name("CellCallsReach1", f"'Cell Calls'!${kcols[0]}${last + 2}")
    put(ws, f"B{last + 3}", "Check: subscriptions on calls 1-20 plus later calls = all subscriptions", F_BOLD)
    put(ws, f"{kcols[0]}{last + 3}",
        f'=SUM({scols[0]}6:{scols[-1]}{last})+COUNTIFS(d_campaign,">{C.MAX_CALL_ROWS}",d_converted,1)', F_BOLD, INT)
    bk.name("CellCallsSubsTotal", f"'Cell Calls'!${kcols[0]}${last + 3}")
    widths(ws, {"A": 8, "B": 40, **{c: 7 for c in kcols + scols}, get_column_letter(3 + C.MAX_CALL_ROWS): 3})
    ws.freeze_panes = "C6"


# ----------------------------------------------------------------------------- Segments (Q2)
SEGMENT_BLOCKS = [
    ("Age band", "d_age_band", ["18-29", "30-39", "40-49", "50-59", "60+"]),
    ("Job", "d_job", ["admin.", "blue-collar", "entrepreneur", "housemaid", "management", "retired",
                      "self-employed", "services", "student", "technician", "unemployed", "unknown"]),
    ("Marital status", "d_marital", ["married", "single", "divorced"]),
    ("Education", "d_education", ["primary", "secondary", "tertiary", "unknown"]),
    ("Credit in default", "d_default", ["no", "yes"]),
    ("Average yearly balance (€)", "d_balance_band", ["Negative", "0-999", "1,000-4,999", "5,000+"]),
    ("Housing loan", "d_housing", ["no", "yes"]),
    ("Personal loan", "d_loan", ["no", "yes"]),
    ("Contact channel", "d_contact", ["cellular", "telephone", "unknown"]),
    ("Previous-campaign outcome", "d_prev_outcome", ["Success", "No success", "Not contacted"]),
    ("Contacted in a previous campaign", "d_contacted_before", ["Yes", "No"]),
    ("Month of last contact (timing)", "d_month", C.MONTHS),
    ("Inferred year (timing)", "d_inferred_year", [2008, 2009, 2010]),
]


def build_segments(bk: Book):
    ws = bk.ws["Segments"]
    title(ws, "Q2 Conversion by client segment",
          "Which client groups convert better? Rates with 95 % Wilson intervals and a two-proportion z-test of each "
          "segment against all other clients.",
          "Associations only (observational data). Month and inferred year describe campaign timing and volume, "
          "not client preference, and are not used for targeting. Lift = segment rate ÷ overall rate.")
    hdr = ["Variable", "Segment", "Clients", "Share of clients", "Subscribed", "Conversion rate", "CI low",
           "CI high", "Lift vs overall", "Conversion of all other clients", "Difference vs others (pp)",
           "z (vs others)", "p-value", "Significant after Bonferroni"]
    header_row(ws, 5, 1, hdr, height=44)
    r = 6
    blocks = {}
    for label, nm, levels in SEGMENT_BLOCKS:
        start = r
        for lev in levels:
            put(ws, f"A{r}", label, border=BOX)
            put(ws, f"B{r}", lev, F_BOLD, border=BOX)
            put(ws, f"C{r}", f"=COUNTIFS({nm},B{r})", fmt=INT, border=BOX)
            put(ws, f"D{r}", f"=C{r}/N_Clients", fmt=PCT, border=BOX)
            put(ws, f"E{r}", f"=COUNTIFS({nm},B{r},d_converted,1)", fmt=INT, border=BOX)
            put(ws, f"F{r}", f"=IF(C{r}=0,0,E{r}/C{r})", F_BOLD, PCT, border=BOX)
            put(ws, f"G{r}", wilson(f"F{r}", f"C{r}", "-"), fmt=PCT, border=BOX)
            put(ws, f"H{r}", wilson(f"F{r}", f"C{r}", "+"), fmt=PCT, border=BOX)
            put(ws, f"I{r}", f"=F{r}/OverallRate", fmt=DEC2, border=BOX)
            put(ws, f"J{r}", f"=(N_Subscribed-E{r})/(N_Clients-C{r})", fmt=PCT, border=BOX)
            put(ws, f"K{r}", f"=F{r}-J{r}", fmt=PP, border=BOX)
            put(ws, f"L{r}", f"=(F{r}-J{r})/SQRT(OverallRate*(1-OverallRate)*(1/C{r}+1/(N_Clients-C{r})))",
                fmt=DEC2, border=BOX)
            put(ws, f"M{r}", f"=2*(1-_xlfn.NORM.S.DIST(ABS(L{r}),TRUE))", fmt=PVAL, border=BOX)
            put(ws, f"N{r}", f'=IF(M{r}<Alpha/SegmentTests,"Yes","No")', align=CENTER, border=BOX)
            if (len(blocks) % 2) == 1:
                for col in "AB":
                    ws[f"{col}{r}"].fill = FILL_BAND
            r += 1
        blocks[label] = (start, r - 1, nm, levels)
    last = r - 1
    put(ws, f"A{r + 1}", "Number of segment tests (Bonferroni divisor)", F_BOLD)
    put(ws, f"F{r + 1}", f"=COUNTA(B6:B{last})", F_BOLD, "0")
    bk.name("SegmentTests", f"Segments!$F${r + 1}")
    put(ws, f"A{r + 2}", "Check: every variable's clients sum to the total", F_BOLD)
    checks = "+".join(f"ABS(SUM(C{s}:C{e})-N_Clients)" for s, e, _, _ in blocks.values())
    put(ws, f"F{r + 2}", f'=IF({checks}=0,"Pass","Fail")', F_BOLD)
    bk.name("SegmentSumCheck", f"Segments!$F${r + 2}")
    bk.name("out_segments", f"Segments!$A$5:$N${last}")
    widths(ws, {"A": 30, "B": 16, "C": 10, "D": 10, "E": 11, "F": 11, "G": 9, "H": 9, "I": 9, "J": 12,
                "K": 12, "L": 9, "M": 10, "N": 13})
    ws.freeze_panes = "C6"
    return blocks


# ----------------------------------------------------------------------------- Statistical tests (Q2)
CONTRASTS = [
    ("Previous outcome: Success vs Not contacted", "d_prev_outcome", "Success", "Not contacted"),
    ("Previous outcome: No success vs Not contacted", "d_prev_outcome", "No success", "Not contacted"),
    ("Housing loan: no vs yes", "d_housing", "no", "yes"),
    ("Personal loan: no vs yes", "d_loan", "no", "yes"),
    ("Age: 60+ vs 30-59", "d_life_stage", "60+", "30-59"),
    ("Age: 18-29 vs 30-59", "d_life_stage", "18-29", "30-59"),
    ("Balance: 1,000-4,999 vs 0-999", "d_balance_band", "1,000-4,999", "0-999"),
    ("Balance: Negative vs 0-999", "d_balance_band", "Negative", "0-999"),
    ("Credit default: no vs yes", "d_default", "no", "yes"),
    ("Contact channel: cellular vs telephone", "d_contact", "cellular", "telephone"),
]


def build_tests(bk: Book, blocks):
    ws = bk.ws["Statistical Tests"]
    title(ws, "Q2 Statistical tests",
          "Is each variable associated with subscription, how large is the effect, and does it survive a check "
          "for campaign timing?",
          "With 45,211 rows almost any difference is 'significant'; read effect sizes (Cramér's V, percentage-point "
          "gaps, odds ratios) and intervals, not only p-values. Rows are not proven independent (no client ID).")
    put(ws, "A5", "A. Chi-square test of independence (variable × subscribed)", F_H2)
    hdr = ["Variable", "Levels", "Chi-square", "df", "p-value", "Cramér's V", "Smallest expected count",
           "Expected counts ≥ 5?", "Effect size (rule of thumb)"]
    header_row(ws, 6, 1, hdr, height=40)
    r = 7
    for label, (s, e, _, levels) in blocks.items():
        cn, en = f"Segments!$C${s}:$C${e}", f"Segments!$E${s}:$E${e}"
        put(ws, f"A{r}", label, F_BOLD, border=BOX)
        put(ws, f"B{r}", f"=ROWS({cn})", fmt="0", border=BOX)
        put(ws, f"C{r}", f"=SUMPRODUCT(({en}-{cn}*OverallRate)^2/({cn}*OverallRate))"
                         f"+SUMPRODUCT((({cn}-{en})-{cn}*(1-OverallRate))^2/({cn}*(1-OverallRate)))",
            fmt="#,##0.0", border=BOX)
        put(ws, f"D{r}", f"=B{r}-1", fmt="0", border=BOX)
        put(ws, f"E{r}", f"=_xlfn.CHISQ.DIST.RT(C{r},D{r})", fmt=PVAL, border=BOX)
        put(ws, f"F{r}", f"=SQRT(C{r}/N_Clients)", F_BOLD, DEC3, border=BOX)
        put(ws, f"G{r}", f"=MIN({cn})*MIN(OverallRate,1-OverallRate)", fmt="#,##0.0", border=BOX)
        put(ws, f"H{r}", f'=IF(G{r}>=5,"Yes","Check")', align=CENTER, border=BOX)
        put(ws, f"I{r}", f'=IF(F{r}<0.1,"Negligible",IF(F{r}<0.3,"Small",IF(F{r}<0.5,"Medium","Large")))',
            align=CENTER, border=BOX)
        r += 1
    chi_last = r - 1
    bk.name("out_chi_square", f"'Statistical Tests'!$A$6:$I${chi_last}")
    put(ws, f"A{r}", "Cramér's V thresholds 0.1 / 0.3 / 0.5 are a conventional rule of thumb for a 2-column table.", F_NOTE)

    # B. pairwise
    r += 2
    put(ws, f"A{r}", "B. Two-proportion comparisons (group A vs group B)", F_H2)
    r += 1
    hdr = ["Comparison", "Clients A", "Subscribed A", "Rate A", "Clients B", "Subscribed B", "Rate B",
           "Difference A - B (pp)", "CI low (pp)", "CI high (pp)", "z", "p-value", "Rate ratio A/B"]
    header_row(ws, r, 1, hdr, height=40)
    pw_head = r
    pair_rows = {}
    for lab, nm, a, b in CONTRASTS:
        r += 1
        pair_rows[lab] = r
        put(ws, f"A{r}", lab, F_BOLD, border=BOX)
        put(ws, f"B{r}", f'=COUNTIFS({nm},"{a}")', fmt=INT, border=BOX)
        put(ws, f"C{r}", f'=COUNTIFS({nm},"{a}",d_converted,1)', fmt=INT, border=BOX)
        put(ws, f"D{r}", f"=C{r}/B{r}", fmt=PCT, border=BOX)
        put(ws, f"E{r}", f'=COUNTIFS({nm},"{b}")', fmt=INT, border=BOX)
        put(ws, f"F{r}", f'=COUNTIFS({nm},"{b}",d_converted,1)', fmt=INT, border=BOX)
        put(ws, f"G{r}", f"=F{r}/E{r}", fmt=PCT, border=BOX)
        put(ws, f"H{r}", f"=D{r}-G{r}", F_BOLD, PP, border=BOX)
        se = f"SQRT(D{r}*(1-D{r})/B{r}+G{r}*(1-G{r})/E{r})"
        put(ws, f"I{r}", f"=H{r}-Zcrit*{se}", fmt=PP, border=BOX)
        put(ws, f"J{r}", f"=H{r}+Zcrit*{se}", fmt=PP, border=BOX)
        pooled = f"((C{r}+F{r})/(B{r}+E{r}))"
        put(ws, f"K{r}", f"=H{r}/SQRT({pooled}*(1-{pooled})*(1/B{r}+1/E{r}))", fmt=DEC2, border=BOX)
        put(ws, f"L{r}", f"=2*(1-_xlfn.NORM.S.DIST(ABS(K{r}),TRUE))", fmt=PVAL, border=BOX)
        put(ws, f"M{r}", f"=D{r}/G{r}", fmt=DEC2, border=BOX)
    bk.name("out_pairwise_tests", f"'Statistical Tests'!$A${pw_head}:$M${r}")
    r += 1
    put(ws, f"A{r}", "Difference CI: Wald interval with unpooled standard error; z-test uses the pooled proportion. "
                     "Contact channel is chosen by the bank and is mixed with campaign timing.", F_NOTE)

    # C. stratified by inferred year
    r += 2
    put(ws, f"A{r}", "C. Confounding check: the same comparisons within each inferred year", F_H2)
    r += 1
    put(ws, f"A{r}", "Conversion rose from 2008 to 2010 while the client mix changed. The Mantel-Haenszel odds ratio "
                     "pools the within-year comparisons, removing differences that are only due to timing.", F_NOTE)
    r += 1
    hdr = ["Comparison", "Inferred year", "Clients A", "Subscribed A", "Clients B", "Subscribed B", "Rate A",
           "Rate B", "Difference (pp)", "Odds ratio", "a·d / n", "b·c / n"]
    header_row(ws, r, 1, hdr, height=40)
    st_head = r
    mh_rows = {}
    for lab, nm, a, b in CONTRASTS:
        rows_here = []
        for yr in (2008, 2009, 2010):
            r += 1
            rows_here.append(r)
            put(ws, f"A{r}", lab, border=BOX)
            put(ws, f"B{r}", yr, F_BOLD, "0", border=BOX)
            put(ws, f"C{r}", f'=COUNTIFS({nm},"{a}",d_inferred_year,B{r})', fmt=INT, border=BOX)
            put(ws, f"D{r}", f'=COUNTIFS({nm},"{a}",d_inferred_year,B{r},d_converted,1)', fmt=INT, border=BOX)
            put(ws, f"E{r}", f'=COUNTIFS({nm},"{b}",d_inferred_year,B{r})', fmt=INT, border=BOX)
            put(ws, f"F{r}", f'=COUNTIFS({nm},"{b}",d_inferred_year,B{r},d_converted,1)', fmt=INT, border=BOX)
            put(ws, f"G{r}", f'=IF(C{r}=0,"n/a",D{r}/C{r})', fmt=PCT, border=BOX)
            put(ws, f"H{r}", f'=IF(E{r}=0,"n/a",F{r}/E{r})', fmt=PCT, border=BOX)
            put(ws, f"I{r}", f'=IF(OR(C{r}=0,E{r}=0),"n/a",G{r}-H{r})', fmt=PP, border=BOX)
            put(ws, f"J{r}", f'=IF((C{r}-D{r})*F{r}=0,"n/a",D{r}*(E{r}-F{r})/((C{r}-D{r})*F{r}))', fmt=DEC2, border=BOX)
            put(ws, f"K{r}", f"=IF(C{r}+E{r}=0,0,D{r}*(E{r}-F{r})/(C{r}+E{r}))", fmt=DEC2, border=BOX)
            put(ws, f"L{r}", f"=IF(C{r}+E{r}=0,0,(C{r}-D{r})*F{r}/(C{r}+E{r}))", fmt=DEC2, border=BOX)
        mh_rows[lab] = rows_here
    bk.name("out_stratified_by_year", f"'Statistical Tests'!$A${st_head}:$L${r}")

    r += 2
    put(ws, f"A{r}", "D. Crude vs year-adjusted (Mantel-Haenszel) odds ratios", F_H2)
    r += 1
    hdr = ["Comparison", "Crude odds ratio", "Year-adjusted odds ratio (MH)", "Change after adjustment",
           "Rate gap 2008 (pp)", "Rate gap 2009 (pp)", "Rate gap 2010 (pp)", "Same direction every year?"]
    header_row(ws, r, 1, hdr, height=40)
    mh_head = r
    for lab, nm, a, b in CONTRASTS:
        r += 1
        pr = pair_rows[lab]
        y0, y1, y2 = mh_rows[lab]
        put(ws, f"A{r}", lab, F_BOLD, border=BOX)
        put(ws, f"B{r}", f"=(C{pr}*(E{pr}-F{pr}))/((B{pr}-C{pr})*F{pr})", fmt=DEC2, border=BOX)
        put(ws, f"C{r}", f"=SUM(K{y0}:K{y2})/SUM(L{y0}:L{y2})", F_BOLD, DEC2, border=BOX)
        put(ws, f"D{r}", f"=C{r}/B{r}-1", fmt='+0%;-0%;0%', border=BOX)
        for col, yr_row in zip("EFG", (y0, y1, y2)):
            put(ws, f"{col}{r}", f"=I{yr_row}", fmt=PP, border=BOX)
        put(ws, f"H{r}", f'=IF(COUNT(E{r}:G{r})<3,"n/a",IF(OR(AND(E{r}>0,F{r}>0,G{r}>0),AND(E{r}<0,F{r}<0,G{r}<0)),"Yes","No"))',
            align=CENTER, border=BOX)
        if lab.startswith("Previous outcome: Success"):
            bk.name("MH_PrevSuccess", f"'Statistical Tests'!$C${r}")
        if lab.startswith("Housing"):
            bk.name("MH_Housing", f"'Statistical Tests'!$C${r}")
    bk.name("out_mantel_haenszel", f"'Statistical Tests'!$A${mh_head}:$H${r}")
    widths(ws, {"A": 44, "B": 13, "C": 13, "D": 13, "E": 13, "F": 13, "G": 13, "H": 14, "I": 14, "J": 12,
                "K": 11, "L": 11, "M": 11})


# ----------------------------------------------------------------------------- Timing
def build_timing(bk: Book, periods):
    ws = bk.ws["Timing"]
    title(ws, "Campaign timing: volume and conversion over time",
          "Context for Q2-Q4: the file has no year column; the year is inferred from the month sequence in the "
          "date-ordered file (May 2008 - Nov 2010).",
          "Inference check (prepare_data.py): months never decrease within a year, days never decrease within a month, "
          "all dates are valid, and 99.9 % of inferred dates fall on a weekday.")
    header_row(ws, 5, 1, ["Inferred year", "Clients", "Share of clients", "Subscribed", "Conversion rate",
                          "CI low", "CI high", "Recorded calls", "Calls per client", "Success rate per call",
                          "Previous-campaign successes (clients)"], height=44)
    for i, yr in enumerate((2008, 2009, 2010)):
        r = 6 + i
        put(ws, f"A{r}", yr, F_BOLD, "0", border=BOX)
        put(ws, f"B{r}", f"=COUNTIFS(d_inferred_year,A{r})", fmt=INT, border=BOX)
        put(ws, f"C{r}", f"=B{r}/N_Clients", fmt=PCT, border=BOX)
        put(ws, f"D{r}", f"=COUNTIFS(d_inferred_year,A{r},d_converted,1)", fmt=INT, border=BOX)
        put(ws, f"E{r}", f"=D{r}/B{r}", F_BOLD, PCT, border=BOX)
        put(ws, f"F{r}", wilson(f"E{r}", f"B{r}", "-"), fmt=PCT, border=BOX)
        put(ws, f"G{r}", wilson(f"E{r}", f"B{r}", "+"), fmt=PCT, border=BOX)
        put(ws, f"H{r}", f"=SUMIFS(d_campaign,d_inferred_year,A{r})", fmt=INT, border=BOX)
        put(ws, f"I{r}", f"=H{r}/B{r}", fmt=DEC2, border=BOX)
        put(ws, f"J{r}", f"=D{r}/H{r}", fmt=PCT2, border=BOX)
        put(ws, f"K{r}", f'=COUNTIFS(d_inferred_year,A{r},d_prev_outcome,"Success")', fmt=INT, border=BOX)
        bk.name(f"Rate{yr}", f"Timing!$E${r}")
    bk.name("out_timing_year", "Timing!$A$5:$K$8")

    put(ws, "A10", "Year-month detail (30 months with calls; no calls are recorded for Sep 2008)", F_H2)
    header_row(ws, 11, 1, ["Period", "Inferred year", "Month", "Clients", "Subscribed", "Conversion rate",
                           "Calls per client", "ln(clients)"], height=30)
    r = 11
    for yr, mon in periods:
        r += 1
        put(ws, f"A{r}", f'=B{r}&"-"&TEXT(MATCH(C{r},{{"jan","feb","mar","apr","may","jun","jul","aug","sep","oct","nov","dec"}},0),"00")',
            F_BOLD, border=BOX)
        put(ws, f"B{r}", yr, fmt="0", border=BOX)
        put(ws, f"C{r}", mon, border=BOX)
        put(ws, f"D{r}", f"=COUNTIFS(d_inferred_year,B{r},d_month,C{r})", fmt=INT, border=BOX)
        put(ws, f"E{r}", f"=COUNTIFS(d_inferred_year,B{r},d_month,C{r},d_converted,1)", fmt=INT, border=BOX)
        put(ws, f"F{r}", f"=E{r}/D{r}", F_BOLD, PCT, border=BOX)
        put(ws, f"G{r}", f"=SUMIFS(d_campaign,d_inferred_year,B{r},d_month,C{r})/D{r}", fmt=DEC2, border=BOX)
        put(ws, f"H{r}", f"=LN(D{r})", fmt=DEC2, border=BOX)
    last = r
    bk.name("out_timing_year_month", f"Timing!$A$11:$H${last}")
    put(ws, "J11", "Volume vs conversion", F_H2)
    put(ws, "J12", "Correlation: clients vs conversion rate (30 months)", F_BOLD)
    put(ws, "N12", f"=CORREL(D12:D{last},F12:F{last})", F_BOLD, DEC2)
    put(ws, "J13", "Correlation: ln(clients) vs conversion rate", F_BOLD)
    put(ws, "N13", f"=CORREL(H12:H{last},F12:F{last})", F_BOLD, DEC2)
    put(ws, "J14", "Months with fewer calls converted better: a sign that list selection, campaign design or the "
                   "economic climate changed over time. The data cannot separate these explanations.", F_NOTE)
    bk.name("CorrVolumeRate", "Timing!$N$12")
    bk.name("CorrLogVolumeRate", "Timing!$N$13")
    widths(ws, {"A": 12, "B": 11, "C": 11, "D": 11, "E": 12, "F": 12, "G": 12, "H": 12, "I": 11, "J": 12, "K": 16})
    return last


# ----------------------------------------------------------------------------- Targeting (Q3)
def gains_table(ws, bk, top, heading, cells, r0, r1, rt, score_col, rank_col, n_col, s_col, prefix):
    """Cumulative gains table: cells sorted by a score column, evaluated on separate (test) columns.
    Returns (first data row incl. the rank-0 row, last row)."""
    put(ws, f"A{top - 1}", heading, F_H2)
    hdr = ["Rank", "Cell key", "Score (conversion on scoring rows)", "Evaluation clients", "Evaluation subscribed",
           "Cumulative evaluation clients", "Cumulative share of clients", "Cumulative share of subscriptions",
           "Evaluation conversion", "Cumulative lift", "Cumulative share of non-subscribers", "AUC (trapezoid)",
           "Expected value per client (€)", "Decision", "Random-calling baseline"]
    header_row(ws, top, 1, hdr, height=54)
    gz = top + 1  # rank 0 row
    put(ws, f"A{gz}", 0, F_BOLD, "0", border=BOX)
    put(ws, f"B{gz}", "(start)", border=BOX)
    for col in "CDEFGHIJKLM":
        put(ws, f"{col}{gz}", 0, fmt=PCT if col in "GHK" else None, border=BOX)
    put(ws, f"O{gz}", f"=G{gz}", fmt=PCT, border=BOX)
    for k in range(1, len(cells) + 1):
        r = gz + k
        m = f"MATCH($A{r},${rank_col}${r0}:${rank_col}${r1},0)"
        put(ws, f"A{r}", k, F_BOLD, "0", border=BOX)
        put(ws, f"B{r}", f"=INDEX($E${r0}:$E${r1},{m})", border=BOX)
        put(ws, f"C{r}", f"=INDEX(${score_col}${r0}:${score_col}${r1},{m})", fmt=PCT, border=BOX)
        put(ws, f"D{r}", f"=INDEX(${n_col}${r0}:${n_col}${r1},{m})", fmt=INT, border=BOX)
        put(ws, f"E{r}", f"=INDEX(${s_col}${r0}:${s_col}${r1},{m})", fmt=INT, border=BOX)
        put(ws, f"F{r}", f"=F{r - 1}+D{r}", fmt=INT, border=BOX)
        put(ws, f"G{r}", f"=F{r}/${n_col}${rt}", fmt=PCT, border=BOX)
        put(ws, f"H{r}", f"=SUM($E${gz}:E{r})/${s_col}${rt}", F_BOLD, PCT, border=BOX)
        put(ws, f"I{r}", f"=IF(D{r}=0,0,E{r}/D{r})", fmt=PCT, border=BOX)
        put(ws, f"J{r}", f"=IF(G{r}=0,0,H{r}/G{r})", fmt=DEC2, border=BOX)
        put(ws, f"K{r}", f"=(F{r}-SUM($E${gz}:E{r}))/(${n_col}${rt}-${s_col}${rt})", fmt=PCT, border=BOX)
        put(ws, f"L{r}", f"=(K{r}-K{r - 1})*(H{r}+H{r - 1})/2", fmt="0.0000", border=BOX)
        put(ws, f"M{r}", f"=INDEX($V${r0}:$V${r1},{m})", fmt=EUR2, border=BOX)
        put(ws, f"N{r}", f"=INDEX($X${r0}:$X${r1},{m})", align=CENTER, border=BOX)
        put(ws, f"O{r}", f"=G{r}", fmt=PCT, border=BOX)
    g1 = gz + len(cells)
    bk.name(f"out_gains_{prefix}", f"Targeting!$A${top}:$O${g1}")
    bk.name(f"g_cum_clients_{prefix}", f"Targeting!$G${gz}:$G${g1}")
    bk.name(f"g_cum_subs_{prefix}", f"Targeting!$H${gz}:$H${g1}")
    return gz, g1


def gains_at(prefix):
    cl, sb = f"g_cum_clients_{prefix}", f"g_cum_subs_{prefix}"
    pos = f"MATCH(TopShare,{cl},1)"
    return (f"=IF(TopShare>=1,1,INDEX({sb},{pos})+(TopShare-INDEX({cl},{pos}))"
            f"/(INDEX({cl},{pos}+1)-INDEX({cl},{pos}))*(INDEX({sb},{pos}+1)-INDEX({sb},{pos})))")


def build_targeting(bk: Book):
    ws = bk.ws["Targeting"]
    title(ws, "Q3 Targeting policy: expected value by client cell",
          "18 client cells = previous-campaign outcome × housing loan × age group (all known before the call). "
          "Cells are scored on the 70 % training rows and the ranking is checked on the 30 % hold-out rows.",
          "Call duration is excluded: it is only known after the call (UCI variable description). Money values use "
          "the HYPOTHETICAL active scenario on the Assumptions sheet.")
    put(ws, "A4", "Active scenario:", F_BOLD)
    put(ws, "B4", "=Scenario", F_LINK)
    put(ws, "C4", "Cost per call", F_BOLD)
    put(ws, "D4", "=CostPerCall", F_LINK, EUR2)
    put(ws, "E4", "Value per subscription", F_BOLD)
    put(ws, "F4", "=ValuePerSub", F_LINK, EUR2)
    put(ws, "G4", "Multiplier", F_BOLD)
    put(ws, "H4", "=ConvMultiplier", F_LINK, DEC2)
    put(ws, "I4", "Call cap", F_BOLD)
    put(ws, "J4", "=CallCap", F_LINK, "0")

    hdr = ["Cell #", "Previous outcome", "Housing loan", "Age group", "Cell key", "Clients", "Share of clients",
           "Subscribed", "Conversion", "CI low", "CI high", "Train clients", "Train subscribed",
           "Train conversion (score)", "Test clients", "Test subscribed", "Test conversion",
           "Calls within cap", "Subscriptions within cap", "Expected subscriptions per client",
           "Expected calls per client", "Expected value per client (€)", "Expected value per call (€)",
           "Decision", "Rank by train score", "Recorded calls (no cap)", "Train calls within cap",
           "Train subscriptions within cap", "Train expected value per client (€)", "Decision from train rows",
           "Test calls within cap", "Test subscriptions within cap",
           f"Clients {C.FIRST_YEAR}-{C.EARLY_LAST_YEAR}", f"Subscribed {C.FIRST_YEAR}-{C.EARLY_LAST_YEAR}",
           f"Conversion {C.FIRST_YEAR}-{C.EARLY_LAST_YEAR} (score)", f"Clients {C.EARLY_LAST_YEAR + 1}",
           f"Subscribed {C.EARLY_LAST_YEAR + 1}", f"Rank by {C.FIRST_YEAR}-{C.EARLY_LAST_YEAR} score",
           "Expected subscriptions given the cell's year mix", "Year-adjusted lift", "Timing check"]
    header_row(ws, 6, 1, hdr, height=66)
    r0 = 7
    cells = [(p, h, a) for p in C.PREV_OUTCOMES for h in C.HOUSING for a in [s[2] for s in C.LIFE_STAGES]]
    r1 = r0 + len(cells) - 1
    early = f'"<={C.EARLY_LAST_YEAR}"'
    late = f'">{C.EARLY_LAST_YEAR}"'
    for i, (p, h, a) in enumerate(cells):
        r = r0 + i
        put(ws, f"A{r}", i + 1, F_BOLD, "0", border=BOX)
        put(ws, f"B{r}", p, border=BOX)
        put(ws, f"C{r}", h, border=BOX)
        put(ws, f"D{r}", a, border=BOX)
        put(ws, f"E{r}", f'=B{r}&" | "&C{r}&" | "&D{r}', border=BOX)
        put(ws, f"F{r}", f"=COUNTIFS(d_target_cell,E{r})", fmt=INT, border=BOX)
        put(ws, f"G{r}", f"=F{r}/N_Clients", fmt=PCT, border=BOX)
        put(ws, f"H{r}", f"=COUNTIFS(d_target_cell,E{r},d_converted,1)", fmt=INT, border=BOX)
        put(ws, f"I{r}", f"=IF(F{r}=0,0,H{r}/F{r})", F_BOLD, PCT, border=BOX)
        put(ws, f"J{r}", wilson(f"I{r}", f"F{r}", "-"), fmt=PCT, border=BOX)
        put(ws, f"K{r}", wilson(f"I{r}", f"F{r}", "+"), fmt=PCT, border=BOX)
        put(ws, f"L{r}", f'=COUNTIFS(d_target_cell,E{r},d_split,"Train")', fmt=INT, border=BOX)
        put(ws, f"M{r}", f'=COUNTIFS(d_target_cell,E{r},d_split,"Train",d_converted,1)', fmt=INT, border=BOX)
        put(ws, f"N{r}", f"=IF(L{r}=0,0,M{r}/L{r})", fmt=PCT, border=BOX)
        put(ws, f"O{r}", f'=COUNTIFS(d_target_cell,E{r},d_split,"Test")', fmt=INT, border=BOX)
        put(ws, f"P{r}", f'=COUNTIFS(d_target_cell,E{r},d_split,"Test",d_converted,1)', fmt=INT, border=BOX)
        put(ws, f"Q{r}", f"=IF(O{r}=0,0,P{r}/O{r})", fmt=PCT, border=BOX)
        put(ws, f"R{r}", f"=SUMIFS(d_calls_within_cap,d_target_cell,E{r})", fmt=INT, border=BOX)
        put(ws, f"S{r}", f"=SUMIFS(d_converted_within_cap,d_target_cell,E{r})", fmt=INT, border=BOX)
        put(ws, f"T{r}", f"=IF(F{r}=0,0,S{r}/F{r}*ConvMultiplier)", fmt=PCT, border=BOX)
        put(ws, f"U{r}", f"=IF(F{r}=0,0,R{r}/F{r})", fmt=DEC2, border=BOX)
        put(ws, f"V{r}", f"=T{r}*ValuePerSub-U{r}*CostPerCall", F_BOLD, EUR2, border=BOX)
        put(ws, f"W{r}", f"=IF(R{r}=0,0,V{r}*F{r}/R{r})", fmt=EUR2, border=BOX)
        put(ws, f"X{r}", f'=IF(V{r}>0,"Call","Do not call")', F_BOLD, align=CENTER, border=BOX)
        put(ws, f"Y{r}", f"=RANK(N{r},$N${r0}:$N${r1},0)+COUNTIF(N${r0 - 1}:N{r - 1},N{r})", fmt="0", border=BOX)
        put(ws, f"Z{r}", f"=SUMIFS(d_campaign,d_target_cell,E{r})", fmt=INT, border=BOX)
        put(ws, f"AA{r}", f'=SUMIFS(d_calls_within_cap,d_target_cell,E{r},d_split,"Train")', fmt=INT, border=BOX)
        put(ws, f"AB{r}", f'=SUMIFS(d_converted_within_cap,d_target_cell,E{r},d_split,"Train")', fmt=INT, border=BOX)
        put(ws, f"AC{r}", f"=IF(L{r}=0,0,(AB{r}*ConvMultiplier*ValuePerSub-AA{r}*CostPerCall)/L{r})", fmt=EUR2,
            border=BOX)
        put(ws, f"AD{r}", f'=IF(AC{r}>0,"Call","Do not call")', align=CENTER, border=BOX)
        put(ws, f"AE{r}", f'=SUMIFS(d_calls_within_cap,d_target_cell,E{r},d_split,"Test")', fmt=INT, border=BOX)
        put(ws, f"AF{r}", f'=SUMIFS(d_converted_within_cap,d_target_cell,E{r},d_split,"Test")', fmt=INT, border=BOX)
        put(ws, f"AG{r}", f"=COUNTIFS(d_target_cell,E{r},d_inferred_year,{early})", fmt=INT, border=BOX)
        put(ws, f"AH{r}", f"=COUNTIFS(d_target_cell,E{r},d_inferred_year,{early},d_converted,1)", fmt=INT, border=BOX)
        put(ws, f"AI{r}", f"=IF(AG{r}=0,0,AH{r}/AG{r})", fmt=PCT, border=BOX)
        put(ws, f"AJ{r}", f"=COUNTIFS(d_target_cell,E{r},d_inferred_year,{late})", fmt=INT, border=BOX)
        put(ws, f"AK{r}", f"=COUNTIFS(d_target_cell,E{r},d_inferred_year,{late},d_converted,1)", fmt=INT, border=BOX)
        put(ws, f"AL{r}", f"=RANK(AI{r},$AI${r0}:$AI${r1},0)+COUNTIF(AI${r0 - 1}:AI{r - 1},AI{r})", fmt="0",
            border=BOX)
        put(ws, f"AM{r}", "=" + "+".join(f"COUNTIFS(d_target_cell,E{r},d_inferred_year,{y})*Rate{y}"
                                         for y in (2008, 2009, 2010)), fmt=DEC1, border=BOX)
        put(ws, f"AN{r}", f"=IF(AM{r}=0,0,H{r}/AM{r})", F_BOLD, DEC2, border=BOX)
        put(ws, f"AO{r}", f'=IF(OR(AND(X{r}="Call",AN{r}<1),AND(X{r}="Do not call",AN{r}>1)),'
                          f'"Timing-sensitive","Consistent")', align=CENTER, border=BOX)
    rt = r1 + 1
    put(ws, f"A{rt}", "Total", F_BOLD, border=BOX)
    for col in ["F", "G", "H", "L", "M", "O", "P", "R", "S", "Z", "AA", "AB", "AE", "AF", "AG", "AH", "AJ", "AK"]:
        put(ws, f"{col}{rt}", f"=SUM({col}{r0}:{col}{r1})", F_BOLD, PCT if col == "G" else INT, border=BOX)
    put(ws, f"I{rt}", f"=H{rt}/F{rt}", F_BOLD, PCT, border=BOX)
    put(ws, f"N{rt}", f"=M{rt}/L{rt}", F_BOLD, PCT, border=BOX)
    put(ws, f"Q{rt}", f"=P{rt}/O{rt}", F_BOLD, PCT, border=BOX)
    put(ws, f"AI{rt}", f"=AH{rt}/AG{rt}", F_BOLD, PCT, border=BOX)
    bk.name("TargetCellsTotal", f"Targeting!$F${rt}")
    bk.name("out_targeting_cells", f"Targeting!$A$6:$AO${r1}")
    rng = lambda col: f"Targeting!${col}${r0}:${col}${r1}"  # noqa: E731
    for nm, col in [("t_clients", "F"), ("t_subs_all", "H"), ("t_calls_cap", "R"), ("t_subs_cap", "S"),
                    ("t_ev_client", "V"), ("t_decision", "X"), ("t_calls_all", "Z"), ("t_decision_train", "AD"),
                    ("t_timing_check", "AO")]:
        bk.name(nm, rng(col))

    # gains on the hold-out (cells sorted by training score)
    g0 = rt + 3
    gz, g1 = gains_table(ws, bk, g0, "A. Cumulative gains on the 30 % hold-out rows (cells sorted by training score)",
                         cells, r0, r1, rt, "N", "Y", "O", "P", "holdout")
    # summary of gains
    s0 = g1 + 2
    put(ws, f"A{s0}", "Ranking quality on the hold-out", F_H2)
    put(ws, f"A{s0 + 1}", "AUC of the cell ranking (0.5 = random, 1 = perfect)", F_BOLD)
    put(ws, f"F{s0 + 1}", f"=SUM(L{gz + 1}:L{g1})", F_BOLD, DEC3, FILL_KEY)
    bk.name("HoldoutAUC", f"Targeting!$F${s0 + 1}")
    put(ws, f"A{s0 + 2}", "Share of clients called (from Assumptions)", F_BOLD)
    put(ws, f"F{s0 + 2}", "=TopShare", F_LINK, PCT)
    put(ws, f"A{s0 + 3}", "Share of hold-out subscriptions captured (linear within a cell)", F_BOLD)
    put(ws, f"F{s0 + 3}", gains_at("holdout"), F_BOLD, PCT, FILL_KEY)
    bk.name("GainsAtTopShare", f"Targeting!$F${s0 + 3}")
    put(ws, f"A{s0 + 4}", "Lift at that share (captured ÷ called)", F_BOLD)
    put(ws, f"F{s0 + 4}", "=GainsAtTopShare/TopShare", F_BOLD, DEC2)
    bk.name("LiftAtTopShare", f"Targeting!$F${s0 + 4}")
    bk.name("out_gains_summary", f"Targeting!$A${s0 + 1}:$F${s0 + 4}")

    # temporal robustness: score on 2008-2009, evaluate on 2010
    t0 = s0 + 8
    tz, t1 = gains_table(ws, bk, t0, f"B. Robustness over time: cells scored on {C.FIRST_YEAR}-{C.EARLY_LAST_YEAR} rows, "
                                     f"evaluated on {C.EARLY_LAST_YEAR + 1} rows (inferred year)",
                         cells, r0, r1, rt, "AI", "AL", "AJ", "AK", "temporal")
    u0 = t1 + 2
    put(ws, f"A{u0}", "Ranking quality in the later period", F_H2)
    put(ws, f"A{u0 + 1}", f"AUC of the cell ranking on {C.EARLY_LAST_YEAR + 1} rows", F_BOLD)
    put(ws, f"F{u0 + 1}", f"=SUM(L{tz + 1}:L{t1})", F_BOLD, DEC3, FILL_KEY)
    bk.name("TemporalAUC", f"Targeting!$F${u0 + 1}")
    put(ws, f"A{u0 + 2}", f"Share of {C.EARLY_LAST_YEAR + 1} subscriptions captured by the top X % (Assumptions)", F_BOLD)
    put(ws, f"F{u0 + 2}", gains_at("temporal"), F_BOLD, PCT, FILL_KEY)
    bk.name("TemporalGainsAtTopShare", f"Targeting!$F${u0 + 2}")
    put(ws, f"A{u0 + 3}", f"Conversion in {C.EARLY_LAST_YEAR + 1} vs {C.FIRST_YEAR}-{C.EARLY_LAST_YEAR}", F_BOLD)
    put(ws, f"F{u0 + 3}", f'=TEXT(AK{rt}/AJ{rt},"0.0%")&" vs "&TEXT(AI{rt},"0.0%")', F_BOLD)
    put(ws, f"A{u0 + 4}", "The level of conversion changed strongly between periods, but the ORDER of the cells is what "
                          "targeting needs. Read the AUC, not the absolute rates.", F_NOTE)
    bk.name("out_gains_temporal_summary", f"Targeting!$A${u0 + 1}:$F${u0 + 3}")

    # policy comparison (all clients)
    p0 = u0 + 8
    put(ws, f"A{p0 - 1}", "C. Policy comparison on all 45,211 clients (active scenario; expected subscriptions = "
                          "observed × multiplier)", F_H2)
    hdr = ["Policy", "Clients called", "Share of clients", "Calls", "Share of recorded calls",
           "Expected subscriptions", "Share of subscriptions", "Calls per subscription", "Net value (€)",
           "Net value per 1,000 listed clients (€)"]
    header_row(ws, p0, 1, hdr, height=44)
    pols = [
        ("A. Call everyone, no cap", "=N_Clients", "=TotalCalls", "=N_Subscribed*ConvMultiplier"),
        ("B. Call everyone, with cap", "=N_Clients", "=CappedCalls", "=CappedSubs*ConvMultiplier"),
        ("C. Targeted cells, with cap",
         '=SUMIFS(t_clients,t_decision,"Call")', '=SUMIFS(t_calls_cap,t_decision,"Call")',
         '=SUMIFS(t_subs_cap,t_decision,"Call")*ConvMultiplier'),
    ]
    for i, (lab, cl, calls, subs) in enumerate(pols):
        r = p0 + 1 + i
        put(ws, f"A{r}", lab, F_BOLD, border=BOX)
        put(ws, f"B{r}", cl, fmt=INT, border=BOX)
        put(ws, f"C{r}", f"=B{r}/N_Clients", fmt=PCT, border=BOX)
        put(ws, f"D{r}", calls, fmt=INT, border=BOX)
        put(ws, f"E{r}", f"=D{r}/TotalCalls", fmt=PCT, border=BOX)
        put(ws, f"F{r}", subs, fmt=INT, border=BOX)
        put(ws, f"G{r}", f"=F{r}/(N_Subscribed*ConvMultiplier)", fmt=PCT, border=BOX)
        put(ws, f"H{r}", f"=IF(F{r}=0,0,D{r}/F{r})", fmt=DEC1, border=BOX)
        put(ws, f"I{r}", f"=F{r}*ValuePerSub-D{r}*CostPerCall", F_BOLD, EUR_SIGNED, border=BOX)
        put(ws, f"J{r}", f"=I{r}/N_Clients*1000", F_BOLD, EUR_SIGNED, border=BOX)
        bk.name(f"NetValue1000_{'ABC'[i]}", f"Targeting!$J${r}")
        bk.name(f"Policy{'ABC'[i]}_SubsShare", f"Targeting!$G${r}")
        bk.name(f"Policy{'ABC'[i]}_ClientsShare", f"Targeting!$C${r}")
        bk.name(f"Policy{'ABC'[i]}_CallsShare", f"Targeting!$E${r}")
        bk.name(f"Policy{'ABC'[i]}_CallsPerSub", f"Targeting!$H${r}")
    bk.name("out_policy_comparison", f"Targeting!$A${p0}:$J${p0 + 3}")
    put(ws, f"A{p0 + 4}", "Cells to call (count)", F_BOLD)
    put(ws, f"F{p0 + 4}", '=COUNTIF(t_decision,"Call")', F_BOLD, "0")
    bk.name("CellsToCall", f"Targeting!$F${p0 + 4}")
    put(ws, f"A{p0 + 5}", "A = call every listed client as recorded; B = call everyone but stop at the call cap; "
                          "C = call only cells with positive expected value per client, stop at the cap.", F_NOTE)
    put(ws, f"A{p0 + 6}", "Assumption: clients who would have subscribed after the cap are lost; nothing else changes. "
                          "Policy C is chosen and evaluated on the same rows (in-sample); table D repeats the test "
                          "out of sample.", F_NOTE)

    # hold-out check of the policy
    h0 = p0 + 10
    put(ws, f"A{h0 - 1}", "D. Out-of-sample check: cells chosen on the 70 % training rows, value measured on the 30 % "
                          "hold-out rows", F_H2)
    header_row(ws, h0, 1, ["Policy (hold-out rows only)", "Clients called", "Share of clients", "Calls",
                           "Expected subscriptions", "Share of subscriptions", "Net value (€)",
                           "Net value per 1,000 listed clients (€)"], height=44)
    test_n, test_s = f"$O${rt}", f"$P${rt}"
    hold = [
        ("A. Call everyone, no cap", f"={test_n}", '=SUMIFS(d_campaign,d_split,"Test")', f"={test_s}*ConvMultiplier"),
        ("C. Cells chosen on training rows, with cap", f'=SUMIFS($O${r0}:$O${r1},t_decision_train,"Call")',
         f'=SUMIFS($AE${r0}:$AE${r1},t_decision_train,"Call")',
         f'=SUMIFS($AF${r0}:$AF${r1},t_decision_train,"Call")*ConvMultiplier'),
    ]
    for i, (lab, cl, calls, subs) in enumerate(hold):
        r = h0 + 1 + i
        put(ws, f"A{r}", lab, F_BOLD, border=BOX)
        put(ws, f"B{r}", cl, fmt=INT, border=BOX)
        put(ws, f"C{r}", f"=B{r}/{test_n}", fmt=PCT, border=BOX)
        put(ws, f"D{r}", calls, fmt=INT, border=BOX)
        put(ws, f"E{r}", subs, fmt=INT, border=BOX)
        put(ws, f"F{r}", f"=E{r}/({test_s}*ConvMultiplier)", fmt=PCT, border=BOX)
        put(ws, f"G{r}", f"=E{r}*ValuePerSub-D{r}*CostPerCall", F_BOLD, EUR, border=BOX)
        put(ws, f"H{r}", f"=G{r}/{test_n}*1000", F_BOLD, EUR, border=BOX)
        bk.name(f"Holdout{'AC'[i]}_NV1000", f"Targeting!$H${r}")
        bk.name(f"Holdout{'AC'[i]}_SubsShare", f"Targeting!$F${r}")
        bk.name(f"Holdout{'AC'[i]}_ClientsShare", f"Targeting!$C${r}")
    bk.name("out_policy_holdout", f"Targeting!$A${h0}:$H${h0 + 2}")
    put(ws, f"A{h0 + 3}", "Cells where the training-row decision equals the all-row decision", F_BOLD)
    put(ws, f"F{h0 + 3}", f'=SUMPRODUCT(--(t_decision=t_decision_train))&" of "&ROWS(t_decision)', F_BOLD)
    bk.name("DecisionAgreement", f"Targeting!$F${h0 + 3}")
    put(ws, f"A{h0 + 4}", "Cells whose decision is 'Timing-sensitive' (year-adjusted lift points the other way)", F_BOLD)
    put(ws, f"F{h0 + 4}", '=COUNTIF(t_timing_check,"Timing-sensitive")', F_BOLD, "0")
    bk.name("TimingSensitiveCells", f"Targeting!$F${h0 + 4}")

    # E. ranking quality within each inferred year (AUC by the rank-sum formula)
    e0 = h0 + 9
    put(ws, f"A{e0 - 2}", "E. Ranking quality within each inferred year (hold-out rows; score = training conversion)",
        F_H2)
    put(ws, f"A{e0 - 1}", "AUC = P(a subscriber's cell scores higher than a non-subscriber's cell), ties count one half. "
                          "Within one year the campaign period is held fixed, so this is the ranking power that a "
                          "single future campaign can expect. 'All years' repeats the trapezoid AUC of table A.", F_NOTE)
    groups = [("All years", None), ("2008", 2008), ("2009", 2009), ("2010", 2010)]
    hdr = ["Cell key", "Score (training conversion)"]
    for lab, _ in groups:
        hdr += [f"{lab}: test clients", f"{lab}: test subscribed", f"{lab}: test non-subscribers",
                f"{lab}: non-subscribers in lower-scored cells", f"{lab}: non-subscribers in equally scored cells"]
    header_row(ws, e0, 1, hdr, height=66)
    q0, q1 = e0 + 1, e0 + len(cells)
    for i in range(len(cells)):
        r = q0 + i
        src = r0 + i
        put(ws, f"A{r}", f"=E{src}", border=BOX)
        put(ws, f"B{r}", f"=N{src}", fmt=PCT2, border=BOX)
        for j, (lab, yr) in enumerate(groups):
            cs = [get_column_letter(3 + 5 * j + x) for x in range(5)]
            yc = "" if yr is None else f",d_inferred_year,{yr}"
            put(ws, f"{cs[0]}{r}", f'=COUNTIFS(d_target_cell,$A{r},d_split,"Test"{yc})', fmt=INT, border=BOX)
            put(ws, f"{cs[1]}{r}", f'=COUNTIFS(d_target_cell,$A{r},d_split,"Test",d_converted,1{yc})', fmt=INT,
                border=BOX)
            put(ws, f"{cs[2]}{r}", f"={cs[0]}{r}-{cs[1]}{r}", fmt=INT, border=BOX)
            put(ws, f"{cs[3]}{r}", f'=SUMIFS({cs[2]}${q0}:{cs[2]}${q1},$B${q0}:$B${q1},"<"&$B{r})', fmt=INT, border=BOX)
            put(ws, f"{cs[4]}{r}", f"=SUMIFS({cs[2]}${q0}:{cs[2]}${q1},$B${q0}:$B${q1},$B{r})", fmt=INT, border=BOX)
    ra = q1 + 1
    put(ws, f"A{ra}", "AUC (rank-sum formula)", F_BOLD, border=BOX)
    for j, (lab, yr) in enumerate(groups):
        cs = [get_column_letter(3 + 5 * j + x) for x in range(5)]
        rng_ = lambda c: f"{c}{q0}:{c}{q1}"  # noqa: E731
        put(ws, f"{cs[0]}{ra}",
            f"=SUMPRODUCT({rng_(cs[1])},{rng_(cs[3])}+0.5*{rng_(cs[4])})/(SUM({rng_(cs[1])})*SUM({rng_(cs[2])}))",
            F_BOLD, DEC3, FILL_KEY, border=BOX)
        bk.name("AUC_RankSum_All" if yr is None else f"WithinYearAUC{yr}", f"Targeting!${cs[0]}${ra}")
    bk.name("out_within_year_auc", f"Targeting!$A${e0}:${get_column_letter(2 + 5 * len(groups))}${ra}")
    widths(ws, {"A": 34, "B": 40, "C": 16, "D": 11, "E": 34, "F": 11, "G": 11, "H": 11, "I": 11, "J": 11,
                "K": 11, "L": 11, "M": 11, "N": 13, "O": 11, "P": 11, "Q": 11, "R": 11, "S": 13, "T": 13,
                "U": 11, "V": 13, "W": 13, "X": 11, "Y": 9, "Z": 11, "AA": 11, "AB": 12, "AC": 12, "AD": 11,
                "AE": 11, "AF": 12, "AG": 11, "AH": 11, "AI": 12, "AJ": 11, "AK": 11, "AL": 11, "AM": 13,
                "AN": 11, "AO": 16})
    ws.freeze_panes = "F7"
    return {"r0": r0, "r1": r1, "gz": gz, "g1": g1, "tz": tz, "t1": t1, "p0": p0}


# ----------------------------------------------------------------------------- Sensitivity (Q4)
def build_sensitivity(bk: Book):
    ws = bk.ws["Sensitivity"]
    title(ws, "Q4 Sensitivity: how robust is the policy to the money assumptions?",
          "All grids are live formulas (no Data Table feature). They use the call cap and, unless stated, the "
          "conversion multiplier of the active scenario.",
          "Net value = expected subscriptions × value - calls × cost, per 1,000 clients on the list (HYPOTHETICAL).")
    ev = lambda c, v, m: f"(t_subs_cap*{m}*{v}-t_calls_cap*{c})"  # noqa: E731

    put(ws, "A5", "A. Scenario comparison", F_H2)
    header_row(ws, 6, 1, ["Measure", "Base", "Optimistic", "Pessimistic"], height=24)
    labels = ["Cost per call (€)", "Value per subscription (€)", "Conversion multiplier",
              "Break-even success rate per call", "Suggested call cap: whole list",
              "Suggested call cap: targeted list", "Cautious call cap: targeted list", "Cells worth calling (of 18)",
              "Share of clients called (policy C)", "Share of subscriptions kept (policy C)",
              "Net value per 1,000 clients: call everyone, no cap (€)",
              "Net value per 1,000 clients: policy C (€)", "Value added by policy C per 1,000 clients (€)"]
    fmts = [EUR2, EUR2, DEC2, PCT2, "0", "0", "0", "0", PCT, PCT, EUR, EUR, EUR]
    n_rows = len(labels)
    # helper block G (targeted-list success rate of call k per scenario) sits below the grids
    hb_head = 96  # first free rows after blocks B-F (asserted below)
    hb0, hb1 = hb_head + 1, hb_head + C.MAX_CALL_ROWS
    for i, lab in enumerate(labels):
        put(ws, f"A{7 + i}", lab, F_BOLD, border=BOX)
    for j, col in enumerate("BCD"):
        src = "CDE"[j]
        cst, val, mul = f"{col}7", f"{col}8", f"{col}9"
        rate_c = get_column_letter(2 + 4 * j + 2)
        lo_c = get_column_letter(2 + 4 * j + 3)
        f = [f"=Assumptions!{src}8", f"=Assumptions!{src}9", f"=Assumptions!{src}10",
             f"={cst}/({val}*{mul})",
             f"=IFERROR(MATCH(TRUE,INDEX(cf_rate*{mul}*{val}<{cst},0),0)-1,{C.MAX_CALL_ROWS})",
             f"=IFERROR(MATCH(TRUE,INDEX(${rate_c}${hb0}:${rate_c}${hb1}*{mul}*{val}<{cst},0),0)-1,{C.MAX_CALL_ROWS})",
             f"=IFERROR(MATCH(TRUE,INDEX(${lo_c}${hb0}:${lo_c}${hb1}*{mul}*{val}<{cst},0),0)-1,{C.MAX_CALL_ROWS})",
             f"=SUMPRODUCT(--({ev(cst, val, mul)}>0))",
             f"=SUMPRODUCT(--({ev(cst, val, mul)}>0),t_clients)/N_Clients",
             f"=SUMPRODUCT(--({ev(cst, val, mul)}>0),t_subs_cap)/N_Subscribed",
             f"=(N_Subscribed*{mul}*{val}-TotalCalls*{cst})/N_Clients*1000",
             f"=SUMPRODUCT(--({ev(cst, val, mul)}>0),{ev(cst, val, mul)})/N_Clients*1000",
             f"={col}{7 + n_rows - 2}-{col}{7 + n_rows - 3}"]
        for i, formula in enumerate(f):
            font = F_LINK if i < 3 else (F_BOLD if i >= n_rows - 2 else F_BASE)
            put(ws, f"{col}{7 + i}", formula, font, fmts[i], border=BOX)
    bk.name("out_scenarios", f"Sensitivity!$A$6:$D${6 + n_rows}")
    put(ws, f"A{7 + n_rows}", "Call caps by scenario use the call-number tables in block G (bottom of this sheet). "
                              "Policy C uses the call cap set on the Assumptions sheet in every scenario.", F_NOTE)

    # G. helper block: targeted-list success rate of call k for each scenario's targeted cells
    put(ws, f"A{hb_head - 2}", "G. Helper: success rate of call k in each scenario's targeted list", F_H2)
    put(ws, f"A{hb_head - 1}", "Targeted list = cells with positive expected value per client under that scenario "
                               "(Cell Calls sheet × Targeting sheet). Feeds the call caps in block A.", F_NOTE)
    hdr = ["Call number (k)"]
    for scen in ("Base", "Optimistic", "Pessimistic"):
        hdr += [f"{scen}: clients reaching call k", f"{scen}: subscribed on call k", f"{scen}: success rate",
                f"{scen}: CI low"]
    header_row(ws, hb_head, 1, hdr, height=54)
    for k in range(1, C.MAX_CALL_ROWS + 1):
        r = hb_head + k
        put(ws, f"A{r}", k, F_BOLD, "0", align=CENTER, border=BOX)
        for j, col in enumerate("BCD"):
            cst, val, mul = f"${col}$7", f"${col}$8", f"${col}$9"
            cs = [get_column_letter(2 + 4 * j + x) for x in range(4)]
            sel = f"--({ev(cst, val, mul)}>0)"
            put(ws, f"{cs[0]}{r}", f"=SUMPRODUCT({sel},INDEX(cc_reach,0,$A{r}))", fmt=INT, border=BOX)
            put(ws, f"{cs[1]}{r}", f"=SUMPRODUCT({sel},INDEX(cc_subs,0,$A{r}))", fmt=INT, border=BOX)
            put(ws, f"{cs[2]}{r}", f"=IF({cs[0]}{r}=0,0,{cs[1]}{r}/{cs[0]}{r})", fmt=PCT2, border=BOX)
            put(ws, f"{cs[3]}{r}", wilson(f"{cs[2]}{r}", f"{cs[0]}{r}", "-"), fmt=PCT2, border=BOX)
    bk.name("out_scenario_call_tables", f"Sensitivity!$A${hb_head}:$M${hb1}")

    def grid(top, heading, note, cell_formula, fmt, name, colour=True):
        put(ws, f"A{top}", heading, F_H2)
        put(ws, f"A{top + 1}", note, F_NOTE)
        h = top + 2
        put(ws, f"A{h}", "Cost per call (€) ↓ / Value per subscription (€) →", F_HEAD, fill=FILL_HEAD, align=CENTER, border=BOX)
        ws.row_dimensions[h].height = 30
        for j, v in enumerate(C.GRID_VALUES):
            put(ws, f"{get_column_letter(2 + j)}{h}", v, Font(name=ARIAL, size=10, bold=True, color="0000FF"),
                EUR, fill=PatternFill("solid", fgColor="DCE3EA"), align=CENTER, border=BOX)
        for i, c in enumerate(C.GRID_COSTS):
            r = h + 1 + i
            put(ws, f"A{r}", c, Font(name=ARIAL, size=10, bold=True, color="0000FF"), EUR2,
                fill=PatternFill("solid", fgColor="DCE3EA"), align=CENTER, border=BOX)
            for j in range(len(C.GRID_VALUES)):
                col = get_column_letter(2 + j)
                put(ws, f"{col}{r}", cell_formula(f"$A{r}", f"{col}${h}"), fmt=fmt, align=CENTER, border=BOX)
        last_col = get_column_letter(1 + len(C.GRID_VALUES))
        last_row = h + len(C.GRID_COSTS)
        if colour:
            ws.conditional_formatting.add(
                f"B{h + 1}:{last_col}{last_row}",
                ColorScaleRule(start_type="min", start_color="F4A582", mid_type="num", mid_value=0,
                               mid_color="FFFFFF", end_type="max", end_color="4FB3A9"))
        bk.name(name, f"Sensitivity!$A${h}:${last_col}${last_row}")
        bk.name(f"{name}_data", f"Sensitivity!$B${h + 1}:${last_col}${last_row}")
        return last_row

    r = 23
    r = grid(r, "B. Net value per 1,000 listed clients under policy C (€)",
             "Policy C calls only the cells whose expected value per client is positive, up to the call cap. "
             "Uses the active conversion multiplier.",
             lambda c, v: f"=SUMPRODUCT(--({ev(c, v, 'ConvMultiplier')}>0),{ev(c, v, 'ConvMultiplier')})/N_Clients*1000",
             EUR, "out_grid_net_value")
    r = grid(r + 2, "C. Share of the client list worth calling under policy C",
             "Share of the 45,211 clients that sit in cells with positive expected value.",
             lambda c, v: f"=SUMPRODUCT(--({ev(c, v, 'ConvMultiplier')}>0),t_clients)/N_Clients",
             "0%", "out_grid_share_called", colour=False)
    r = grid(r + 2, "D. Suggested call cap if the whole list is called",
             "Last call number whose whole-list success rate × multiplier × value still covers the cost of the call "
             "(0 = even the first call does not pay on average). Targeted-list caps are higher: see block A.",
             lambda c, v: f"=IFERROR(MATCH(TRUE,INDEX(cf_rate*ConvMultiplier*{v}<{c},0),0)-1,20)",
             "0", "out_grid_call_cap", colour=False)
    r = grid(r + 2, "E. Value added by policy C vs calling everyone with no cap (€ per 1,000 listed clients)",
             "Difference between grid B and the net value of calling every client as recorded.",
             lambda c, v: (f"=SUMPRODUCT(--({ev(c, v, 'ConvMultiplier')}>0),{ev(c, v, 'ConvMultiplier')})/N_Clients*1000"
                           f"-(N_Subscribed*ConvMultiplier*{v}-TotalCalls*{c})/N_Clients*1000"),
             EUR, "out_grid_value_added")

    r += 2
    put(ws, f"A{r}", "Grid summary", F_H2)
    summary = [
        ("Cost/value combinations in each grid", "=COUNT(out_grid_value_added_data)", "0", "GridCells"),
        ("Combinations where policy C is worth at least as much as calling everyone (grid E ≥ 0)",
         '=COUNTIF(out_grid_value_added_data,">=0")', "0", "GridCWins"),
        ("Lowest share of clients worth calling (grid C)", "=MIN(out_grid_share_called_data)", "0%", "GridShareMin"),
        ("Highest share of clients worth calling (grid C)", "=MAX(out_grid_share_called_data)", "0%", "GridShareMax"),
    ]
    for lab, f, fmt, nm in summary:
        r += 1
        put(ws, f"A{r}", lab, F_BOLD, border=BOX, align=WRAP)
        put(ws, f"B{r}", f, F_BOLD, fmt, border=BOX)
        ws.row_dimensions[r].height = 28
        bk.name(nm, f"Sensitivity!$B${r}")
    bk.name("out_grid_summary", f"Sensitivity!$A${r - len(summary) + 1}:$B${r}")

    # one-way: multiplier
    r += 3
    put(ws, f"A{r}", "F. One-way sensitivity to the conversion level (active cost and value)", F_H2)
    r += 1
    header_row(ws, r, 1, ["Conversion multiplier", "Break-even success rate per call", "Suggested call cap: whole list",
                          "Cells worth calling", "Share of clients called", "Net value per 1,000 clients: policy C (€)",
                          "Net value per 1,000 clients: call everyone (€)"], height=44)
    head = r
    for m in [0.5, 0.75, 1.0, 1.25, 1.5]:
        r += 1
        put(ws, f"A{r}", m, F_INPUT, DEC2, align=CENTER, border=BOX)
        e = ev("CostPerCall", "ValuePerSub", f"$A{r}")
        put(ws, f"B{r}", f"=CostPerCall/(ValuePerSub*$A{r})", fmt=PCT2, border=BOX)
        put(ws, f"C{r}", f"=IFERROR(MATCH(TRUE,INDEX(cf_rate*$A{r}*ValuePerSub<CostPerCall,0),0)-1,20)", fmt="0", border=BOX)
        put(ws, f"D{r}", f"=SUMPRODUCT(--({e}>0))", fmt="0", border=BOX)
        put(ws, f"E{r}", f"=SUMPRODUCT(--({e}>0),t_clients)/N_Clients", fmt=PCT, border=BOX)
        put(ws, f"F{r}", f"=SUMPRODUCT(--({e}>0),{e})/N_Clients*1000", F_BOLD, EUR, border=BOX)
        put(ws, f"G{r}", f"=(N_Subscribed*$A{r}*ValuePerSub-TotalCalls*CostPerCall)/N_Clients*1000", fmt=EUR, border=BOX)
    bk.name("out_multiplier_sensitivity", f"Sensitivity!$A${head}:$G${r}")
    assert r < hb_head - 3, "block F overlaps helper block G"
    widths(ws, {"A": 46, **{get_column_letter(2 + j): 13 for j in range(12)}})
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ----------------------------------------------------------------------------- Data Quality
def build_quality(bk: Book, audit: pd.DataFrame):
    ws = bk.ws["Data Quality"]
    title(ws, "Data quality profile, leakage check and cleaning log",
          "Live checks over the Data sheet. The cleaning log records the preparation steps in scripts/prepare_data.py.",
          "Source: UCI Bank Marketing, bank-full.csv (45,211 rows, 17 columns). 'unknown' is a recorded label, not a blank.")
    header_row(ws, 5, 1, ["Column", "Kind", "Rows", "Blank cells", "'unknown' labels", "Min", "Max", "Mean",
                          "Used for targeting?"], height=30)
    numeric = {"age", "balance", "day", "duration", "campaign", "pdays", "previous", "inferred_year", "row_id"}
    usage = {"age": "Yes (age group)", "housing": "Yes", "poutcome": "Yes (previous outcome)", "pdays": "Yes (sentinel -1)",
             "duration": "NO - known only after the call", "y": "Outcome", "month": "No (timing)",
             "day": "No (timing)", "inferred_year": "No (timing; derived)", "row_id": "Split only",
             "contact": "No (bank's channel)", "campaign": "Call-cap analysis"}
    for i, c in enumerate(DATA_COLS):
        r = 6 + i
        nm = f"d_{c}"
        put(ws, f"A{r}", c, F_BOLD, border=BOX)
        put(ws, f"B{r}", "numeric" if c in numeric else "categorical", border=BOX)
        put(ws, f"C{r}", f"=ROWS({nm})", fmt=INT, border=BOX)
        put(ws, f"D{r}", f"=COUNTBLANK({nm})", fmt=INT, border=BOX)
        put(ws, f"E{r}", f'=COUNTIF({nm},"unknown")', fmt=INT, border=BOX)
        if c in numeric:
            put(ws, f"F{r}", f"=MIN({nm})", fmt="#,##0", border=BOX)
            put(ws, f"G{r}", f"=MAX({nm})", fmt="#,##0", border=BOX)
            put(ws, f"H{r}", f"=AVERAGE({nm})", fmt="#,##0.0", border=BOX)
        else:
            for col in "FGH":
                put(ws, f"{col}{r}", "-", align=CENTER, border=BOX)
        put(ws, f"I{r}", usage.get(c, "Segment description"), border=BOX)
    last = 6 + len(DATA_COLS) - 1
    bk.name("out_dq_profile", f"'Data Quality'!$A$5:$I${last}")

    r = last + 2
    put(ws, f"A{r}", "Rule checks", F_H2)
    r += 1
    header_row(ws, r, 1, ["Check", "Result", "Expected", "Status", "Comment"], height=24)
    head = r
    checks = [
        ("Rows in Data", "=ROWS(d_row_id)", 45211, "Matches bank-names.txt and UCI page"),
        ("Subscriptions (y = yes)", '=COUNTIF(d_y,"yes")', 5289, "Matches the 5,289 successes in Moro, Laureano and Cortez (2011)"),
        ("pdays = -1 (never contacted before)", "=COUNTIF(d_pdays,-1)", 36954, "Sentinel, not a number of days"),
        ("pdays = -1 but previous > 0", '=COUNTIFS(d_pdays,-1,d_previous,">0")', 0, "Sentinel consistent with 'previous'"),
        ("pdays >= 0 but previous = 0", '=COUNTIFS(d_pdays,">=0",d_previous,0)', 0, "Sentinel consistent with 'previous'"),
        ("poutcome recorded but pdays = -1", '=COUNTIFS(d_pdays,-1,d_poutcome,"<>unknown")', 0, "Consistent"),
        ("poutcome 'unknown' but contacted before", '=COUNTIFS(d_pdays,">=0",d_poutcome,"unknown")', 5,
         "Kept; grouped as 'No success'"),
        ("duration = 0 seconds", "=COUNTIF(d_duration,0)", 3, "All three have y = no (as documented)"),
        ("duration = 0 and y = yes", '=COUNTIFS(d_duration,0,d_y,"yes")', 0, "Documented edge case holds"),
        ("Negative average balance", '=COUNTIF(d_balance,"<0")', 3766, "Plausible (overdrawn); kept"),
        ("Age outside 18-95", '=COUNTIF(d_age,"<18")+COUNTIF(d_age,">95")', 0, "Plausible adult range"),
        ("campaign < 1", '=COUNTIF(d_campaign,"<1")', 0, "Includes the last contact, so at least 1"),
        ("Rows in Train split", '=COUNTIF(d_split,"Train")', 31648, "row_id mod 10 < 7"),
        ("Every row falls in exactly one target cell", "=TargetCellsTotal", 45211, "18 cells cover the file"),
        ("Segment blocks each sum to the total", "=SegmentSumCheck", "Pass", "See Segments sheet"),
        ("Cell Calls: clients reaching call 1", "=CellCallsReach1", 45211, "Every client makes call 1"),
        ("Cell Calls: subscriptions on calls 1-20 + later", "=CellCallsSubsTotal", 5289, "Matches total subscriptions"),
    ]
    for lab, f, exp, com in checks:
        r += 1
        put(ws, f"A{r}", lab, F_BOLD, border=BOX)
        put(ws, f"B{r}", f, fmt=INT if not isinstance(exp, str) else None, border=BOX)
        put(ws, f"C{r}", exp, F_INPUT, INT if not isinstance(exp, str) else None, border=BOX)
        put(ws, f"D{r}", f'=IF(B{r}=C{r},"Pass","Review")', F_BOLD, align=CENTER, border=BOX)
        put(ws, f"E{r}", com, F_NOTE, border=BOX)
    bk.name("out_dq_checks", f"'Data Quality'!$A${head}:$E${r}")
    put(ws, f"A{r + 1}", "Checks passed", F_BOLD)
    put(ws, f"B{r + 1}", f'=COUNTIF(D{head + 1}:D{r},"Pass")&" of "&ROWS(D{head + 1}:D{r})', F_BOLD)
    bk.name("DQChecksPassed", f"'Data Quality'!$B${r + 1}")

    r += 3
    put(ws, f"A{r}", "Leakage check: conversion by call duration (why duration is excluded)", F_H2)
    r += 1
    put(ws, f"A{r}", "Duration is only known once the call has ended, and the outcome is known at the same moment "
                     "(UCI variable description). Its strong link with y cannot be used to decide whom to call.", F_NOTE)
    r += 1
    header_row(ws, r, 1, ["Duration of last call", "From (s)", "To (s)", "Clients", "Subscribed", "Conversion rate"], height=24)
    head = r
    for lab, lo, hi in [("Under 1 minute", 0, 59), ("1-3 minutes", 60, 179), ("3-5 minutes", 180, 299),
                        ("5-10 minutes", 300, 599), ("10 minutes or more", 600, 99999)]:
        r += 1
        put(ws, f"A{r}", lab, F_BOLD, border=BOX)
        put(ws, f"B{r}", lo, fmt=INT, border=BOX)
        put(ws, f"C{r}", hi, fmt=INT, border=BOX)
        put(ws, f"D{r}", f'=COUNTIFS(d_duration,">="&B{r},d_duration,"<="&C{r})', fmt=INT, border=BOX)
        put(ws, f"E{r}", f'=COUNTIFS(d_duration,">="&B{r},d_duration,"<="&C{r},d_converted,1)', fmt=INT, border=BOX)
        put(ws, f"F{r}", f"=IF(D{r}=0,0,E{r}/D{r})", F_BOLD, PCT, border=BOX)
    bk.name("out_leakage_duration", f"'Data Quality'!$A${head}:$F${r}")
    bk.name("LeakShortRate", f"'Data Quality'!$F${head + 1}")
    bk.name("LeakLongRate", f"'Data Quality'!$F${r}")

    r += 2
    put(ws, f"A{r}", "Cleaning log (scripts/prepare_data.py -> results/cleaning_audit.csv)", F_H2)
    r += 1
    header_row(ws, r, 1, ["Step", "Treatment", "Rows before", "Rows after", "Records affected"], height=24)
    for row in audit.itertuples(index=False):
        r += 1
        put(ws, f"A{r}", row.step, border=BOX, align=WRAP)
        put(ws, f"B{r}", row.treatment, border=BOX, align=WRAP)
        put(ws, f"C{r}", int(row.rows_before), fmt=INT, border=BOX)
        put(ws, f"D{r}", int(row.rows_after), fmt=INT, border=BOX)
        put(ws, f"E{r}", int(row.records_affected), fmt=INT, border=BOX)
        ws.row_dimensions[r].height = 28
    put(ws, f"A{r + 1}", "No row is removed and no source value is changed; derived fields are added. "
                         "Static values in this log come from the preparation script, not from formulas.", F_NOTE)
    widths(ws, {"A": 48, "B": 52, "C": 12, "D": 12, "E": 14, "F": 12, "G": 12, "H": 12, "I": 30})


# ----------------------------------------------------------------------------- Dashboard
def card(ws, col, row, label, formula, fmt, sub_formula):
    c1, c2 = col, get_column_letter(ws[f"{col}1"].column + 2)
    ws.merge_cells(f"{c1}{row}:{c2}{row}")
    ws.merge_cells(f"{c1}{row + 1}:{c2}{row + 1}")
    ws.merge_cells(f"{c1}{row + 2}:{c2}{row + 2}")
    put(ws, f"{c1}{row}", label, F_KPI_LABEL, fill=PatternFill("solid", fgColor=TEAL), align=CENTER)
    put(ws, f"{c1}{row + 1}", formula, F_KPI, fmt, FILL_CARD, CENTER)
    put(ws, f"{c1}{row + 2}", sub_formula, F_KPI_SUB, fill=FILL_CARD, align=CENTER)


def value_labels(fmt):
    dl = DataLabelList()
    dl.showVal = True
    dl.showSerName = False
    dl.showCatName = False
    dl.showLegendKey = False
    dl.showPercent = False
    dl.numFmt = fmt
    return dl


def euro(name):
    """Signed euro text for findings: -€2,121 / €3,459."""
    return f'IF({name}<0,"-€","€")&TEXT(ABS({name}),"#,##0")'


CHART_W, CHART_H = 12.2, 7.5   # cm; three charts per row, six columns of the dashboard grid each
CHART_ROW_PT = 15              # explicit height of the chart rows, so a 7.5 cm chart spans about 14 rows
H5_HEAD = 91                   # chart helper block (below the KPI table, outside the printed area)
H5_0 = H5_HEAD + 1             # 18 rows: expected value per client by rank, split by decision
H6_HEAD = H5_0 + 18 + 1
H6_0 = H6_HEAD + 1             # 3 rows: net value per 1,000 clients by policy, split by sign


def build_dashboard(bk: Book, t):
    ws = bk.ws["Dashboard"]
    put(ws, "A1", "Term-deposit telemarketing: whom to call and how often", F_TITLE)
    put(ws, "A2", '="UCI Bank Marketing data (bank-full.csv): "&TEXT(N_Clients,"#,##0")&" clients contacted by a Portuguese '
                  'retail bank, May 2008 - Nov 2010. Independently formulated planning scenario; money values are hypothetical."',
        F_BASE)
    put(ws, "A3", '="Active scenario: "&Scenario&"  |  cost per call €"&TEXT(CostPerCall,"0.00")&"  |  value per subscription €"'
                  '&TEXT(ValuePerSub,"0")&"  |  conversion multiplier "&TEXT(ConvMultiplier,"0.00")&"  |  call cap "&CallCap'
                  '&"  (change on the Assumptions sheet)"', F_NOTE)
    for i in range(1, 19):
        ws.column_dimensions[get_column_letter(i)].width = 10.5
    ws.row_dimensions[6].height = 34
    card(ws, "A", 5, "CONVERSION RATE", "=OverallRate", PCT,
         '=TEXT(N_Subscribed,"#,##0")&" of "&TEXT(N_Clients,"#,##0")&" clients"')
    card(ws, "D", 5, "CALLS PER SUBSCRIPTION", "=CallsPerSub", DEC1,
         '=TEXT(TotalCalls,"#,##0")&" recorded calls"')
    card(ws, "G", 5, "CELLS WORTH CALLING", "=CellsToCall", '0" of 18"',
         '=TEXT(PolicyC_ClientsShare,"0%")&" of clients hold "&TEXT(PolicyC_SubsShare,"0%")&" of subscriptions"')
    card(ws, "J", 5, "CALL CAP, TARGETED LIST", "=CautiousCapTargeted", '0" calls"',
         '="cautious; point estimate "&SuggestedCapTargeted&"; whole list "&SuggestedCap&"; in use "&CallCap')
    card(ws, "M", 5, "TOP 30% OF LIST CAPTURES", "=GainsAtTopShare", "0%",
         '="of hold-out subscriptions (AUC "&TEXT(HoldoutAUC,"0.00")&"; 2010: "&TEXT(TemporalAUC,"0.00")&")"')
    ws["M5"].value = '="TOP "&TEXT(TopShare,"0%")&" OF LIST CAPTURES"'
    card(ws, "P", 5, "NET VALUE / 1,000 CLIENTS", "=NetValue1000_C", EUR,
         '="targeted (C); call everyone: "&' + euro("NetValue1000_A"))

    put(ws, "A9", "Key findings (update automatically with the assumptions)", F_H2)
    findings = [
        '="1. "&TEXT(OverallRate,"0.0%")&" of contacted clients subscribed; the bank recorded "&TEXT(CallsPerSub,"0.0")'
        '&" calls per subscription. Conversion rose from "&TEXT(Rate2008,"0%")&" (2008) to "&TEXT(Rate2010,"0%")'
        '&" (2010) while monthly volume fell (correlation of ln(volume) and rate: "&TEXT(CorrLogVolumeRate,"0.00")&")."',
        '="2. Each extra call works less often: whole list call 1 "&TEXT(INDEX(cf_rate,1),"0.0%")&", call 4 "'
        '&TEXT(INDEX(cf_rate,4),"0.0%")&". In the targeted cells call 1 "&TEXT(INDEX(cf_rate_t,1),"0.0%")&", call 4 "'
        '&TEXT(INDEX(cf_rate_t,4),"0.0%")&": calls clear break-even ("&TEXT(BreakEvenPerCall,"0.0%")&") up to call "'
        '&SuggestedCapTargeted&" (cautious: "&CautiousCapTargeted&") vs call "&SuggestedCap&" for the whole list."',
        '="3. Clients whose previous campaign succeeded converted at "&TEXT(INDEX(Segments!$F:$F,MATCH("Success",Segments!$B:$B,0)),"0%")'
        '&" vs "&TEXT(INDEX(Segments!$F:$F,MATCH("Not contacted",Segments!$B:$B,0)),"0%")&" for clients never contacted before;'
        ' within each inferred year the odds ratio is still "&TEXT(MH_PrevSuccess,"0.0")&"."',
        '="4. Ranking 18 client cells on training rows and calling the top "&TEXT(TopShare,"0%")&" reached "'
        '&TEXT(GainsAtTopShare,"0%")&" of hold-out subscriptions (lift "&TEXT(LiftAtTopShare,"0.0")&", AUC "'
        '&TEXT(HoldoutAUC,"0.00")&"); within one year the ranking is weaker (AUC "&TEXT(WithinYearAUC2008,"0.00")'
        '&" in 2008, "&TEXT(WithinYearAUC2009,"0.00")&" in 2009, "&TEXT(WithinYearAUC2010,"0.00")&" in 2010)."',
        '="5. "&Scenario&" scenario (hypothetical): policy C calls "&TEXT(PolicyC_ClientsShare,"0%")&" of clients up to "'
        '&CallCap&" times, keeps "&TEXT(PolicyC_SubsShare,"0%")&" of subscriptions and is worth "&' + euro("NetValue1000_C") +
        '&" per 1,000 clients vs "&' + euro("NetValue1000_A") + '&" for calling everyone (hold-out rows: "&'
        + euro("HoldoutC_NV1000") + '&" vs "&' + euro("HoldoutA_NV1000") + '&")."',
        '="6. Robustness: policy C is worth at least as much as calling everyone in "&GridCWins&" of "&GridCells'
        '&" cost/value combinations on the Sensitivity sheet; the share of clients worth calling ranges from "'
        '&TEXT(GridShareMin,"0%")&" to "&TEXT(GridShareMax,"0%")&"."',
    ]
    for i, f in enumerate(findings):
        put(ws, f"A{10 + i}", f, F_BASE)
    put(ws, "A16", "Associations in observational data, not causal effects. See the report for limitations "
                   "(filtered contacts, no inbound/outbound flag, no client ID, strong change over time).", F_NOTE)

    for r in range(17, 51):  # charts are anchored at rows 18 and 34; fixed heights keep them inside the print area
        ws.row_dimensions[r].height = CHART_ROW_PT
    cf = bk.ws["Contact Frequency"]
    k_last = HZ_HEAD + 10
    # Chart 1: success rate by call number, whole list vs targeted list, vs break-even
    bar = BarChart()
    bar.type = "col"
    bar.add_data(Reference(cf, min_col=4, min_row=HZ0, max_row=k_last), titles_from_data=False)
    bar.add_data(Reference(cf, min_col=20, min_row=HZ0, max_row=k_last), titles_from_data=False)
    bar.set_categories(Reference(cf, min_col=1, min_row=HZ0, max_row=k_last))
    bar.series[0].tx = SeriesLabel(v="Whole list")
    bar.series[1].tx = SeriesLabel(v="Targeted list")
    colour_series(bar.series[0], GREY)
    colour_series(bar.series[1], NAVY)
    bar.gapWidth = 60
    line = LineChart()
    line.add_data(Reference(cf, min_col=15, min_row=HZ0, max_row=k_last), titles_from_data=False)
    line.series[0].tx = SeriesLabel(v="Break-even")
    colour_series(line.series[0], ORANGE, line=True)
    style_chart(bar, "Targeted clients stay above break-even for more calls", "Call number within the campaign",
                "Success rate of the call", "0%")
    line.x_axis.delete = False
    line.y_axis.delete = False
    bar += line
    bar.width, bar.height = CHART_W, CHART_H
    ws.add_chart(bar, "A18")

    # Chart 2: net value by call cap
    c2 = LineChart()
    n_last = NV_HEAD + 12
    c2.add_data(Reference(cf, min_col=4, min_row=NV0, max_row=n_last), titles_from_data=False)
    c2.add_data(Reference(cf, min_col=7, min_row=NV0, max_row=n_last), titles_from_data=False)
    c2.set_categories(Reference(cf, min_col=1, min_row=NV0, max_row=n_last))
    c2.series[0].tx = SeriesLabel(v="Call the whole list")
    c2.series[1].tx = SeriesLabel(v="Call the targeted list")
    colour_series(c2.series[0], GREY, line=True)
    colour_series(c2.series[1], NAVY, line=True)
    for s_ in c2.series:
        s_.marker = Marker(symbol="none")
    style_chart(c2, "Net value by call cap (€ per 1,000 listed clients)", "Call cap (maximum calls per client)",
                "€ per 1,000 clients (hypothetical)", '"€"#,##0')
    c2.y_axis.scaling.min = None
    c2.x_axis.tickLblPos = "low"
    c2.width, c2.height = CHART_W, CHART_H
    ws.add_chart(c2, "G18")

    # Chart 3: conversion by previous outcome
    sg = bk.ws["Segments"]
    s, e = t["blocks"]["Previous-campaign outcome"][:2]
    c3 = BarChart()
    c3.type = "bar"
    c3.add_data(Reference(sg, min_col=6, min_row=s, max_row=e), titles_from_data=False)
    c3.set_categories(Reference(sg, min_col=2, min_row=s, max_row=e))
    colour_series(c3.series[0], NAVY)
    c3.dataLabels = value_labels("0%")
    style_chart(c3, "Past success is the strongest client signal", None, "Conversion rate", "0%", y_max=1,
                legend=False)
    c3.width, c3.height = CHART_W, CHART_H
    ws.add_chart(c3, "M18")

    # Chart 4: gains curves
    tg = bk.ws["Targeting"]
    c4 = ScatterChart()
    c4.scatterStyle = "line"
    xs = Reference(tg, min_col=7, min_row=t["gz"], max_row=t["g1"])
    xt = Reference(tg, min_col=7, min_row=t["tz"], max_row=t["t1"])
    s1 = Series(Reference(tg, min_col=8, min_row=t["gz"], max_row=t["g1"]), xs, title="Hold-out rows (30 %)")
    s2 = Series(Reference(tg, min_col=8, min_row=t["tz"], max_row=t["t1"]), xt, title="2010 rows, scored on 2008-09")
    s3 = Series(Reference(tg, min_col=15, min_row=t["gz"], max_row=t["g1"]), xs, title="Random calling")
    for s_, colr in ((s1, NAVY), (s2, TEAL), (s3, GREY)):
        s_.marker = Marker(symbol="none")
        colour_series(s_, colr, line=True)
        c4.series.append(s_)
    style_chart(c4, "Ranking finds subscribers earlier than random calling", "Share of clients called",
                "Share of subscriptions captured", "0%", y_max=1)
    c4.x_axis.numFmt = NumFmt(formatCode="0%", sourceLinked=False)
    c4.x_axis.scaling.min, c4.x_axis.scaling.max = 0, 1
    c4.width, c4.height = CHART_W, CHART_H
    ws.add_chart(c4, "A34")

    # Chart 5: expected value per client by ranked cell
    c5 = BarChart()
    c5.add_data(Reference(ws, min_col=2, min_row=H5_0, max_row=H5_0 + 17), titles_from_data=False)
    c5.add_data(Reference(ws, min_col=3, min_row=H5_0, max_row=H5_0 + 17), titles_from_data=False)
    c5.set_categories(Reference(tg, min_col=1, min_row=t["gz"] + 1, max_row=t["g1"]))
    c5.series[0].tx = SeriesLabel(v="Call")
    c5.series[1].tx = SeriesLabel(v="Do not call")
    colour_series(c5.series[0], NAVY)
    colour_series(c5.series[1], ORANGE)
    for s_ in c5.series:
        s_.invertIfNegative = False
    c5.overlap = 100
    c5.gapWidth = 60
    style_chart(c5, "Expected value per client by cell (rank 1 = best score)", "Cell rank (Targeting sheet)",
                "€ per client (hypothetical)", '"€"#,##0')
    c5.y_axis.scaling.min = None
    c5.x_axis.tickLblPos = "low"
    c5.width, c5.height = CHART_W, CHART_H
    ws.add_chart(c5, "G34")

    # Chart 6: policy comparison
    p0 = t["p0"]
    c6 = BarChart()
    c6.type = "col"
    c6.add_data(Reference(ws, min_col=2, min_row=H6_0, max_row=H6_0 + 2), titles_from_data=False)
    c6.add_data(Reference(ws, min_col=3, min_row=H6_0, max_row=H6_0 + 2), titles_from_data=False)
    c6.set_categories(Reference(tg, min_col=1, min_row=p0 + 1, max_row=p0 + 3))
    colour_series(c6.series[0], NAVY)
    colour_series(c6.series[1], ORANGE)
    for s_ in c6.series:
        s_.invertIfNegative = False
    c6.overlap = 100
    c6.dataLabels = value_labels('"€"#,##0;-"€"#,##0;;')  # empty zero section hides the 0 of the other series
    style_chart(c6, "Net value of each policy (hypothetical €)", None, "€ per 1,000 listed clients",
                '"€"#,##0;-"€"#,##0', legend=False)
    c6.y_axis.scaling.min = None
    c6.x_axis.tickLblPos = "low"
    c6.width, c6.height = CHART_W, CHART_H
    ws.add_chart(c6, "M34")

    # KPI definitions (below the printed area)
    put(ws, "A51", "KPI definitions", F_H2)
    header_row(ws, 52, 1, ["KPI", "", "", "", "Value", "", "Definition"], height=22)
    kpis = [
        ("Clients contacted", "=N_Clients", INT, "Rows in bank-full.csv (client contacted in a campaign)"),
        ("Subscriptions", "=N_Subscribed", INT, "Rows with y = yes"),
        ("Conversion rate", "=OverallRate", PCT2, "Subscriptions ÷ clients"),
        ("Recorded calls", "=TotalCalls", INT, "Sum of campaign (calls in the current campaign, incl. last)"),
        ("Calls per subscription", "=CallsPerSub", DEC2, "Recorded calls ÷ subscriptions"),
        ("Success rate per call", "=SuccessPerCall", PCT2, "Subscriptions ÷ recorded calls"),
        ("Success rate of call 1: whole list", "=INDEX(cf_rate,1)", PCT2, "Subscribed on call 1 ÷ clients reaching call 1"),
        ("Success rate of call 4: whole list", "=INDEX(cf_rate,4)", PCT2, "Subscribed on call 4 ÷ clients reaching call 4"),
        ("Success rate of call 1: targeted list", "=INDEX(cf_rate_t,1)", PCT2, "Same, clients in cells marked 'Call'"),
        ("Success rate of call 4: targeted list", "=INDEX(cf_rate_t,4)", PCT2, "Same, clients in cells marked 'Call'"),
        ("Suggested call cap: whole list", "=SuggestedCap", "0", "Last call whose whole-list success rate clears break-even"),
        ("Suggested call cap: targeted list", "=SuggestedCapTargeted", "0", "Same rule within the targeted cells"),
        ("Cautious call cap: targeted list", "=CautiousCapTargeted", "0", "95 % lower bound clears break-even"),
        ("Call cap in use", "=CallCap", "0", "Assumptions sheet"),
        ("Share of subscriptions kept by the cap (whole list)", "=CappedSubsShare", PCT2,
         "Subscribed on or before the cap ÷ all"),
        ("Share of calls kept by the cap (whole list)", "=CappedCallsShare", PCT2, "Σ min(campaign, cap) ÷ recorded calls"),
        ("Hold-out AUC", "=HoldoutAUC", DEC3, "Area under ROC of the 18-cell ranking on test rows"),
        ("Share of hold-out subscriptions in top X%", "=GainsAtTopShare", PCT2, "Cumulative gains at TopShare"),
        ("Lift at top X%", "=LiftAtTopShare", DEC2, "Captured share ÷ called share"),
        ("AUC on 2010 rows (scored on 2008-09)", "=TemporalAUC", DEC3, "Ranking stability over time"),
        ("Within-year hold-out AUC: 2008", "=WithinYearAUC2008", DEC3, "Rank-sum AUC, test rows of 2008"),
        ("Within-year hold-out AUC: 2009", "=WithinYearAUC2009", DEC3, "Rank-sum AUC, test rows of 2009"),
        ("Within-year hold-out AUC: 2010", "=WithinYearAUC2010", DEC3, "Rank-sum AUC, test rows of 2010"),
        ("Timing-sensitive cell decisions", "=TimingSensitiveCells", "0", "Year-adjusted lift points the other way"),
        ("Net value per 1,000 clients: call everyone", "=NetValue1000_A", EUR, "Hypothetical; policy A"),
        ("Net value per 1,000 clients: call everyone with cap", "=NetValue1000_B", EUR, "Hypothetical; policy B"),
        ("Net value per 1,000 clients: targeted with cap", "=NetValue1000_C", EUR, "Hypothetical; policy C"),
        ("Hold-out net value per 1,000: call everyone", "=HoldoutA_NV1000", EUR, "Test rows only"),
        ("Hold-out net value per 1,000: cells chosen on train", "=HoldoutC_NV1000", EUR, "Test rows only"),
        ("Cells worth calling", "=CellsToCall", "0", "Cells with positive expected value per client"),
        ("Conversion 2008 (inferred year)", "=Rate2008", PCT2, "Timing sheet"),
        ("Conversion 2010 (inferred year)", "=Rate2010", PCT2, "Timing sheet"),
        ("Year-adjusted odds ratio: previous success", "=MH_PrevSuccess", DEC2, "Mantel-Haenszel, Statistical Tests"),
        ("Break-even success rate per call", "=BreakEvenPerCall", PCT2, "Cost ÷ (value × multiplier)"),
        ("Data-quality checks passed", "=DQChecksPassed", None, "Data Quality sheet"),
    ]
    for i, (lab, f, fmt, d) in enumerate(kpis):
        r = 53 + i
        put(ws, f"A{r}", lab, F_BOLD)
        put(ws, f"E{r}", f, F_LINK, fmt)
        put(ws, f"G{r}", d, F_NOTE)
    bk.name("out_kpis", f"Dashboard!$A$52:$G${53 + len(kpis) - 1}")
    assert 53 + len(kpis) < H5_HEAD - 1, "KPI table runs into the chart helper block"

    # Chart helper ranges: values split by decision / sign so that bar colours follow the formulas
    put(ws, f"A{H5_HEAD - 1}", "Chart helper ranges (bar colours follow the decision and the sign)", F_H2)
    header_row(ws, H5_HEAD, 1, ["Cell rank", "Call: € per client", "Do not call: € per client"], height=30)
    for k in range(18):
        r, src = H5_0 + k, t["gz"] + 1 + k
        put(ws, f"A{r}", f"=Targeting!$A${src}", F_LINK, "0")
        put(ws, f"B{r}", f'=IF(Targeting!$N${src}="Call",Targeting!$M${src},0)', fmt=EUR2)
        put(ws, f"C{r}", f'=IF(Targeting!$N${src}="Call",0,Targeting!$M${src})', fmt=EUR2)
    header_row(ws, H6_HEAD, 1, ["Policy", "Gain: € per 1,000", "Loss: € per 1,000"], height=30)
    for i in range(3):
        r, src = H6_0 + i, p0 + 1 + i
        put(ws, f"A{r}", f"=Targeting!$A${src}", F_LINK)
        put(ws, f"B{r}", f"=MAX(Targeting!$J${src},0)", fmt=EUR)
        put(ws, f"C{r}", f"=MIN(Targeting!$J${src},0)", fmt=EUR)
    ws.print_area = "A1:R49"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.3
    ws.page_margins.top = ws.page_margins.bottom = 0.4


# ----------------------------------------------------------------------------- About
def build_about(bk: Book):
    ws = bk.ws["About"]
    put(ws, "A1", "Bank telemarketing decision model", F_TITLE)
    put(ws, "A2", "Whom should the next term-deposit campaign call, and how many times?", F_H2)
    lines = [
        ("Purpose", "A formula-driven decision model for a campaign manager planning the next term-deposit telemarketing "
                    "campaign: baseline economics (Q1), segment differences (Q2), a targeting policy with expected value "
                    "(Q3) and sensitivity to the money assumptions (Q4)."),
        ("Scenario disclaimer", "The business scenario is independently formulated on a public dataset. No bank or "
                                "organisation commissioned this work. Costs and values are hypothetical placeholders."),
        ("How to use", "1) Pick a scenario and call cap on the Assumptions sheet (blue = input, yellow = key input). "
                       "2) Read the Dashboard. 3) Drill into the question sheets. Every number recalculates from the Data sheet."),
        ("Data", "UCI Machine Learning Repository, Bank Marketing (dataset 222), file bank-full.csv: 45,211 clients "
                 "contacted by phone by a Portuguese retail bank, ordered by date from May 2008 to November 2010."),
        ("Citation", "Moro, S., Rita, P. and Cortez, P. (2014) Bank Marketing [Dataset]. UCI Machine Learning Repository. "
                     "https://doi.org/10.24432/C5K306"),
        ("Licence", "Creative Commons Attribution 4.0 International (CC BY 4.0), https://creativecommons.org/licenses/by/4.0/. "
                    "Changes: added row_id and inferred_year plus formula helper columns; no source values altered."),
        ("Original study", "Moro, S., Laureano, R. and Cortez, P. (2011) ESM'2011, pp. 117-121; "
                           "Moro, S., Cortez, P. and Rita, P. (2014) Decision Support Systems, 62, pp. 22-31."),
        ("Key caveats", "Observational data (associations, not causes). Inconclusive calls were removed by the data "
                        "creators, so conversion is higher than in the raw campaigns. No inbound/outbound flag, no client ID, "
                        "no year column (year inferred), strong change in conversion over time. Call duration is excluded "
                        "from targeting because it is only known after the call."),
    ]
    for i, (k, v) in enumerate(lines):
        r = 4 + i
        put(ws, f"A{r}", k, F_BOLD, align=WRAP)
        put(ws, f"B{r}", v, F_BASE, align=WRAP)
        ws.row_dimensions[r].height = 46
    r = 4 + len(lines) + 1
    put(ws, f"A{r}", "Sheet map", F_H2)
    sheets = [
        ("Dashboard", "KPI cards, six charts and findings text that update with the assumptions"),
        ("Assumptions", "Scenario selector (Base / Optimistic / Pessimistic), cost and value inputs, call cap, confidence level"),
        ("Contact Frequency", "Q1: baseline economics, success rate of call k (whole and targeted list), "
                              "net value by call cap, suggested caps"),
        ("Segments", "Q2: conversion by segment with Wilson intervals and z-tests against all other clients"),
        ("Statistical Tests", "Q2: chi-square and Cramér's V, two-proportion tests, year-adjusted (Mantel-Haenszel) odds ratios"),
        ("Timing", "Context: conversion and volume by inferred year and month"),
        ("Targeting", "Q3: 18 client cells, expected value, hold-out and over-time gains (AUC), policy comparison "
                      "in-sample and out-of-sample"),
        ("Sensitivity", "Q4: scenario comparison and two-way grids (cost × value) built with formulas"),
        ("Cell Calls", "Helper: clients reaching / subscribing on call k for each of the 18 targeting cells"),
        ("Data Quality", "Profile, rule checks, duration leakage check, cleaning log"),
        ("Data", "45,211 rows (Excel Table tblData): source columns + derived helper columns as formulas"),
    ]
    for i, (k, v) in enumerate(sheets):
        put(ws, f"A{r + 1 + i}", k, F_BOLD)
        put(ws, f"B{r + 1 + i}", v)
    widths(ws, {"A": 24, "B": 120})


# ----------------------------------------------------------------------------- main
def main():
    df = pd.read_csv(C.PROCESSED_CSV)
    audit = pd.read_csv(C.RESULTS / "cleaning_audit.csv")
    periods = df[["inferred_year", "month"]].drop_duplicates().itertuples(index=False, name=None)
    periods = list(periods)

    bk = Book()
    for s in ["About", "Dashboard", "Assumptions", "Contact Frequency", "Segments", "Statistical Tests", "Timing",
              "Targeting", "Sensitivity", "Cell Calls", "Data Quality", "Data"]:
        bk.sheet(s)
    build_data(bk, df)
    build_assumptions(bk)
    build_contact(bk)
    blocks = build_segments(bk)
    build_tests(bk, blocks)
    build_timing(bk, periods)
    t = build_targeting(bk)
    t["blocks"] = blocks
    build_cell_calls(bk, (t["r0"], t["r1"]))
    build_sensitivity(bk)
    build_quality(bk, audit)
    build_dashboard(bk, t)
    build_about(bk)

    wb = bk.wb
    for name in ["About", "Contact Frequency", "Segments", "Statistical Tests", "Timing", "Targeting", "Cell Calls",
                 "Data Quality"]:
        ws = wb[name]  # landscape, one page wide, as many pages tall as needed
        ws.page_setup.orientation = "landscape"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
    wb.active = 1
    for ws in wb.worksheets:
        ws.sheet_view.tabSelected = ws.title == "Dashboard"
    wb.calculation.fullCalcOnLoad = True
    wb.properties.creator = ""
    wb.properties.lastModifiedBy = ""
    wb.properties.title = "Bank telemarketing decision model"
    C.WORKBOOK.parent.mkdir(exist_ok=True)
    wb.save(C.WORKBOOK)
    print(f"build_workbook: wrote {C.WORKBOOK.relative_to(C.ROOT)} ({C.WORKBOOK.stat().st_size / 1e6:.1f} MB)")


if __name__ == "__main__":
    main()
