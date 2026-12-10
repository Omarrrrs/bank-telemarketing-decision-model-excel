"""Shared paths and project definitions.

Band edges and labels are business definitions (the specification). The workbook implements
them as Excel formulas; the pandas cross-check re-implements them independently from this spec.
"""
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
RAW_CSV = ROOT / "data" / "raw" / "bank-full.csv"
PROCESSED_CSV = ROOT / "data" / "processed" / "bank_clean.csv"
SAMPLE_CSV = ROOT / "data" / "sample" / "bank_clean_sample.csv"
WORKBOOK = ROOT / "workbook" / "bank_telemarketing_decision_model.xlsx"
RESULTS = ROOT / "results"
VISUALS = ROOT / "visuals"

# SHA-256 of bank-full.csv as extracted from the UCI download (bank+marketing.zip -> bank.zip).
RAW_CSV_SHA256 = "d1513ec63b385506f7cfce9f2c5caa9fe99e7ba4e8c3fa264b3aaf0f849ed32d"
RAW_ROWS = 45211

MONTHS = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"]
FIRST_YEAR = 2008  # documented start of the file: May 2008 (bank-names.txt)

# Age bands for description (Segments) and life stages for targeting cells.
AGE_BANDS = [(18, 29, "18-29"), (30, 39, "30-39"), (40, 49, "40-49"), (50, 59, "50-59"), (60, 200, "60+")]
LIFE_STAGES = [(18, 29, "18-29"), (30, 59, "30-59"), (60, 200, "60+")]
# Balance bands in euros: label, lower bound (inclusive), upper bound (exclusive)
BALANCE_BANDS = [("Negative", None, 0), ("0-999", 0, 1000), ("1,000-4,999", 1000, 5000), ("5,000+", 5000, None)]
PREV_OUTCOMES = ["Success", "No success", "Not contacted"]  # previous-campaign outcome groups
HOUSING = ["No housing loan", "Housing loan"]

# Hypothetical scenario inputs (euros). Placeholders only: the dataset has no cost or value data.
SCENARIOS = {
    "Base": {"cost_per_call": 5.0, "value_per_subscription": 100.0, "conversion_multiplier": 1.0},
    "Optimistic": {"cost_per_call": 4.0, "value_per_subscription": 150.0, "conversion_multiplier": 1.25},
    "Pessimistic": {"cost_per_call": 6.0, "value_per_subscription": 75.0, "conversion_multiplier": 0.75},
}
ACTIVE_SCENARIO = "Base"
CALL_CAP = 5          # default call cap: cautious cap for the targeted list in the Base scenario
TOP_SHARE = 0.30      # "call the top X% of clients" lookup
CONF_LEVEL = 0.95
ALPHA = 0.05
TRAIN_RULE = "row_id mod 10 < 7"  # 70 % train / 30 % test, interleaved through the date-ordered file

GRID_COSTS = [2, 3, 4, 5, 6, 7, 8, 9, 10]
GRID_VALUES = [50, 75, 100, 125, 150, 175, 200, 225, 250]
MAX_CALL_ROWS = 20    # rows in the contact-frequency table (1..20 calls)
EARLY_LAST_YEAR = 2009  # temporal check: score cells on 2008-2009 rows, evaluate on 2010 rows


def age_band(age: int, bands=AGE_BANDS) -> str:
    for lo, hi, label in bands:
        if lo <= age <= hi:
            return label
    raise ValueError(f"age out of range: {age}")


def balance_band(balance: float) -> str:
    if balance < 0:
        return "Negative"
    if balance < 1000:
        return "0-999"
    if balance < 5000:
        return "1,000-4,999"
    return "5,000+"
