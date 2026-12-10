"""Data-quality rules for the source file and the prepared file."""
import hashlib

import pandas as pd
import pytest

import common as C


@pytest.fixture(scope="module")
def raw():
    return pd.read_csv(C.RAW_CSV, sep=";")


@pytest.fixture(scope="module")
def clean():
    return pd.read_csv(C.PROCESSED_CSV)


def test_raw_file_is_the_documented_uci_file():
    digest = hashlib.sha256(C.RAW_CSV.read_bytes()).hexdigest()
    assert digest == C.RAW_CSV_SHA256


def test_shape_and_outcome(raw):
    assert raw.shape == (45211, 17)
    assert raw.isna().sum().sum() == 0
    assert set(raw["y"]) == {"yes", "no"}
    assert (raw["y"] == "yes").sum() == 5289


def test_no_exact_duplicate_rows(raw):
    assert raw.duplicated().sum() == 0


def test_pdays_sentinel_is_consistent(raw):
    # pdays = -1 means "not previously contacted": it must coincide with previous = 0
    assert ((raw["pdays"] == -1) == (raw["previous"] == 0)).all()
    assert (raw["pdays"] == -1).sum() == 36954
    # a previous outcome is only recorded for clients contacted before
    assert ((raw["pdays"] == -1) & (raw["poutcome"] != "unknown")).sum() == 0


def test_value_ranges(raw):
    assert raw["age"].between(18, 95).all()
    assert raw["day"].between(1, 31).all()
    assert raw["campaign"].min() >= 1
    assert set(raw["month"]) <= set(C.MONTHS)


def test_duration_zero_means_no_subscription(raw):
    # documented edge case: duration = 0 implies y = 'no' (UCI variable description)
    assert (raw.loc[raw["duration"] == 0, "y"] == "no").all()


def test_prepared_file_keeps_every_source_value(raw, clean):
    assert len(clean) == len(raw)
    pd.testing.assert_frame_equal(clean[raw.columns].reset_index(drop=True), raw, check_dtype=False)


def test_row_id_and_inferred_year(clean):
    assert clean["row_id"].tolist() == list(range(1, len(clean) + 1))
    assert clean["inferred_year"].is_monotonic_increasing
    assert set(clean["inferred_year"]) == {2008, 2009, 2010}
    first, last = clean.iloc[0], clean.iloc[-1]
    assert (first["inferred_year"], first["month"]) == (2008, "may")
    assert (last["inferred_year"], last["month"]) == (2010, "nov")


def test_all_profiling_rules_passed():
    checks = pd.read_csv(C.RESULTS / "data_quality_checks.csv")
    assert checks["passed"].astype(str).eq("True").all(), checks[checks["passed"].astype(str) != "True"]


def test_cleaning_audit_removes_nothing():
    audit = pd.read_csv(C.RESULTS / "cleaning_audit.csv")
    assert (audit["rows_after"] == C.RAW_ROWS).all()
