"""The shipped workbook: recalculated by Excel, free of formula errors, formula-driven, clean metadata."""
import re
import zipfile

import pytest
from openpyxl import load_workbook

import common as C
import workbook_io as X

FORBIDDEN_FUNCTIONS = re.compile(r"\b(XLOOKUP|XMATCH|FILTER|UNIQUE|SORT|SORTBY|SEQUENCE|LET|LAMBDA)\(", re.I)


@pytest.fixture(scope="module")
def values():
    wb = X.open_values()
    yield wb
    wb.close()


@pytest.fixture(scope="module")
def formula_scan():
    """Walk every formula once: count formulas, missing cached values and error values."""
    f_wb = load_workbook(C.WORKBOOK, read_only=True)
    v_wb = load_workbook(C.WORKBOOK, read_only=True, data_only=True)
    total, missing, errors, forbidden = 0, [], [], []
    for ws in f_wb.worksheets:
        vs = v_wb[ws.title]
        for f_row, v_row in zip(ws.iter_rows(values_only=True), vs.iter_rows(values_only=True)):
            for f, v in zip(f_row, v_row):
                if isinstance(f, str) and f.startswith("="):
                    total += 1
                    if v is None:
                        missing.append((ws.title, f))
                    elif isinstance(v, str) and v.startswith("#"):
                        errors.append((ws.title, f, v))
                    if FORBIDDEN_FUNCTIONS.search(f):
                        forbidden.append((ws.title, f))
    f_wb.close()
    v_wb.close()
    return {"total": total, "missing": missing, "errors": errors, "forbidden": forbidden}


def test_workbook_has_many_formulas(formula_scan):
    assert formula_scan["total"] > 400_000


def test_every_formula_has_a_cached_value(formula_scan):
    # a formula whose result is "" also reads back as None; the model has none of those
    assert formula_scan["missing"] == []


def test_no_formula_errors(formula_scan):
    assert formula_scan["errors"] == []


def test_no_dynamic_array_functions(formula_scan):
    assert formula_scan["forbidden"] == []


def test_headline_numbers(values):
    assert X.cell(values, "N_Clients") == 45211
    assert X.cell(values, "N_Subscribed") == 5289
    assert X.cell(values, "OverallRate") == pytest.approx(5289 / 45211)
    assert X.cell(values, "TotalCalls") == 124956
    assert X.cell(values, "CallsPerSub") == pytest.approx(124956 / 5289)


def test_internal_checks_pass(values):
    assert X.cell(values, "SegmentSumCheck") == "Pass"
    passed, _, total = X.cell(values, "DQChecksPassed").partition(" of ")
    assert passed == total
    assert X.cell(values, "TargetCellsTotal") == 45211
    assert X.cell(values, "CellCallsReach1") == 45211
    assert X.cell(values, "CellCallsSubsTotal") == 5289


def test_ranking_beats_random(values):
    assert X.cell(values, "HoldoutAUC") > 0.5
    assert X.cell(values, "TemporalAUC") > 0.5
    assert X.cell(values, "GainsAtTopShare") > X.cell(values, "TopShare")


def test_reported_cells_are_formulas():
    wb = load_workbook(C.WORKBOOK, read_only=True)  # formulas, not values
    try:
        for name in ["N_Clients", "OverallRate", "CallsPerSub", "SuggestedCapTargeted", "CautiousCapTargeted",
                     "HoldoutAUC", "GainsAtTopShare", "NetValue1000_A", "NetValue1000_C", "MH_PrevSuccess",
                     "GridCWins", "BreakEvenPerCall"]:
            value = X.cell(wb, name)
            assert isinstance(value, str) and value.startswith("="), f"{name} is not a formula"
    finally:
        wb.close()


def test_inputs_are_the_documented_defaults(values):
    assert X.cell(values, "Scenario") == C.ACTIVE_SCENARIO
    assert X.cell(values, "CallCap") == C.CALL_CAP
    assert X.cell(values, "TopShare") == pytest.approx(C.TOP_SHARE)


def test_metadata_has_no_names_or_local_paths():
    with zipfile.ZipFile(C.WORKBOOK) as z:
        core = z.read("docProps/core.xml").decode("utf-8")
        app = z.read("docProps/app.xml").decode("utf-8")
        book = z.read("xl/workbook.xml").decode("utf-8")
    assert re.search(r"<dc:creator>[^<]+</dc:creator>", core) is None
    assert re.search(r"<cp:lastModifiedBy>[^<]+</cp:lastModifiedBy>", core) is None
    assert "openpyxl" not in core + app
    assert "<Company>" not in app and "<Manager>" not in app
    assert "absPath" not in book and "/Users/" not in book
