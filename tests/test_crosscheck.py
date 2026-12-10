"""Independent pandas/SciPy re-computation agrees with every workbook result it checks."""
import pandas as pd
import pytest

import common as C
import validate_with_pandas as V


@pytest.fixture(scope="module")
def crosscheck():
    V.CHECKS.clear()
    V.main()  # exits with code 1 if any comparison fails
    return pd.read_csv(C.RESULTS / "validation_crosscheck.csv")


def test_cross_check_passes(crosscheck):
    failed = crosscheck[~crosscheck["passed"]]
    assert failed.empty, failed.to_string()


def test_cross_check_covers_every_question(crosscheck):
    areas = set(crosscheck["area"])
    for prefix in ["Q1", "Q2", "Q3", "Q4", "Data quality", "Leakage", "Timing"]:
        assert any(a.startswith(prefix) for a in areas), prefix
    assert len(crosscheck) >= 250


def test_exported_results_match_the_workbook():
    import workbook_io as X
    wb = X.open_values()
    try:
        kpis = pd.read_csv(C.RESULTS / "kpis.csv").set_index("KPI")["Value"]
        assert int(float(kpis["Clients contacted"])) == X.cell(wb, "N_Clients")
        assert float(kpis["Net value per 1,000 clients: targeted with cap"]) == pytest.approx(
            X.cell(wb, "NetValue1000_C"))
        assert float(kpis["Hold-out AUC"]) == pytest.approx(X.cell(wb, "HoldoutAUC"))
    finally:
        wb.close()
