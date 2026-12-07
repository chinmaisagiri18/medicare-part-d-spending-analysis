"""End-to-end test on the synthetic fixture (tests/fixtures/sample_partd.csv)."""
import shutil
import subprocess
from pathlib import Path

import pandas as pd
import pytest
from openpyxl import load_workbook

from partd import analysis, build_workbook, transform

FIXTURE = Path(__file__).parent / "fixtures" / "sample_partd.csv"


@pytest.fixture(scope="module")
def processed(tmp_path_factory):
    out = tmp_path_factory.mktemp("processed")
    transform.run(FIXTURE, out, docs=out)
    res = analysis.run(out)
    return out, res


def test_years_detected():
    raw = pd.read_csv(FIXTURE, nrows=1)
    assert transform.detect_years(raw.columns) == [2020, 2021, 2022, 2023, 2024]


def test_tidy_shapes(processed):
    out, _ = processed
    dy = pd.read_csv(out / "drug_year.csv")
    drug = pd.read_csv(out / "drug.csv")
    assert drug["drug_id"].is_unique
    assert not dy.duplicated(["drug_id", "manufacturer", "year"]).any()
    assert (dy["total_spending"] > 0).all()
    # the "*" multiple-routes marker is stripped from the name and kept as a flag
    row = drug[drug["brand_name"] == "Inhaler Duo"].iloc[0]
    assert bool(row["multiple_routes"])


def test_dq_checks_pass_on_clean_fixture(processed):
    out, _ = processed
    dq = pd.read_csv(out / "dq_results.csv")
    assert dq.loc[dq["severity"] == "error", "passed"].all()


def test_dq_catches_overall_mismatch(tmp_path):
    raw = pd.read_csv(FIXTURE, dtype=str, keep_default_na=False, na_values=[""])
    i = raw.index[(raw["Brnd_Name"] == "Eliquis") & (raw["Mftr_Name"] == "Overall")][0]
    raw.loc[i, "Tot_Spndng_2024"] = str(float(raw.loc[i, "Tot_Spndng_2024"]) * 1.5)
    long, drug = transform.tidy(raw)
    dq = transform.dq_checks(raw, long, drug).set_index("check")
    assert not dq.loc["Overall spending = sum of manufacturer rows (0.5% tolerance)", "passed"]


def test_negotiation_flags(processed):
    out, _ = processed
    drug = pd.read_csv(out / "drug.csv").set_index("brand_name")
    assert drug.loc["Eliquis", "negotiation_group"] == "Eliquis"
    assert drug.loc["Novolog Flexpen", "negotiation_group"] == "NovoLog/Fiasp"
    assert drug.loc["Ozempic", "negotiation_cycle"] == 2027
    assert pd.isna(drug.loc["Apixaban", "negotiation_group"])  # the generic is not the negotiated brand


def test_decomposition_adds_up(processed):
    _, res = processed
    m = res["drug_metrics"]
    both = m[m["status"] == "in both years"]
    parts = both["price_effect"] + both["volume_effect"] + both["interaction_effect"]
    assert (parts - both["spending_change"]).abs().max() < 1e-3
    statuses = dict(zip(m["brand_name"], m["status"]))
    assert statuses["Apixaban"] == "new to Part D"
    assert statuses["Oldbrand Xr"] == "left Part D"


def test_bridge_reconciles(processed):
    _, res = processed
    a = res["growth_bridge"]["amount"]
    assert abs(a.iloc[0] + a.iloc[1:-1].sum() - a.iloc[-1]) < 1


def test_workbook_structure(processed, tmp_path):
    out, _ = processed
    path = build_workbook.build(out, tmp_path / "wb.xlsx")
    wb = load_workbook(path)
    assert wb.sheetnames == ["About", "Inputs", "Dashboard", "Drug_Data", "Bridge", "Segments",
                             "Pareto", "Negotiation"]
    assert str(wb["Bridge"]["C11"].value).startswith("=SUM(")
    # every calculated column on Drug_Data is a formula, never a pasted value
    ws = wb["Drug_Data"]
    hdr = [c.value for c in ws[1]]
    first_calc = hdr.index("Status") + 1
    for row in ws.iter_rows(min_row=2, min_col=first_calc, max_col=len(hdr)):
        assert all(isinstance(c.value, str) and c.value.startswith("=") for c in row)


@pytest.mark.skipif(shutil.which("soffice") is None, reason="LibreOffice not installed")
def test_workbook_matches_python(processed, tmp_path):
    """Recalculate with LibreOffice and compare the Excel bridge with the pandas bridge."""
    out, res = processed
    path = build_workbook.build(out, tmp_path / "wb.xlsx")
    conv = tmp_path / "calc"
    subprocess.run(["soffice", "--headless", "--calc", "--convert-to", "xlsx", "--outdir", str(conv), str(path)],
                   check=True, capture_output=True, timeout=180)
    wb = load_workbook(conv / "wb.xlsx", data_only=True)
    excel = [wb["Bridge"][f"C{r}"].value for r in range(4, 12)]
    pandas_ = res["growth_bridge"]["amount"].tolist()
    assert excel == pytest.approx(pandas_, rel=1e-9, abs=1e-3)
