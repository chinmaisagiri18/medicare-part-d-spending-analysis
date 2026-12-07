"""Drug-level metrics, a spending-growth bridge and segment rollups.

Uses the Overall rows only (one per drug and year), so each drug is counted once.

Price / volume decomposition for a drug present in both the first year (0)
and the last year (1), with P = spending per dosage unit and Q = dosage units:
    price effect       = (P1 - P0) * Q0
    volume effect      = (Q1 - Q0) * P0
    interaction        = (P1 - P0) * (Q1 - Q0)
The three add up exactly to S1 - S0. Drugs only in year 1 are "new to Part D",
drugs only in year 0 are "left Part D".

Outputs (data/processed/): drug_metrics.csv, growth_bridge.csv,
segment_summary.csv, yearly_totals.csv, negotiation_summary.csv
"""
from __future__ import annotations

from pathlib import Path

import numpy as np
import pandas as pd

OUT = Path("data/processed")


def _safe_div(a, b):
    a, b = np.asarray(a, dtype=float), np.asarray(b, dtype=float)
    with np.errstate(divide="ignore", invalid="ignore"):
        return np.where((b != 0) & ~np.isnan(b), a / b, np.nan)


def drug_metrics(drug_year: pd.DataFrame, drug: pd.DataFrame) -> pd.DataFrame:
    ov = drug_year[drug_year["is_overall"]]
    y0, y1 = int(ov["year"].min()), int(ov["year"].max())
    n = y1 - y0
    cols = ["total_spending", "total_dosage_units", "total_claims", "total_beneficiaries", "outlier_flag"]
    a = ov[ov["year"] == y0].set_index("drug_id")[cols].add_suffix("_first")
    b = ov[ov["year"] == y1].set_index("drug_id")[cols].add_suffix("_last")
    m = drug.set_index("drug_id").join(a, how="left").join(b, how="left")
    m = m[m["total_spending_first"].notna() | m["total_spending_last"].notna()].copy()

    s0, s1 = m["total_spending_first"], m["total_spending_last"]
    q0, q1 = m["total_dosage_units_first"], m["total_dosage_units_last"]
    m["unit_cost_first"] = _safe_div(s0, q0)
    m["unit_cost_last"] = _safe_div(s1, q1)
    m["spending_change"] = s1.fillna(0) - s0.fillna(0)
    m["spending_cagr"] = np.where((s0 > 0) & (s1 > 0), (s1 / s0) ** (1 / n) - 1, np.nan)
    m["unit_cost_cagr"] = np.where((m["unit_cost_first"] > 0) & (m["unit_cost_last"] > 0),
                                   (m["unit_cost_last"] / m["unit_cost_first"]) ** (1 / n) - 1, np.nan)
    # unit-cost trends are unreliable where CMS flags outliers in either end year
    flagged = (m["outlier_flag_first"] == 1) | (m["outlier_flag_last"] == 1)
    m.loc[flagged, "unit_cost_cagr"] = np.nan
    m["unit_cost_outlier"] = flagged

    both = s0.notna() & s1.notna() & (q0 > 0) & (q1 > 0)
    p0, p1 = m["unit_cost_first"], m["unit_cost_last"]
    m["price_effect"] = np.where(both, (p1 - p0) * q0, np.nan)
    m["volume_effect"] = np.where(both, (q1 - q0) * p0, np.nan)
    m["interaction_effect"] = np.where(both, (p1 - p0) * (q1 - q0), np.nan)
    m["status"] = np.select([both, s0.isna() & s1.notna(), s0.notna() & s1.isna()],
                            ["in both years", "new to Part D", "left Part D"], "in both years")
    # a drug present in both years but without usable units falls back to "unsplit"
    m.loc[s0.notna() & s1.notna() & ~both, "status"] = "in both years (units missing)"

    m = m.sort_values("total_spending_last", ascending=False, na_position="last")
    total_last = m["total_spending_last"].sum()
    m["rank_last"] = np.arange(1, len(m) + 1)
    m["share_last"] = m["total_spending_last"] / total_last
    m["cum_share_last"] = m["share_last"].fillna(0).cumsum()
    m["spend_per_bene_last"] = _safe_div(m["total_spending_last"], m["total_beneficiaries_last"])
    m.attrs.update(first_year=y0, last_year=y1)
    return m.reset_index()


def growth_bridge(m: pd.DataFrame, y0: int, y1: int) -> pd.DataFrame:
    unsplit = m["status"].eq("in both years (units missing)")
    steps = [
        (f"{y0} spending", m["total_spending_first"].sum()),
        ("Price (unit cost) change", m["price_effect"].sum()),
        ("Volume (dosage units) change", m["volume_effect"].sum()),
        ("Price x volume interaction", m["interaction_effect"].sum()),
        ("Drugs with missing units (unsplit)", m.loc[unsplit, "spending_change"].sum()),
        ("New to Part D", m.loc[m["status"].eq("new to Part D"), "total_spending_last"].sum()),
        ("Left Part D", -m.loc[m["status"].eq("left Part D"), "total_spending_first"].sum()),
        (f"{y1} spending", m["total_spending_last"].sum()),
    ]
    b = pd.DataFrame(steps, columns=["step", "amount"])
    b.insert(0, "order", range(1, len(b) + 1))
    return b


def segment_summary(m: pd.DataFrame) -> pd.DataFrame:
    m = m.assign(name_type=np.where(m["is_generic_name"], "Generic name", "Brand name"))
    g = m.groupby(["name_type", "competition"], dropna=False)
    s = g.agg(drugs=("drug_id", "count"),
              spending_first=("total_spending_first", "sum"),
              spending_last=("total_spending_last", "sum"),
              median_unit_cost_cagr=("unit_cost_cagr", "median"),
              price_effect=("price_effect", "sum"),
              volume_effect=("volume_effect", "sum")).reset_index()
    s["share_last"] = s["spending_last"] / s["spending_last"].sum()
    return s.sort_values("spending_last", ascending=False)


def yearly_totals(drug_year: pd.DataFrame, drug: pd.DataFrame) -> pd.DataFrame:
    ov = drug_year[drug_year["is_overall"]].merge(drug[["drug_id", "negotiation_cycle"]], on="drug_id")
    ov["negotiated"] = ov["negotiation_cycle"].notna()
    t = ov.groupby("year").agg(total_spending=("total_spending", "sum"),
                               total_claims=("total_claims", "sum"),
                               drugs=("drug_id", "nunique")).reset_index()
    neg = ov[ov["negotiated"]].groupby("year")["total_spending"].sum().rename("negotiated_drug_spending")
    t = t.merge(neg, on="year", how="left").fillna({"negotiated_drug_spending": 0})
    t["negotiated_share"] = t["negotiated_drug_spending"] / t["total_spending"]
    return t


def negotiation_summary(m: pd.DataFrame) -> pd.DataFrame:
    n = m[m["negotiation_group"].notna()]
    out = n.groupby(["negotiation_group", "negotiation_cycle"]).agg(
        spending_first=("total_spending_first", "sum"),
        spending_last=("total_spending_last", "sum"),
        beneficiaries_last=("total_beneficiaries_last", "sum"),
        claims_last=("total_claims_last", "sum")).reset_index()
    out["share_of_total_last"] = out["spending_last"] / m["total_spending_last"].sum()
    return out.sort_values("spending_last", ascending=False)


def run(out: Path = OUT) -> dict[str, pd.DataFrame]:
    drug_year = pd.read_csv(out / "drug_year.csv")
    drug = pd.read_csv(out / "drug.csv")
    m = drug_metrics(drug_year, drug)
    y0, y1 = m.attrs["first_year"], m.attrs["last_year"]
    res = {
        "drug_metrics": m,
        "growth_bridge": growth_bridge(m, y0, y1),
        "segment_summary": segment_summary(m),
        "yearly_totals": yearly_totals(drug_year, drug),
        "negotiation_summary": negotiation_summary(m),
    }
    for name, df in res.items():
        df.to_csv(out / f"{name}.csv", index=False)
    b = res["growth_bridge"]
    gap = b["amount"].iloc[0] + b["amount"].iloc[1:-1].sum() - b["amount"].iloc[-1]
    assert abs(gap) < 1, f"growth bridge does not reconcile (gap {gap:,.2f})"
    print(f"drug metrics for {len(m):,} drugs, {y0}-{y1}; bridge reconciles")
    return res


if __name__ == "__main__":
    run()
