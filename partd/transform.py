"""Reshape the wide CMS file into tidy tables and run data-quality checks.

Outputs (data/processed/):
  drug_year.csv      one row per drug x manufacturer x year (long format)
  drug.csv           one row per drug (brand + generic name) with attributes
  dq_results.csv     each data-quality check with pass/fail and counts
"""
from __future__ import annotations

import argparse
import hashlib
import re
from pathlib import Path

import pandas as pd

from partd.download import RAW_PATH

OUT = Path("data/processed")
REF = Path(__file__).resolve().parent.parent / "reference" / "negotiated_drugs.csv"

# CMS column stem -> tidy name
MEASURES = {
    "Tot_Spndng": "total_spending",
    "Tot_Dsg_Unts": "total_dosage_units",
    "Tot_Clms": "total_claims",
    "Tot_Benes": "total_beneficiaries",
    "Avg_Spnd_Per_Dsg_Unt_Wghtd": "avg_spend_per_unit_wghtd",
    "Avg_Spnd_Per_Clm": "avg_spend_per_claim",
    "Avg_Spnd_Per_Bene": "avg_spend_per_bene",
    "Outlier_Flag": "outlier_flag",
}
YEAR_RE = re.compile(r"^Tot_Spndng_(\d{4})$")


def detect_years(columns) -> list[int]:
    years = sorted(int(m.group(1)) for c in columns if (m := YEAR_RE.match(c)))
    if len(years) < 2:
        raise ValueError(f"expected at least two Tot_Spndng_YYYY columns, found {years}")
    return years


def drug_id(brand: str, generic: str) -> str:
    return hashlib.md5(f"{brand.lower()}|{generic.lower()}".encode()).hexdigest()[:12]


def competition_bucket(n) -> str:
    if pd.isna(n):
        return "Unknown"
    n = int(n)
    if n <= 1:
        return "1 maker"
    if n <= 3:
        return "2-3 makers"
    return "4+ makers"


def load_negotiated(path: Path = REF) -> pd.DataFrame:
    ref = pd.read_csv(path)
    ref["prefixes"] = ref["brand_prefixes"].str.lower().str.split("|")
    return ref


def match_negotiated(brand: str, ref: pd.DataFrame) -> tuple[str | None, float | None]:
    b = brand.lower()
    for row in ref.itertuples():
        if any(b.startswith(p) for p in row.prefixes):
            return row.drug_group, row.cycle_year
    return None, None


def tidy(raw: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    years = detect_years(raw.columns)
    df = raw.copy()
    for c in ("Brnd_Name", "Gnrc_Name", "Mftr_Name"):
        df[c] = df[c].fillna("").astype(str).str.strip()
    df["multiple_routes"] = df["Brnd_Name"].str.endswith("*")
    df["brand_name"] = df["Brnd_Name"].str.rstrip("*").str.strip()
    df["generic_name"] = df["Gnrc_Name"].str.rstrip("*").str.strip()
    df["manufacturer"] = df["Mftr_Name"]
    df["is_overall"] = df["Mftr_Name"].str.lower().eq("overall")
    df["tot_mftr"] = pd.to_numeric(df.get("Tot_Mftr"), errors="coerce")
    df["drug_id"] = [drug_id(b, g) for b, g in zip(df["brand_name"], df["generic_name"])]

    keys = ["drug_id", "brand_name", "generic_name", "manufacturer", "is_overall"]
    frames = []
    for y in years:
        cols = {f"{stem}_{y}": name for stem, name in MEASURES.items() if f"{stem}_{y}" in df.columns}
        part = df[keys + list(cols)].rename(columns=cols)
        part.insert(5, "year", y)
        frames.append(part)
    long = pd.concat(frames, ignore_index=True)
    for name in MEASURES.values():
        if name in long.columns:
            long[name] = pd.to_numeric(long[name], errors="coerce")
    # a drug that was not on the market in a year has no spending that year
    long = long[long["total_spending"].fillna(0) > 0].reset_index(drop=True)

    ref = load_negotiated()
    overall = df[df["is_overall"]].drop_duplicates("drug_id")
    drug = overall[["drug_id", "brand_name", "generic_name", "tot_mftr", "multiple_routes"]].copy()
    drug["is_generic_name"] = drug["brand_name"].str.lower().eq(drug["generic_name"].str.lower())
    drug["competition"] = drug["tot_mftr"].map(competition_bucket)
    matches = [match_negotiated(b, ref) for b in drug["brand_name"]]
    drug["negotiation_group"] = [m[0] for m in matches]
    drug["negotiation_cycle"] = [m[1] for m in matches]
    return long, drug.reset_index(drop=True)


def dq_checks(raw: pd.DataFrame, long: pd.DataFrame, drug: pd.DataFrame) -> pd.DataFrame:
    results = []

    def add(name, failed, total, detail, severity="error"):
        results.append({"check": name, "severity": severity, "rows_checked": int(total),
                        "rows_failed": int(failed), "passed": failed == 0, "detail": detail})

    raw_ids = raw.assign(b=raw["Brnd_Name"].fillna("").astype(str).str.rstrip("*").str.strip(),
                         g=raw["Gnrc_Name"].fillna("").astype(str).str.rstrip("*").str.strip())
    raw_ids = {drug_id(b, g) for b, g in zip(raw_ids["b"], raw_ids["g"])}
    add("every drug has an Overall row", len(raw_ids - set(drug["drug_id"])), len(raw_ids),
        "Drugs with manufacturer rows but no Overall summary row")

    dup = long.duplicated(["drug_id", "manufacturer", "year"]).sum()
    add("unique drug x manufacturer x year", dup, len(long), "Duplicate keys after reshaping")

    num = long.select_dtypes("number").drop(columns=["year"], errors="ignore")
    add("no negative measures", int((num < 0).any(axis=1).sum()), len(long), "Any measure below zero")

    ov = long[long["is_overall"]].set_index(["drug_id", "year"])["total_spending"]
    mf = long[~long["is_overall"]].groupby(["drug_id", "year"])["total_spending"].sum()
    both = pd.concat([ov.rename("overall"), mf.rename("mftr_sum")], axis=1).dropna()
    bad = (both["overall"] - both["mftr_sum"]).abs() > 0.005 * both["overall"]
    add("Overall spending = sum of manufacturer rows (0.5% tolerance)", bad.sum(), len(both),
        "Overall row disagrees with its manufacturer rows", severity="warn")

    c = long.dropna(subset=["total_claims", "total_beneficiaries"])
    bad = c["total_claims"] < c["total_beneficiaries"]
    add("claims >= beneficiaries (manufacturer rows)", int((bad & ~c["is_overall"]).sum()),
        int((~c["is_overall"]).sum()), "Each beneficiary has at least one claim")
    add("claims >= beneficiaries (Overall rows)", int((bad & c["is_overall"]).sum()),
        int(c["is_overall"].sum()),
        "Some CMS Overall rows publish fewer claims than beneficiaries; reported, and claims are not "
        "used in any metric", severity="warn")

    c = long.dropna(subset=["avg_spend_per_claim", "total_claims"])
    c = c[c["total_claims"] > 0]
    implied = c["total_spending"] / c["total_claims"]
    off = (implied - c["avg_spend_per_claim"]).abs() > 0.01 * c["avg_spend_per_claim"].abs() + 0.01
    add("avg spend per claim = spending / claims (1% tolerance)", off.sum(), len(c),
        "Published average disagrees with the totals", severity="warn")

    add("beneficiary count present", int(long["total_beneficiaries"].isna().sum()), len(long),
        "CMS suppresses counts under 11 beneficiaries; blanks are expected", severity="info")
    add("outlier flag set", int((long.get("outlier_flag", pd.Series(dtype=float)) == 1).sum()), len(long),
        "CMS flags unit costs distorted by outlier records; excluded from unit-cost trends", severity="info")
    return pd.DataFrame(results)


def write_dq_markdown(dq: pd.DataFrame, path: Path) -> None:
    lines = ["# Data-quality checks", "",
             "Generated by `python -m partd.transform`. Errors stop the pipeline; warnings and info are reported.", "",
             "| Check | Severity | Rows checked | Rows failed | Result |", "|---|---|---:|---:|---|"]
    for r in dq.itertuples():
        result = "pass" if r.passed else ("FAIL" if r.severity == "error" else "flagged")
        lines.append(f"| {r.check} | {r.severity} | {r.rows_checked:,} | {r.rows_failed:,} | {result} |")
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text("\n".join(lines) + "\n")


def run(csv: Path = RAW_PATH, out: Path = OUT, docs: Path = Path("docs")) -> dict[str, pd.DataFrame]:
    raw = pd.read_csv(csv, dtype=str, keep_default_na=False, na_values=[""])
    long, drug = tidy(raw)
    dq = dq_checks(raw, long, drug)
    out.mkdir(parents=True, exist_ok=True)
    long.to_csv(out / "drug_year.csv", index=False)
    drug.to_csv(out / "drug.csv", index=False)
    dq.to_csv(out / "dq_results.csv", index=False)
    write_dq_markdown(dq, docs / "data_quality.md")
    errors = dq[(dq["severity"] == "error") & ~dq["passed"]]
    print(f"{len(drug):,} drugs, {len(long):,} drug-manufacturer-years, "
          f"years {long['year'].min()}-{long['year'].max()}")
    print(dq[["check", "severity", "rows_failed", "passed"]].to_string(index=False))
    if not errors.empty:
        raise SystemExit(f"{len(errors)} data-quality error(s); see docs/data_quality.md")
    return {"drug_year": long, "drug": drug, "dq": dq}


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--csv", type=Path, default=RAW_PATH)
    ap.add_argument("--out", type=Path, default=OUT)
    args = ap.parse_args()
    run(args.csv, args.out)


if __name__ == "__main__":
    main()
