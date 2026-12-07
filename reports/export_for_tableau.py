"""Write the CSVs Tableau (Public or Desktop) reads into tableau/data/."""
from pathlib import Path

import pandas as pd

SRC = Path("data/processed")
DST = Path("tableau/data")


def main() -> None:
    DST.mkdir(parents=True, exist_ok=True)
    dy = pd.read_csv(SRC / "drug_year.csv")
    drug = pd.read_csv(SRC / "drug.csv")
    # drug x year at the Overall level, with drug attributes, for trend and segment views
    ov = dy[dy["is_overall"]].drop(columns=["is_overall", "manufacturer"]).merge(
        drug[["drug_id", "competition", "is_generic_name", "negotiation_group", "negotiation_cycle", "tot_mftr"]],
        on="drug_id")
    ov.to_csv(DST / "drug_year_overall.csv", index=False)
    # manufacturer rows, for share-of-drug views (who supplies a generic)
    dy[~dy["is_overall"]].drop(columns=["is_overall"]).to_csv(DST / "drug_year_manufacturer.csv", index=False)
    for name in ("drug_metrics", "growth_bridge", "segment_summary", "yearly_totals", "negotiation_summary"):
        pd.read_csv(SRC / f"{name}.csv").to_csv(DST / f"{name}.csv", index=False)
    print(f"wrote {len(list(DST.glob('*.csv')))} CSVs to {DST}")


if __name__ == "__main__":
    main()
