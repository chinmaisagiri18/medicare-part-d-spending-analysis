"""Build a small SYNTHETIC file in the CMS wide layout, for tests and CI.

The numbers are invented. Only the column layout matches the real CMS file.
Run: python tests/fixtures/make_fixture.py
"""
from pathlib import Path

import numpy as np
import pandas as pd

YEARS = range(2020, 2025)
rng = np.random.default_rng(7)

# brand, generic, manufacturers, base spend ($), unit price ($), yearly price growth, yearly volume growth
DRUGS = [
    ("Eliquis", "Apixaban", ["Bristol-Myers Squibb"], 12e9, 9.0, 0.06, 0.08),
    ("Jardiance", "Empagliflozin", ["Boehringer Ingelheim"], 5e9, 17.0, 0.07, 0.15),
    ("Januvia", "Sitagliptin", ["Merck Sharp & Dohme"], 4e9, 16.0, 0.05, -0.04),
    ("Ozempic", "Semaglutide", ["Novo Nordisk"], 3e9, 300.0, 0.04, 0.45),
    ("Novolog Flexpen", "Insulin Aspart", ["Novo Nordisk"], 1.5e9, 30.0, 0.0, -0.02),
    ("Xtandi", "Enzalutamide", ["Astellas"], 2e9, 120.0, 0.05, 0.05),
    ("Trulicity", "Dulaglutide", ["Eli Lilly"], 4e9, 220.0, 0.05, 0.10),
    ("Revlimid", "Lenalidomide", ["Celgene"], 4e9, 700.0, 0.06, -0.25),
    ("Atorvastatin Calcium", "Atorvastatin Calcium", ["Mfr A", "Mfr B", "Mfr C", "Mfr D", "Mfr E"], 6e8, 0.08, -0.05, 0.03),
    ("Lisinopril", "Lisinopril", ["Mfr A", "Mfr F", "Mfr G", "Mfr H"], 3e8, 0.05, -0.04, 0.0),
    ("Levothyroxine Sodium", "Levothyroxine Sodium", ["Mfr B", "Mfr I", "Mfr J"], 9e8, 0.35, 0.02, 0.01),
    ("Apixaban", "Apixaban", ["Mfr K", "Mfr L"], 0, 4.0, -0.10, 0.0),  # enters late
    ("Metformin Hcl", "Metformin Hcl", ["Mfr A", "Mfr C", "Mfr M", "Mfr N", "Mfr O", "Mfr P"], 2.5e8, 0.04, -0.03, 0.02),
    ("Amlodipine Besylate", "Amlodipine Besylate", ["Mfr D", "Mfr Q", "Mfr R", "Mfr S"], 2e8, 0.03, -0.06, 0.01),
    ("Humira(Cf) Pen", "Adalimumab", ["AbbVie"], 3e9, 3200.0, 0.07, -0.08),
    ("Oldbrand Xr", "Oldmolecule", ["Legacy Pharma"], 2e8, 5.0, 0.03, -0.30),  # leaves early
    ("Inhaler Duo*", "Tiotropium/Olodaterol", ["Resp Pharma"], 6e8, 45.0, 0.04, 0.02),
    ("Gabapentin", "Gabapentin", ["Mfr A", "Mfr B"], 3.5e8, 0.12, 0.01, 0.02),
]


def build() -> pd.DataFrame:
    rows = []
    for brand, generic, mftrs, base, price, pg, vg in DRUGS:
        years = {}
        for i, y in enumerate(YEARS):
            if brand == "Apixaban" and y < 2023:
                continue
            if brand == "Oldbrand Xr" and y > 2022:
                continue
            b = base if base else 4e8
            spend = b * (1 + vg) ** i * (1 + pg) ** i * rng.uniform(0.97, 1.03)
            unit_price = price * (1 + pg) ** i
            years[y] = (spend, unit_price)
        weights = rng.dirichlet(np.ones(len(mftrs))) if len(mftrs) > 1 else np.array([1.0])
        for name, w in [("Overall", 1.0)] + list(zip(mftrs, weights)):
            r = {"Brnd_Name": brand, "Gnrc_Name": generic, "Tot_Mftr": len(mftrs), "Mftr_Name": name}
            for y in YEARS:
                if y not in years:
                    for stem in ("Tot_Spndng", "Tot_Dsg_Unts", "Tot_Clms", "Tot_Benes",
                                 "Avg_Spnd_Per_Dsg_Unt_Wghtd", "Avg_Spnd_Per_Clm", "Avg_Spnd_Per_Bene", "Outlier_Flag"):
                        r[f"{stem}_{y}"] = ""
                    continue
                spend, unit_price = years[y]
                s = spend * w
                units = s / unit_price
                claims = max(units / 60, 1)
                benes = max(claims / 6, 11)
                r[f"Tot_Spndng_{y}"] = round(s, 2)
                r[f"Tot_Dsg_Unts_{y}"] = round(units, 0)
                r[f"Tot_Clms_{y}"] = round(claims, 0)
                r[f"Tot_Benes_{y}"] = round(benes, 0)
                r[f"Avg_Spnd_Per_Dsg_Unt_Wghtd_{y}"] = round(unit_price, 4)
                r[f"Avg_Spnd_Per_Clm_{y}"] = round(s / round(claims, 0), 2)
                r[f"Avg_Spnd_Per_Bene_{y}"] = round(s / round(benes, 0), 2)
                r[f"Outlier_Flag_{y}"] = 0
            rows.append(r)
    df = pd.DataFrame(rows)
    df["Chg_Avg_Spnd_Per_Dsg_Unt_23_24"] = ""
    df["CAGR_Avg_Spnd_Per_Dsg_Unt_20_24"] = ""
    return df


if __name__ == "__main__":
    out = Path(__file__).with_name("sample_partd.csv")
    build().to_csv(out, index=False)
    print(f"wrote {out}")
