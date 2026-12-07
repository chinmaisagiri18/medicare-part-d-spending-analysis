"""Download the CMS "Medicare Part D Spending by Drug" table.

Source: https://data.cms.gov/summary-statistics-on-use-and-payments/medicare-medicaid-spending-by-drug/medicare-part-d-spending-by-drug

The CMS data API serves the latest release as JSON, 5,000 rows a page.
The file is wide: one row per brand / generic / manufacturer, with a block of
columns per year (Tot_Spndng_2024, Tot_Clms_2024, ...). Manufacturer rows sit
next to an "Overall" row per drug.

If the API is unreachable, download the CSV from the page above and pass it to
`python -m partd.transform --csv path/to/file.csv` instead.
"""
from __future__ import annotations

import argparse
import time
from pathlib import Path

import pandas as pd
import requests

DATASET_ID = "7e0b4365-fd63-4a29-8f5e-e0ac9f66a81b"
API = f"https://data.cms.gov/data-api/v1/dataset/{DATASET_ID}/data"
PAGE = 5000
RAW_PATH = Path("data/raw/partd_spending_by_drug.csv")


def fetch(session: requests.Session | None = None, page_size: int = PAGE) -> pd.DataFrame:
    s = session or requests.Session()
    s.headers.setdefault("User-Agent", "partd-portfolio-analysis/1.0")
    rows: list[dict] = []
    offset = 0
    while True:
        for attempt in range(5):
            r = s.get(API, params={"size": page_size, "offset": offset}, timeout=120)
            if r.status_code < 500 and r.status_code != 429:
                break
            time.sleep(2 ** attempt)
        r.raise_for_status()
        batch = r.json()
        if not batch:
            break
        rows.extend(batch)
        print(f"  fetched {len(rows):,} rows")
        if len(batch) < page_size:
            break
        offset += page_size
    if not rows:
        raise RuntimeError("CMS API returned no rows")
    return pd.DataFrame(rows)


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--out", type=Path, default=RAW_PATH)
    args = ap.parse_args()
    df = fetch()
    args.out.parent.mkdir(parents=True, exist_ok=True)
    df.to_csv(args.out, index=False)
    print(f"wrote {len(df):,} rows x {df.shape[1]} columns to {args.out}")


if __name__ == "__main__":
    main()
