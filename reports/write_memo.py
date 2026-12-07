"""Write the one-page executive memo (memo/exec_memo.md) from the processed data.

The numbers are filled in from data/processed, so the memo always matches the
workbook. The wording of each finding adapts to what the data shows.
"""
from datetime import date
from pathlib import Path

import pandas as pd

SRC = Path("data/processed")
OUT = Path("memo/exec_memo.md")


def b(x: float) -> str:
    return f"${x / 1e9:,.1f}B"


def pct(x: float) -> str:
    return f"{x * 100:.0f}%"


def main() -> None:
    m = pd.read_csv(SRC / "drug_metrics.csv")
    bridge = pd.read_csv(SRC / "growth_bridge.csv").set_index("step")["amount"]
    seg = pd.read_csv(SRC / "segment_summary.csv")
    neg = pd.read_csv(SRC / "negotiation_summary.csv")
    yt = pd.read_csv(SRC / "yearly_totals.csv")
    y0, y1 = int(yt["year"].min()), int(yt["year"].max())
    s0, s1 = bridge[f"{y0} spending"], bridge[f"{y1} spending"]
    growth = s1 - s0
    cagr = (s1 / s0) ** (1 / (y1 - y0)) - 1
    price = bridge["Price (unit cost) change"]
    vol = bridge["Volume (dosage units) change"]
    price_share, vol_share = price / growth, vol / growth
    new_drugs = bridge["New to Part D"]
    new_share = new_drugs / growth
    driver = "more units dispensed" if vol > price else "higher spending per unit"

    top10 = m.nsmallest(10, "rank_last")
    top10_share = top10["share_last"].sum()
    n_80 = int((m["cum_share_last"] <= 0.8).sum()) + 1
    n_drugs = int((m["total_spending_last"] > 0).sum())

    brand1 = seg[(seg["name_type"] == "Brand name") & (seg["competition"] == "1 maker")]
    gen4 = seg[(seg["name_type"] == "Generic name") & (seg["competition"] == "4+ makers")]
    b1_share = float(brand1["share_last"].sum())
    g4_share = float(gen4["share_last"].sum())
    b1_unit = brand1["median_unit_cost_cagr"].iloc[0] if len(brand1) else float("nan")
    g4_unit = gen4["median_unit_cost_cagr"].iloc[0] if len(gen4) else float("nan")

    neg_total = neg["spending_last"].sum()
    neg_share = neg_total / s1
    c1 = neg.loc[neg["negotiation_cycle"] == 2026, "spending_last"].sum()
    c2 = neg.loc[neg["negotiation_cycle"] == 2027, "spending_last"].sum()
    top_neg = neg.iloc[0]

    gainers = m[m["status"] == "in both years"].nlargest(5, "spending_change")
    gain_lines = "\n".join(
        f"   | {r.brand_name} | {b(r.total_spending_first)} | {b(r.total_spending_last)} | {b(r.spending_change)} | "
        f"{b(r.price_effect)} | {b(r.volume_effect)} |" for r in gainers.itertuples())

    text = f"""# Memo: what is driving Medicare Part D drug spending

**To:** Pharmacy benefit and finance leadership (portfolio exercise)
**From:** Chinmai Sagiri, analyst
**Date:** {date.today():%B %-d, %Y}
**Data:** CMS Medicare Part D Spending by Drug, {y0} to {y1}. Gross spending, before manufacturer rebates.

## Bottom line

Part D gross drug spending rose from {b(s0)} in {y0} to {b(s1)} in {y1}, {pct(cagr)} a year.
Most of the {b(growth)} increase came from **{driver}**: volume explains {pct(vol_share)} of the growth and
unit cost explains {pct(price_share)}, and drugs new to Part D since {y0} add {b(new_drugs)}
({pct(new_share)} of the growth). Spending is concentrated: {n_80} of {n_drugs:,} drugs make up 80% of it,
and the drugs picked for Medicare price negotiation account for {pct(neg_share)} of {y1} spending.

## Findings

1. **Growth is mostly {"volume" if vol > price else "price"}.** Holding unit cost at {y0} levels, more units
   would have added {b(vol)}; higher unit costs on the same units added {b(price)}.
   The drugs that added the most spending:

   | Drug | {y0} | {y1} | Change | Price effect | Volume effect |
   |---|---:|---:|---:|---:|---:|
{gain_lines}

2. **Single-source brands carry the cost.** Brand-name drugs with one manufacturer were {pct(b1_share)} of {y1}
   spending, against {pct(g4_share)} for generics with four or more manufacturers. The median unit cost of a
   single-source brand grew {b1_unit * 100:.1f}% a year, against {g4_unit * 100:.1f}% for those generics.

3. **Negotiation covers a large, concentrated slice.** The 2026 cycle drugs were {b(c1)} of {y1} spending and the
   2027 cycle drugs {b(c2)}. The largest single group is {top_neg.negotiation_group} at
   {b(top_neg.spending_last)}. Applying CMS's own 22% net-savings estimate to all of it gives about
   {b(neg_total * 0.22)} a year, before any change in use.

## Recommendation

Track the negotiated drugs as their own cost line from 2026 and watch volume as closely as price: {'volume drove most of the growth, so ' if vol > price else ''}if use of these drugs keeps growing, part of the price cut will be offset. For the rest of the
portfolio, the biggest lever is moving volume from single-source brands to multi-source generics
where a clinically equivalent option exists.

## Caveats

- Gross spending overstates net cost, because rebates are not published by drug.
- Unit cost compares a drug with itself over time; dosage units differ across drugs.
- The 22% figure is CMS's estimate for the first ten drugs; the 2027 cycle may differ.
- Prepared as a portfolio analysis from public data; not advice to any plan or manufacturer.

Workbook: `excel/partd_spending_analysis.xlsx` (Inputs sheet holds every assumption).
"""
    OUT.parent.mkdir(parents=True, exist_ok=True)
    OUT.write_text(text)
    print(f"wrote {OUT}")


if __name__ == "__main__":
    main()
