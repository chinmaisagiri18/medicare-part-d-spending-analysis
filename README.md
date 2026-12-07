# Medicare Part D drug spending: what is driving the growth?

An analysis of the CMS **Medicare Part D Spending by Drug** data, delivered three ways for three audiences:
an **Excel model** for analysts, a **Tableau dashboard** for managers, and a **one-page memo** for executives.

> **Status:** pipeline, workbook and tests are built and run in CI on a synthetic fixture.
> The real-data run (CMS release covering 2020 to 2024) and the findings below are pending.

## The questions

1. Is spending growth driven by **price** (spending per dosage unit) or **volume** (units dispensed)?
2. How much spending sits in **single-source brands** versus **competitive generics**, and how do their unit costs move?
3. How **concentrated** is spending in a few drugs?
4. How much spending do the drugs picked for **Medicare price negotiation** cover, and what might negotiation save?

## Findings

_Pending the real-data run. See [`memo/exec_memo.md`](memo/exec_memo.md)._

## How it works

```
CMS data API ──► partd/download.py ──► data/raw/*.csv (wide: one block of columns per year)
                                   │
                partd/transform.py ├─► drug_year (long), drug (attributes), dq_results
                                   │     8 data-quality checks ─► docs/data_quality.md
                partd/analysis.py  ├─► drug_metrics, growth_bridge, segment_summary,
                                   │   yearly_totals, negotiation_summary
     partd/build_workbook.py  ─────┼─► excel/partd_spending_analysis.xlsx (8 sheets, formula-driven)
     reports/write_memo.py    ─────┼─► memo/exec_memo.md
     reports/export_for_tableau.py ┴─► tableau/data/*.csv ─► Tableau Public dashboard
```

### Price / volume decomposition

For each drug in both the first and last year, with P = spending per dosage unit and Q = dosage units:

| Effect | Formula |
|---|---|
| Price | (P₁ − P₀) × Q₀ |
| Volume | (Q₁ − Q₀) × P₀ |
| Interaction | (P₁ − P₀) × (Q₁ − Q₀) |

The three add up exactly to the change in spending. Drugs that entered or left Part D are separate bridge steps,
so the bridge reconciles to the dollar. Both Python and the workbook check this.

### The Excel workbook

| Sheet | What it shows | Excel techniques |
|---|---|---|
| Inputs | Every assumption in one place | Data validation, input colour coding, sourced notes |
| Dashboard | KPIs, drug lookup, trend charts | Dropdown + `INDEX`/`MATCH`, charts linked to formulas |
| Drug_Data | One row per drug | Excel Table, formula columns (CAGR, decomposition, `RANK`, `SUMIF` Pareto), conditional formatting |
| Bridge | Growth waterfall | `SUM`/`SUMIFS`, stacked-bar waterfall with hidden base, reconciliation check |
| Segments | Brand vs generic, by number of manufacturers | `SUMIFS`/`COUNTIFS`, data bars |
| Pareto | Top 50 drugs | `INDEX`/`MATCH` by rank, bar + line combo chart on two axes |
| Negotiation | Spending in scope, savings | Scenario levers, two-way sensitivity table, colour scale |

Only the CMS source columns are values; every other number is a formula, so changing an input updates the whole
workbook. A test recalculates the workbook in LibreOffice and checks that the Excel bridge equals the Python bridge.

### Data-quality checks

Errors stop the pipeline; warnings are reported in `docs/data_quality.md`.

- Every drug has an "Overall" row; keys are unique after reshaping; no negative measures; claims ≥ beneficiaries.
- The Overall row equals the sum of its manufacturer rows (0.5% tolerance).
- Published average spend per claim matches spending ÷ claims (1% tolerance).
- Suppressed beneficiary counts and CMS outlier flags are counted; outlier drugs are left out of unit-cost trends.

## Run it

```bash
make setup && source .venv/bin/activate
make all          # download, transform, analyze, workbook, memo, Tableau CSVs
make sample       # offline run on the synthetic fixture
make test
```

If the CMS API is unreachable, download the CSV from the
[dataset page](https://data.cms.gov/summary-statistics-on-use-and-payments/medicare-medicaid-spending-by-drug/medicare-part-d-spending-by-drug)
and run `python -m partd.transform --csv path/to/file.csv`, then the remaining steps.

## Caveats

- **Gross, not net.** CMS spending includes plan, beneficiary and subsidy payments, before manufacturer rebates,
  which are not published by drug. Savings figures against gross spending are upper bounds.
- **Units differ across drugs**, so unit cost is only compared within a drug over time.
- **Name type** is a proxy: a drug sold under its generic name counts as generic.
- The negotiation list and the 2026 discounts come from CMS ([selected drugs](https://www.cms.gov/priorities/medicare-prescription-drug-affordability/overview/medicare-drug-price-negotiation-program/selected-drugs-negotiated-prices),
  [2026 fact sheet](https://cms.gov/files/document/fact-sheet-negotiated-prices-initial-price-applicability-year-2026.pdf)); see `reference/`.
- `tests/fixtures/sample_partd.csv` is **synthetic** and only for tests.

## Repository layout

```
partd/        download, transform + DQ checks, analysis, workbook builder
reports/      memo writer, Tableau export
reference/    negotiated drug list with sources
excel/        the workbook (generated)
memo/         the executive memo (generated)
tableau/      dashboard build guide
docs/         data-quality report (generated)
tests/        pytest suite + synthetic fixture
```
