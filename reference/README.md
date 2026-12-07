# Reference data

`negotiated_drugs.csv` lists the drugs selected for the first two cycles of the
Medicare Drug Price Negotiation Program, and is used to flag them in the analysis.

- Selected drugs, both cycles: [CMS, Selected Drugs and Negotiated Prices](https://www.cms.gov/priorities/medicare-prescription-drug-affordability/overview/medicare-drug-price-negotiation-program/selected-drugs-negotiated-prices)
- Discounts from 2023 list price, 2026 cycle: [CMS fact sheet, negotiated prices for 2026](https://cms.gov/files/document/fact-sheet-negotiated-prices-initial-price-applicability-year-2026.pdf).
  CMS estimates these prices would have cut 2023 net spending on the ten drugs by about 22%, or $6 billion.
- The 2027 cycle discounts are left blank. The Excel scenario sheet takes them as inputs.

`brand_prefixes` is matched, case-insensitively, against the start of `Brnd_Name`. A pipe separates alternatives.
