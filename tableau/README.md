# Tableau dashboard: Part D spending drivers

Built in Tableau Public (free), which connects to text files. Run `make tableau` first;
it writes the CSVs below to `tableau/data/`.

| File | Grain | Used for |
|---|---|---|
| `yearly_totals.csv` | year | Spending trend, negotiated-drug share |
| `growth_bridge.csv` | bridge step | Waterfall |
| `drug_metrics.csv` | drug | Pareto, scatter, top movers |
| `segment_summary.csv` | name type x competition | Segment bars |
| `drug_year_overall.csv` | drug x year | Drug drill-down |
| `negotiation_summary.csv` | negotiated drug group | Negotiation view |

## Sheets to build

1. **Spending trend.** `yearly_totals`: Year on Columns, `Total Spending` and `Negotiated Drug Spending` as a dual-axis line (synchronise axes).
2. **Growth waterfall.** `growth_bridge`: `Step` on Columns sorted by `Order`. Create
   `Running = RUNNING_SUM(SUM([Amount]))` but reset for the end bars:
   `Bar Start = IF ATTR([Order]) = 1 OR ATTR([Order]) = MAX([Order]) THEN 0 ELSE RUNNING_SUM(SUM([Amount])) - SUM([Amount]) END`.
   Use a Gantt Bar mark with `Bar Start` on Rows and `Size = SUM([Amount])`. Colour by `SIGN([Amount])`.
3. **Pareto.** `drug_metrics`: `Brand Name` on Columns sorted by `Total Spending Last` descending, filtered to `Rank Last <= 50`.
   Bars = `SUM([Total Spending Last])`; dual-axis line = `RUNNING_SUM(SUM([Total Spending Last])) / TOTAL(SUM([Total Spending Last]))`.
   Add a reference line at 80%.
4. **Price vs volume scatter.** `drug_metrics` filtered to `Status = "in both years"`: `Unit Cost Cagr` on Columns,
   `Spending Cagr` on Rows, size = `Total Spending Last`, colour = `Competition`. Label the top 10 by spending.
5. **Segments.** `segment_summary`: `Name Type` and `Competition` on Rows, `Share Last` as bars, `Median Unit Cost Cagr` as a label.
6. **Negotiation savings.** `negotiation_summary`: create a parameter `Net Discount` (float, 0 to 0.8, step 0.01, default 0.22)
   and a calculated field `Estimated Savings = SUM([Spending Last]) * [Net Discount]`. Show the parameter control.

## Dashboard

One 1200 x 800 dashboard: headline KPIs across the top (text tiles from `yearly_totals`), trend and waterfall in the
middle, Pareto and scatter below, negotiation view with the parameter on the right. Use `Competition` as a dashboard
filter action from the Segments sheet to the scatter and Pareto. Add the caveat "Gross spending before rebates" in the footer.

Publish to Tableau Public and put the link in the main README.
