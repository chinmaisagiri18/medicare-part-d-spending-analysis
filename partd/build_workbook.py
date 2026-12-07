"""Build the Excel workbook: excel/partd_spending_analysis.xlsx

Every number past the Drug_Data source columns is an Excel formula, so the
workbook recalculates when an input changes. Sheets:

  About         purpose, source, colour legend, caveats
  Inputs        scenario levers and the analysis window
  Dashboard     KPIs, a drug lookup (dropdown + INDEX/MATCH), spending trend chart
  Drug_Data     one row per drug: CMS source values + formula columns
                (CAGR, unit cost, price / volume decomposition, rank, Pareto share)
  Bridge        spending-growth bridge (waterfall) built with SUM / SUMIFS
  Segments      brand vs generic x number of manufacturers, with SUMIFS / COUNTIFS
  Pareto        top 50 drugs and cumulative share (combo chart)
  Negotiation   drugs picked for Medicare price negotiation: savings scenario and
                a two-way sensitivity table
"""
from __future__ import annotations

import argparse
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

from partd.transform import load_negotiated

PROCESSED = Path("data/processed")
OUT = Path("excel/partd_spending_analysis.xlsx")

FONT = "Arial"
F = Font(name=FONT, size=10)
F_BOLD = Font(name=FONT, size=10, bold=True)
F_TITLE = Font(name=FONT, size=14, bold=True)
F_INPUT = Font(name=FONT, size=10, color="0000FF")
F_LINK = Font(name=FONT, size=10, color="008000")
F_NOTE = Font(name=FONT, size=9, italic=True, color="595959")
FILL_KEY = PatternFill("solid", fgColor="FFFF00")
FILL_HEAD = PatternFill("solid", fgColor="1F3864")
F_HEAD = Font(name=FONT, size=10, bold=True, color="FFFFFF")
FILL_KPI = PatternFill("solid", fgColor="F2F2F2")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)

USD = '$#,##0;($#,##0);"-"'
USD_M = '$#,##0.0,,"M";($#,##0.0,,"M");"-"'
USD_B = '$#,##0.00,,,"B";($#,##0.00,,,"B");"-"'
USD_2 = '$#,##0.00;($#,##0.00);"-"'
PCT = '0.0%;-0.0%;"-"'
NUM = '#,##0;(#,##0);"-"'


def head(ws, row, labels, col=1):
    for i, lab in enumerate(labels):
        c = ws.cell(row=row, column=col + i, value=lab)
        c.font, c.fill = F_HEAD, FILL_HEAD
        c.alignment = Alignment(wrap_text=True, vertical="center")


def put(ws, ref, value, font=F, fmt=None, fill=None, comment=None):
    c = ws[ref]
    c.value = value
    c.font = font
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if comment:
        c.comment = Comment(comment, "analysis")
    return c


def widths(ws, mapping):
    for col, w in mapping.items():
        ws.column_dimensions[col].width = w


def chart_clean(ch, axes=True):
    ch.roundedCorners = False
    if ch.legend is not None:
        ch.legend.overlay = False
    if ch.title is not None:
        ch.title.overlay = False
    if axes:
        ch.x_axis.delete = False
        ch.y_axis.delete = False


# --------------------------------------------------------------------------- data
def load(processed: Path) -> tuple[pd.DataFrame, list[int]]:
    dy = pd.read_csv(processed / "drug_year.csv")
    drug = pd.read_csv(processed / "drug.csv")
    ov = dy[dy["is_overall"]]
    years = sorted(ov["year"].unique().tolist())
    wide = ov.pivot_table(index="drug_id", columns="year", values="total_spending", aggfunc="sum")
    wide.columns = [f"spend_{y}" for y in wide.columns]
    y0, y1 = years[0], years[-1]

    def pick(year, col):
        return ov[ov["year"] == year].set_index("drug_id")[col]

    d = drug.set_index("drug_id").join(wide, how="inner")
    d["units_first"] = pick(y0, "total_dosage_units")
    d["units_last"] = pick(y1, "total_dosage_units")
    d["claims_last"] = pick(y1, "total_claims")
    d["benes_last"] = pick(y1, "total_beneficiaries")
    flag0 = pick(y0, "outlier_flag").reindex(d.index).fillna(0)
    flag1 = pick(y1, "outlier_flag").reindex(d.index).fillna(0)
    d["outlier"] = ((flag0 == 1) | (flag1 == 1)).astype(int)
    d["name_type"] = d["is_generic_name"].map({True: "Generic name", False: "Brand name"})
    d = d.sort_values(f"spend_{y1}", ascending=False, na_position="last").reset_index()
    return d, years


# --------------------------------------------------------------------------- sheets
def build(processed: Path = PROCESSED, out: Path = OUT) -> Path:
    d, years = load(processed)
    y0, y1 = years[0], years[-1]
    n = len(d)
    last_row = n + 1
    wb = Workbook()

    about = wb.active
    about.title = "About"
    inputs = wb.create_sheet("Inputs")
    dash = wb.create_sheet("Dashboard")
    data = wb.create_sheet("Drug_Data")
    bridge = wb.create_sheet("Bridge")
    seg = wb.create_sheet("Segments")
    pareto = wb.create_sheet("Pareto")
    neg = wb.create_sheet("Negotiation")

    # ---- Drug_Data -----------------------------------------------------------
    src_cols = (["Drug ID", "Brand name", "Generic name", "Manufacturers", "Competition",
                 "Name type", "Negotiation group", "Negotiation cycle"]
                + [f"Spending {y}" for y in years]
                + [f"Dosage units {y0}", f"Dosage units {y1}", f"Claims {y1}",
                   f"Beneficiaries {y1}", "Unit-cost outlier"])
    calc_cols = ["Status", "Spending CAGR", f"Unit cost {y0}", f"Unit cost {y1}", "Unit cost CAGR",
                 "Price effect", "Volume effect", "Interaction", "Spending change",
                 f"Share of {y1}", f"Rank {y1}", "Cumulative share"]
    head(data, 1, src_cols + calc_cols)
    col = {name: L(i + 1) for i, name in enumerate(src_cols + calc_cols)}
    S0, S1 = col[f"Spending {y0}"], col[f"Spending {y1}"]
    Q0, Q1 = col[f"Dosage units {y0}"], col[f"Dosage units {y1}"]
    ST, OUTL = col["Status"], col["Unit-cost outlier"]
    UC0, UC1 = col[f"Unit cost {y0}"], col[f"Unit cost {y1}"]
    rng = lambda c: f"Drug_Data!${c}$2:${c}${last_row}"  # noqa: E731

    def val(x):
        return None if pd.isna(x) else x

    for i, r in enumerate(d.itertuples(index=False), start=2):
        rd = r._asdict()
        row = [rd["drug_id"], rd["brand_name"], rd["generic_name"], val(rd["tot_mftr"]),
               rd["competition"], rd["name_type"], val(rd["negotiation_group"]),
               val(rd["negotiation_cycle"])]
        row += [val(rd.get(f"spend_{y}")) for y in years]
        row += [val(rd["units_first"]), val(rd["units_last"]), val(rd["claims_last"]),
                val(rd["benes_last"]), int(rd["outlier"])]
        for j, v in enumerate(row, start=1):
            data.cell(row=i, column=j, value=v).font = F
        span = "Inputs!$B$6"
        total = "Bridge!$C$11"
        f = {
            "Status": f'=IF(AND(N({S0}{i})>0,N({S1}{i})>0),IF(AND(N({Q0}{i})>0,N({Q1}{i})>0),'
                      f'"in both years","in both years (units missing)"),IF(N({S1}{i})>0,"new to Part D","left Part D"))',
            "Spending CAGR": f'=IF(AND(N({S0}{i})>0,N({S1}{i})>0),({S1}{i}/{S0}{i})^(1/{span})-1,"")',
            f"Unit cost {y0}": f'=IF(N({Q0}{i})>0,{S0}{i}/{Q0}{i},"")',
            f"Unit cost {y1}": f'=IF(N({Q1}{i})>0,{S1}{i}/{Q1}{i},"")',
            "Unit cost CAGR": f'=IF(AND({OUTL}{i}=0,N({UC0}{i})>0,N({UC1}{i})>0),({UC1}{i}/{UC0}{i})^(1/{span})-1,"")',
            "Price effect": f'=IF({ST}{i}="in both years",({UC1}{i}-{UC0}{i})*{Q0}{i},0)',
            "Volume effect": f'=IF({ST}{i}="in both years",({Q1}{i}-{Q0}{i})*{UC0}{i},0)',
            "Interaction": f'=IF({ST}{i}="in both years",({UC1}{i}-{UC0}{i})*({Q1}{i}-{Q0}{i}),0)',
            "Spending change": f"=N({S1}{i})-N({S0}{i})",
            f"Share of {y1}": f"=N({S1}{i})/{total}",
            f"Rank {y1}": f'=IF(N({S1}{i})>0,RANK({S1}{i},${S1}$2:${S1}${last_row},0),"")',
            "Cumulative share": f'=IF(N({S1}{i})>0,SUMIF(${S1}$2:${S1}${last_row},">="&{S1}{i})/{total},"")',
        }
        for name, formula in f.items():
            data[f"{col[name]}{i}"] = formula
            data[f"{col[name]}{i}"].font = F

    fmts = {**{f"Spending {y}": USD for y in years},
            f"Dosage units {y0}": NUM, f"Dosage units {y1}": NUM, f"Claims {y1}": NUM,
            f"Beneficiaries {y1}": NUM, "Spending CAGR": PCT, f"Unit cost {y0}": USD_2,
            f"Unit cost {y1}": USD_2, "Unit cost CAGR": PCT, "Price effect": USD,
            "Volume effect": USD, "Interaction": USD, "Spending change": USD,
            f"Share of {y1}": PCT, f"Rank {y1}": "0", "Cumulative share": PCT}
    for name, fmt in fmts.items():
        for i in range(2, last_row + 1):
            data[f"{col[name]}{i}"].number_format = fmt
    tbl = Table(displayName="tblDrugs", ref=f"A1:{L(len(src_cols) + len(calc_cols))}{last_row}")
    tbl.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
    data.add_table(tbl)
    data.freeze_panes = "C2"
    data.row_dimensions[1].height = 30
    for j in range(1, len(src_cols) + len(calc_cols) + 1):
        data.column_dimensions[L(j)].width = 14
    data.column_dimensions["A"].hidden = True
    widths(data, {"B": 26, "C": 28, "G": 20, ST: 22})
    data.conditional_formatting.add(f"{col['Spending CAGR']}2:{col['Spending CAGR']}{last_row}",
                                    ColorScaleRule(start_type="num", start_value=-0.2, start_color="5B9BD5",
                                                   mid_type="num", mid_value=0, mid_color="FFFFFF",
                                                   end_type="num", end_value=0.3, end_color="ED7D31"))
    data.conditional_formatting.add(f"{col['Unit cost CAGR']}2:{col['Unit cost CAGR']}{last_row}",
                                    CellIsRule(operator="greaterThan", formula=["Inputs!$B$10"],
                                               fill=PatternFill("solid", fgColor="F8CBAD")))

    # ---- Inputs ---------------------------------------------------------------
    widths(inputs, {"A": 52, "B": 16, "C": 70})
    put(inputs, "A1", "Inputs and assumptions", F_TITLE)
    put(inputs, "A2", "Blue = input you can change. Yellow = key assumption. Black = formula.", F_NOTE)
    head(inputs, 3, ["Item", "Value", "Note / source"])
    rows = [
        (4, "First year in the data", y0, F_INPUT, "0", None, "Detected from the CMS file"),
        (5, "Last year in the data", y1, F_INPUT, "0", None, "Detected from the CMS file"),
        (6, "Years between first and last (CAGR periods)", "=B5-B4", F, "0", None, "Formula"),
        (8, "Assumed net discount, negotiated drugs", 0.22, F_INPUT, PCT, FILL_KEY,
         "CMS estimated the 2026 negotiated prices would have cut 2023 net spending on the first ten "
         "drugs by 22% (CMS fact sheet, negotiated prices for 2026). Used as the default for every drug."),
        (9, "Utilisation change after negotiation", 0.0, F_INPUT, PCT, FILL_KEY,
         "Change in volume once prices fall. 0% = same use as the last year."),
        (10, "Unit-cost growth alert threshold (per year)", 0.10, F_INPUT, PCT, None,
         "Drug_Data highlights unit-cost CAGR above this"),
        (12, "Pareto cut-off (share of spending)", 0.80, F_INPUT, PCT, None,
         "Dashboard counts the drugs that make up this share"),
    ]
    for r, label, value, font, fmt, fill, note in rows:
        put(inputs, f"A{r}", label)
        put(inputs, f"B{r}", value, font, fmt, fill)
        put(inputs, f"C{r}", note, F_NOTE)
        inputs[f"C{r}"].alignment = Alignment(wrap_text=True, vertical="top")
    dv = DataValidation(type="decimal", operator="between", formula1="0", formula2="1",
                        showErrorMessage=True, error="Enter a share between 0% and 100%")
    inputs.add_data_validation(dv)
    for ref in ("B8", "B10", "B12"):
        dv.add(ref)
    dv2 = DataValidation(type="decimal", operator="between", formula1="-1", formula2="5")
    inputs.add_data_validation(dv2)
    dv2.add("B9")

    # ---- Bridge -----------------------------------------------------------------
    widths(bridge, {"A": 4, "B": 40, "C": 18, "D": 16, "E": 16, "F": 16})
    put(bridge, "B1", f"What drove the change in Part D spending, {y0} to {y1}", F_TITLE)
    put(bridge, "B2", "Price effect = change in spending per dosage unit x first-year units. "
                      "Volume effect = change in units x first-year unit cost.", F_NOTE)
    head(bridge, 3, ["Step", "Amount", "Base (hidden bar)", "Increase", "Decrease"], col=2)
    sr = lambda c: rng(col[c])  # noqa: E731
    steps = [
        (4, f"{y0} spending", f"=SUM({rng(S0)})"),
        (5, "Price (unit cost) change", f"=SUM({sr('Price effect')})"),
        (6, "Volume (dosage units) change", f"=SUM({sr('Volume effect')})"),
        (7, "Price x volume interaction", f"=SUM({sr('Interaction')})"),
        (8, "Drugs with missing units (unsplit)",
         f'=SUMIFS({sr("Spending change")},{rng(ST)},"in both years (units missing)")'),
        (9, "New to Part D", f'=SUMIFS({rng(S1)},{rng(ST)},"new to Part D")'),
        (10, "Left Part D", f'=-SUMIFS({rng(S0)},{rng(ST)},"left Part D")'),
        (11, f"{y1} spending", f"=SUM({rng(S1)})"),
    ]
    for r, label, formula in steps:
        put(bridge, f"B{r}", label, F_BOLD if r in (4, 11) else F)
        put(bridge, f"C{r}", formula, F, USD_B)
        if r in (4, 11):
            put(bridge, f"D{r}", 0, F, USD_B)
            put(bridge, f"E{r}", f"=C{r}", F, USD_B)
            put(bridge, f"F{r}", 0, F, USD_B)
        else:
            # running total before this step = first-year total + earlier steps
            put(bridge, f"D{r}", f"=IF(C{r}>=0,$C$4+SUM($C$5:C{r})-C{r},$C$4+SUM($C$5:C{r}))", F, USD_B)
            put(bridge, f"E{r}", f"=MAX(C{r},0)", F, USD_B)
            put(bridge, f"F{r}", f"=MAX(-C{r},0)", F, USD_B)
    put(bridge, "B13", "Check: first year + steps - last year (should be 0)", F_NOTE)
    put(bridge, "C13", "=C4+SUM(C5:C10)-C11", F, USD)
    put(bridge, "B14", "Share of growth from price", F_BOLD)
    put(bridge, "C14", "=IF(C11<>C4,C5/(C11-C4),0)", F, PCT)
    put(bridge, "B15", "Share of growth from volume", F_BOLD)
    put(bridge, "C15", "=IF(C11<>C4,C6/(C11-C4),0)", F, PCT)

    ch = BarChart()
    ch.type, ch.grouping, ch.overlap = "col", "stacked", 100
    ch.title = f"Spending bridge, {y0} to {y1}"
    ch.add_data(Reference(bridge, min_col=4, max_col=6, min_row=3, max_row=11), titles_from_data=True)
    ch.set_categories(Reference(bridge, min_col=2, min_row=4, max_row=11))
    base, inc, dec = ch.series
    base.graphicalProperties.noFill = True
    base.graphicalProperties.line.noFill = True
    inc.graphicalProperties.solidFill = "2E75B6"
    dec.graphicalProperties.solidFill = "C00000"
    ch.legend = None
    ch.y_axis.numFmt = USD_B
    ch.y_axis.title = "Spending"
    ch.height, ch.width = 9, 22
    chart_clean(ch)
    bridge.add_chart(ch, "B17")

    # ---- Segments ---------------------------------------------------------------
    widths(seg, {"A": 16, "B": 14, "C": 10, "D": 16, "E": 16, "F": 12, "G": 14, "H": 14, "I": 16, "J": 16})
    put(seg, "A1", "Where the money goes: brand vs generic, by number of manufacturers", F_TITLE)
    put(seg, "A2", "Name type compares the brand and generic names in CMS: if they match, the drug is sold "
                   "under its generic name. Manufacturers = Tot_Mftr for the drug.", F_NOTE)
    head(seg, 4, ["Name type", "Competition", "Drugs", f"Spending {y0}", f"Spending {y1}",
                  f"Share {y1}", "Spending CAGR", "Price effect", "Volume effect", "Price share of change"])
    segs = [(a, b) for a in ("Brand name", "Generic name") for b in ("1 maker", "2-3 makers", "4+ makers")]
    NT, CP = rng(col["Name type"]), rng(col["Competition"])
    for k, (a, b) in enumerate(segs, start=5):
        put(seg, f"A{k}", a)
        put(seg, f"B{k}", b)
        crit = f'{NT},$A{k},{CP},$B{k}'
        put(seg, f"C{k}", f"=COUNTIFS({crit})", F, NUM)
        put(seg, f"D{k}", f"=SUMIFS({rng(S0)},{crit})", F, USD_M)
        put(seg, f"E{k}", f"=SUMIFS({rng(S1)},{crit})", F, USD_M)
        put(seg, f"F{k}", f"=E{k}/$E$11", F, PCT)
        put(seg, f"G{k}", f'=IF(AND(D{k}>0,E{k}>0),(E{k}/D{k})^(1/Inputs!$B$6)-1,"")', F, PCT)
        put(seg, f"H{k}", f"=SUMIFS({sr('Price effect')},{crit})", F, USD_M)
        put(seg, f"I{k}", f"=SUMIFS({sr('Volume effect')},{crit})", F, USD_M)
        put(seg, f"J{k}", f'=IF(E{k}<>D{k},H{k}/(E{k}-D{k}),"")', F, PCT)
    put(seg, "A11", "Total", F_BOLD)
    for c in "CDEHI":
        put(seg, f"{c}11", f"=SUM({c}5:{c}10)", F_BOLD, NUM if c == "C" else USD_M)
    put(seg, "F11", "=SUM(F5:F10)", F_BOLD, PCT)
    put(seg, "G11", '=IF(AND(D11>0,E11>0),(E11/D11)^(1/Inputs!$B$6)-1,"")', F_BOLD, PCT)
    put(seg, "A12", "Check: total equals the Bridge last-year total (should be 0)", F_NOTE)
    put(seg, "E12", "=E11-Bridge!C11", F, USD)
    seg.conditional_formatting.add("F5:F10", DataBarRule(start_type="num", start_value=0, end_type="num",
                                                         end_value=1, color="5B9BD5"))
    sc = BarChart()
    sc.type, sc.title = "bar", f"Share of {y1} spending by segment"
    sc.add_data(Reference(seg, min_col=6, min_row=4, max_row=10), titles_from_data=True)
    sc.set_categories(Reference(seg, min_col=1, max_col=2, min_row=5, max_row=10))
    sc.legend = None
    sc.y_axis.numFmt = "0%"
    sc.height, sc.width = 8, 18
    chart_clean(sc)
    seg.add_chart(sc, "A15")

    # ---- Pareto -----------------------------------------------------------------
    widths(pareto, {"A": 7, "B": 28, "C": 28, "D": 16, "E": 12, "F": 14, "G": 14})
    put(pareto, "A1", f"Top 50 drugs by {y1} spending", F_TITLE)
    put(pareto, "A2", "Pulled from Drug_Data by rank with INDEX/MATCH, so it re-sorts if the data changes.", F_NOTE)
    head(pareto, 3, ["Rank", "Brand", "Generic", f"Spending {y1}", "Share", "Cumulative", "Spending CAGR"])
    RK = rng(col[f"Rank {y1}"])
    top = min(50, n)
    for k in range(4, 4 + top):
        rank = k - 3
        put(pareto, f"A{k}", rank, F, "0")
        m = f"MATCH($A{k},{RK},0)"
        put(pareto, f"B{k}", f'=IFERROR(INDEX({rng("B")},{m}),"")')
        put(pareto, f"C{k}", f'=IFERROR(INDEX({rng("C")},{m}),"")')
        put(pareto, f"D{k}", f"=IFERROR(INDEX({rng(S1)},{m}),0)", F, USD_M)
        put(pareto, f"E{k}", f"=D{k}/Bridge!$C$11", F, PCT)
        put(pareto, f"F{k}", f"=SUM($E$4:E{k})", F, PCT)
        put(pareto, f"G{k}", f'=IFERROR(INDEX({rng(col["Spending CAGR"])},{m}),"")', F, PCT)
    end = 3 + top
    bar = BarChart()
    bar.title = f"Top 20 drugs: spending and cumulative share, {y1}"
    bar.add_data(Reference(pareto, min_col=4, min_row=3, max_row=min(23, end)), titles_from_data=True)
    bar.set_categories(Reference(pareto, min_col=2, min_row=4, max_row=min(23, end)))
    bar.y_axis.numFmt = USD_B
    bar.y_axis.majorGridlines = None
    line = LineChart()
    line.add_data(Reference(pareto, min_col=6, min_row=3, max_row=min(23, end)), titles_from_data=True)
    line.y_axis.axId = 200
    line.y_axis.numFmt = "0%"
    line.y_axis.crosses = "max"
    line.y_axis.delete = False
    bar += line
    bar.height, bar.width = 10, 26
    chart_clean(bar)
    pareto.add_chart(bar, "I3")

    # ---- Negotiation ------------------------------------------------------------
    ref = load_negotiated()
    widths(neg, {"A": 26, "B": 10, "C": 16, "D": 12, "E": 14, "F": 16, "G": 16, "H": 16})
    put(neg, "A1", "Medicare drug price negotiation: how much Part D spending is in scope", F_TITLE)
    put(neg, "A2", f"Spending is CMS gross spending in {y1}, before manufacturer rebates, so savings against it "
                   "overstate net savings. The net column uses the assumption on Inputs.", F_NOTE)
    head(neg, 4, ["Drug group", "Cycle", f"Spending {y1}", f"Share of {y1}", "List-price discount (CMS)",
                  "Savings vs gross (list discount)", "Estimated net savings", "Beneficiaries"])
    NG = rng(col["Negotiation group"])
    BN = rng(col[f"Beneficiaries {y1}"])
    for k, row in enumerate(ref.itertuples(), start=5):
        put(neg, f"A{k}", row.drug_group)
        put(neg, f"B{k}", int(row.cycle_year), F, "0")
        put(neg, f"C{k}", f"=SUMIFS({rng(S1)},{NG},$A{k})", F, USD_M)
        put(neg, f"D{k}", f"=C{k}/Bridge!$C$11", F, PCT)
        if pd.notna(row.list_price_discount_pct):
            put(neg, f"E{k}", float(row.list_price_discount_pct), F_INPUT, PCT,
                comment="Discount from 2023 list price. Source: CMS fact sheet, negotiated prices for 2026.")
            put(neg, f"F{k}", f"=C{k}*E{k}*(1+Inputs!$B$9)", F, USD_M)
        else:
            put(neg, f"E{k}", None, F_INPUT, PCT)
            put(neg, f"F{k}", f'=IF(ISNUMBER(E{k}),C{k}*E{k}*(1+Inputs!$B$9),"")', F, USD_M)
        put(neg, f"G{k}", f"=C{k}*Inputs!$B$8*(1+Inputs!$B$9)", F, USD_M)
        put(neg, f"H{k}", f"=SUMIFS({BN},{NG},$A{k})", F, NUM)
    last = 4 + len(ref)
    tot = last + 1
    put(neg, f"A{tot}", "Total, both cycles", F_BOLD)
    for c, fmt in (("C", USD_M), ("D", PCT), ("F", USD_M), ("G", USD_M), ("H", NUM)):
        put(neg, f"{c}{tot}", f"=SUM({c}5:{c}{last})", F_BOLD, fmt)
    for cyc, r in ((2026, tot + 1), (2027, tot + 2)):
        put(neg, f"A{r}", f"Cycle {cyc} drugs", F_BOLD)
        put(neg, f"C{r}", f"=SUMIFS(C5:C{last},B5:B{last},{cyc})", F, USD_M)
        put(neg, f"D{r}", f"=C{r}/Bridge!$C$11", F, PCT)
        put(neg, f"G{r}", f"=SUMIFS(G5:G{last},B5:B{last},{cyc})", F, USD_M)
    put(neg, f"A{tot + 3}", "Blank list-price discounts: CMS had not published them for this cycle "
                            "when this was built. Type one in to see the gross figure.", F_NOTE)
    neg.conditional_formatting.add(f"D5:D{last}", DataBarRule(start_type="num", start_value=0,
                                                              end_type="max", color="5B9BD5"))
    # two-way sensitivity: net discount (rows) x utilisation change (columns)
    s0 = tot + 6
    put(neg, f"A{s0 - 1}", "Sensitivity: estimated net savings, both cycles", F_BOLD)
    put(neg, f"A{s0}", "Net discount  \\  Utilisation change", F_BOLD)
    utils = [-0.10, 0.0, 0.10, 0.20]
    discounts = [0.10, 0.15, 0.22, 0.30, 0.40, 0.50]
    for j, u in enumerate(utils):
        put(neg, f"{L(2 + j)}{s0}", u, F_INPUT, PCT)
    for i2, dsc in enumerate(discounts, start=1):
        r = s0 + i2
        put(neg, f"A{r}", dsc, F_INPUT, PCT)
        for j in range(len(utils)):
            cl = L(2 + j)
            put(neg, f"{cl}{r}", f"=$C${tot}*$A{r}*(1+{cl}${s0})", F, USD_B)
    neg.conditional_formatting.add(f"B{s0 + 1}:{L(1 + len(utils))}{s0 + len(discounts)}",
                                   ColorScaleRule(start_type="min", start_color="FFFFFF",
                                                  end_type="max", end_color="63BE7B"))

    # ---- Dashboard --------------------------------------------------------------
    widths(dash, {"A": 2, "B": 36, "C": 16, "D": 16, "E": 16, "F": 3, "G": 24, "H": 20})
    put(dash, "B1", f"Medicare Part D drug spending, {y0} to {y1}", F_TITLE)
    put(dash, "B2", "Source: CMS Medicare Part D Spending by Drug. Gross spending before rebates.", F_NOTE)
    kpis = [
        (4, f"Part D spending, {y1}", "=Bridge!C11", USD_B),
        (5, f"Spending CAGR, {y0} to {y1}", "=(Bridge!C11/Bridge!C4)^(1/Inputs!B6)-1", PCT),
        (6, "Share of growth from price", "=Bridge!C14", PCT),
        (7, "Share of growth from volume", "=Bridge!C15", PCT),
        (8, f"Drugs with {y1} spending", f'=COUNTIF({rng(S1)},">0")', NUM),
        (9, "Top 10 drugs' share of spending", "=Pareto!F13", PCT),
        (10, "Drugs that make up the Pareto cut-off", f'=COUNTIFS({rng(col["Cumulative share"])},"<="&Inputs!B12)+1', NUM),
        (11, "Share of spending on negotiated drugs", f"=Negotiation!D{tot}", PCT),
        (12, "Estimated net savings, negotiated drugs", f"=Negotiation!G{tot}", USD_B),
    ]
    head(dash, 3, ["Headline", "Value"], col=2)
    for r, label, formula, fmt in kpis:
        put(dash, f"B{r}", label, F, fill=FILL_KPI)
        put(dash, f"C{r}", formula, F_LINK, fmt, FILL_KPI)
        dash[f"B{r}"].border = dash[f"C{r}"].border = BOX

    # drug lookup with a dropdown of the top 100 drugs
    put(dash, "G3", "Drug lookup (pick a drug)", F_BOLD)
    first_pick = d["brand_name"].iloc[0] if n else ""
    put(dash, "H3", first_pick, F_INPUT, fill=FILL_KEY)
    lst = DataValidation(type="list", formula1=f"=Drug_Data!$B$2:$B${min(101, last_row)}", allow_blank=False)
    dash.add_data_validation(lst)
    lst.add("H3")
    m = f"MATCH($H$3,{rng('B')},0)"
    look = [
        (4, "Generic name", f'=IFERROR(INDEX({rng("C")},{m}),"not found")', None),
        (5, "Manufacturers", f'=IFERROR(INDEX({rng("D")},{m}),"")', NUM),
        (6, f"Spending {y1}", f"=IFERROR(INDEX({rng(S1)},{m}),0)", USD_M),
        (7, f"Rank {y1}", f'=IFERROR(INDEX({rng(col[f"Rank {y1}"])},{m}),"")', "0"),
        (8, "Spending CAGR", f'=IFERROR(INDEX({rng(col["Spending CAGR"])},{m}),"")', PCT),
        (9, "Unit cost CAGR", f'=IFERROR(INDEX({rng(col["Unit cost CAGR"])},{m}),"")', PCT),
        (10, "Price effect", f'=IFERROR(INDEX({rng(col["Price effect"])},{m}),"")', USD_M),
        (11, "Volume effect", f'=IFERROR(INDEX({rng(col["Volume effect"])},{m}),"")', USD_M),
        (12, "Negotiation group", f'=IFERROR(IF(INDEX({rng("G")},{m})="","not selected",INDEX({rng("G")},{m})),"")', None),
    ]
    for r, label, formula, fmt in look:
        put(dash, f"G{r}", label)
        put(dash, f"H{r}", formula, F_LINK, fmt)
    # yearly trend for the chart
    put(dash, "B15", "Spending by year", F_BOLD)
    head(dash, 16, ["Year", "All drugs", "Negotiated drugs", "Selected drug"], col=2)
    for k, y in enumerate(years):
        r = 17 + k
        c = col[f"Spending {y}"]
        put(dash, f"B{r}", str(y))
        put(dash, f"C{r}", f"=SUM({rng(c)})", F, USD_B)
        put(dash, f"D{r}", f'=SUMIFS({rng(c)},{rng(col["Negotiation cycle"])},">0")', F, USD_B)
        put(dash, f"E{r}", f"=IFERROR(INDEX({rng(c)},{m}),0)", F, USD_M)
    yl = 16 + len(years)
    lc = LineChart()
    lc.title = "Part D gross spending by year"
    lc.add_data(Reference(dash, min_col=3, max_col=4, min_row=16, max_row=yl), titles_from_data=True)
    lc.set_categories(Reference(dash, min_col=2, min_row=17, max_row=yl))
    lc.y_axis.numFmt = USD_B
    lc.height, lc.width = 8, 16
    chart_clean(lc)
    dash.add_chart(lc, "B24")
    dc = BarChart()
    dc.title = "Selected drug: spending by year"
    dc.add_data(Reference(dash, min_col=5, min_row=16, max_row=yl), titles_from_data=True)
    dc.set_categories(Reference(dash, min_col=2, min_row=17, max_row=yl))
    dc.legend = None
    dc.y_axis.numFmt = USD_M
    dc.dataLabels = DataLabelList()
    dc.dataLabels.showVal = False
    dc.height, dc.width = 8, 14
    chart_clean(dc)
    dash.add_chart(dc, "G24")

    # ---- About ------------------------------------------------------------------
    widths(about, {"A": 2, "B": 110})
    lines = [
        ("Medicare Part D drug spending analysis", F_TITLE),
        (f"Data: CMS Medicare Part D Spending by Drug, {y0} to {y1}, {n:,} drugs (one Overall row per drug).", F),
        ("https://data.cms.gov/summary-statistics-on-use-and-payments/medicare-medicaid-spending-by-drug/"
         "medicare-part-d-spending-by-drug", F_NOTE),
        ("", F),
        ("Questions this workbook answers", F_BOLD),
        ("1. Is Part D spending growth driven by higher prices per unit or by more units dispensed? (Bridge)", F),
        ("2. How much spending sits in single-source brands versus competitive generics? (Segments)", F),
        ("3. How concentrated is spending in a few drugs? (Pareto)", F),
        ("4. How much spending is covered by Medicare price negotiation, and what could it save? (Negotiation)", F),
        ("", F),
        ("How to use it", F_BOLD),
        ("Change blue cells on Inputs and Negotiation; everything else recalculates. Pick a drug on the "
         "Dashboard to look it up.", F),
        ("Colour legend: blue text = input, black = formula, green = link to another sheet, "
         "yellow fill = key assumption.", F),
        ("", F),
        ("Caveats", F_BOLD),
        ("Spending is gross: it includes plan, beneficiary and low-income subsidy payments, and is before "
         "manufacturer rebates, which CMS does not publish by drug.", F),
        ("Unit cost = spending / dosage units. Units differ across drugs (tablets, mL, pens), so unit costs "
         "compare a drug with itself over time, not drugs with each other.", F),
        ("Unit-cost CAGR is blank where CMS flags outlier records in the first or last year.", F),
        ("Negotiation savings are scenarios, not forecasts: they apply a discount to past gross spending.", F),
        ("", F),
        ("Built by partd/build_workbook.py. Source columns on Drug_Data are values from the CMS file; "
         "every other number is a formula.", F_NOTE),
    ]
    for i, (text, font) in enumerate(lines, start=1):
        put(about, f"B{i}", text, font)
        about[f"B{i}"].alignment = Alignment(wrap_text=True)

    for ws in wb.worksheets:
        ws.sheet_view.showGridLines = ws.title == "Drug_Data"
    wb.defined_names["TotalSpendLast"] = DefinedName("TotalSpendLast", attr_text="Bridge!$C$11")
    wb.calculation.fullCalcOnLoad = True
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    print(f"wrote {out} ({n:,} drugs, {len(wb.sheetnames)} sheets)")
    return out


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--processed", type=Path, default=PROCESSED)
    ap.add_argument("--out", type=Path, default=OUT)
    args = ap.parse_args()
    build(args.processed, args.out)


if __name__ == "__main__":
    main()
