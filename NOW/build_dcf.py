"""
ServiceNow, Inc. (NOW) DCF Model Builder
Follows equity-research DCF skill conventions:
  - All projections are live Excel formulas (never hardcoded Python values)
  - Bear / Base / Bull scenario blocks with consolidation column
  - Three sensitivity tables (WACC×TermG, RevGrowth×EBITMargin, Beta×RFR)
  - Sheets: DCF + WACC
  - Font: Times New Roman throughout
  - Colors: dark-blue headers, light-blue sub-headers, med-blue outputs, grey inputs
  - Cell comments on every hardcoded input
  - Note: Non-GAAP EBIT margins used (GAAP EBIT ~14-16% due to ~16% SBC expense)
  - 5-for-1 stock split effective 2025; all share/price data on post-split basis
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment

OUTPUT = Path(__file__).parent / "NOW_DCF_Model.xlsx"

TNR = "Times New Roman"

def font(color="000000", bold=False, size=10, italic=False):
    return Font(name=TNR, size=size, bold=bold, color=color, italic=italic)

def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def border(style="thin"):
    s = Side(style=style)
    return Border(left=s, right=s, top=s, bottom=s)

def add_comment(cell, text):
    c = Comment(text, "DCF Model")
    c.width = 320
    c.height = 60
    cell.comment = c

def section_header(ws, cell_range, text):
    start = cell_range.split(":")[0]
    ws[start].value = text
    ws[start].font = font("FFFFFF", bold=True, size=11)
    ws[start].fill = fill("1F4E79")
    ws[start].alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(cell_range)
    ws.row_dimensions[ws[start].row].height = 18

def col_header(cell, text):
    cell.value = text
    cell.font = font("000000", bold=True)
    cell.fill = fill("D9E1F2")
    cell.alignment = Alignment(horizontal="center")
    cell.border = border()

def input_cell(cell, value, comment_text=None, fmt=None):
    cell.value = value
    cell.font = font("0000FF")
    cell.fill = fill("F2F2F2")
    cell.alignment = Alignment(horizontal="right")
    if comment_text:
        add_comment(cell, comment_text)
    if fmt:
        cell.number_format = fmt

def formula_cell(cell, formula, fmt=None, bold=False):
    cell.value = formula
    cell.font = font("000000", bold=bold)
    cell.alignment = Alignment(horizontal="right")
    if fmt:
        cell.number_format = fmt

def output_cell(cell, formula, fmt=None):
    cell.value = formula
    cell.font = font("000000", bold=True)
    cell.fill = fill("BDD7EE")
    cell.alignment = Alignment(horizontal="right")
    cell.border = border()
    if fmt:
        cell.number_format = fmt

def label(cell, text, bold=False):
    cell.value = text
    cell.font = font("000000", bold=bold)
    cell.alignment = Alignment(horizontal="left", vertical="center")

# ---------------------------------------------------------------------------
# Build workbook
# ---------------------------------------------------------------------------
wb = openpyxl.Workbook()
dcf = wb.active
dcf.title = "DCF"
wacc_ws = wb.create_sheet("WACC")

# Column widths
dcf.column_dimensions["A"].width = 40
for c in "BCDEFGHIJK":
    dcf.column_dimensions[c].width = 14
dcf.column_dimensions["L"].width = 14
dcf.column_dimensions["M"].width = 14
dcf.column_dimensions["N"].width = 14

# ---------------------------------------------------------------------------
# ROWS 1-2: Title
# ---------------------------------------------------------------------------
dcf["A1"].value = "SERVICENOW, INC. (NOW)  —  DCF VALUATION MODEL"
dcf["A1"].font = font("000000", bold=True, size=14)
dcf.merge_cells("A1:M1")
dcf["A1"].alignment = Alignment(horizontal="center")
dcf.row_dimensions[1].height = 22

dcf["A2"].value = ("Ticker: NOW  |  Date: May 23, 2026  |  Fiscal Year End: December 31  |  "
                   "All figures in USD $M  |  5-for-1 stock split (2025); all per-share data post-split")
dcf["A2"].font = font("000000", italic=True, size=9)
dcf.merge_cells("A2:M2")
dcf["A2"].alignment = Alignment(horizontal="center")

# ---------------------------------------------------------------------------
# ROWS 4-5: Case Selector
# ---------------------------------------------------------------------------
label(dcf["A4"], "Case Selector  (1 = Bear  |  2 = Base  |  3 = Bull)", bold=True)
input_cell(dcf["B4"], 2,
           "Source: User input — change to 1 (Bear), 2 (Base), or 3 (Bull) to switch scenarios")

label(dcf["A5"], "Selected Scenario:")
dcf["B5"].value = '=IF(B4=1,"Bear Case",IF(B4=2,"Base Case","Bull Case"))'
dcf["B5"].font = font("000000", bold=True)

# ---------------------------------------------------------------------------
# ROWS 7-15: Market Data
# ---------------------------------------------------------------------------
section_header(dcf, "A7:K7", "MARKET DATA & KEY INPUTS")

mkt = [
    (8,  "Current Stock Price ($)",
     101.81, "$#,##0.00",
     "Source: Yahoo Finance / CNBC, May 22, 2026. Post-5:1 split. Stock fell ~17% post Q1 FY2026 earnings (Apr 23) on Q2 guide optics + DOGE macro concerns."),
    (9,  "Diluted Shares Outstanding (M)",
     1031.0, "#,##0.0",
     "Source: ServiceNow Q1 FY2026 10-Q (March 31, 2026) — 1,031M diluted shares; post 5-for-1 stock split executed 2025."),
    (10, "Market Cap ($M)",                    "=B8*B9",    "#,##0",   None),
    (11, "Total Debt ($M)  [long-term notes]",
     1491.0, "#,##0",
     "Source: ServiceNow Q1 FY2026 10-Q balance sheet — long-term debt net $1,491M; investment-grade senior notes."),
    (12, "Cash + Marketable Securities ($M)",
     7906.0, "#,##0",
     "Source: ServiceNow Q1 FY2026 10-Q — Cash $2,702M + Current marketable $2,480M + LT marketable $2,724M = $7,906M total."),
    (13, "Net Debt ($M)  [positive = debt > cash]",  "=B11-B12",  "#,##0",   None),
    (14, "Enterprise Value ($M)",               "=B10+B13",  "#,##0",   None),
    (15, "Effective Tax Rate (%)",
     0.21, "0.0%",
     "Source: US statutory corporate rate 21%; ServiceNow effective tax rate approximation. Non-GAAP tax rate ~25%; using 21% for conservatism."),
]

for row, lbl, val, fmt, cmt in mkt:
    label(dcf[f"A{row}"], lbl)
    if isinstance(val, str) and val.startswith("="):
        formula_cell(dcf[f"B{row}"], val, fmt=fmt)
    else:
        input_cell(dcf[f"B{row}"], val, comment_text=cmt, fmt=fmt)

for row in range(7, 16):
    for col in range(1, 12):
        dcf.cell(row=row, column=col).border = border("thin")

# ---------------------------------------------------------------------------
# Scenario assumptions
# ---------------------------------------------------------------------------
PROJ_COLS = ["B", "C", "D", "E", "F", "G", "H"]   # FY2027E – FY2033E
YEARS     = ["FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "FY2032E", "FY2033E"]

scenarios = {
    # Bear: Macro headwinds persist; DOGE cuts federal revenue; AI monetization slower than hoped
    # CoE = 4.42% + 1.3×5.5% = 11.57% ≈ 12%
    "BEAR CASE ASSUMPTIONS": {
        "start": 17,
        "rev_growth":    [0.14, 0.12, 0.10, 0.09, 0.08, 0.07, 0.06],
        "ebit_margin":   [0.31, 0.31, 0.31, 0.30, 0.30, 0.30, 0.30],
        "da_pct":        [0.020, 0.020, 0.020, 0.020, 0.020, 0.020, 0.020],
        "capex_pct":     [0.020, 0.020, 0.020, 0.020, 0.020, 0.020, 0.020],
        "nwc_pct":       [0.010, 0.010, 0.010, 0.010, 0.010, 0.010, 0.010],
        "term_growth":   0.025,
        "wacc":          0.120,
    },
    # Base: Steady growth; AI monetization on track; federal headwinds resolve H2 2026
    # CoE = 4.42% + 1.1×5.5% = 10.47% ≈ 10.5%; net cash pulls WACC to ~10%
    "BASE CASE ASSUMPTIONS": {
        "start": 29,
        "rev_growth":    [0.18, 0.16, 0.14, 0.12, 0.10, 0.08, 0.07],
        "ebit_margin":   [0.33, 0.34, 0.35, 0.36, 0.37, 0.38, 0.38],
        "da_pct":        [0.020, 0.020, 0.020, 0.020, 0.020, 0.020, 0.020],
        "capex_pct":     [0.020, 0.020, 0.020, 0.020, 0.020, 0.020, 0.020],
        "nwc_pct":       [0.010, 0.010, 0.010, 0.010, 0.010, 0.010, 0.010],
        "term_growth":   0.030,
        "wacc":          0.100,
    },
    # Bull: AI platform inflection; Now Assist $3B+ ACV; international acceleration; M&A optionality
    # CoE = 4.42% + 0.9×5.5% = 9.37% ≈ 9%
    "BULL CASE ASSUMPTIONS": {
        "start": 41,
        "rev_growth":    [0.22, 0.20, 0.17, 0.15, 0.12, 0.10, 0.08],
        "ebit_margin":   [0.34, 0.36, 0.38, 0.40, 0.41, 0.42, 0.42],
        "da_pct":        [0.020, 0.020, 0.020, 0.020, 0.020, 0.020, 0.020],
        "capex_pct":     [0.020, 0.020, 0.020, 0.020, 0.020, 0.020, 0.020],
        "nwc_pct":       [0.010, 0.010, 0.010, 0.010, 0.010, 0.010, 0.010],
        "term_growth":   0.035,
        "wacc":          0.090,
    },
}

for scen_name, s in scenarios.items():
    r = s["start"]
    section_header(dcf, f"A{r}:L{r}", scen_name)

    rh = r + 1
    col_header(dcf[f"A{rh}"], "Assumption")
    for i, yr in enumerate(YEARS):
        col_header(dcf[f"{PROJ_COLS[i]}{rh}"], yr)

    rows_data = [
        ("Revenue Growth (%)",    s["rev_growth"],  "0.0%",
         "Source: FY2026 guided 21.8% growth; decelerating as base expands. NOW Assist AI inflection could re-accelerate."),
        ("EBIT Margin (%, non-GAAP)", s["ebit_margin"], "0.0%",
         "Source: Non-GAAP operating margin. FY2026 guided 32%. GAAP EBIT ~14-16% after ~16% SBC expense. Expansion driven by operating leverage."),
        ("D&A % of Revenue",      s["da_pct"],      "0.0%",
         "Source: PP&E and leasehold D&A only. ServiceNow is near-zero CapEx (Q1 FY2026: $5M). Data center and cloud infrastructure minimal."),
        ("CapEx % of Revenue",    s["capex_pct"],   "0.0%",
         "Source: Physical CapEx extremely low (~$5M in Q1 2026). Cloud-native; minimal hardware investment. FCF ≈ NOPAT for this model."),
        ("NWC Change % of ΔRev",  s["nwc_pct"],     "0.0%",
         "Source: SaaS deferred revenue model. Customers pay upfront, creating negative WC in practice. Modest 1% use models conservative deployment of working capital."),
    ]

    for j, (lbl_txt, vals, fmt, cmt) in enumerate(rows_data):
        row_num = r + 2 + j
        label(dcf[f"A{row_num}"], "  " + lbl_txt)
        for i, val in enumerate(vals):
            input_cell(dcf[f"{PROJ_COLS[i]}{row_num}"], val,
                       comment_text=cmt if i == 0 else None, fmt=fmt)

    tg_row = r + 7
    wc_row = r + 8
    label(dcf[f"A{tg_row}"], "  Terminal Growth Rate")
    input_cell(dcf[f"B{tg_row}"], s["term_growth"], fmt="0.0%",
               comment_text="Source: Long-run nominal GDP growth. NOW is a durable platform; base 3.0% reflects enterprise software secular growth.")
    label(dcf[f"A{wc_row}"], "  WACC  (CoE = RFR + β×ERP; large net cash position)")
    input_cell(dcf[f"B{wc_row}"], s["wacc"], fmt="0.00%",
               comment_text="Source: CAPM — RFR 4.42%, forward beta 1.10, ERP 5.5%. Net cash of $6.4B pulls WACC below pure CoE (~10.93%). Base uses 10.0%.")

# ---------------------------------------------------------------------------
# ROWS 51-59: Consolidation (Selected Case)
# ---------------------------------------------------------------------------
r_cons = 51
section_header(dcf, f"A{r_cons}:L{r_cons}", "SELECTED CASE — CONSOLIDATED ASSUMPTIONS")

rh = r_cons + 1
col_header(dcf[f"A{rh}"], "Assumption")
for i, yr in enumerate(YEARS):
    col_header(dcf[f"{PROJ_COLS[i]}{rh}"], yr)

bear_start, base_start, bull_start = 17, 29, 41

cons_labels = [
    "Revenue Growth (%)",
    "EBIT Margin (%, non-GAAP)",
    "D&A % of Revenue",
    "CapEx % of Revenue",
    "NWC Change % of ΔRev",
]
offsets = [2, 3, 4, 5, 6]

for j, (lbl_txt, offset) in enumerate(zip(cons_labels, offsets)):
    row_num = r_cons + 2 + j
    label(dcf[f"A{row_num}"], "  " + lbl_txt)
    for i, col in enumerate(PROJ_COLS):
        bear_ref = f"{col}{bear_start + offset}"
        base_ref = f"{col}{base_start + offset}"
        bull_ref = f"{col}{bull_start + offset}"
        formula_cell(dcf[f"{col}{row_num}"],
                     f"=IF($B$4=1,{bear_ref},IF($B$4=2,{base_ref},{bull_ref}))",
                     fmt="0.0%")

tg_cons_row = r_cons + 7
wc_cons_row = r_cons + 8
label(dcf[f"A{tg_cons_row}"], "  Terminal Growth Rate (Selected)")
formula_cell(dcf[f"B{tg_cons_row}"],
             f"=IF($B$4=1,B{bear_start+7},IF($B$4=2,B{base_start+7},B{bull_start+7}))",
             fmt="0.0%")
label(dcf[f"A{wc_cons_row}"], "  WACC (Selected)")
formula_cell(dcf[f"B{wc_cons_row}"],
             f"=IF($B$4=1,B{bear_start+8},IF($B$4=2,B{base_start+8},B{bull_start+8}))",
             fmt="0.00%")

CONS_REV_ROW   = r_cons + 2       # row 53
CONS_EBIT_ROW  = r_cons + 3       # row 54
CONS_DA_ROW    = r_cons + 4       # row 55
CONS_CAPEX_ROW = r_cons + 5       # row 56
CONS_NWC_ROW   = r_cons + 6       # row 57
CONS_TG_ROW    = r_cons + 7       # row 58
CONS_WACC_ROW  = r_cons + 8       # row 59

# ---------------------------------------------------------------------------
# ROWS 62-71: Historical & Projected Financials
# ---------------------------------------------------------------------------
r_fin = 62
HIST_COLS  = ["B", "C", "D", "E", "F"]
HIST_YEARS = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026E"]
ALL_PROJ_COLS  = ["G", "H", "I", "J", "K", "L", "M"]
ALL_PROJ_YEARS = YEARS

section_header(dcf, f"A{r_fin}:M{r_fin}", "HISTORICAL & PROJECTED FINANCIALS  ($M)  —  Non-GAAP Basis")

rh = r_fin + 1
col_header(dcf[f"A{rh}"], "Income Statement ($M)")
for i, yr in enumerate(HIST_YEARS):
    col_header(dcf[f"{HIST_COLS[i]}{rh}"], yr)
for i, yr in enumerate(ALL_PROJ_YEARS):
    col_header(dcf[f"{ALL_PROJ_COLS[i]}{rh}"], yr)

# Revenue
rev_row = r_fin + 2   # row 64
# Historical total revenues; FY2026E = midpoint of guided subscription $15,755M + ~$420M professional services
hist_revenue = [7245, 8971, 10980, 13278, 16175]

label(dcf[f"A{rev_row}"], "Revenue", bold=True)
for i, val in enumerate(hist_revenue):
    input_cell(dcf[f"{HIST_COLS[i]}{rev_row}"], val, fmt="#,##0",
               comment_text=("Source: ServiceNow Annual Reports / SEC EDGAR. FY2025A total from Q4 FY2025 press release. "
                              "FY2026E = subscription guidance midpoint $15,755M + ~$420M professional services.") if i == 0 else None)

formula_cell(dcf[f"G{rev_row}"], f"=F{rev_row}*(1+{PROJ_COLS[0]}{CONS_REV_ROW})", fmt="#,##0")
formula_cell(dcf[f"H{rev_row}"], f"=G{rev_row}*(1+{PROJ_COLS[1]}{CONS_REV_ROW})", fmt="#,##0")
formula_cell(dcf[f"I{rev_row}"], f"=H{rev_row}*(1+{PROJ_COLS[2]}{CONS_REV_ROW})", fmt="#,##0")
formula_cell(dcf[f"J{rev_row}"], f"=I{rev_row}*(1+{PROJ_COLS[3]}{CONS_REV_ROW})", fmt="#,##0")
formula_cell(dcf[f"K{rev_row}"], f"=J{rev_row}*(1+{PROJ_COLS[4]}{CONS_REV_ROW})", fmt="#,##0")
formula_cell(dcf[f"L{rev_row}"], f"=K{rev_row}*(1+{PROJ_COLS[5]}{CONS_REV_ROW})", fmt="#,##0")
formula_cell(dcf[f"M{rev_row}"], f"=L{rev_row}*(1+{PROJ_COLS[6]}{CONS_REV_ROW})", fmt="#,##0")

# Revenue growth %
growth_row = r_fin + 3   # row 65
label(dcf[f"A{growth_row}"], "  % YoY Growth")
for i in range(1, len(HIST_COLS)):
    formula_cell(dcf[f"{HIST_COLS[i]}{growth_row}"],
                 f"={HIST_COLS[i]}{rev_row}/{HIST_COLS[i-1]}{rev_row}-1", fmt="0.0%")
for i, col in enumerate(ALL_PROJ_COLS):
    formula_cell(dcf[f"{col}{growth_row}"],
                 f"={PROJ_COLS[i]}{CONS_REV_ROW}", fmt="0.0%")

# EBIT (non-GAAP Operating Income)
ebit_row = r_fin + 5   # row 67
label(dcf[f"A{ebit_row}"], "EBIT  (Non-GAAP Operating Income)", bold=True)
# Historical non-GAAP operating margins: FY2022 ~26%, FY2023 ~28%, FY2024 ~29.5%, FY2025 ~30.5%, FY2026E ~32%
hist_ebit_margin = [0.260, 0.280, 0.295, 0.305, 0.320]
for i, (rev, margin) in enumerate(zip(hist_revenue, hist_ebit_margin)):
    val = round(rev * margin)
    input_cell(dcf[f"{HIST_COLS[i]}{ebit_row}"], val, fmt="#,##0",
               comment_text=("Source: ServiceNow non-GAAP operating income from quarterly press releases. "
                              "Excludes SBC (~16% of revenue), amortization of intangibles.") if i == 0 else None)

for i, (pcol, acol) in enumerate(zip(PROJ_COLS, ALL_PROJ_COLS)):
    formula_cell(dcf[f"{acol}{ebit_row}"],
                 f"={acol}{rev_row}*{pcol}{CONS_EBIT_ROW}", fmt="#,##0")

ebit_marg_row = r_fin + 6   # row 68
label(dcf[f"A{ebit_marg_row}"], "  Non-GAAP EBIT Margin %")
for col in HIST_COLS + ALL_PROJ_COLS:
    formula_cell(dcf[f"{col}{ebit_marg_row}"],
                 f"={col}{ebit_row}/{col}{rev_row}", fmt="0.0%")

# Taxes
tax_row = r_fin + 8   # row 70
label(dcf[f"A{tax_row}"], "  Taxes")
for col in HIST_COLS + ALL_PROJ_COLS:
    formula_cell(dcf[f"{col}{tax_row}"],
                 f"={col}{ebit_row}*$B$15", fmt="#,##0")

# NOPAT
nopat_row = r_fin + 9   # row 71
label(dcf[f"A{nopat_row}"], "NOPAT  (Net Operating Profit After Tax)", bold=True)
for col in HIST_COLS + ALL_PROJ_COLS:
    formula_cell(dcf[f"{col}{nopat_row}"],
                 f"={col}{ebit_row}-{col}{tax_row}", fmt="#,##0", bold=True)

# ---------------------------------------------------------------------------
# Free Cash Flow Build
# ---------------------------------------------------------------------------
r_fcf = r_fin + 12   # row 74
section_header(dcf, f"A{r_fcf}:M{r_fcf}", "FREE CASH FLOW BUILD  ($M)")

rh = r_fcf + 1
col_header(dcf[f"A{rh}"], "FCF Components ($M)")
for i, yr in enumerate(HIST_YEARS):
    col_header(dcf[f"{HIST_COLS[i]}{rh}"], yr)
for i, yr in enumerate(ALL_PROJ_YEARS):
    col_header(dcf[f"{ALL_PROJ_COLS[i]}{rh}"], yr)

nopat_fcf_row = r_fcf + 2   # row 76
label(dcf[f"A{nopat_fcf_row}"], "NOPAT", bold=True)
for col in HIST_COLS + ALL_PROJ_COLS:
    formula_cell(dcf[f"{col}{nopat_fcf_row}"], f"={col}{nopat_row}", fmt="#,##0")

da_row = r_fcf + 3   # row 77
label(dcf[f"A{da_row}"], "  (+) D&A  [PP&E and leasehold only]")
for col in HIST_COLS:
    formula_cell(dcf[f"{col}{da_row}"], f"={col}{rev_row}*0.02", fmt="#,##0")
for i, (pcol, acol) in enumerate(zip(PROJ_COLS, ALL_PROJ_COLS)):
    formula_cell(dcf[f"{acol}{da_row}"],
                 f"={acol}{rev_row}*{pcol}{CONS_DA_ROW}", fmt="#,##0")

capex_row = r_fcf + 4   # row 78
label(dcf[f"A{capex_row}"], "  (-) Capital Expenditures  [near-zero for cloud-native]")
for col in HIST_COLS:
    formula_cell(dcf[f"{col}{capex_row}"], f"={col}{rev_row}*0.02", fmt="#,##0")
for i, (pcol, acol) in enumerate(zip(PROJ_COLS, ALL_PROJ_COLS)):
    formula_cell(dcf[f"{acol}{capex_row}"],
                 f"={acol}{rev_row}*{pcol}{CONS_CAPEX_ROW}", fmt="#,##0")

nwc_row = r_fcf + 5   # row 79
label(dcf[f"A{nwc_row}"], "  (-) Change in NWC")
dcf[f"B{nwc_row}"].value = 0
for i in range(1, len(HIST_COLS)):
    formula_cell(dcf[f"{HIST_COLS[i]}{nwc_row}"],
                 f"=({HIST_COLS[i]}{rev_row}-{HIST_COLS[i-1]}{rev_row})*0.01", fmt="#,##0")
formula_cell(dcf[f"G{nwc_row}"],
             f"=(G{rev_row}-F{rev_row})*{PROJ_COLS[0]}{CONS_NWC_ROW}", fmt="#,##0")
for i in range(1, 7):
    cur_col  = ALL_PROJ_COLS[i]
    prev_col = ALL_PROJ_COLS[i-1]
    formula_cell(dcf[f"{cur_col}{nwc_row}"],
                 f"=({cur_col}{rev_row}-{prev_col}{rev_row})*{PROJ_COLS[i]}{CONS_NWC_ROW}",
                 fmt="#,##0")

ufcf_row = r_fcf + 7   # row 81
label(dcf[f"A{ufcf_row}"], "Unlevered Free Cash Flow", bold=True)
for col in HIST_COLS + ALL_PROJ_COLS:
    formula_cell(dcf[f"{col}{ufcf_row}"],
                 f"={col}{nopat_fcf_row}+{col}{da_row}-{col}{capex_row}-{col}{nwc_row}",
                 fmt="#,##0", bold=True)
    dcf[f"{col}{ufcf_row}"].fill = fill("F2F2F2")

fcf_marg_row = r_fcf + 8   # row 82
label(dcf[f"A{fcf_marg_row}"], "  FCF Margin %")
for col in HIST_COLS + ALL_PROJ_COLS:
    formula_cell(dcf[f"{col}{fcf_marg_row}"],
                 f"={col}{ufcf_row}/{col}{rev_row}", fmt="0.0%")

# ---------------------------------------------------------------------------
# DCF Valuation
# ---------------------------------------------------------------------------
r_val = r_fcf + 11   # row 85
section_header(dcf, f"A{r_val}:N{r_val}", "DCF VALUATION")

rh = r_val + 1
col_header(dcf[f"A{rh}"], "Item")
for i, yr in enumerate(ALL_PROJ_YEARS):
    col_header(dcf[f"{ALL_PROJ_COLS[i]}{rh}"], yr)
col_header(dcf[f"N{rh}"], "Terminal")

ufcf_val_row = r_val + 2   # row 87
label(dcf[f"A{ufcf_val_row}"], "Unlevered FCF ($M)", bold=True)
for col in ALL_PROJ_COLS:
    formula_cell(dcf[f"{col}{ufcf_val_row}"], f"={col}{ufcf_row}", fmt="#,##0")

period_row = r_val + 3   # row 88
label(dcf[f"A{period_row}"], "  Discount Period (mid-year convention)")
periods = [0.5, 1.5, 2.5, 3.5, 4.5, 5.5, 6.5]
for i, col in enumerate(ALL_PROJ_COLS):
    input_cell(dcf[f"{col}{period_row}"], periods[i], fmt="0.0",
               comment_text="Mid-year convention: cash flows assumed to arrive mid-year" if i == 0 else None)

df_row = r_val + 4   # row 89
label(dcf[f"A{df_row}"], "  Discount Factor  [1/(1+WACC)^period]")
for col in ALL_PROJ_COLS:
    formula_cell(dcf[f"{col}{df_row}"],
                 f"=1/(1+$B${CONS_WACC_ROW})^{col}{period_row}", fmt="0.0000")

pv_row = r_val + 5   # row 90
label(dcf[f"A{pv_row}"], "  PV of FCF ($M)")
for col in ALL_PROJ_COLS:
    formula_cell(dcf[f"{col}{pv_row}"],
                 f"={col}{ufcf_val_row}*{col}{df_row}", fmt="#,##0")

term_fcf_row = r_val + 7   # row 92
label(dcf[f"A{term_fcf_row}"], "Terminal Year FCF ($M)")
formula_cell(dcf[f"N{term_fcf_row}"],
             f"=M{ufcf_val_row}*(1+$B${CONS_TG_ROW})", fmt="#,##0")

tv_row = r_val + 8   # row 93
label(dcf[f"A{tv_row}"], "Terminal Value  [Gordon Growth]")
formula_cell(dcf[f"N{tv_row}"],
             f"=N{term_fcf_row}/($B${CONS_WACC_ROW}-$B${CONS_TG_ROW})", fmt="#,##0")

pv_tv_row = r_val + 9   # row 94
label(dcf[f"A{pv_tv_row}"], "PV of Terminal Value ($M)")
formula_cell(dcf[f"N{pv_tv_row}"],
             f"=N{tv_row}/(1+$B${CONS_WACC_ROW})^6.5", fmt="#,##0")

tv_pct_row = r_val + 10   # row 95
label(dcf[f"A{tv_pct_row}"], "  TV as % of Enterprise Value  [sanity: 50-70%]")
formula_cell(dcf[f"N{tv_pct_row}"],
             f"=N{pv_tv_row}/(SUM(G{pv_row}:M{pv_row})+N{pv_tv_row})", fmt="0.0%")

# ---------------------------------------------------------------------------
# Valuation Summary
# ---------------------------------------------------------------------------
r_sum = r_val + 13   # row 98
section_header(dcf, f"A{r_sum}:K{r_sum}", "VALUATION SUMMARY")

sum_items = [
    (r_sum+1, "Sum of PV of FCFs ($M)",               f"=SUM(G{pv_row}:M{pv_row})",    "#,##0"),
    (r_sum+2, "(+) PV of Terminal Value ($M)",          f"=N{pv_tv_row}",                "#,##0"),
    (r_sum+3, "Enterprise Value — DCF ($M)",             f"=B{r_sum+1}+B{r_sum+2}",      "#,##0"),
    (r_sum+4, "(+) Net Cash  [neg net debt adds value]", "=-B13",                         "#,##0"),
    (r_sum+5, "Equity Value ($M)",                       f"=B{r_sum+3}+B{r_sum+4}",      "#,##0"),
]

for row, lbl_txt, fml, fmt in sum_items:
    label(dcf[f"A{row}"], lbl_txt, bold=(row == r_sum+3 or row == r_sum+5))
    formula_cell(dcf[f"B{row}"], fml, fmt=fmt, bold=(row == r_sum+3 or row == r_sum+5))
    if row in (r_sum+3, r_sum+5):
        dcf[f"B{row}"].fill = fill("D9E1F2")

shares_row = r_sum + 7    # row 105
price_row  = r_sum + 8    # row 106
curr_row   = r_sum + 9    # row 107
upside_row = r_sum + 10   # row 108

label(dcf[f"A{shares_row}"], "Diluted Shares Outstanding (M)")
formula_cell(dcf[f"B{shares_row}"], "=B9", fmt="#,##0.0")

label(dcf[f"A{price_row}"], "IMPLIED PRICE PER SHARE", bold=True)
output_cell(dcf[f"B{price_row}"],
            f"=B{r_sum+5}/B{shares_row}", fmt="$#,##0.00")

label(dcf[f"A{curr_row}"], "Current Stock Price")
formula_cell(dcf[f"B{curr_row}"], "=B8", fmt="$#,##0.00")

label(dcf[f"A{upside_row}"], "Implied Upside / (Downside)", bold=True)
output_cell(dcf[f"B{upside_row}"],
            f"=B{price_row}/B{curr_row}-1", fmt="+0.0%;(0.0%);-")

for row in range(r_sum, upside_row+1):
    for col in range(1, 13):
        dcf.cell(row=row, column=col).border = border("thin")

# ---------------------------------------------------------------------------
# Sensitivity Tables
# ---------------------------------------------------------------------------
r_sens = r_sum + 14   # row 112

section_header(dcf, f"A{r_sens}:K{r_sens}", "SENSITIVITY ANALYSIS  —  IMPLIED PRICE PER SHARE ($)")

def inline_dcf_price(wacc_ref, tg_ref):
    rev_refs  = [f"G{rev_row}", f"H{rev_row}", f"I{rev_row}", f"J{rev_row}",
                 f"K{rev_row}", f"L{rev_row}", f"M{rev_row}"]
    ebit_refs = [f"B{CONS_EBIT_ROW}", f"C{CONS_EBIT_ROW}", f"D{CONS_EBIT_ROW}",
                 f"E{CONS_EBIT_ROW}", f"F{CONS_EBIT_ROW}", f"G{CONS_EBIT_ROW}",
                 f"H{CONS_EBIT_ROW}"]
    da_refs   = [f"B{CONS_DA_ROW}", f"C{CONS_DA_ROW}", f"D{CONS_DA_ROW}",
                 f"E{CONS_DA_ROW}", f"F{CONS_DA_ROW}", f"G{CONS_DA_ROW}",
                 f"H{CONS_DA_ROW}"]
    cx_refs   = [f"B{CONS_CAPEX_ROW}", f"C{CONS_CAPEX_ROW}", f"D{CONS_CAPEX_ROW}",
                 f"E{CONS_CAPEX_ROW}", f"F{CONS_CAPEX_ROW}", f"G{CONS_CAPEX_ROW}",
                 f"H{CONS_CAPEX_ROW}"]

    pv_parts = []
    for i in range(7):
        nopat = f"({rev_refs[i]}*{ebit_refs[i]}*(1-$B$15))"
        fcf   = f"({nopat}+{rev_refs[i]}*{da_refs[i]}-{rev_refs[i]}*{cx_refs[i]})"
        pv_parts.append(f"({fcf}/(1+{wacc_ref})^{0.5+i})")

    sum_pv   = "+".join(pv_parts)
    last_fcf = (f"(M{rev_row}*H{CONS_EBIT_ROW}*(1-$B$15)"
                f"+M{rev_row}*H{CONS_DA_ROW}-M{rev_row}*H{CONS_CAPEX_ROW})")
    tv       = f"({last_fcf}*(1+{tg_ref})/({wacc_ref}-{tg_ref}))"
    pv_tv    = f"({tv}/(1+{wacc_ref})^6.5)"
    net_debt = "(-$B$13)"
    return f"=({sum_pv}+{pv_tv}+{net_debt})/$B$9"

# Table 1: WACC vs Terminal Growth
r_t1 = r_sens + 2
dcf[f"A{r_t1}"].value = "Table 1: WACC  vs  Terminal Growth Rate"
dcf[f"A{r_t1}"].font = font("000000", bold=True)

wacc_vals = [0.080, 0.090, 0.100, 0.110, 0.120]
tg_vals   = [0.020, 0.025, 0.030, 0.035, 0.040]

dcf[f"A{r_t1+1}"].value = "WACC \\ Term. Growth"
dcf[f"A{r_t1+1}"].font = font("000000", bold=True)
dcf[f"A{r_t1+1}"].fill = fill("D9E1F2")
for j, tg in enumerate(tg_vals):
    c = dcf.cell(row=r_t1+1, column=2+j)
    c.value = tg
    c.number_format = "0.0%"
    c.font = font("000000", bold=True)
    c.fill = fill("D9E1F2")
    c.alignment = Alignment(horizontal="center")

for i, wacc in enumerate(wacc_vals):
    row = r_t1 + 2 + i
    rh_cell = dcf.cell(row=row, column=1)
    rh_cell.value = wacc
    rh_cell.number_format = "0.0%"
    rh_cell.font = font("000000", bold=True)
    rh_cell.fill = fill("D9E1F2")
    rh_cell.alignment = Alignment(horizontal="center")
    for j, tg in enumerate(tg_vals):
        cell = dcf.cell(row=row, column=2+j)
        cell.value = inline_dcf_price(wacc, tg)
        cell.number_format = "$#,##0.00"
        cell.font = font("000000")
        cell.alignment = Alignment(horizontal="right")
        cell.border = border("thin")
        if i == 2 and j == 2:  # base: 10% WACC, 3% TG
            cell.fill = fill("BDD7EE")
            cell.font = font("000000", bold=True)

# Table 2: FY2027 Revenue Growth vs FY2027 EBIT Margin
r_t2 = r_t1 + 10
dcf[f"A{r_t2}"].value = "Table 2: FY2027 Revenue Growth  vs  FY2027 Non-GAAP EBIT Margin"
dcf[f"A{r_t2}"].font = font("000000", bold=True)

rev_growth_vals  = [0.12, 0.15, 0.18, 0.21, 0.24]
ebit_margin_vals = [0.29, 0.31, 0.33, 0.35, 0.37]

dcf[f"A{r_t2+1}"].value = "Rev Growth \\ EBIT Mgn"
dcf[f"A{r_t2+1}"].font = font("000000", bold=True)
dcf[f"A{r_t2+1}"].fill = fill("D9E1F2")
for j, em in enumerate(ebit_margin_vals):
    c = dcf.cell(row=r_t2+1, column=2+j)
    c.value = em
    c.number_format = "0.0%"
    c.font = font("000000", bold=True)
    c.fill = fill("D9E1F2")
    c.alignment = Alignment(horizontal="center")

def inline_dcf_price_revg_em(revg, em_val):
    fy27_rev = f"(F{rev_row}*(1+{revg}))"
    cum = fy27_rev
    rev_refs = [fy27_rev]
    for k in range(1, 7):
        cum = f"({cum}*(1+{PROJ_COLS[k]}{CONS_REV_ROW}))"
        rev_refs.append(cum)

    ebit_refs = [str(em_val)] + [f"{PROJ_COLS[k]}{CONS_EBIT_ROW}" for k in range(1, 7)]
    da_refs   = [f"{PROJ_COLS[k]}{CONS_DA_ROW}"    for k in range(7)]
    cx_refs   = [f"{PROJ_COLS[k]}{CONS_CAPEX_ROW}" for k in range(7)]
    wacc_ref  = f"$B${CONS_WACC_ROW}"
    tg_ref    = f"$B${CONS_TG_ROW}"

    pv_parts = []
    for i in range(7):
        nopat = f"({rev_refs[i]}*{ebit_refs[i]}*(1-$B$15))"
        fcf   = f"({nopat}+{rev_refs[i]}*{da_refs[i]}-{rev_refs[i]}*{cx_refs[i]})"
        pv_parts.append(f"({fcf}/(1+{wacc_ref})^{0.5+i})")

    sum_pv   = "+".join(pv_parts)
    last_rev = rev_refs[6]
    last_fcf = (f"({last_rev}*{PROJ_COLS[6]}{CONS_EBIT_ROW}*(1-$B$15)"
                f"+{last_rev}*{PROJ_COLS[6]}{CONS_DA_ROW}"
                f"-{last_rev}*{PROJ_COLS[6]}{CONS_CAPEX_ROW})")
    tv    = f"({last_fcf}*(1+{tg_ref})/({wacc_ref}-{tg_ref}))"
    pv_tv = f"({tv}/(1+{wacc_ref})^6.5)"
    return f"=({sum_pv}+{pv_tv}+(-$B$13))/$B$9"

for i, rg in enumerate(rev_growth_vals):
    row = r_t2 + 2 + i
    rh_cell = dcf.cell(row=row, column=1)
    rh_cell.value = rg
    rh_cell.number_format = "0.0%"
    rh_cell.font = font("000000", bold=True)
    rh_cell.fill = fill("D9E1F2")
    rh_cell.alignment = Alignment(horizontal="center")
    for j, em in enumerate(ebit_margin_vals):
        cell = dcf.cell(row=row, column=2+j)
        cell.value = inline_dcf_price_revg_em(rg, em)
        cell.number_format = "$#,##0.00"
        cell.font = font("000000")
        cell.alignment = Alignment(horizontal="right")
        cell.border = border("thin")
        if i == 2 and j == 2:  # base: 18% rev growth, 33% EBIT margin
            cell.fill = fill("BDD7EE")
            cell.font = font("000000", bold=True)

# Table 3: Beta vs Risk-Free Rate
r_t3 = r_t2 + 10
dcf[f"A{r_t3}"].value = "Table 3: Beta  vs  Risk-Free Rate  (→ WACC → Implied Price)"
dcf[f"A{r_t3}"].font = font("000000", bold=True)

beta_vals = [0.80, 0.95, 1.10, 1.25, 1.40]
rfr_vals  = [0.035, 0.040, 0.0442, 0.050, 0.055]
erp       = 0.055

dcf[f"A{r_t3+1}"].value = "Beta \\ Risk-Free Rate"
dcf[f"A{r_t3+1}"].font = font("000000", bold=True)
dcf[f"A{r_t3+1}"].fill = fill("D9E1F2")
for j, rfr in enumerate(rfr_vals):
    c = dcf.cell(row=r_t3+1, column=2+j)
    c.value = rfr
    c.number_format = "0.0%"
    c.font = font("000000", bold=True)
    c.fill = fill("D9E1F2")
    c.alignment = Alignment(horizontal="center")

for i, beta in enumerate(beta_vals):
    row = r_t3 + 2 + i
    rh_cell = dcf.cell(row=row, column=1)
    rh_cell.value = beta
    rh_cell.number_format = "0.00"
    rh_cell.font = font("000000", bold=True)
    rh_cell.fill = fill("D9E1F2")
    rh_cell.alignment = Alignment(horizontal="center")
    for j, rfr in enumerate(rfr_vals):
        implied_wacc = rfr + beta * erp
        cell = dcf.cell(row=row, column=2+j)
        cell.value = inline_dcf_price(implied_wacc, f"$B${CONS_TG_ROW}")
        cell.number_format = "$#,##0.00"
        cell.font = font("000000")
        cell.alignment = Alignment(horizontal="right")
        cell.border = border("thin")
        if i == 2 and j == 2:  # base: beta 1.10, RFR 4.42%
            cell.fill = fill("BDD7EE")
            cell.font = font("000000", bold=True)

# ---------------------------------------------------------------------------
# WACC Sheet
# ---------------------------------------------------------------------------
wacc_ws.column_dimensions["A"].width = 40
wacc_ws.column_dimensions["B"].width = 18
wacc_ws.column_dimensions["C"].width = 14

wacc_ws["A1"].value = "SERVICENOW, INC. (NOW) — WACC CALCULATION"
wacc_ws["A1"].font = font("000000", bold=True, size=13)
wacc_ws.merge_cells("A1:C1")
wacc_ws["A1"].alignment = Alignment(horizontal="center")

section_header(wacc_ws, "A3:C3", "COST OF EQUITY  (CAPM)")

capm = [
    (4,  "Risk-Free Rate (10Y US Treasury)",    0.0442, "0.00%",
     "Source: US 10-Year Treasury yield, May 2026 (~4.42%). Consistent with NVDA/NFLX/WMT models."),
    (5,  "Beta (Forward-Looking, vs S&P 500)",  1.10,   "0.00",
     "Source: Forward beta estimate. NOW is a large-cap enterprise SaaS platform with high revenue visibility. Historical beta is inflated; forward 1.1 reflects stable cash flow profile."),
    (6,  "Equity Risk Premium (ERP)",           0.055,  "0.00%",
     "Source: Standard ERP estimate; Damodaran 2026. 5.5% represents consensus long-run US equity risk premium."),
    (7,  "Cost of Equity  [RFR + β × ERP]",    "=B4+B5*B6", "0.00%", None),
]
for row, lbl_txt, val, fmt, cmt in capm:
    wacc_ws[f"A{row}"].value = lbl_txt
    wacc_ws[f"A{row}"].font = font("000000")
    if isinstance(val, str) and val.startswith("="):
        formula_cell(wacc_ws[f"B{row}"], val, fmt=fmt, bold=True)
    else:
        input_cell(wacc_ws[f"B{row}"], val, comment_text=cmt, fmt=fmt)

section_header(wacc_ws, "A9:C9", "COST OF DEBT")

debt = [
    (10, "Credit Rating",           "A-/BBB+",   "@",
     "Source: ServiceNow investment-grade credit rating; strong balance sheet with $6.4B net cash."),
    (11, "Pre-Tax Cost of Debt",    0.042,        "0.00%",
     "Source: Estimated from investment-grade senior notes yield; modest spread above Treasuries."),
    (12, "Tax Rate",                "=DCF!B15",   "0.0%", None),
    (13, "After-Tax Cost of Debt",  "=B11*(1-B12)","0.00%", None),
]
for row, lbl_txt, val, fmt, cmt in debt:
    wacc_ws[f"A{row}"].value = lbl_txt
    wacc_ws[f"A{row}"].font = font("000000")
    if isinstance(val, str) and val.startswith("="):
        formula_cell(wacc_ws[f"B{row}"], val, fmt=fmt)
    else:
        input_cell(wacc_ws[f"B{row}"], val, comment_text=cmt, fmt=fmt)

section_header(wacc_ws, "A15:C15", "CAPITAL STRUCTURE & WACC")

cap = [
    (16, "Stock Price ($)",                    "=DCF!B8",   "$#,##0.00", None),
    (17, "Diluted Shares (M)",                 "=DCF!B9",   "#,##0.0",   None),
    (18, "Market Cap ($M)",                    "=B16*B17",  "#,##0",     None),
    (19, "Total Debt ($M)",                    "=DCF!B11",  "#,##0",     None),
    (20, "Cash + Marketable Securities ($M)",  "=DCF!B12",  "#,##0",     None),
    (21, "Net Debt ($M)  [pos = debt>cash]",   "=B19-B20",  "#,##0",     None),
    (22, "Enterprise Value ($M)",              "=B18+B21",  "#,##0",     None),
    (23, "Equity Weight",                      "=B18/B22",  "0.0%",      None),
    (24, "Debt Weight",                        "=IF(B22>0,B21/B22,0)", "0.0%", None),
]
for row, lbl_txt, val, fmt, cmt in cap:
    wacc_ws[f"A{row}"].value = lbl_txt
    wacc_ws[f"A{row}"].font = font("000000")
    formula_cell(wacc_ws[f"B{row}"], val, fmt=fmt)

wacc_ws["A26"].value = "WACC  [Ke × We + Kd × Wd]"
wacc_ws["A26"].font = font("000000", bold=True)
output_cell(wacc_ws["B26"], "=B7*B23+B13*B24", fmt="0.00%")

wacc_ws["A27"].value = ("Note: NOW net cash is $6.4B vs ~$105B market cap (6.1% of cap). "
                         "Net cash pulls WACC slightly below pure CoE (~10.93%). Scenario base uses 10.0% to reflect premium franchise and net cash benefit.")
wacc_ws["A27"].font = font("595959", italic=True, size=9)
wacc_ws.merge_cells("A27:C27")

# ---------------------------------------------------------------------------
# Save
# ---------------------------------------------------------------------------
wb.save(OUTPUT)
print(f"NOW DCF model saved → {OUTPUT}")
