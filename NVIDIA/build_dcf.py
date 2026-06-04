"""
NVIDIA (NVDA) DCF Model Builder
Follows equity-research DCF skill conventions:
  - All projections are live Excel formulas (never hardcoded Python values)
  - Bear / Base / Bull scenario blocks with INDEX consolidation column
  - Three sensitivity tables (WACC×TermG, RevGrowth×EBITMargin, Beta×RFR)
  - Two sheets: DCF (with sensitivity at bottom) and WACC
  - Font: Times New Roman throughout
  - Colors: dark-blue headers, light-blue sub-headers, med-blue outputs, grey inputs
  - Cell comments on every hardcoded input
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment

OUTPUT = Path(__file__).parent / "NVDA_DCF_Model.xlsx"

# ---------------------------------------------------------------------------
# Style helpers
# ---------------------------------------------------------------------------
TNR = "Times New Roman"

def font(color="000000", bold=False, size=10, italic=False):
    return Font(name=TNR, size=size, bold=bold, color=color, italic=italic)

def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def border(style="thin"):
    s = Side(style=style)
    return Border(left=s, right=s, top=s, bottom=s)

def thick_border():
    t = Side(style="medium")
    return Border(left=t, right=t, top=t, bottom=t)

def add_comment(cell, text):
    c = Comment(text, "DCF Model")
    c.width = 300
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
# Build DCF sheet
# ---------------------------------------------------------------------------
wb = openpyxl.Workbook()
dcf = wb.active
dcf.title = "DCF"
wacc_ws = wb.create_sheet("WACC")

# Column widths
dcf.column_dimensions["A"].width = 38
for c in "BCDEFGHIJK":
    dcf.column_dimensions[c].width = 14

# ---------------------------------------------------------------------------
# ROW 1-2: Title
# ---------------------------------------------------------------------------
dcf["A1"].value = "NVIDIA CORPORATION (NVDA)  —  DCF VALUATION MODEL"
dcf["A1"].font = font("000000", bold=True, size=14)
dcf.merge_cells("A1:K1")
dcf["A1"].alignment = Alignment(horizontal="center")
dcf.row_dimensions[1].height = 22

dcf["A2"].value = "Ticker: NVDA  |  Date: May 21, 2026  |  Fiscal Year End: January  |  All figures in USD $M"
dcf["A2"].font = font("000000", italic=True, size=9)
dcf.merge_cells("A2:K2")
dcf["A2"].alignment = Alignment(horizontal="center")

# ROW 3: blank

# ---------------------------------------------------------------------------
# ROW 4-5: Case Selector
# ---------------------------------------------------------------------------
label(dcf["A4"], "Case Selector  (1 = Bear  |  2 = Base  |  3 = Bull)", bold=True)
input_cell(dcf["B4"], 2,
           "Source: User input — change to 1 (Bear), 2 (Base), or 3 (Bull) to switch scenarios")

label(dcf["A5"], "Selected Scenario:")
dcf["B5"].value = '=IF(B4=1,"Bear Case",IF(B4=2,"Base Case","Bull Case"))'
dcf["B5"].font = font("000000", bold=True)

# ROW 6: blank

# ---------------------------------------------------------------------------
# ROW 7-15: Market Data
# ---------------------------------------------------------------------------
section_header(dcf, "A7:K7", "MARKET DATA & KEY INPUTS")

mkt = [
    (8,  "Current Stock Price ($)",                   223.31,   "#,##0.00",  "Source: Yahoo Finance, May 21, 2026"),
    (9,  "Diluted Shares Outstanding (M)",             24220,   "#,##0",     "Source: NVIDIA Q1 FY2027 10-Q, filed May 20, 2026 — SEC EDGAR"),
    (10, "Market Cap ($M)",                            "=B8*B9", "#,##0",    None),
    (11, "Total Debt ($M)",                            8500,     "#,##0",    "Source: Estimated — implied from Q1 FY2027 interest expense of $102M/quarter at ~4.8% cost of debt"),
    (12, "Cash & Marketable Securities ($M)",          50300,    "#,##0",    "Source: NVIDIA Q1 FY2027 CFO Commentary, May 20, 2026 — SEC EDGAR"),
    (13, "Net Debt ($M)  [negative = Net Cash]",       "=B11-B12","#,##0",  None),
    (14, "Enterprise Value ($M)",                      "=B10+B13","#,##0",  None),
    (15, "Effective Tax Rate (%)",                     0.13,     "0.0%",     "Source: NVIDIA Q1 FY2027 blended non-GAAP effective tax rate estimate"),
]

for row, lbl, val, fmt, cmt in mkt:
    label(dcf[f"A{row}"], lbl)
    if isinstance(val, str) and val.startswith("="):
        formula_cell(dcf[f"B{row}"], val, fmt=fmt)
    else:
        input_cell(dcf[f"B{row}"], val, comment_text=cmt, fmt=fmt)

# Apply thick border around market data block
for row in range(7, 16):
    for col in range(1, 12):
        cell = dcf.cell(row=row, column=col)
        cell.border = border("thin")

# ROW 16: blank

# ---------------------------------------------------------------------------
# ROWS 17-25: Bear Case Assumptions
# ROWS 27-35: Base Case Assumptions
# ROWS 37-45: Bull Case Assumptions
# ---------------------------------------------------------------------------
PROJ_COLS = ["B", "C", "D", "E", "F", "G", "H"]   # FY2027E – FY2033E
YEARS     = ["FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "FY2032E", "FY2033E"]

scenarios = {
    # Bear: conservative growth, higher WACC from elevated risk premium
    "BEAR CASE ASSUMPTIONS": {
        "start": 17,
        "color": "1F4E79",
        "rev_growth":    [0.50, 0.22, 0.14, 0.09, 0.06, 0.05, 0.04],
        "ebit_margin":   [0.55, 0.56, 0.57, 0.57, 0.58, 0.58, 0.58],
        "da_pct":        [0.025, 0.025, 0.025, 0.025, 0.025, 0.025, 0.025],
        "capex_pct":     [0.035, 0.035, 0.035, 0.035, 0.035, 0.035, 0.035],
        "nwc_pct":       [0.020, 0.020, 0.020, 0.020, 0.020, 0.020, 0.020],
        "term_growth":   0.020,
        # Beta ~1.4 → CoE = 4.42% + 1.4*5.5% = 12.1%; net-cash so WACC ≈ CoE
        "wacc":          0.121,
    },
    # Base: consensus-aligned growth, beta 1.1 (forward-looking, net-cash mega-cap)
    # CoE = 4.42% + 1.1*5.5% = 10.5%; net-cash so WACC ≈ CoE
    "BASE CASE ASSUMPTIONS": {
        "start": 29,
        "color": "1F4E79",
        "rev_growth":    [0.75, 0.35, 0.22, 0.15, 0.10, 0.08, 0.06],
        "ebit_margin":   [0.60, 0.62, 0.63, 0.64, 0.65, 0.65, 0.66],
        "da_pct":        [0.020, 0.020, 0.020, 0.020, 0.020, 0.020, 0.020],
        "capex_pct":     [0.030, 0.030, 0.030, 0.030, 0.030, 0.030, 0.030],
        "nwc_pct":       [0.020, 0.020, 0.020, 0.020, 0.020, 0.020, 0.020],
        "term_growth":   0.030,
        "wacc":          0.105,
    },
    # Bull: strong Blackwell/NIM cycle, beta 0.9 (lower risk as cash generation dominates)
    # CoE = 4.42% + 0.9*5.5% = 9.4%
    "BULL CASE ASSUMPTIONS": {
        "start": 41,
        "color": "1F4E79",
        "rev_growth":    [0.90, 0.45, 0.28, 0.18, 0.12, 0.10, 0.08],
        "ebit_margin":   [0.63, 0.65, 0.66, 0.67, 0.68, 0.68, 0.69],
        "da_pct":        [0.020, 0.020, 0.020, 0.020, 0.020, 0.020, 0.020],
        "capex_pct":     [0.025, 0.025, 0.025, 0.025, 0.025, 0.025, 0.025],
        "nwc_pct":       [0.015, 0.015, 0.015, 0.015, 0.015, 0.015, 0.015],
        "term_growth":   0.035,
        "wacc":          0.094,
    },
}

# scenario name -> start row (for cross-referencing in consolidation)
scen_rows = {}

for scen_name, s in scenarios.items():
    r = s["start"]
    scen_rows[scen_name] = r
    section_header(dcf, f"A{r}:L{r}", scen_name)

    # Column header row
    rh = r + 1
    col_header(dcf[f"A{rh}"], "Assumption")
    for i, yr in enumerate(YEARS):
        col_header(dcf[f"{PROJ_COLS[i]}{rh}"], yr)

    rows_data = [
        ("Revenue Growth (%)",    s["rev_growth"],  "0.0%",   "Source: Analyst model — based on Q2 FY2027 guidance of $91B and Blackwell/NIM demand trajectory"),
        ("EBIT Margin (%)",       s["ebit_margin"], "0.0%",   "Source: NVIDIA non-GAAP operating margin trend; Q1 FY2027 est. ~60-62%"),
        ("D&A % of Revenue",      s["da_pct"],      "0.0%",   "Source: Historical D&A as % of revenue from NVIDIA 10-K filings"),
        ("CapEx % of Revenue",    s["capex_pct"],   "0.0%",   "Source: Historical CapEx intensity from NVIDIA 10-K; data center companies ~3-4%"),
        ("NWC Change % of ΔRev",  s["nwc_pct"],     "0.0%",   "Source: Working capital model assumption; NVIDIA runs lean WC"),
    ]

    for j, (lbl_txt, vals, fmt, cmt) in enumerate(rows_data):
        row_num = r + 2 + j
        label(dcf[f"A{row_num}"], "  " + lbl_txt)
        for i, val in enumerate(vals):
            input_cell(dcf[f"{PROJ_COLS[i]}{row_num}"], val,
                       comment_text=cmt if i == 0 else None, fmt=fmt)

    # Terminal growth & WACC (single value in col B)
    tg_row = r + 7
    wc_row = r + 8
    label(dcf[f"A{tg_row}"], "  Terminal Growth Rate")
    input_cell(dcf[f"B{tg_row}"], s["term_growth"], fmt="0.0%",
               comment_text="Source: Long-run nominal GDP growth; forward beta corrected to 1.0-1.4 range vs inflated 5-yr historical beta")
    label(dcf[f"A{wc_row}"], "  WACC  (CoE = RFR + β×ERP; net-cash so WACC ≈ CoE)")
    input_cell(dcf[f"B{wc_row}"], s["wacc"], fmt="0.00%",
               comment_text="Source: CAPM — RFR 4.42%, forward beta 0.9-1.4, ERP 5.5%. Historical 5yr beta overstated due to run-up; forward beta used.")

# ---------------------------------------------------------------------------
# ROWS 51-59: Consolidation (Selected Case)
# Scenario starts: Bear=17, Base=29, Bull=41
# Each block is 9 rows (header + col-header + 5 data + term-growth + WACC)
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
    "EBIT Margin (%)",
    "D&A % of Revenue",
    "CapEx % of Revenue",
    "NWC Change % of ΔRev",
]
offsets = [2, 3, 4, 5, 6]  # relative to scenario start row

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

# Terminal growth consolidation (col B only)
tg_cons_row = r_cons + 7
wc_cons_row = r_cons + 8
label(dcf[f"A{tg_cons_row}"], "  Terminal Growth Rate (Selected)")
formula_cell(dcf[f"B{tg_cons_row}"],
             f"=IF($B$4=1,B{bear_start+7},IF($B$4=2,B{base_start+7},B{bull_start+7}))",
             fmt="0.0%")
label(dcf[f"A{wc_cons_row}"], "  WACC (Selected)")
formula_cell(dcf[f"B{wc_cons_row}"],
             f"=IF($B$4=1,B{bear_start+8},IF($B$4=2,B{base_start+8},B{bull_start+8}))",
             fmt="0.0%")

# Store consolidation row references for use in projections
# cons_rev_rows[i] = row number for revenue growth for year i  (i=0..4)
# Using PROJ_COLS[i] and row = r_cons+2+0 = 49 for revenue growth
CONS_REV_ROW   = r_cons + 2       # row 53
CONS_EBIT_ROW  = r_cons + 3       # row 54
CONS_DA_ROW    = r_cons + 4       # row 55
CONS_CAPEX_ROW = r_cons + 5       # row 56
CONS_NWC_ROW   = r_cons + 6       # row 57
CONS_TG_ROW    = r_cons + 7       # row 58  (col B)
CONS_WACC_ROW  = r_cons + 8       # row 59  (col B) — WACC formula is at wc_cons_row = r_cons+8

# ROW 56: blank

# ---------------------------------------------------------------------------
# ROWS 57-72: Historical & Projected Financials
# Columns: A=Label, B=FY2022A, C=FY2023A, D=FY2024A, E=FY2025A, F=FY2026A
#          G=FY2027E, H=FY2028E, I=FY2029E, J=FY2030E, K=FY2031E
# ---------------------------------------------------------------------------
r_fin = 61
HIST_COLS  = ["B", "C", "D", "E", "F"]
HIST_YEARS = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026A"]
ALL_PROJ_COLS  = ["G", "H", "I", "J", "K", "L", "M"]   # 7 projection columns in financials
ALL_PROJ_YEARS = YEARS

section_header(dcf, f"A{r_fin}:M{r_fin}", "HISTORICAL & PROJECTED FINANCIALS  ($M)")

# Column headers
rh = r_fin + 1
col_header(dcf[f"A{rh}"], "Income Statement ($M)")
for i, yr in enumerate(HIST_YEARS):
    col_header(dcf[f"{HIST_COLS[i]}{rh}"], yr)
for i, yr in enumerate(ALL_PROJ_YEARS):
    col_header(dcf[f"{ALL_PROJ_COLS[i]}{rh}"], yr)

# --- Revenue ---
rev_row = r_fin + 2   # row 59
hist_revenue = [26914, 26970, 60922, 130497, 215938]

label(dcf[f"A{rev_row}"], "Revenue", bold=True)
for i, val in enumerate(hist_revenue):
    input_cell(dcf[f"{HIST_COLS[i]}{rev_row}"], val, fmt="#,##0",
               comment_text="Source: NVIDIA Annual Reports / 10-K filings, SEC EDGAR" if i == 0 else None)

# Projected revenue — year 0 (FY2027E) based on last historical × (1+growth)
# PROJ_COLS for the consolidation are B-F (FY2027E-FY2031E)
# In the financials section, projection cols are G-K
# Revenue growth consolidation: row CONS_REV_ROW, cols B-F (for years 0-4)
formula_cell(dcf[f"G{rev_row}"],
             f"=F{rev_row}*(1+{PROJ_COLS[0]}{CONS_REV_ROW})", fmt="#,##0")
formula_cell(dcf[f"H{rev_row}"],
             f"=G{rev_row}*(1+{PROJ_COLS[1]}{CONS_REV_ROW})", fmt="#,##0")
formula_cell(dcf[f"I{rev_row}"],
             f"=H{rev_row}*(1+{PROJ_COLS[2]}{CONS_REV_ROW})", fmt="#,##0")
formula_cell(dcf[f"J{rev_row}"],
             f"=I{rev_row}*(1+{PROJ_COLS[3]}{CONS_REV_ROW})", fmt="#,##0")
formula_cell(dcf[f"K{rev_row}"],
             f"=J{rev_row}*(1+{PROJ_COLS[4]}{CONS_REV_ROW})", fmt="#,##0")
formula_cell(dcf[f"L{rev_row}"],
             f"=K{rev_row}*(1+{PROJ_COLS[5]}{CONS_REV_ROW})", fmt="#,##0")
formula_cell(dcf[f"M{rev_row}"],
             f"=L{rev_row}*(1+{PROJ_COLS[6]}{CONS_REV_ROW})", fmt="#,##0")

# Revenue growth %
growth_row = r_fin + 3   # row 60
label(dcf[f"A{growth_row}"], "  % YoY Growth")
for i in range(1, len(HIST_COLS)):
    formula_cell(dcf[f"{HIST_COLS[i]}{growth_row}"],
                 f"={HIST_COLS[i]}{rev_row}/{HIST_COLS[i-1]}{rev_row}-1", fmt="0.0%")
# Projected growth = consolidation values directly
for i, col in enumerate(ALL_PROJ_COLS):
    formula_cell(dcf[f"{col}{growth_row}"],
                 f"={PROJ_COLS[i]}{CONS_REV_ROW}", fmt="0.0%")

# --- EBIT ---
ebit_row = r_fin + 5   # row 62
label(dcf[f"A{ebit_row}"], "EBIT  (Non-GAAP)", bold=True)
# Historical EBIT margins (approximate non-GAAP):
hist_ebit_margin = [0.26, 0.26, 0.54, 0.62, 0.65]
for i, (rev, margin) in enumerate(zip(hist_revenue, hist_ebit_margin)):
    val = round(rev * margin)
    input_cell(dcf[f"{HIST_COLS[i]}{ebit_row}"], val, fmt="#,##0",
               comment_text="Source: Estimated from NVIDIA non-GAAP operating margin; annual 10-K" if i == 0 else None)

for i, (pcol, acol) in enumerate(zip(PROJ_COLS, ALL_PROJ_COLS)):
    formula_cell(dcf[f"{acol}{ebit_row}"],
                 f"={acol}{rev_row}*{pcol}{CONS_EBIT_ROW}", fmt="#,##0")

# EBIT margin %
ebit_marg_row = r_fin + 6   # row 63
label(dcf[f"A{ebit_marg_row}"], "  EBIT Margin %")
for col in HIST_COLS + ALL_PROJ_COLS:
    formula_cell(dcf[f"{col}{ebit_marg_row}"],
                 f"={col}{ebit_row}/{col}{rev_row}", fmt="0.0%")

# --- Taxes ---
tax_row = r_fin + 8   # row 65
label(dcf[f"A{tax_row}"], "  Taxes")
for col in HIST_COLS + ALL_PROJ_COLS:
    formula_cell(dcf[f"{col}{tax_row}"],
                 f"={col}{ebit_row}*$B$15", fmt="#,##0")

# --- NOPAT ---
nopat_row = r_fin + 9   # row 66
label(dcf[f"A{nopat_row}"], "NOPAT", bold=True)
for col in HIST_COLS + ALL_PROJ_COLS:
    formula_cell(dcf[f"{col}{nopat_row}"],
                 f"={col}{ebit_row}-{col}{tax_row}", fmt="#,##0", bold=True)

# ROW 67: blank

# ---------------------------------------------------------------------------
# ROWS 68-78: Free Cash Flow Build
# ---------------------------------------------------------------------------
r_fcf = 72
section_header(dcf, f"A{r_fcf}:M{r_fcf}", "FREE CASH FLOW BUILD  ($M)")

rh = r_fcf + 1
col_header(dcf[f"A{rh}"], "FCF Components ($M)")
for i, yr in enumerate(HIST_YEARS):
    col_header(dcf[f"{HIST_COLS[i]}{rh}"], yr)
for i, yr in enumerate(ALL_PROJ_YEARS):
    col_header(dcf[f"{ALL_PROJ_COLS[i]}{rh}"], yr)

# NOPAT reference
nopat_fcf_row = r_fcf + 2   # row 70
label(dcf[f"A{nopat_fcf_row}"], "NOPAT", bold=True)
for col in HIST_COLS + ALL_PROJ_COLS:
    formula_cell(dcf[f"{col}{nopat_fcf_row}"],
                 f"={col}{nopat_row}", fmt="#,##0")

# D&A
da_row = r_fcf + 3   # row 71
label(dcf[f"A{da_row}"], "  (+) D&A")
for col in HIST_COLS:
    # Historical D&A ~1.5-2% of revenue (rough estimate)
    formula_cell(dcf[f"{col}{da_row}"],
                 f"={col}{rev_row}*0.02", fmt="#,##0")
for i, (pcol, acol) in enumerate(zip(PROJ_COLS, ALL_PROJ_COLS)):
    formula_cell(dcf[f"{acol}{da_row}"],
                 f"={acol}{rev_row}*{pcol}{CONS_DA_ROW}", fmt="#,##0")

# CapEx
capex_row = r_fcf + 4   # row 72
label(dcf[f"A{capex_row}"], "  (-) Capital Expenditures")
for col in HIST_COLS:
    formula_cell(dcf[f"{col}{capex_row}"],
                 f"={col}{rev_row}*0.025", fmt="#,##0")
for i, (pcol, acol) in enumerate(zip(PROJ_COLS, ALL_PROJ_COLS)):
    formula_cell(dcf[f"{acol}{capex_row}"],
                 f"={acol}{rev_row}*{pcol}{CONS_CAPEX_ROW}", fmt="#,##0")

# Change in NWC
nwc_row = r_fcf + 5   # row 73
label(dcf[f"A{nwc_row}"], "  (-) Change in NWC")
# Historical NWC change (placeholder ~1% of revenue change)
dcf[f"B{nwc_row}"].value = 0
for i in range(1, len(HIST_COLS)):
    formula_cell(dcf[f"{HIST_COLS[i]}{nwc_row}"],
                 f"=({HIST_COLS[i]}{rev_row}-{HIST_COLS[i-1]}{rev_row})*0.02", fmt="#,##0")
# Projected: use consolidation NWC%
# For FY2027E (G): delta rev = G_rev - F_rev
formula_cell(dcf[f"G{nwc_row}"],
             f"=(G{rev_row}-F{rev_row})*{PROJ_COLS[0]}{CONS_NWC_ROW}", fmt="#,##0")
for i in range(1, 7):
    cur_col  = ALL_PROJ_COLS[i]
    prev_col = ALL_PROJ_COLS[i-1]
    formula_cell(dcf[f"{cur_col}{nwc_row}"],
                 f"=({cur_col}{rev_row}-{prev_col}{rev_row})*{PROJ_COLS[i]}{CONS_NWC_ROW}",
                 fmt="#,##0")

# Unlevered FCF
ufcf_row = r_fcf + 7   # row 75
label(dcf[f"A{ufcf_row}"], "Unlevered Free Cash Flow", bold=True)
for col in HIST_COLS + ALL_PROJ_COLS:
    formula_cell(dcf[f"{col}{ufcf_row}"],
                 f"={col}{nopat_fcf_row}+{col}{da_row}-{col}{capex_row}-{col}{nwc_row}",
                 fmt="#,##0", bold=True)
    dcf[f"{col}{ufcf_row}"].fill = fill("F2F2F2")

# FCF Margin
fcf_marg_row = r_fcf + 8   # row 76
label(dcf[f"A{fcf_marg_row}"], "  FCF Margin %")
for col in HIST_COLS + ALL_PROJ_COLS:
    formula_cell(dcf[f"{col}{fcf_marg_row}"],
                 f"={col}{ufcf_row}/{col}{rev_row}", fmt="0.0%")

# ROW 77: blank

# ---------------------------------------------------------------------------
# ROWS 78-92: DCF Valuation (5-year explicit + terminal)
# Only projection cols G-K, plus a terminal col (L)
# ---------------------------------------------------------------------------
r_val = 82
section_header(dcf, f"A{r_val}:M{r_val}", "DCF VALUATION")
dcf.column_dimensions["N"].width = 14   # terminal value column

rh = r_val + 1
col_header(dcf[f"A{rh}"], "Item")
for i, yr in enumerate(ALL_PROJ_YEARS):
    col_header(dcf[f"{ALL_PROJ_COLS[i]}{rh}"], yr)
col_header(dcf[f"N{rh}"], "Terminal")

# Unlevered FCF reference
ufcf_val_row = r_val + 2   # row 80
label(dcf[f"A{ufcf_val_row}"], "Unlevered FCF ($M)", bold=True)
for col in ALL_PROJ_COLS:
    formula_cell(dcf[f"{col}{ufcf_val_row}"],
                 f"={col}{ufcf_row}", fmt="#,##0")

# Discount periods (mid-year convention)
period_row = r_val + 3   # row 81
label(dcf[f"A{period_row}"], "  Discount Period (mid-year)")
periods = [0.5, 1.5, 2.5, 3.5, 4.5, 5.5, 6.5]
for i, col in enumerate(ALL_PROJ_COLS):
    input_cell(dcf[f"{col}{period_row}"], periods[i], fmt="0.0",
               comment_text="Mid-year convention: cash flows assumed mid-year" if i == 0 else None)

# Discount factors
df_row = r_val + 4   # row 82
label(dcf[f"A{df_row}"], "  Discount Factor  [1/(1+WACC)^period]")
for col in ALL_PROJ_COLS:
    formula_cell(dcf[f"{col}{df_row}"],
                 f"=1/(1+$B${CONS_WACC_ROW})^{col}{period_row}", fmt="0.0000")

# PV of FCF
pv_row = r_val + 5   # row 83
label(dcf[f"A{pv_row}"], "  PV of FCF ($M)")
for col in ALL_PROJ_COLS:
    formula_cell(dcf[f"{col}{pv_row}"],
                 f"={col}{ufcf_val_row}*{col}{df_row}", fmt="#,##0")

# Terminal FCF
term_fcf_row = r_val + 7
label(dcf[f"A{term_fcf_row}"], "Terminal Year FCF ($M)")
formula_cell(dcf[f"N{term_fcf_row}"],
             f"=M{ufcf_val_row}*(1+$B${CONS_TG_ROW})", fmt="#,##0")

# Terminal Value
tv_row = r_val + 8
label(dcf[f"A{tv_row}"], "Terminal Value  [Gordon Growth]")
formula_cell(dcf[f"N{tv_row}"],
             f"=N{term_fcf_row}/($B${CONS_WACC_ROW}-$B${CONS_TG_ROW})", fmt="#,##0")

# PV of Terminal Value  — terminal period = 6.5 (end of year 7)
pv_tv_row = r_val + 9
label(dcf[f"A{pv_tv_row}"], "PV of Terminal Value ($M)")
formula_cell(dcf[f"N{pv_tv_row}"],
             f"=N{tv_row}/(1+$B${CONS_WACC_ROW})^6.5", fmt="#,##0")

# TV as % of EV (sanity check — target 50-70%)
tv_pct_row = r_val + 10
label(dcf[f"A{tv_pct_row}"], "  TV as % of Enterprise Value  [sanity: 50-70%]")
formula_cell(dcf[f"N{tv_pct_row}"],
             f"=N{pv_tv_row}/(SUM(G{pv_row}:M{pv_row})+N{pv_tv_row})", fmt="0.0%")

# ROW 89: blank

# ---------------------------------------------------------------------------
# ROWS 90-98: Valuation Summary
# ---------------------------------------------------------------------------
r_sum = 94
section_header(dcf, f"A{r_sum}:K{r_sum}", "VALUATION SUMMARY")

sum_items = [
    (r_sum+1, "Sum of PV of FCFs ($M)",              f"=SUM(G{pv_row}:M{pv_row})",    "#,##0"),
    (r_sum+2, "(+) PV of Terminal Value ($M)",        f"=N{pv_tv_row}",                "#,##0"),
    (r_sum+3, "Enterprise Value — DCF ($M)",          f"=B{r_sum+1}+B{r_sum+2}",       "#,##0"),
    (r_sum+4, "(+) Net Cash  /  (-) Net Debt ($M)",   "=-B13",                         "#,##0"),
    (r_sum+5, "Equity Value ($M)",                    f"=B{r_sum+3}+B{r_sum+4}",       "#,##0"),
]

for row, lbl_txt, fml, fmt in sum_items:
    label(dcf[f"A{row}"], lbl_txt, bold=(row == r_sum+3 or row == r_sum+5))
    formula_cell(dcf[f"B{row}"], fml, fmt=fmt, bold=(row == r_sum+3 or row == r_sum+5))
    if row in (r_sum+3, r_sum+5):
        dcf[f"B{row}"].fill = fill("D9E1F2")

# ROW r_sum+6: blank

shares_row = r_sum + 7
price_row  = r_sum + 8
curr_row   = r_sum + 9
upside_row = r_sum + 10

label(dcf[f"A{shares_row}"], "Diluted Shares Outstanding (M)")
formula_cell(dcf[f"B{shares_row}"], "=B9", fmt="#,##0")

label(dcf[f"A{price_row}"], "IMPLIED PRICE PER SHARE", bold=True)
output_cell(dcf[f"B{price_row}"],
            f"=B{r_sum+5}/B{shares_row}", fmt="$#,##0.00")

label(dcf[f"A{curr_row}"], "Current Stock Price")
formula_cell(dcf[f"B{curr_row}"], "=B8", fmt="$#,##0.00")

label(dcf[f"A{upside_row}"], "Implied Upside / (Downside)", bold=True)
output_cell(dcf[f"B{upside_row}"],
            f"=B{price_row}/B{curr_row}-1", fmt="+0.0%;(0.0%);-")

# Apply thick borders to valuation summary
for row in range(r_sum, upside_row+1):
    for col in range(1, 13):
        dcf.cell(row=row, column=col).border = border("thin")

# ---------------------------------------------------------------------------
# SENSITIVITY TABLES  (rows 104+)
# Three 5×5 tables:
#   1. WACC vs Terminal Growth Rate → Implied Price
#   2. Revenue Growth (FY2027) vs EBIT Margin (FY2027) → Implied Price
#   3. Beta vs Risk-Free Rate → Implied Price (via WACC recalc)
# ---------------------------------------------------------------------------
r_sens = r_sum + 14   # leave some space

section_header(dcf, f"A{r_sens}:K{r_sens}", "SENSITIVITY ANALYSIS  —  IMPLIED PRICE PER SHARE ($)")

# Helper: build a full DCF implied price formula for a given WACC and terminal growth
# We'll reference the main model but override WACC and TermG inline
# Since we can't easily override mid-calculation, we inline the full calc:

def inline_dcf_price(wacc_ref, tg_ref):
    """
    Inline 7-year DCF implied price formula.
    Rev projections G-M ref the model; EBIT/DA/CapEx from consolidation cols B-H.
    Terminal period = 6.5 years (end of year 7).
    """
    rev_refs  = [f"G{rev_row}", f"H{rev_row}", f"I{rev_row}", f"J{rev_row}",
                 f"K{rev_row}", f"L{rev_row}", f"M{rev_row}"]
    ebit_refs = [f"B{CONS_EBIT_ROW}",  f"C{CONS_EBIT_ROW}",  f"D{CONS_EBIT_ROW}",
                 f"E{CONS_EBIT_ROW}",  f"F{CONS_EBIT_ROW}",  f"G{CONS_EBIT_ROW}",
                 f"H{CONS_EBIT_ROW}"]
    da_refs   = [f"B{CONS_DA_ROW}",    f"C{CONS_DA_ROW}",    f"D{CONS_DA_ROW}",
                 f"E{CONS_DA_ROW}",    f"F{CONS_DA_ROW}",    f"G{CONS_DA_ROW}",
                 f"H{CONS_DA_ROW}"]
    cx_refs   = [f"B{CONS_CAPEX_ROW}", f"C{CONS_CAPEX_ROW}", f"D{CONS_CAPEX_ROW}",
                 f"E{CONS_CAPEX_ROW}", f"F{CONS_CAPEX_ROW}", f"G{CONS_CAPEX_ROW}",
                 f"H{CONS_CAPEX_ROW}"]

    pv_parts = []
    for i in range(7):
        rv    = rev_refs[i]
        em    = ebit_refs[i]
        da    = da_refs[i]
        cx    = cx_refs[i]
        nopat = f"({rv}*{em}*(1-$B$15))"
        fcf   = f"({nopat}+{rv}*{da}-{rv}*{cx})"
        pv_parts.append(f"({fcf}/(1+{wacc_ref})^{0.5+i})")

    sum_pv   = "+".join(pv_parts)
    last_fcf = (f"(M{rev_row}*H{CONS_EBIT_ROW}*(1-$B$15)"
                f"+M{rev_row}*H{CONS_DA_ROW}-M{rev_row}*H{CONS_CAPEX_ROW})")
    tv       = f"({last_fcf}*(1+{tg_ref})/({wacc_ref}-{tg_ref}))"
    pv_tv    = f"({tv}/(1+{wacc_ref})^6.5)"
    net_cash = "(-$B$13)"
    return f"=({sum_pv}+{pv_tv}+{net_cash})/$B$9"

# ----- Table 1: WACC vs Terminal Growth -----
r_t1 = r_sens + 2
dcf[f"A{r_t1}"].value = "Table 1: WACC  vs  Terminal Growth Rate"
dcf[f"A{r_t1}"].font = font("000000", bold=True)

# Base WACC ~10.5%, base TG ~3.0%
wacc_vals = [0.085, 0.095, 0.105, 0.115, 0.125]
tg_vals   = [0.020, 0.025, 0.030, 0.035, 0.040]

# Column headers (TG values) at r_t1+1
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
    # Row header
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
        # Highlight base case (center: wacc=13.8%, tg=2.5%)
        if i == 2 and j == 2:
            cell.fill = fill("BDD7EE")
            cell.font = font("000000", bold=True)

# ----- Table 2: FY2027 Revenue Growth vs FY2027 EBIT Margin -----
r_t2 = r_t1 + 10
dcf[f"A{r_t2}"].value = "Table 2: FY2027 Revenue Growth  vs  FY2027 EBIT Margin"
dcf[f"A{r_t2}"].font = font("000000", bold=True)

rev_growth_vals = [0.50, 0.62, 0.75, 0.85, 0.90]
ebit_margin_vals = [0.53, 0.57, 0.60, 0.63, 0.66]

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
    """Override FY2027 rev growth and EBIT margin; hold years 2-7 at consolidation."""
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
        if i == 2 and j == 2:
            cell.fill = fill("BDD7EE")
            cell.font = font("000000", bold=True)

# ----- Table 3: Beta vs Risk-Free Rate -----
r_t3 = r_t2 + 10
dcf[f"A{r_t3}"].value = "Table 3: Beta  vs  Risk-Free Rate  (→ WACC → Implied Price)"
dcf[f"A{r_t3}"].font = font("000000", bold=True)

beta_vals = [1.30, 1.50, 1.70, 1.90, 2.10]
rfr_vals  = [0.035, 0.040, 0.0442, 0.050, 0.055]
erp       = 0.055   # equity risk premium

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
        # Implied WACC (NVIDIA is ~100% equity weight due to net cash)
        implied_wacc = rfr + beta * erp
        cell = dcf.cell(row=row, column=2+j)
        cell.value = inline_dcf_price(implied_wacc, f"$B${CONS_TG_ROW}")
        cell.number_format = "$#,##0.00"
        cell.font = font("000000")
        cell.alignment = Alignment(horizontal="right")
        cell.border = border("thin")
        if i == 2 and j == 2:
            cell.fill = fill("BDD7EE")
            cell.font = font("000000", bold=True)

# ---------------------------------------------------------------------------
# WACC SHEET
# ---------------------------------------------------------------------------
wacc_ws.column_dimensions["A"].width = 38
wacc_ws.column_dimensions["B"].width = 18
wacc_ws.column_dimensions["C"].width = 14

# Title
wacc_ws["A1"].value = "NVIDIA (NVDA) — WACC CALCULATION"
wacc_ws["A1"].font = font("000000", bold=True, size=13)
wacc_ws.merge_cells("A1:C1")
wacc_ws["A1"].alignment = Alignment(horizontal="center")

section_header(wacc_ws, "A3:C3", "COST OF EQUITY  (CAPM)")

capm = [
    (4,  "Risk-Free Rate (10Y US Treasury)",  0.0442, "0.00%", "Source: US 10-Year Treasury yield, May 2026"),
    (5,  "Beta (5-Year Monthly vs S&P 500)",  1.70,   "0.00",  "Source: Blended estimate — GuruFocus / Alpha Spread, May 2026"),
    (6,  "Equity Risk Premium (ERP)",         0.055,  "0.00%", "Source: Standard ERP estimate; Damodaran 2026"),
    (7,  "Cost of Equity  [RFR + β × ERP]",  "=B4+B5*B6", "0.00%", None),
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
    (10, "Credit Rating",             "AA",    "@",     "Source: NVIDIA long-term credit rating estimate"),
    (11, "Pre-Tax Cost of Debt",      0.048,   "0.00%", "Source: Estimated from interest expense / total debt"),
    (12, "Tax Rate",                  "=DCF!B15", "0.0%", None),
    (13, "After-Tax Cost of Debt",    "=B11*(1-B12)", "0.00%", None),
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
    (16, "Stock Price ($)",               "=DCF!B8",  "$#,##0.00", None),
    (17, "Diluted Shares (M)",            "=DCF!B9",  "#,##0",     None),
    (18, "Market Cap ($M)",               "=B16*B17", "#,##0",     None),
    (19, "Total Debt ($M)",               "=DCF!B11", "#,##0",     None),
    (20, "Cash & Securities ($M)",        "=DCF!B12", "#,##0",     None),
    (21, "Net Debt ($M)  [neg = cash]",   "=B19-B20", "#,##0",     None),
    (22, "Enterprise Value ($M)",         "=B18+B21", "#,##0",     None),
    (23, "Equity Weight",                 "=B18/B22", "0.0%",      None),
    (24, "Debt Weight",                   "=IF(B22>0,B21/B22,0)", "0.0%", None),
]
for row, lbl_txt, val, fmt, cmt in cap:
    wacc_ws[f"A{row}"].value = lbl_txt
    wacc_ws[f"A{row}"].font = font("000000")
    formula_cell(wacc_ws[f"B{row}"], val, fmt=fmt)

# WACC output
wacc_ws["A26"].value = "WACC  [Ke × We + Kd × Wd]"
wacc_ws["A26"].font = font("000000", bold=True)
output_cell(wacc_ws["B26"], "=B7*B23+B13*B24", fmt="0.00%")

wacc_ws["A27"].value = "Note: NVIDIA is net-cash; equity weight ≈ 100% → WACC ≈ Cost of Equity"
wacc_ws["A27"].font = font("595959", italic=True, size=9)
wacc_ws.merge_cells("A27:C27")

# ---------------------------------------------------------------------------
# Save
# ---------------------------------------------------------------------------
wb.save(OUTPUT)
print(f"Model saved → {OUTPUT}")
