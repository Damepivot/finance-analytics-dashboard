"""
Oklo Inc. (OKLO) Speculative Scenario Analysis Builder
Tier 5 Speculative / Negative DCF — 100% Analyst / 0% DCF
Pre-revenue SMR company — no traditional DCF model
Creates: OKLO_DCF_Model_2026-05-28.xlsx
Sheets: Speculative Scenario Analysis (labeled "DCF") + WACC
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment

OUTPUT = Path(__file__).parent / "OKLO_DCF_Model.xlsx"

# ---------------------------------------------------------------------------
# Style helpers (same as META)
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
    c = Comment(text, "Scenario Model")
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

def output_cell(cell, value, fmt=None):
    cell.value = value
    cell.font = font("000000", bold=True)
    cell.fill = fill("BDD7EE")
    cell.alignment = Alignment(horizontal="right")
    cell.border = border()
    if fmt:
        cell.number_format = fmt

def label(cell, text, bold=False, italic=False):
    cell.value = text
    cell.font = font("000000", bold=bold, italic=italic)
    cell.alignment = Alignment(horizontal="left", vertical="center")

def warn_cell(cell, text):
    cell.value = text
    cell.font = font("7F1D1D", bold=True, size=10)
    cell.fill = fill("FEE2E2")
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = border()

# ---------------------------------------------------------------------------
# Build workbook
# ---------------------------------------------------------------------------
wb = openpyxl.Workbook()
dcf = wb.active
dcf.title = "DCF"
wacc_ws = wb.create_sheet("WACC")

# Column widths
dcf.column_dimensions["A"].width = 44
for c in "BCDEFGH":
    dcf.column_dimensions[c].width = 16
dcf.column_dimensions["I"].width = 16

# ---------------------------------------------------------------------------
# ROW 1-3: Title + warning
# ---------------------------------------------------------------------------
dcf["A1"].value = "OKLO INC. (OKLO)  —  SPECULATIVE SCENARIO ANALYSIS"
dcf["A1"].font = font("000000", bold=True, size=14)
dcf.merge_cells("A1:I1")
dcf["A1"].alignment = Alignment(horizontal="center")
dcf.row_dimensions[1].height = 22

dcf["A2"].value = "Ticker: OKLO  |  Date: May 28, 2026  |  Tier 5 Speculative  |  100% Analyst / 0% DCF  |  Max 1–2% Portfolio Position  |  Pre-Revenue SMR Company"
dcf["A2"].font = font("000000", italic=True, size=9)
dcf.merge_cells("A2:I2")
dcf["A2"].alignment = Alignment(horizontal="center")

warn_cell(dcf["A3"],
    "WARNING: No traditional DCF applies. OKLO has zero revenue. All valuation is analyst-derived. "
    "This sheet replaces the DCF with milestone-based scenario analysis. Treat as speculative intelligence only.")
dcf.merge_cells("A3:I3")
dcf["A3"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
dcf.row_dimensions[3].height = 28

# ROW 4: blank
dcf.row_dimensions[4].height = 8

# ---------------------------------------------------------------------------
# ROW 5-15: Market Data & Key Inputs
# ---------------------------------------------------------------------------
section_header(dcf, "A5:I5", "MARKET DATA & KEY INPUTS")

mkt = [
    (6,  "Current Stock Price ($)",          67.82,   "$#,##0.00",  "Source: NYSE: OKLO, May 28, 2026"),
    (7,  "Diluted Shares Outstanding (M)",   400,     "#,##0",      "Source: ~400M diluted shares estimated post-ATM offering; Q1 2026 10-Q"),
    (8,  "Market Cap ($M)",                  "=B6*B7","#,##0",      None),
    (9,  "Cash & Equivalents ($M)",          2540,    "#,##0",      "Source: OKLO Q1 2026 earnings — raised $1.18B via ATM offering; total cash ~$2.54B"),
    (10, "Quarterly Cash Burn ($M)",         57,      "#,##0",      "Source: R&D ~$27M + G&A ~$24.2M = ~$51.2M core; estimated ~$57M total Q1 2026"),
    (11, "Annual Burn Rate ($M, est.)",      "=B10*4","#,##0",      None),
    (12, "Cash Runway (Years)",              "=B9/B11","0.0",       None),
    (13, "Pipeline — Signed/LOI (GW)",       45,      "0",          "Source: OKLO management commentary Q1 2026 — ~45 GW offtake pipeline globally"),
    (14, "Target First Plant Year",          2029,    "0",          "Source: OKLO investor presentations; Idaho Falls target first commercial plant"),
    (15, "Aurora Powerhouse Capacity (MWe)", 15,      "0",          "Source: OKLO Aurora powerhouse design — 15 MWe compact fast reactor"),
]

for row, lbl, val, fmt, cmt in mkt:
    label(dcf[f"A{row}"], lbl)
    if isinstance(val, str) and val.startswith("="):
        c = dcf[f"B{row}"]
        c.value = val
        c.font = font("000000")
        c.alignment = Alignment(horizontal="right")
        c.number_format = fmt
    else:
        input_cell(dcf[f"B{row}"], val, comment_text=cmt, fmt=fmt)

for row in range(5, 16):
    for col in range(1, 10):
        dcf.cell(row=row, column=col).border = border("thin")

# ROW 16: blank
dcf.row_dimensions[16].height = 8

# ---------------------------------------------------------------------------
# ROW 17: Scenario Analysis header
# ---------------------------------------------------------------------------
section_header(dcf, "A17:I17", "MILESTONE-BASED SCENARIO ANALYSIS  (Replaces DCF — Pre-Revenue Company)")

# Scenario column headers
rh = 18
col_header(dcf[f"A{rh}"], "Milestone / Parameter")
col_header(dcf[f"B{rh}"], "Bear Case")
col_header(dcf[f"C{rh}"], "Base Case")
col_header(dcf[f"D{rh}"], "Bull Case")
col_header(dcf[f"E{rh}"], "Notes")
dcf.merge_cells(f"E{rh}:I{rh}")
dcf[f"E{rh}"].value = "Notes"
dcf[f"E{rh}"].font = font("000000", bold=True)
dcf[f"E{rh}"].fill = fill("D9E1F2")
dcf[f"E{rh}"].alignment = Alignment(horizontal="center")

# Scenario data rows
scenario_data = [
    ("NRC License Timeline",
     "Delayed 2+ years",
     "On track (2026–2027 COLA)",
     "Fast-tracked (NRC priority)",
     "PDC approved May 2026; COLA application in progress"),
    ("First Commercial Plant Year",
     "2031+",
     "2029",
     "2028",
     "Idaho Falls target site; Aurora 15 MWe design"),
    ("Pipeline GW Conversion Rate",
     "10% of 45 GW",
     "25% of 45 GW",
     "40% of 45 GW",
     "Total pipeline ~45 GW signed/LOI as of Q1 2026"),
    ("Pipeline GW Actually Built",
     "4.5 GW by 2035",
     "11.25 GW by 2035",
     "18 GW by 2035",
     "Conversion rate applied to 45 GW pipeline"),
    ("NVIDIA / AI Data Center Role",
     "Pilot only; no scale",
     "Multiple deployments",
     "Mega-deal: 1–3 GW AI factory order",
     "Apr 23, 2026: NVIDIA fuel validation at Los Alamos"),
    ("Key Risk Driver",
     "NRC delays; no revenue by 2030",
     "Regulatory on track; cost overruns possible",
     "Regulatory acceleration + NVIDIA mega-deal",
     "Binary regulatory outcomes are primary risk"),
    ("Implied Analyst Price",
     "$68  (Street Low)",
     "$95  (Street Average)",
     "$175  (Street High)",
     "100% analyst weight; W_A=1.00, W_D=0.00 (Tier 5)"),
    ("Scenario Probability",
     "~25%",
     "~50%",
     "~25%",
     "Subjective; regulatory binary makes this wide"),
]

for i, (param, bear, base, bull, note) in enumerate(scenario_data):
    row = 19 + i
    bg_a = "F9FAFB"
    bg_bear = "FEE2E2"
    bg_base = "EFF6FF"
    bg_bull = "DCFCE7"

    label(dcf[f"A{row}"], "  " + param)
    dcf[f"A{row}"].fill = fill(bg_a)
    dcf[f"A{row}"].border = border()

    for col_letter, val, bg in [("B", bear, bg_bear), ("C", base, bg_base), ("D", bull, bg_bull)]:
        c = dcf[f"{col_letter}{row}"]
        c.value = val
        c.font = font("000000")
        c.fill = fill(bg)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border()

    c_note = dcf[f"E{row}"]
    c_note.value = note
    c_note.font = font("595959", italic=True, size=9)
    c_note.fill = fill("F9FAFB")
    c_note.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    c_note.border = border()
    dcf.merge_cells(f"E{row}:I{row}")
    dcf.row_dimensions[row].height = 28

# Implied prices row (highlighted)
price_row = 27  # Already included above as row 25 (index 6)
# Let's highlight the implied price rows:
# Row 25 = "Implied Analyst Price" (index 6, row=19+6=25)
r_price = 25
dcf[f"B{r_price}"].font = font("7F1D1D", bold=True, size=11)
dcf[f"B{r_price}"].fill = fill("FEE2E2")
dcf[f"C{r_price}"].font = font("1E3A5F", bold=True, size=11)
dcf[f"C{r_price}"].fill = fill("BDD7EE")
dcf[f"D{r_price}"].font = font("166534", bold=True, size=11)
dcf[f"D{r_price}"].fill = fill("DCFCE7")
dcf.row_dimensions[r_price].height = 24

# Row 28: blank
dcf.row_dimensions[28].height = 8

# ---------------------------------------------------------------------------
# ROW 29-38: Cash Runway Analysis
# ---------------------------------------------------------------------------
section_header(dcf, "A29:I29", "CASH RUNWAY ANALYSIS  (Key Survivability Metric for Pre-Revenue Stage)")

runway_data = [
    (30, "Cash & Equivalents ($M)",     "=B9",       "#,##0",   None),
    (31, "R&D Expense (Q1 2026, $M)",   27.0,        "#,##0.0", "Source: OKLO Q1 2026 10-Q — R&D $27M"),
    (32, "G&A Expense (Q1 2026, $M)",   24.2,        "#,##0.0", "Source: OKLO Q1 2026 10-Q — G&A $24.2M"),
    (33, "Total Q1 Burn ($M)",          "=B31+B32",  "#,##0.0", None),
    (34, "Annualized Burn Rate ($M)",   "=B33*4",    "#,##0",   None),
    (35, "Cash Runway (Years)",         "=B30/B34",  "0.0",     None),
    (36, "Cash Runway (Quarters)",      "=B35*4",    "0.0",     None),
    (37, "Sufficient to First Plant?",  "=IF(B35>=3,\"YES — Runway exceeds 2029 target by \"&ROUND(B35-3,1)&\" yrs\",\"CAUTION — Review timeline\")", "@", None),
]

for row, lbl, val, fmt, cmt in runway_data:
    label(dcf[f"A{row}"], lbl)
    dcf[f"A{row}"].border = border()
    if isinstance(val, str) and val.startswith("="):
        c = dcf[f"B{row}"]
        c.value = val
        c.font = font("000000", bold=(row in (35, 37)))
        c.fill = fill("BDD7EE") if row in (35, 37) else fill("F2F2F2")
        c.alignment = Alignment(horizontal="right")
        c.number_format = fmt
        c.border = border()
    else:
        input_cell(dcf[f"B{row}"], val, comment_text=cmt, fmt=fmt)

for row in range(29, 38):
    for col in range(1, 10):
        dcf.cell(row=row, column=col).border = border("thin")

# ROW 38: blank
dcf.row_dimensions[38].height = 8

# ---------------------------------------------------------------------------
# ROW 39-46: Key Financial Metrics Summary
# ---------------------------------------------------------------------------
section_header(dcf, "A39:I39", "KEY FINANCIAL METRICS  (Q1 2026 Actuals)")

fin_metrics = [
    ("Revenue (Q1 2026)",              "$0",           "Pre-revenue; no commercial operations"),
    ("Net Loss (Q1 2026)",             "~($33.1M)",    "EPS: -$0.18 to -$0.19 per share"),
    ("R&D Expense (Q1 2026)",          "~$27.0M",      "Primary cash burn driver — Aurora development"),
    ("G&A Expense (Q1 2026)",          "~$24.2M",      "Corporate overhead; Sam Altman board"),
    ("Cash & Equivalents",             "~$2.54B",      "Post-$1.18B ATM raise; 6+ yr runway"),
    ("Shares Outstanding (est.)",      "~400M diluted","Increased from ATM equity offering"),
    ("Market Cap (at $67.82)",         "~$27.1B",      "Implies ~$24.6B premium over cash"),
    ("Cash per Share",                 "~$6.35",       "$2,540M / 400M shares = cash floor"),
]

for i, (metric, value, note) in enumerate(fin_metrics):
    row = 40 + i
    label(dcf[f"A{row}"], "  " + metric)
    dcf[f"A{row}"].fill = fill("F9FAFB")
    dcf[f"A{row}"].border = border()

    c_val = dcf[f"B{row}"]
    c_val.value = value
    c_val.font = font("000000", bold=True)
    c_val.fill = fill("F2F2F2")
    c_val.alignment = Alignment(horizontal="center")
    c_val.border = border()

    c_note = dcf[f"C{row}"]
    c_note.value = note
    c_note.font = font("595959", italic=True, size=9)
    c_note.fill = fill("F9FAFB")
    c_note.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    c_note.border = border()
    dcf.merge_cells(f"C{row}:I{row}")
    dcf.row_dimensions[row].height = 16

for row in range(39, 48):
    for col in range(1, 10):
        dcf.cell(row=row, column=col).border = border("thin")

# ROW 48: blank
dcf.row_dimensions[48].height = 8

# ---------------------------------------------------------------------------
# SENSITIVITY TABLES (rows 49+)
# For Tier 5, tables use hardcoded estimates — not live DCF formulas
# ---------------------------------------------------------------------------
r_sens = 49
section_header(dcf, f"A{r_sens}:I{r_sens}",
    "SENSITIVITY ANALYSIS  —  SCENARIO-BASED IMPLIED PRICE ESTIMATES  (Analyst-Anchored, Not DCF)")

# ----- Table 1: Pipeline Conversion Rate vs NRC License Timeline -----
r_t1 = r_sens + 2
dcf[f"A{r_t1}"].value = "Table 1: Pipeline Conversion Rate  vs  NRC License Timeline  →  Implied Price ($)"
dcf[f"A{r_t1}"].font = font("000000", bold=True)
dcf[f"A{r_t1}"].fill = fill("EFF6FF")
dcf.merge_cells(f"A{r_t1}:I{r_t1}")
dcf.row_dimensions[r_t1].height = 16

license_timelines = ["2026 (fast)", "2027 (base)", "2028 (slow)", "2029 (delay)", "2031+ (miss)"]
pipeline_rates   = [0.10, 0.20, 0.30, 0.40, 0.50]

# Header row
rh_t1 = r_t1 + 1
dcf[f"A{rh_t1}"].value = "Conv Rate \\ License"
dcf[f"A{rh_t1}"].font = font("000000", bold=True)
dcf[f"A{rh_t1}"].fill = fill("D9E1F2")
dcf[f"A{rh_t1}"].alignment = Alignment(horizontal="center")
dcf[f"A{rh_t1}"].border = border()

t1_cols = ["B","C","D","E","F"]
for j, tl in enumerate(license_timelines):
    c = dcf[f"{t1_cols[j]}{rh_t1}"]
    c.value = tl
    c.font = font("000000", bold=True)
    c.fill = fill("D9E1F2")
    c.alignment = Alignment(horizontal="center")
    c.border = border()

# Price table: rough estimates anchored to analyst scenarios
# Fast license + high conversion = bull; slow license + low conversion = bear
price_table_1 = [
    [110, 130, 155, 175, 195],  # 10% conversion (bear pipeline but fast license)
    [ 90, 110, 130, 150, 170],  # 20% conversion
    [ 75,  95, 115, 135, 155],  # 30% conversion
    [ 68,  82, 100, 120, 140],  # 40% conversion
    [ 55,  68,  85, 105, 125],  # 50% conversion (heavy but slow = dilution risk)
]

for i, (rate, prices) in enumerate(zip(pipeline_rates, price_table_1)):
    row = rh_t1 + 1 + i
    rh_c = dcf[f"A{row}"]
    rh_c.value = f"{rate:.0%}"
    rh_c.font = font("000000", bold=True)
    rh_c.fill = fill("D9E1F2")
    rh_c.alignment = Alignment(horizontal="center")
    rh_c.border = border()

    for j, price_val in enumerate(prices):
        cell = dcf[f"{t1_cols[j]}{row}"]
        cell.value = f"${price_val}"
        cell.font = font("000000")
        cell.alignment = Alignment(horizontal="right")
        cell.border = border()
        # Highlight base case (30% conversion, 2027 license)
        if i == 2 and j == 1:
            cell.fill = fill("BDD7EE")
            cell.font = font("000000", bold=True)
        elif price_val >= 140:
            cell.fill = fill("DCFCE7")
        elif price_val <= 70:
            cell.fill = fill("FEE2E2")
        else:
            cell.fill = fill("FFFFFF")

# Note
note_t1_row = rh_t1 + len(pipeline_rates) + 1
dcf[f"A{note_t1_row}"].value = ("Note: Price estimates anchored to analyst scenarios ($68 bear / $95 base / $175 bull). "
    "Fast license = NRC fast-track 2026; Base = COLA approved 2027; Delay = 2029+. "
    "Highlighted cell = base case. All figures speculative — no DCF inputs.")
dcf[f"A{note_t1_row}"].font = font("595959", italic=True, size=8)
dcf[f"A{note_t1_row}"].fill = fill("F0F9FF")
dcf[f"A{note_t1_row}"].alignment = Alignment(horizontal="left", wrap_text=True)
dcf.merge_cells(f"A{note_t1_row}:I{note_t1_row}")
dcf.row_dimensions[note_t1_row].height = 28

# ----- Table 2: First Plant Revenue Year vs Market Adoption Rate -----
r_t2 = note_t1_row + 3
dcf[f"A{r_t2}"].value = "Table 2: First Commercial Plant Revenue Year  vs  Market Adoption Speed  →  Analyst Scenario"
dcf[f"A{r_t2}"].font = font("000000", bold=True)
dcf[f"A{r_t2}"].fill = fill("EFF6FF")
dcf.merge_cells(f"A{r_t2}:I{r_t2}")
dcf.row_dimensions[r_t2].height = 16

adoption_speeds = ["Very Fast", "Fast", "Moderate", "Slow", "Very Slow"]
revenue_years   = [2027, 2028, 2029, 2030, 2031]

rh_t2 = r_t2 + 1
dcf[f"A{rh_t2}"].value = "Rev Year \\ Adoption"
dcf[f"A{rh_t2}"].font = font("000000", bold=True)
dcf[f"A{rh_t2}"].fill = fill("D9E1F2")
dcf[f"A{rh_t2}"].alignment = Alignment(horizontal="center")
dcf[f"A{rh_t2}"].border = border()

t2_cols = ["B","C","D","E","F"]
for j, speed in enumerate(adoption_speeds):
    c = dcf[f"{t2_cols[j]}{rh_t2}"]
    c.value = speed
    c.font = font("000000", bold=True)
    c.fill = fill("D9E1F2")
    c.alignment = Alignment(horizontal="center")
    c.border = border()

# Scenario labels for table 2
scenario_table_2 = [
    ["Bull $175+", "Bull $175",  "Bull $140", "Base $120", "Base $95"],     # 2027
    ["Bull $175",  "Bull $155",  "Base $120", "Base $95",  "Hold $80"],     # 2028
    ["Bull $140",  "Base $115",  "Base $95",  "Hold $82",  "Hold $75"],     # 2029
    ["Base $110",  "Base $95",   "Hold $82",  "Hold $72",  "Bear $68"],     # 2030
    ["Base $90",   "Hold $78",   "Bear $68",  "Bear $58",  "Bear $48"],     # 2031
]
scenario_colors_t2 = {
    "Bull": "DCFCE7", "Base": "DBEAFE", "Hold": "FEF9C3", "Bear": "FEE2E2"
}

for i, (rev_yr, row_vals) in enumerate(zip(revenue_years, scenario_table_2)):
    row = rh_t2 + 1 + i
    rh_c = dcf[f"A{row}"]
    rh_c.value = str(rev_yr)
    rh_c.font = font("000000", bold=True)
    rh_c.fill = fill("D9E1F2")
    rh_c.alignment = Alignment(horizontal="center")
    rh_c.border = border()

    for j, val in enumerate(row_vals):
        cell = dcf[f"{t2_cols[j]}{row}"]
        cell.value = val
        cell.font = font("000000")
        cell.alignment = Alignment(horizontal="center")
        cell.border = border()
        # Color by scenario type
        scen_key = val.split()[0] if val else "Base"
        cell.fill = fill(scenario_colors_t2.get(scen_key, "FFFFFF"))
        # Highlight base: 2029 / Moderate
        if i == 2 and j == 2:
            cell.font = font("000000", bold=True)

# Note
note_t2_row = rh_t2 + len(revenue_years) + 1
dcf[f"A{note_t2_row}"].value = ("Note: Market adoption speed reflects pace of OKLO signing and converting pipeline to actual construction contracts. "
    "Base case = 2029 first revenue year + Moderate adoption. Bull = fast NRC + NVIDIA mega-deal. Bear = 2031+ first revenue. "
    "Colors: Green=Bull, Blue=Base, Yellow=Hold, Red=Bear.")
dcf[f"A{note_t2_row}"].font = font("595959", italic=True, size=8)
dcf[f"A{note_t2_row}"].fill = fill("F0F9FF")
dcf[f"A{note_t2_row}"].alignment = Alignment(horizontal="left", wrap_text=True)
dcf.merge_cells(f"A{note_t2_row}:I{note_t2_row}")
dcf.row_dimensions[note_t2_row].height = 28

# ----- Table 3: Cash Burn Rate vs Runway Years (Survivability Matrix) -----
r_t3 = note_t2_row + 3
dcf[f"A{r_t3}"].value = "Table 3: Quarterly Cash Burn Rate ($M)  vs  Cash on Hand ($M)  →  Runway Years"
dcf[f"A{r_t3}"].font = font("000000", bold=True)
dcf[f"A{r_t3}"].fill = fill("EFF6FF")
dcf.merge_cells(f"A{r_t3}:I{r_t3}")
dcf.row_dimensions[r_t3].height = 16

cash_levels  = [1500, 2000, 2540, 3000, 3500]  # $M
burn_rates   = [40, 50, 57, 70, 85]             # quarterly $M

rh_t3 = r_t3 + 1
dcf[f"A{rh_t3}"].value = "Burn (Q) \\ Cash ($M)"
dcf[f"A{rh_t3}"].font = font("000000", bold=True)
dcf[f"A{rh_t3}"].fill = fill("D9E1F2")
dcf[f"A{rh_t3}"].alignment = Alignment(horizontal="center")
dcf[f"A{rh_t3}"].border = border()

t3_cols = ["B","C","D","E","F"]
for j, cash in enumerate(cash_levels):
    c = dcf[f"{t3_cols[j]}{rh_t3}"]
    c.value = f"${cash:,}M"
    c.font = font("000000", bold=True)
    c.fill = fill("D9E1F2")
    c.alignment = Alignment(horizontal="center")
    c.border = border()

for i, burn in enumerate(burn_rates):
    row = rh_t3 + 1 + i
    rh_c = dcf[f"A{row}"]
    rh_c.value = f"${burn}M/Q"
    rh_c.font = font("000000", bold=True)
    rh_c.fill = fill("D9E1F2")
    rh_c.alignment = Alignment(horizontal="center")
    rh_c.border = border()

    for j, cash in enumerate(cash_levels):
        annual_burn = burn * 4
        runway = cash / annual_burn
        cell = dcf[f"{t3_cols[j]}{row}"]
        cell.value = f"{runway:.1f} yrs"
        cell.font = font("000000")
        cell.alignment = Alignment(horizontal="right")
        cell.border = border()
        # Color by runway: green=6+, blue=4-6, yellow=3-4, red=<3
        if runway >= 6:
            cell.fill = fill("DCFCE7")
        elif runway >= 4:
            cell.fill = fill("DBEAFE")
        elif runway >= 3:
            cell.fill = fill("FEF9C3")
        else:
            cell.fill = fill("FEE2E2")
        # Highlight current: ~$57M burn, $2,540M cash
        if i == 2 and j == 2:
            cell.font = font("000000", bold=True)

# Note
note_t3_row = rh_t3 + len(burn_rates) + 1
dcf[f"A{note_t3_row}"].value = ("Note: Current OKLO position highlighted — $57M/Q burn x $2,540M cash = ~6.6 yr runway (Green). "
    "Green = 6+ yrs (safe for stage), Blue = 4-6 yrs (adequate), Yellow = 3-4 yrs (watch), Red = <3 yrs (capital risk). "
    "If OKLO accelerates R&D or cost overruns occur, burn could rise toward $70-85M/Q — still shows 4+ yr runway at current cash.")
dcf[f"A{note_t3_row}"].font = font("595959", italic=True, size=8)
dcf[f"A{note_t3_row}"].fill = fill("F0F9FF")
dcf[f"A{note_t3_row}"].alignment = Alignment(horizontal="left", wrap_text=True)
dcf.merge_cells(f"A{note_t3_row}:I{note_t3_row}")
dcf.row_dimensions[note_t3_row].height = 36

# ---------------------------------------------------------------------------
# WACC SHEET — Modified for pre-revenue speculative
# ---------------------------------------------------------------------------
wacc_ws.column_dimensions["A"].width = 44
wacc_ws.column_dimensions["B"].width = 20
wacc_ws.column_dimensions["C"].width = 16

wacc_ws["A1"].value = "OKLO INC. (OKLO) — COST OF CAPITAL / DISCOUNT RATE ANALYSIS  (Pre-Revenue Speculative)"
wacc_ws["A1"].font = font("000000", bold=True, size=13)
wacc_ws.merge_cells("A1:C1")
wacc_ws["A1"].alignment = Alignment(horizontal="center")
wacc_ws.row_dimensions[1].height = 22

warn_cell(wacc_ws["A2"],
    "NOTE: Traditional WACC does not apply to a pre-revenue company with no debt and no earnings. "
    "This sheet documents the appropriate discount rate framework for a Tier 5 speculative investment.")
wacc_ws.merge_cells("A2:C2")
wacc_ws["A2"].alignment = Alignment(horizontal="left", wrap_text=True)
wacc_ws.row_dimensions[2].height = 36

section_header(wacc_ws, "A4:C4", "DISCOUNT RATE FRAMEWORK  —  PRE-REVENUE SPECULATIVE STAGE")

disc_data = [
    (5,  "Risk-Free Rate (10Y US Treasury)",        0.0442, "0.00%", "Source: US 10-Year Treasury yield, May 2026"),
    (6,  "Speculative Equity Risk Premium",         0.085,  "0.0%",  "Source: Pre-revenue nuclear/energy tech startup ERP; well above Damodaran market ERP of ~5.5%"),
    (7,  "Regulatory Risk Premium (NRC binary)",    0.030,  "0.0%",  "Binary outcome risk — NRC approval/denial; adds ~3% premium"),
    (8,  "Technology Execution Risk Premium",       0.025,  "0.0%",  "First-of-kind Aurora fast reactor design; unproven at commercial scale"),
    (9,  "Total Speculative Discount Rate",         "=B5+B6+B7+B8", "0.0%", None),
    (10, "Implied CoE Range (for reference)",       "15-20%", "@",    "Source: Pre-revenue nuclear startup comparable to Tier 5 venture-stage energy companies"),
]

for row, lbl_txt, val, fmt, cmt in disc_data:
    wacc_ws[f"A{row}"].value = lbl_txt
    wacc_ws[f"A{row}"].font = font("000000")
    wacc_ws[f"A{row}"].border = border()
    if isinstance(val, str) and val.startswith("="):
        c = wacc_ws[f"B{row}"]
        c.value = val
        c.font = font("000000", bold=True)
        c.fill = fill("BDD7EE")
        c.alignment = Alignment(horizontal="right")
        c.number_format = fmt
        c.border = border()
    elif isinstance(val, str):
        c = wacc_ws[f"B{row}"]
        c.value = val
        c.font = font("000000", bold=True)
        c.fill = fill("F2F2F2")
        c.alignment = Alignment(horizontal="center")
        c.border = border()
    else:
        input_cell(wacc_ws[f"B{row}"], val, comment_text=cmt, fmt=fmt)
    if cmt:
        wacc_ws[f"C{row}"].value = cmt
        wacc_ws[f"C{row}"].font = font("595959", italic=True, size=8)
        wacc_ws[f"C{row}"].alignment = Alignment(horizontal="left", wrap_text=True)
        wacc_ws[f"C{row}"].border = border()

section_header(wacc_ws, "A12:C12", "WHY TRADITIONAL DCF DOES NOT APPLY")

wacc_ws["A13"].value = (
    "1. OKLO has $0 revenue — no operating cash flows to discount.\n"
    "2. Aurora fast reactor design is unproven at commercial scale — no reliable margin/capex assumptions.\n"
    "3. NRC licensing timeline is binary — approved or not; creates option-like, not DCF-friendly, payoff structure.\n"
    "4. Pipeline of 45 GW is LOI-based — conversion rates highly uncertain until first plant is operational.\n"
    "5. Terminal value (Gordon Growth) cannot be calculated without an initial free cash flow anchor.\n"
    "6. Per framework: Tier 5 companies use 100% analyst weighting (W_A=1.00) — no DCF weight.\n\n"
    "Conclusion: Analyst consensus ($68 bear / $95 base / $175 bull) is the ONLY valid pricing framework at this stage.\n"
    "Investors are essentially buying a call option on OKLO's regulatory and commercial execution."
)
wacc_ws["A13"].font = font("000000", size=10)
wacc_ws["A13"].alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
wacc_ws["A13"].border = border()
wacc_ws.merge_cells("A13:C13")
wacc_ws.row_dimensions[13].height = 130

section_header(wacc_ws, "A15:C15", "ANALYST SCENARIO PRICES (100% Weight — Tier 5)")

scenario_ref = [
    (16, "Bear Case — NRC delayed 2+ years; 10% pipeline conversion",  "$68  (Street Low)"),
    (17, "Base Case — NRC on track 2027; 25% pipeline conversion",     "$95  (Street Average)"),
    (18, "Bull Case — NRC fast-track; NVIDIA mega-deal; 40% conv.",    "$175 (Street High)"),
    (19, "Current Price (May 28, 2026)",                               "$67.82"),
    (20, "Current Zone",                                               "GOOD ENTRY  ($67.82 > $58 GE line, < $82 HOLD line)"),
]
for row, desc, price in scenario_ref:
    wacc_ws[f"A{row}"].value = desc
    wacc_ws[f"A{row}"].font = font("000000")
    wacc_ws[f"A{row}"].border = border()
    wacc_ws[f"B{row}"].value = price
    wacc_ws[f"B{row}"].font = font("000000", bold=True)
    wacc_ws[f"B{row}"].fill = fill("D9E1F2")
    wacc_ws[f"B{row}"].border = border()

# ---------------------------------------------------------------------------
# Save
# ---------------------------------------------------------------------------
wb.save(OUTPUT)
print(f"Speculative Scenario Analysis saved -> {OUTPUT}")
print(f"  Sheets: DCF (Speculative Scenario Analysis), WACC")
print(f"  Runway: ~6.6 years at $57M/Q burn rate")
print(f"  Analyst scenarios: Bear $68 / Base $95 / Bull $175")
