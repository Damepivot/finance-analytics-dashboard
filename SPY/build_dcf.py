"""
SPDR S&P 500 ETF (SPY) — Macro Scenario Analysis Builder
Tier 5 — No-DCF: 100% Macro/Technical, 0% DCF
ETF tracking S&P 500 Index — 503 holdings
Creates: SPY_DCF_Model_2026-05-29.xlsx
Sheets: DCF (Macro Scenario Analysis) + Market Risk Premium Analysis (replaces WACC)
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment

try:
    import yfinance as yf
    spy_price = yf.Ticker("SPY").fast_info.last_price
    if not spy_price or spy_price <= 0:
        spy_price = 588.0
except Exception:
    spy_price = 588.0

CURRENT_PRICE = round(spy_price, 2)
OUTPUT = Path(__file__).parent / "SPY_DCF_Model.xlsx"

# ---------------------------------------------------------------------------
# Style helpers (same as META / OKLO)
# ---------------------------------------------------------------------------
TNR = "Times New Roman"

def font(color="000000", bold=False, size=10, italic=False):
    return Font(name=TNR, size=size, bold=bold, color=color, italic=italic)

def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def border(style="thin"):
    s = Side(style=style)
    return Border(left=s, right=s, top=s, bottom=s)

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

def col_header(cell, text, center=True):
    cell.value = text
    cell.font = font("000000", bold=True)
    cell.fill = fill("D9E1F2")
    cell.alignment = Alignment(horizontal="center" if center else "left", vertical="center")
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

# ---------------------------------------------------------------------------
# Build workbook
# ---------------------------------------------------------------------------
wb = openpyxl.Workbook()
dcf = wb.active
dcf.title = "DCF"
wacc_ws = wb.create_sheet("Market Risk Premium")

# Column widths
dcf.column_dimensions["A"].width = 44
for c in "BCDEFGH":
    dcf.column_dimensions[c].width = 16
dcf.column_dimensions["I"].width = 16

# ---------------------------------------------------------------------------
# ROW 1-2: Title
# ---------------------------------------------------------------------------
dcf["A1"].value = "SPDR S&P 500 ETF (SPY)  —  MACRO SCENARIO ANALYSIS"
dcf["A1"].font = font("000000", bold=True, size=14)
dcf.merge_cells("A1:I1")
dcf["A1"].alignment = Alignment(horizontal="center")
dcf.row_dimensions[1].height = 22

dcf["A2"].value = (f"Ticker: SPY  |  Date: May 29, 2026  |  Current Price: ${CURRENT_PRICE}  |  "
                   f"Tier 5 — No-DCF  |  100% Macro/Strategist / 0% DCF  |  "
                   f"Max 10–15% Portfolio Position  |  ~503 Holdings  |  Benchmark US Equities")
dcf["A2"].font = font("000000", italic=True, size=9)
dcf.merge_cells("A2:I2")
dcf["A2"].alignment = Alignment(horizontal="center")

# ETF notice banner
notice = dcf["A3"]
notice.value = ("NOTE: SPY is an index ETF — no traditional DCF applies. "
                "This sheet replaces DCF with Macro Scenario Analysis based on Wall Street strategist "
                "S&P 500 year-end targets converted to SPY prices (÷10.5). "
                "SPY serves as the portfolio anchor (broad market benchmark). Max 10–15% allocation.")
notice.font = font("1F4E79", bold=True, size=9)
notice.fill = fill("EFF6FF")
notice.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
notice.border = border()
dcf.merge_cells("A3:I3")
dcf["A3"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
dcf.row_dimensions[3].height = 28

dcf.row_dimensions[4].height = 8

# ---------------------------------------------------------------------------
# ROW 5-14: Market Data & Key Inputs
# ---------------------------------------------------------------------------
section_header(dcf, "A5:I5", "MARKET DATA & KEY INPUTS")

mkt = [
    (6,  "Current SPY Price ($)",                CURRENT_PRICE, "$#,##0.00",
     f"Source: Yahoo Finance, May 29, 2026. Fallback: $588.00"),
    (7,  "S&P 500 Level (approx)",               round(CURRENT_PRICE * 10.5), "#,##0",
     "Source: SPY ≈ S&P 500 / 10.5 conversion ratio (May 2026)"),
    (8,  "SPY Conversion Ratio (S&P ÷ SPY)",     10.5, "0.0",
     "Source: SPY price ≈ S&P 500 index level / 10.5 as of May 2026"),
    (9,  "Assets Under Management ($B)",          590, "#,##0",
     "Source: SPDR SPY AUM ~$590B — largest ETF by AUM globally"),
    (10, "Number of Holdings",                    503, "#,##0",
     "Source: SPDR factsheet — SPY tracks S&P 500 with ~503 holdings"),
    (11, "Expense Ratio (%)",                     0.0945, "0.000%",
     "Source: SPDR SPY gross expense ratio 0.0945% (among lowest for broad market ETFs)"),
    (12, "Top-10 Concentration (% of AUM)",       0.355, "0.0%",
     "Source: AAPL+MSFT+NVDA+AMZN+META+GOOGL+TSLA+BRK.B+LLY+AVGO ≈ 35.5% of SPY"),
    (13, "Trailing 12M Dividend Yield (%)",       0.0125, "0.00%",
     "Source: SPY trailing dividend yield approximately 1.25% (paid quarterly)"),
    (14, "52-Week Range Low ($)",                 480, "$#,##0",
     "Source: SPY 52-week low approximately $480 (April 2026 tariff selloff)"),
    (15, "52-Week Range High ($)",                613, "$#,##0",
     "Source: SPY 52-week high approximately $613 (early 2026)"),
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

dcf.row_dimensions[16].height = 8

# ---------------------------------------------------------------------------
# ROW 17: Macro Scenario Analysis Header
# ---------------------------------------------------------------------------
section_header(dcf, "A17:I17",
    "MACRO SCENARIO ANALYSIS  (Replaces DCF — Index ETF; Strategist S&P 500 Targets → SPY Price)")

# Column headers
rh = 18
col_header(dcf[f"A{rh}"], "Scenario Parameter")
col_header(dcf[f"B{rh}"], "Bear Case")
col_header(dcf[f"C{rh}"], "Base Case")
col_header(dcf[f"D{rh}"], "Bull Case")
col_header(dcf[f"E{rh}"], "Notes")
dcf.merge_cells(f"E{rh}:I{rh}")
dcf[f"E{rh}"].value = "Notes"
dcf[f"E{rh}"].font = font("000000", bold=True)
dcf[f"E{rh}"].fill = fill("D9E1F2")
dcf[f"E{rh}"].alignment = Alignment(horizontal="center")

# Scenario data
scenario_data = [
    ("Economic Environment",
     "Recession 2026; GDP -1.5%",
     "Soft landing; GDP +2.0%",
     "AI productivity boom; GDP +3.0%",
     "Recession = earnings -15%; Soft landing = consensus; AI boom = upside surprise"),
    ("Fed Policy",
     "Fed cuts too late (only 1x); restrictive too long",
     "Fed cuts 2x in 2026 (Sep + Dec)",
     "Fed cuts 3x or more; easing accelerates",
     "Base: 2x cuts (Sep + Dec 2026); Bear: 1x only; Bull: 3x or more"),
    ("S&P 500 EPS Growth (2026E)",
     "-15% YoY  (recession earnings compression)",
     "+8% YoY  (consensus; ~$262 EPS estimate)",
     "+15% YoY  (AI productivity + strong margins)",
     "2025 S&P 500 EPS ~$242; Base: $261; Bull: $278; Bear: $206"),
    ("S&P 500 Forward P/E",
     "~20x  (multiple compression in recession)",
     "~23x  (current consensus fair value)",
     "~25x  (multiple expansion on AI optimism)",
     "Historical avg P/E 18-19x; current elevated at ~21-22x; range reflects recession vs growth"),
    ("Tariff / Trade Risk",
     "Escalation; 25%+ blanket tariffs on key sectors",
     "Partial resolution; targeted tariffs maintained",
     "Trade deal resolution; tariff rollback announced",
     "Tariff uncertainty = primary near-term macro risk as of May 2026"),
    ("S&P 500 Year-End Target",
     "5,000",
     "6,100",
     "6,800",
     "Wall Street strategist consensus: Bear $5,000 / Base $6,100 / Bull $6,800"),
    ("SPY Year-End Target (÷10.5)",
     "$476  ($5,000 ÷ 10.5)",
     "$581  ($6,100 ÷ 10.5)",
     "$648  ($6,800 ÷ 10.5)",
     "SPY = S&P 500 ÷ 10.5 conversion ratio; Wall Street strategist consensus (Goldman, JPM, MS, BofA et al.)"),
    ("Scenario Probability",
     "~25%",
     "~55%",
     "~20%",
     "Soft landing base case; recession risk real but not consensus; AI bull tail scenario"),
]

BG_BEAR = "FEE2E2"
BG_BASE = "EFF6FF"
BG_BULL = "DCFCE7"
BG_LABEL = "F9FAFB"

for i, (param, bear, base, bull, note) in enumerate(scenario_data):
    row = 19 + i
    label(dcf[f"A{row}"], "  " + param)
    dcf[f"A{row}"].fill = fill(BG_LABEL)
    dcf[f"A{row}"].border = border()

    for col_letter, val, bg in [("B", bear, BG_BEAR), ("C", base, BG_BASE), ("D", bull, BG_BULL)]:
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

# Highlight SPY target and probability rows
R_SPY_TARGET = 19 + 6   # row 25
R_PROB       = 19 + 7   # row 26
dcf[f"B{R_SPY_TARGET}"].font = font("7F1D1D", bold=True, size=11)
dcf[f"B{R_SPY_TARGET}"].fill = fill("FEE2E2")
dcf[f"C{R_SPY_TARGET}"].font = font("1E3A5F", bold=True, size=11)
dcf[f"C{R_SPY_TARGET}"].fill = fill("BDD7EE")
dcf[f"D{R_SPY_TARGET}"].font = font("166534", bold=True, size=11)
dcf[f"D{R_SPY_TARGET}"].fill = fill("DCFCE7")
dcf.row_dimensions[R_SPY_TARGET].height = 24

dcf.row_dimensions[27].height = 8

# ---------------------------------------------------------------------------
# ROW 28-36: S&P 500 Fundamental Context
# ---------------------------------------------------------------------------
section_header(dcf, "A28:I28", "S&P 500 FUNDAMENTAL CONTEXT  (Index Health Metrics)")

fund_metrics = [
    ("S&P 500 Forward P/E (12-mo forward EPS)",  "~21-22x",   "Historical avg: 18-19x; elevated but supported by low rates + AI"),
    ("S&P 500 TTM EPS (2025A est.)",              "~$242",     "Based on aggregate S&P 500 earnings; 2026 consensus ~$261"),
    ("S&P 500 2026E EPS Consensus",               "~$261",     "Bloomberg consensus; +8% YoY from $242 2025A"),
    ("S&P 500 Earnings Yield",                    "~4.5%",     "EPS $261 / S&P 6,100 = 4.3%; vs 10Y Treasury 4.4% = tight spread"),
    ("S&P 500 Dividend Yield",                    "~1.3%",     "Historically low; buybacks have replaced dividends structurally"),
    ("Mag-7 Weight in S&P 500",                   "~35%",      "AAPL+MSFT+NVDA+AMZN+META+GOOGL+TSLA = ~35% of S&P 500 by market cap"),
    ("S&P 500 Profit Margin (TTM)",               "~12.5%",    "Near historical highs; AI-driven productivity + tech sector margin expansion"),
    ("US GDP Growth (2026 consensus)",             "+2.0%",     "Bloomberg consensus; downside risk from tariffs; Fed policy still restrictive"),
]

for i, (metric, value, note) in enumerate(fund_metrics):
    row = 29 + i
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

for row in range(28, 37):
    for col in range(1, 10):
        dcf.cell(row=row, column=col).border = border("thin")

dcf.row_dimensions[37].height = 8

# ---------------------------------------------------------------------------
# ROW 38-55: Risk Scoring & Zone Calculations
# ---------------------------------------------------------------------------
section_header(dcf, "A38:I38",
    "RISK SCORING & RISK-ADJUSTED OPERATIVE ZONES  (Tier 5 — 100% Macro/Strategist)")

# ST Risk factors
st_factors = [
    ("Index Volatility (VIX context)",     2, "VIX ~15-18 range; moderate — not panic, not complacent"),
    ("Macro Guidance Clarity",             2, "Fed guidance uncertain but improving; tariff resolution partial"),
    ("Sector Concentration Risk",          2, "Mag-7 = ~35% of S&P; elevated but diversified across 503 stocks"),
    ("Balance Sheet / Leverage",           1, "N/A for index ETF — component companies avg debt modest"),
    ("Near-Term Event Risk",               3, "FOMC Jun 18, PCE Jun 27, Jobs Jul 2, earnings season Jul"),
]

rh = 40
col_header(dcf[f"A{rh}"], "ST Risk Factor", center=False)
col_header(dcf[f"B{rh}"], "Score (1–5)")
col_header(dcf[f"C{rh}"], "Notes")
dcf.merge_cells(f"C{rh}:I{rh}")
dcf[f"C{rh}"].value = "Notes"
dcf[f"C{rh}"].font = font("000000", bold=True)
dcf[f"C{rh}"].fill = fill("D9E1F2")
dcf[f"C{rh}"].alignment = Alignment(horizontal="center")
dcf[f"C{rh}"].border = border()

for i, (factor, score, note) in enumerate(st_factors):
    row = 41 + i
    label(dcf[f"A{row}"], "  " + factor)
    dcf[f"A{row}"].fill = fill("F9FAFB"); dcf[f"A{row}"].border = border()
    c_s = dcf[f"B{row}"]
    c_s.value = score; c_s.font = font("000000", bold=True)
    color = "166534" if score <= 2 else ("854D0E" if score <= 3 else "7F1D1D")
    c_s.font = font(color, bold=True)
    c_s.fill = fill("DCFCE7" if score <= 2 else ("FEF9C3" if score <= 3 else "FEE2E2"))
    c_s.alignment = Alignment(horizontal="center"); c_s.border = border()
    c_n = dcf[f"C{row}"]
    c_n.value = note; c_n.font = font("595959", italic=True, size=9)
    c_n.fill = fill("F9FAFB"); c_n.alignment = Alignment(horizontal="left", wrap_text=True)
    c_n.border = border()
    dcf.merge_cells(f"C{row}:I{row}")

st_score = 2.0
row_st_total = 46
dcf[f"A{row_st_total}"].value = "ST RISK SCORE (avg)"
dcf[f"A{row_st_total}"].font = font("000000", bold=True)
dcf[f"A{row_st_total}"].fill = fill("D9E1F2"); dcf[f"A{row_st_total}"].border = border()
dcf[f"B{row_st_total}"].value = st_score
dcf[f"B{row_st_total}"].font = font("000000", bold=True, size=11)
dcf[f"B{row_st_total}"].fill = fill("BDD7EE")
dcf[f"B{row_st_total}"].alignment = Alignment(horizontal="center"); dcf[f"B{row_st_total}"].border = border()
dcf[f"C{row_st_total}"].value = "Low Risk — broad diversification dampens short-term volatility"
dcf[f"C{row_st_total}"].font = font("000000", italic=True)
dcf.merge_cells(f"C{row_st_total}:I{row_st_total}")
dcf[f"C{row_st_total}"].border = border()

dcf.row_dimensions[47].height = 8

# LT Risk factors
rh2 = 48
col_header(dcf[f"A{rh2}"], "LT Risk Factor", center=False)
col_header(dcf[f"B{rh2}"], "Score (1–5)")
col_header(dcf[f"C{rh2}"], "Notes")
dcf.merge_cells(f"C{rh2}:I{rh2}")
dcf[f"C{rh2}"].value = "Notes"; dcf[f"C{rh2}"].font = font("000000", bold=True)
dcf[f"C{rh2}"].fill = fill("D9E1F2"); dcf[f"C{rh2}"].alignment = Alignment(horizontal="center")
dcf[f"C{rh2}"].border = border()

lt_factors = [
    ("Moat Width / Durability",            1, "US equities 150-year track record; S&P 500 structural compounding engine"),
    ("Competitive Position",               1, "Index = whole market; no single competitor; self-diversifying"),
    ("Industry Structure",                 1, "Secular US equity growth; capitalism + innovation drives long-run returns"),
    ("Management / Governance",            1, "N/A for ETF; State Street manages with passive mandate; minimal governance risk"),
    ("Structural Tail Risk",               2, "Geopolitical disruption, dollar debasement, 2008-style systemic event risk"),
]

for i, (factor, score, note) in enumerate(lt_factors):
    row = 49 + i
    label(dcf[f"A{row}"], "  " + factor)
    dcf[f"A{row}"].fill = fill("EFF6FF"); dcf[f"A{row}"].border = border()
    c_s = dcf[f"B{row}"]
    c_s.value = score; color2 = "166534" if score <= 2 else ("854D0E" if score <= 3 else "7F1D1D")
    c_s.font = font(color2, bold=True)
    c_s.fill = fill("DCFCE7" if score <= 2 else ("FEF9C3" if score <= 3 else "FEE2E2"))
    c_s.alignment = Alignment(horizontal="center"); c_s.border = border()
    c_n = dcf[f"C{row}"]
    c_n.value = note; c_n.font = font("595959", italic=True, size=9)
    c_n.fill = fill("EFF6FF"); c_n.alignment = Alignment(horizontal="left", wrap_text=True)
    c_n.border = border()
    dcf.merge_cells(f"C{row}:I{row}")

lt_score = 1.2
row_lt_total = 54
dcf[f"A{row_lt_total}"].value = "LT RISK SCORE (avg)"
dcf[f"A{row_lt_total}"].font = font("000000", bold=True)
dcf[f"A{row_lt_total}"].fill = fill("D9E1F2"); dcf[f"A{row_lt_total}"].border = border()
dcf[f"B{row_lt_total}"].value = lt_score
dcf[f"B{row_lt_total}"].font = font("000000", bold=True, size=11)
dcf[f"B{row_lt_total}"].fill = fill("BDD7EE")
dcf[f"B{row_lt_total}"].alignment = Alignment(horizontal="center"); dcf[f"B{row_lt_total}"].border = border()
dcf[f"C{row_lt_total}"].value = "Minimal LT Risk — US equity long-run compounding thesis intact"
dcf[f"C{row_lt_total}"].font = font("000000", italic=True)
dcf.merge_cells(f"C{row_lt_total}:I{row_lt_total}")
dcf[f"C{row_lt_total}"].border = border()

dcf.row_dimensions[55].height = 8

# ---------------------------------------------------------------------------
# ROW 56-68: Zone Calculations (Risk-Adjusted Operative Zones)
# ---------------------------------------------------------------------------
section_header(dcf, "A56:I56", "ZONE CALCULATIONS  (100% Strategist Targets  →  Risk-Adjusted Operative Zones)")

# Risk math
zone_disc = (lt_score - 1) / 4 * 0.35       # (0.2/4) * 0.35 = 0.0175
mos_mult  = 1 - zone_disc                    # 0.9825
size_mult = 1 - (st_score - 1) / 4 * 0.65   # 1 - (1.0/4 * 0.65) = 0.8375

# Strategist targets (pre-risk)
STREET_BULL  = 648   # S&P 6800 ÷ 10.5
STREET_BASE  = 581   # S&P 6100 ÷ 10.5
STREET_BEAR  = 476   # S&P 5000 ÷ 10.5

TRIM_S = STREET_BULL
HOLD_S = STREET_BASE
GE_S   = STREET_BEAR
EB_S   = round(STREET_BEAR * 0.75)   # 476 × 0.75 = 357
GEN_S  = round(STREET_BEAR * 0.55)   # 476 × 0.55 = 262

# Risk-adjusted
TRIM = round(TRIM_S * mos_mult)   # 637
HOLD = round(HOLD_S * mos_mult)   # 571
GE   = round(GE_S   * mos_mult)   # 468
EB   = round(EB_S   * mos_mult)   # 351
GEN  = round(GEN_S  * mos_mult)   # 257
HARD_STOP = 210

risk_calc_rows = [
    ("Zone Discount", f"(LT {lt_score} - 1) / 4 × 35%",
     f"{zone_disc*100:.2f}%", "Reduces all zone boundaries downward"),
    ("MoS Multiplier", f"1 - {zone_disc*100:.2f}%",
     f"{mos_mult:.4f}", "Applied to all standard zones → operative zones"),
    ("Size Multiplier", f"1 - (ST {st_score} - 1) / 4 × 65%",
     f"{size_mult:.4f}", f"~{round(size_mult*100)}% of standard sizing"),
]

rh3 = 57
col_header(dcf[f"A{rh3}"], "Risk Parameter", center=False)
col_header(dcf[f"B{rh3}"], "Formula")
col_header(dcf[f"C{rh3}"], "Result")
col_header(dcf[f"D{rh3}"], "Interpretation")
dcf.merge_cells(f"D{rh3}:I{rh3}")
dcf[f"D{rh3}"].value = "Interpretation"; dcf[f"D{rh3}"].font = font("000000", bold=True)
dcf[f"D{rh3}"].fill = fill("D9E1F2"); dcf[f"D{rh3}"].alignment = Alignment(horizontal="center")
dcf[f"D{rh3}"].border = border()

for i, (param, formula, result, interp) in enumerate(risk_calc_rows):
    row = 58 + i
    for col_l, val in [("A", param), ("B", formula), ("C", result)]:
        c = dcf[f"{col_l}{row}"]
        c.value = val; c.font = font("000000", bold=(col_l == "C"))
        c.fill = fill("F2F2F2" if col_l == "C" else "F9FAFB")
        c.alignment = Alignment(horizontal="center" if col_l == "C" else "left", vertical="center")
        c.border = border()
    c_i = dcf[f"D{row}"]
    c_i.value = interp; c_i.font = font("595959", italic=True, size=9)
    c_i.fill = fill("F9FAFB"); c_i.alignment = Alignment(horizontal="left")
    c_i.border = border()
    dcf.merge_cells(f"D{row}:I{row}")

dcf.row_dimensions[61].height = 8

# Zone table
rh4 = 62
col_header(dcf[f"A{rh4}"], "Zone", center=False)
col_header(dcf[f"B{rh4}"], "Formula")
col_header(dcf[f"C{rh4}"], "Standard (Pre-Risk)")
col_header(dcf[f"D{rh4}"], f"× {mos_mult:.4f}")
col_header(dcf[f"E{rh4}"], "Risk-Adjusted (Operative)")
col_header(dcf[f"F{rh4}"], "Derivation")
dcf.merge_cells(f"F{rh4}:I{rh4}")
dcf[f"F{rh4}"].value = "Derivation"; dcf[f"F{rh4}"].font = font("000000", bold=True)
dcf[f"F{rh4}"].fill = fill("D9E1F2"); dcf[f"F{rh4}"].alignment = Alignment(horizontal="center")
dcf[f"F{rh4}"].border = border()

ZONE_COLORS = {
    "TRIM":         ("FEF9C3", "854D0E"),
    "HOLD":         ("DBEAFE", "1E3A5F"),
    "GOOD ENTRY":   ("DCFCE7", "166534"),
    "ELITE BUY":    ("BBF7D0", "14532D"),
    "GENERATIONAL": ("FED7AA", "7C2D12"),
}

zone_rows_data = [
    ("TRIM",         f"Strategist Bull × {mos_mult:.4f}",  TRIM_S, TRIM,  "TRIM",
     f"Wall Street Bull $6,800 → SPY ${TRIM_S} × {mos_mult:.4f} = ${TRIM}"),
    ("HOLD",         f"Strategist Base × {mos_mult:.4f}",  HOLD_S, HOLD,  "HOLD",
     f"Wall Street Base $6,100 → SPY ${HOLD_S} × {mos_mult:.4f} = ${HOLD}"),
    ("GOOD ENTRY",   f"Strategist Bear × {mos_mult:.4f}",  GE_S,   GE,    "GOOD ENTRY",
     f"Wall Street Bear $5,000 → SPY ${GE_S} × {mos_mult:.4f} = ${GE}"),
    ("ELITE BUY",    f"Bear × 0.75 × {mos_mult:.4f}",     EB_S,   EB,    "ELITE BUY",
     f"${GE_S} × 0.75 = ${EB_S} → × {mos_mult:.4f} = ${EB}"),
    ("GENERATIONAL", f"Bear × 0.55 × {mos_mult:.4f}",     GEN_S,  GEN,   "GENERATIONAL",
     f"${GE_S} × 0.55 = ${GEN_S} → × {mos_mult:.4f} = ${GEN}"),
]

for i, (zone_name, formula, std, adj, zone_key, deriv) in enumerate(zone_rows_data):
    row = 63 + i
    bg, _ = ZONE_COLORS.get(zone_key, ("FFFFFF", "000000"))
    for col_l, val in [("A", zone_name), ("B", formula),
                       ("C", f"${std}"), ("D", f"×{mos_mult:.4f}"),
                       ("E", f"${adj}")]:
        c = dcf[f"{col_l}{row}"]
        c.value = val; c.font = font("000000", bold=(col_l == "E"))
        c.fill = fill(bg)
        c.alignment = Alignment(horizontal="center" if col_l != "A" else "left", vertical="center")
        c.border = border()
    c_d = dcf[f"F{row}"]
    c_d.value = deriv; c_d.font = font("595959", italic=True, size=9)
    c_d.fill = fill(bg); c_d.alignment = Alignment(horizontal="left"); c_d.border = border()
    dcf.merge_cells(f"F{row}:I{row}")

# Hard stop row
row_hs = 68
for col_l, val in [("A", "HARD STOP"), ("B", "2008-style crash scenario floor"),
                   ("C", ""), ("D", ""), ("E", f"${HARD_STOP}")]:
    c = dcf[f"{col_l}{row_hs}"]
    c.value = val; c.font = font("FFFFFF", bold=True)
    c.fill = fill("7F1D1D")
    c.alignment = Alignment(horizontal="center" if col_l != "A" else "left", vertical="center")
    c.border = border()
c_d = dcf[f"F{row_hs}"]
c_d.value = "Exit full position. 2008-style systemic financial crisis. S&P 500 below 2,200."
c_d.font = font("FFFFFF", bold=True)
c_d.fill = fill("7F1D1D"); c_d.alignment = Alignment(horizontal="left")
c_d.border = border()
dcf.merge_cells(f"F{row_hs}:I{row_hs}")

dcf.row_dimensions[69].height = 8

# ---------------------------------------------------------------------------
# ROW 70-74: Current Zone Assessment
# ---------------------------------------------------------------------------
section_header(dcf, "A70:I70", "CURRENT ZONE ASSESSMENT")

# Determine current zone
if CURRENT_PRICE >= TRIM:
    current_zone = "TRIM"
    zone_bg = "FEF9C3"
elif CURRENT_PRICE >= HOLD:
    current_zone = "HOLD"
    zone_bg = "DBEAFE"
elif CURRENT_PRICE >= GE:
    current_zone = "GOOD ENTRY"
    zone_bg = "DCFCE7"
elif CURRENT_PRICE >= EB:
    current_zone = "ELITE BUY"
    zone_bg = "BBF7D0"
elif CURRENT_PRICE >= GEN:
    current_zone = "GENERATIONAL"
    zone_bg = "FED7AA"
else:
    current_zone = "PUT YOUR LIFE SAVINGS"
    zone_bg = "FECACA"

assessment_rows = [
    ("Current SPY Price",   f"${CURRENT_PRICE}"),
    ("Current Zone",        f"{current_zone}"),
    ("Range",               f"${HOLD} – ${TRIM}  (HOLD zone: ${HOLD}–${TRIM})"),
    ("Interpretation",      (f"At ${CURRENT_PRICE}, SPY sits in the {current_zone} zone "
                             f"(${HOLD}–${TRIM}). Fully valued at current levels. "
                             f"No new buys; let existing positions ride. "
                             f"Trim above ${TRIM}. Add on pullbacks to ${GE}–${HOLD} (Good Entry). "
                             f"Position sizing: SPY/QQQ = portfolio anchors; max 10-15% allocation.")),
]

for i, (lbl_txt, val) in enumerate(assessment_rows):
    row = 71 + i
    c1 = dcf[f"A{row}"]
    c1.value = lbl_txt; c1.font = font("000000", bold=True)
    c1.fill = fill(zone_bg); c1.alignment = Alignment(horizontal="left", vertical="center")
    c1.border = border()
    c2 = dcf[f"B{row}"]
    c2.value = val; c2.font = font("000000", bold=(i == 1), size=11 if i == 1 else 10)
    c2.fill = fill(zone_bg); c2.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    c2.border = border()
    dcf.merge_cells(f"B{row}:I{row}")
    for col in range(3, 10):
        dcf.cell(row=row, column=col).fill = fill(zone_bg)
    dcf.row_dimensions[row].height = 44 if i == 3 else 18

dcf.row_dimensions[75].height = 8

# ---------------------------------------------------------------------------
# SENSITIVITY TABLES (rows 76+)
# Tier 5 — macro-based sensitivity
# ---------------------------------------------------------------------------
r_sens = 76
section_header(dcf, f"A{r_sens}:I{r_sens}",
    "SENSITIVITY ANALYSIS  —  SPY IMPLIED PRICE UNDER MACRO SCENARIOS")

# ----- Table 1: S&P 500 EPS vs Forward P/E -----
r_t1 = r_sens + 2
dcf[f"A{r_t1}"].value = "Table 1: S&P 500 2026E EPS  vs  Forward P/E  →  SPY Implied Price ($)"
dcf[f"A{r_t1}"].font = font("000000", bold=True)
dcf[f"A{r_t1}"].fill = fill("EFF6FF")
dcf.merge_cells(f"A{r_t1}:I{r_t1}")
dcf.row_dimensions[r_t1].height = 16

eps_vals = [180, 210, 240, 261, 280]   # S&P EPS
pe_vals  = [17, 19, 21, 23, 25]        # Forward P/E

rh_t1 = r_t1 + 1
dcf[f"A{rh_t1}"].value = "EPS \\ Fwd P/E"
dcf[f"A{rh_t1}"].font = font("000000", bold=True)
dcf[f"A{rh_t1}"].fill = fill("D9E1F2")
dcf[f"A{rh_t1}"].alignment = Alignment(horizontal="center")
dcf[f"A{rh_t1}"].border = border()

t1_cols = ["B","C","D","E","F"]
for j, pe in enumerate(pe_vals):
    c = dcf[f"{t1_cols[j]}{rh_t1}"]
    c.value = f"{pe}x P/E"
    c.font = font("000000", bold=True)
    c.fill = fill("D9E1F2")
    c.alignment = Alignment(horizontal="center")
    c.border = border()

for i, eps in enumerate(eps_vals):
    row = rh_t1 + 1 + i
    rh_c = dcf[f"A{row}"]
    rh_c.value = f"${eps} EPS"
    rh_c.font = font("000000", bold=True)
    rh_c.fill = fill("D9E1F2")
    rh_c.alignment = Alignment(horizontal="center")
    rh_c.border = border()
    for j, pe in enumerate(pe_vals):
        sp500_implied = eps * pe
        spy_implied = round(sp500_implied / 10.5)
        cell = dcf[f"{t1_cols[j]}{row}"]
        cell.value = f"${spy_implied}"
        cell.font = font("000000")
        cell.alignment = Alignment(horizontal="right")
        cell.border = border()
        # Color: green if bull, red if bear, blue if base
        if spy_implied >= TRIM:
            cell.fill = fill("DCFCE7")
        elif spy_implied >= HOLD:
            cell.fill = fill("DBEAFE")
        elif spy_implied >= GE:
            cell.fill = fill("FEF9C3")
        else:
            cell.fill = fill("FEE2E2")
        # Highlight base: $261 EPS, 23x P/E
        if i == 3 and j == 3:
            cell.fill = fill("BDD7EE")
            cell.font = font("000000", bold=True)

note_t1 = r_t1 + 8
dcf[f"A{note_t1}"].value = (
    "Note: S&P 500 implied price = EPS × P/E; SPY = S&P 500 ÷ 10.5. "
    "Base case: $261 EPS × 23x = S&P 6,003 → SPY ~$572. "
    "Strategist bull: EPS $278 × 24.5x = S&P 6,800 → SPY $648. "
    "Strategist bear: EPS $206 × 24x = S&P 5,000 → SPY $476. "
    "Highlighted cell = base case approximation. Colors: Green=TRIM+, Blue=HOLD+, Yellow=GOOD ENTRY, Red=below GE."
)
dcf[f"A{note_t1}"].font = font("595959", italic=True, size=8)
dcf[f"A{note_t1}"].fill = fill("F0F9FF")
dcf[f"A{note_t1}"].alignment = Alignment(horizontal="left", wrap_text=True)
dcf.merge_cells(f"A{note_t1}:I{note_t1}")
dcf.row_dimensions[note_t1].height = 28

# ----- Table 2: Fed Funds Rate vs US GDP Growth → S&P Scenario -----
r_t2 = note_t1 + 3
dcf[f"A{r_t2}"].value = "Table 2: Fed Policy (Rate Cuts 2026)  vs  GDP Growth  →  S&P 500 / SPY Scenario"
dcf[f"A{r_t2}"].font = font("000000", bold=True)
dcf[f"A{r_t2}"].fill = fill("EFF6FF")
dcf.merge_cells(f"A{r_t2}:I{r_t2}")
dcf.row_dimensions[r_t2].height = 16

gdp_vals   = ["-1.5%", "-0.5%", "+0.5%", "+2.0%", "+3.0%"]
fed_cuts   = ["0 cuts", "1 cut", "2 cuts", "3 cuts", "4 cuts+"]

rh_t2 = r_t2 + 1
dcf[f"A{rh_t2}"].value = "Fed Cuts \\ GDP"
dcf[f"A{rh_t2}"].font = font("000000", bold=True)
dcf[f"A{rh_t2}"].fill = fill("D9E1F2")
dcf[f"A{rh_t2}"].alignment = Alignment(horizontal="center")
dcf[f"A{rh_t2}"].border = border()

t2_cols = ["B","C","D","E","F"]
for j, gdp in enumerate(gdp_vals):
    c = dcf[f"{t2_cols[j]}{rh_t2}"]
    c.value = f"GDP {gdp}"
    c.font = font("000000", bold=True)
    c.fill = fill("D9E1F2")
    c.alignment = Alignment(horizontal="center")
    c.border = border()

# Scenario table: Fed cuts x GDP → SPY price
scenario_table_2 = [
    ["$476 Bear",   "$476 Bear",  "$519",      "$533",      "$552"],   # 0 cuts
    ["$476 Bear",   "$514",       "$533",       "$552",      "$571"],   # 1 cut
    ["$476 Bear",   "$533",       "$562",       "$581 Base", "$600"],   # 2 cuts
    ["$514",        "$552",       "$581 Base",  "$610",      "$637"],   # 3 cuts
    ["$533",        "$571",       "$610",       "$637",      "$648 Bull"],  # 4 cuts+
]
scenario_colors_t2 = {
    "Bear": "FEE2E2", "Base": "DBEAFE", "Bull": "DCFCE7"
}

for i, (cut_label, row_vals) in enumerate(zip(fed_cuts, scenario_table_2)):
    row = rh_t2 + 1 + i
    rh_c = dcf[f"A{row}"]
    rh_c.value = cut_label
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
        scen_key = "Bear" if "Bear" in val else ("Bull" if "Bull" in val else ("Base" if "Base" in val else ""))
        cell.fill = fill(scenario_colors_t2.get(scen_key, "FFFFFF"))
        if i == 2 and j == 3:  # base: 2 cuts, GDP +2%
            cell.font = font("000000", bold=True)

note_t2 = rh_t2 + len(fed_cuts) + 1
dcf[f"A{note_t2}"].value = (
    "Note: Each cell shows implied SPY year-end price range based on Fed policy × GDP scenario. "
    "Bear = 0-1 cuts + GDP ≤ -0.5%. Base = 2 cuts + GDP +2.0% → SPY ~$581. "
    "Bull = 3-4 cuts + GDP +3.0% → SPY $637-$648. "
    "Colors: Green=Bull/TRIM zone, Blue=Base/HOLD zone, Red=Bear/below GE. "
    "Current base path: 2 Fed cuts + soft landing GDP +2.0% → SPY $581."
)
dcf[f"A{note_t2}"].font = font("595959", italic=True, size=8)
dcf[f"A{note_t2}"].fill = fill("F0F9FF")
dcf[f"A{note_t2}"].alignment = Alignment(horizontal="left", wrap_text=True)
dcf.merge_cells(f"A{note_t2}:I{note_t2}")
dcf.row_dimensions[note_t2].height = 28

# ----- Table 3: Mag-7 Earnings Growth vs Macro Risk Premium → SPY -----
r_t3 = note_t2 + 3
dcf[f"A{r_t3}"].value = "Table 3: Tariff Risk Level  vs  Recession Probability  →  SPY Implied Zone"
dcf[f"A{r_t3}"].font = font("000000", bold=True)
dcf[f"A{r_t3}"].fill = fill("EFF6FF")
dcf.merge_cells(f"A{r_t3}:I{r_t3}")
dcf.row_dimensions[r_t3].height = 16

tariff_levels = ["Resolved", "Partial", "Current", "Escalated", "Full War"]
rec_probs     = ["5%", "10%", "20%", "35%", "50%"]

rh_t3 = r_t3 + 1
dcf[f"A{rh_t3}"].value = "Tariff \\ Rec. Risk"
dcf[f"A{rh_t3}"].font = font("000000", bold=True)
dcf[f"A{rh_t3}"].fill = fill("D9E1F2")
dcf[f"A{rh_t3}"].alignment = Alignment(horizontal="center")
dcf[f"A{rh_t3}"].border = border()

t3_cols = ["B","C","D","E","F"]
for j, rp in enumerate(rec_probs):
    c = dcf[f"{t3_cols[j]}{rh_t3}"]
    c.value = f"Rec {rp}"
    c.font = font("000000", bold=True)
    c.fill = fill("D9E1F2")
    c.alignment = Alignment(horizontal="center")
    c.border = border()

# SPY scenario prices
spy_scenario_t3 = [
    [648, 637, 620, 600, 581],   # Tariff resolved
    [637, 620, 600, 581, 552],   # Partial
    [620, 600, 581, 552, 514],   # Current (now)
    [600, 571, 533, 500, 476],   # Escalated
    [571, 533, 500, 476, 440],   # Full war
]

for i, (tar_label, row_vals) in enumerate(zip(tariff_levels, spy_scenario_t3)):
    row = rh_t3 + 1 + i
    rh_c = dcf[f"A{row}"]
    rh_c.value = tar_label
    rh_c.font = font("000000", bold=True)
    rh_c.fill = fill("D9E1F2")
    rh_c.alignment = Alignment(horizontal="center")
    rh_c.border = border()
    for j, price_val in enumerate(row_vals):
        cell = dcf[f"{t3_cols[j]}{row}"]
        cell.value = f"${price_val}"
        cell.font = font("000000")
        cell.alignment = Alignment(horizontal="right")
        cell.border = border()
        if price_val >= TRIM:
            cell.fill = fill("DCFCE7")
        elif price_val >= HOLD:
            cell.fill = fill("DBEAFE")
        elif price_val >= GE:
            cell.fill = fill("FEF9C3")
        else:
            cell.fill = fill("FEE2E2")
        if i == 2 and j == 1:  # base: current tariffs, 10% rec risk
            cell.fill = fill("BDD7EE")
            cell.font = font("000000", bold=True)

note_t3 = rh_t3 + len(tariff_levels) + 1
dcf[f"A{note_t3}"].value = (
    "Note: Highlighted cell = base case (current tariffs + 10% recession probability → SPY $600). "
    "All prices are year-end 2026 estimates based on macro scenario analysis. "
    "Tariff resolution = significant upside catalyst. Full trade war = bear case floor $440-$476. "
    "Colors: Green=$637+, Blue=$571-$637, Yellow=$468-$571, Red=below $468."
)
dcf[f"A{note_t3}"].font = font("595959", italic=True, size=8)
dcf[f"A{note_t3}"].fill = fill("F0F9FF")
dcf[f"A{note_t3}"].alignment = Alignment(horizontal="left", wrap_text=True)
dcf.merge_cells(f"A{note_t3}:I{note_t3}")
dcf.row_dimensions[note_t3].height = 28

# ---------------------------------------------------------------------------
# MARKET RISK PREMIUM SHEET (replaces WACC for ETF)
# ---------------------------------------------------------------------------
wacc_ws.column_dimensions["A"].width = 44
wacc_ws.column_dimensions["B"].width = 20
wacc_ws.column_dimensions["C"].width = 16

wacc_ws["A1"].value = "SPY — MARKET RISK PREMIUM ANALYSIS  (Replaces WACC for Index ETF)"
wacc_ws["A1"].font = font("000000", bold=True, size=13)
wacc_ws.merge_cells("A1:C1")
wacc_ws["A1"].alignment = Alignment(horizontal="center")
wacc_ws.row_dimensions[1].height = 22

note_wacc = wacc_ws["A2"]
note_wacc.value = ("NOTE: Traditional WACC does not apply to an index ETF. "
                   "This sheet documents the market risk premium framework "
                   "and equity risk premium components used to assess S&P 500 valuations.")
note_wacc.font = font("1F4E79", bold=False, size=9, italic=True)
note_wacc.fill = fill("EFF6FF")
note_wacc.alignment = Alignment(horizontal="left", wrap_text=True)
wacc_ws.merge_cells("A2:C2")
wacc_ws.row_dimensions[2].height = 36

section_header(wacc_ws, "A4:C4", "EQUITY RISK PREMIUM FRAMEWORK  (S&P 500 / SPY)")

mrp_data = [
    (5,  "Risk-Free Rate (10Y US Treasury)",        0.0442, "0.00%", "Source: US 10-Year Treasury yield, May 2026 ~4.42%"),
    (6,  "Historical US Equity Risk Premium (ERP)", 0.055,  "0.0%",  "Source: Damodaran 2026 estimate — long-run US market ERP ~5.5%"),
    (7,  "Current Market Risk Premium",             0.0992, "0.0%",  "RFR 4.42% + ERP 5.5% = 9.92% implied equity return hurdle"),
    (8,  "S&P 500 Earnings Yield",                  0.045,  "0.0%",  "EPS $261 / S&P 6,100 = 4.3-4.5% earnings yield"),
    (9,  "Earnings Yield vs Risk-Free Rate (Spread)","=B8-B5","0.0%", "Equity risk premium implied by current market: tight (~0 bp)"),
    (10, "Cyclically Adjusted P/E (CAPE)",          34.0,   "0.0",   "Source: Shiller CAPE ~34x as of May 2026 — elevated vs history (avg 17x)"),
    (11, "CAPE-Implied 10-Year Return",             0.029,  "0.0%",  "1/CAPE = 1/34 = 2.9% — Shiller expected 10-yr real return"),
    (12, "Beta of SPY vs S&P 500",                  1.00,   "0.00",  "SPY IS the S&P 500; beta = 1.00 by definition"),
    (13, "SPY 30-Day Volatility (annualized)",      0.145,  "0.0%",  "VIX-implied ~14-15% annualized SPY vol; moderate regime"),
]

for row, lbl_txt, val, fmt, cmt in mrp_data:
    wacc_ws[f"A{row}"].value = lbl_txt
    wacc_ws[f"A{row}"].font = font("000000")
    wacc_ws[f"A{row}"].border = border()
    if isinstance(val, str) and val.startswith("="):
        c = wacc_ws[f"B{row}"]
        c.value = val; c.font = font("000000", bold=True)
        c.fill = fill("BDD7EE"); c.alignment = Alignment(horizontal="right")
        c.number_format = fmt; c.border = border()
    else:
        input_cell(wacc_ws[f"B{row}"], val, comment_text=cmt, fmt=fmt)
    wacc_ws[f"C{row}"].value = cmt
    wacc_ws[f"C{row}"].font = font("595959", italic=True, size=8)
    wacc_ws[f"C{row}"].alignment = Alignment(horizontal="left", wrap_text=True)
    wacc_ws[f"C{row}"].border = border()

section_header(wacc_ws, "A15:C15", "WHY TRADITIONAL DCF / WACC DOES NOT APPLY TO SPY")

wacc_ws["A16"].value = (
    "1. SPY is a passively managed index ETF — it generates no standalone free cash flows to discount.\n"
    "2. The 'intrinsic value' of SPY is determined by the aggregate earnings and multiples of 503 stocks.\n"
    "3. SPY valuation is 100% macro-driven: Fed policy, earnings growth, P/E expansion/contraction.\n"
    "4. Per framework: Tier 5 ETFs use 100% strategist/macro weighting (W_A=1.00) — no DCF weight.\n"
    "5. The appropriate framework is: S&P 500 target ÷ 10.5 conversion ratio = SPY price target.\n\n"
    "Conclusion: Wall Street strategist year-end S&P 500 targets are the ONLY valid pricing framework.\n"
    "Bear: S&P 5,000 → SPY $476  |  Base: S&P 6,100 → SPY $581  |  Bull: S&P 6,800 → SPY $648\n"
    f"Risk-adjusted operative zones: TRIM ${TRIM}  |  HOLD ${HOLD}  |  GE ${GE}  |  EB ${EB}  |  GEN ${GEN}"
)
wacc_ws["A16"].font = font("000000", size=10)
wacc_ws["A16"].alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
wacc_ws["A16"].border = border()
wacc_ws.merge_cells("A16:C16")
wacc_ws.row_dimensions[16].height = 130

section_header(wacc_ws, "A18:C18", "OPERATIVE ZONE REFERENCE (Risk-Adjusted)")

zone_ref = [
    (19, "TRIM zone (fully valued — reduce exposure)",  f"${TRIM}+  (S&P 6,800 scenario)"),
    (20, "HOLD zone (fairly valued — hold, no new buys)", f"${HOLD}–${TRIM}"),
    (21, f"Current Price (May 29, 2026)",               f"${CURRENT_PRICE}  →  {current_zone}"),
    (22, "GOOD ENTRY zone (buy on weakness)",           f"${GE}–${HOLD}  (S&P 5,000–6,100)"),
    (23, "ELITE BUY zone (significant pullback)",        f"${EB}–${GE}"),
    (24, "GENERATIONAL zone (market crash)",             f"${GEN}–${EB}"),
    (25, "HARD STOP (2008-style systemic crisis)",       f"${HARD_STOP}  — exit full position"),
    (26, "Max Position Size (portfolio anchor)",         "10–15% of portfolio  (broad market ETF)"),
]

for row, desc, price in zone_ref:
    wacc_ws[f"A{row}"].value = desc
    wacc_ws[f"A{row}"].font = font("000000")
    wacc_ws[f"A{row}"].border = border()
    wacc_ws[f"B{row}"].value = price
    wacc_ws[f"B{row}"].font = font("000000", bold=True)
    wacc_ws[f"B{row}"].fill = fill("D9E1F2")
    wacc_ws[f"B{row}"].border = border()
    if row == 21:
        wacc_ws[f"B{row}"].fill = fill("4ADE80")

# ---------------------------------------------------------------------------
# Save
# ---------------------------------------------------------------------------
wb.save(OUTPUT)
print(f"SPY Macro Scenario Analysis saved -> {OUTPUT}")
print(f"  Current Price: ${CURRENT_PRICE}  ->  Zone: {current_zone}")
print(f"  ST Risk: {st_score}/5  |  LT Risk: {lt_score}/5")
print(f"  Zone Discount: {zone_disc*100:.2f}%  |  MoS Mult: {mos_mult:.4f}  |  Size Mult: {size_mult:.4f}")
print(f"\nOperative Zones (Risk-Adjusted):")
print(f"  TRIM:         ${TRIM}")
print(f"  HOLD:         ${HOLD}")
print(f"  GOOD ENTRY:   ${GE}")
print(f"  ELITE BUY:    ${EB}")
print(f"  GENERATIONAL: ${GEN}")
print(f"  HARD STOP:    ${HARD_STOP}")
print(f"\nMAX POSITION: 10-15% of portfolio (broad market ETF anchor)")
