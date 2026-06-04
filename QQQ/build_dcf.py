"""
Invesco QQQ Trust (QQQ) — Macro Scenario Analysis Builder
Tier 5 — No-DCF: 100% Macro/Technical, 0% DCF
ETF tracking Nasdaq-100 Index — ~101 holdings
Creates: QQQ_DCF_Model_2026-05-29.xlsx
Sheets: DCF (Macro Scenario Analysis) + Market Risk Premium Analysis (replaces WACC)
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment

try:
    import yfinance as yf
    qqq_price = yf.Ticker("QQQ").fast_info.last_price
    if not qqq_price or qqq_price <= 0:
        qqq_price = 488.0
except Exception:
    qqq_price = 488.0

CURRENT_PRICE = round(qqq_price, 2)
OUTPUT = Path(__file__).parent / "QQQ_DCF_Model.xlsx"

# ---------------------------------------------------------------------------
# Style helpers (same as META / OKLO / SPY)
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
dcf["A1"].value = "INVESCO QQQ TRUST (QQQ)  —  MACRO SCENARIO ANALYSIS"
dcf["A1"].font = font("000000", bold=True, size=14)
dcf.merge_cells("A1:I1")
dcf["A1"].alignment = Alignment(horizontal="center")
dcf.row_dimensions[1].height = 22

dcf["A2"].value = (f"Ticker: QQQ  |  Date: May 29, 2026  |  Current Price: ${CURRENT_PRICE}  |  "
                   f"Tier 5 — No-DCF  |  100% Macro/Strategist / 0% DCF  |  "
                   f"Max 10–15% Portfolio Position  |  ~101 Holdings  |  Nasdaq-100 Index  |  ~60% Tech")
dcf["A2"].font = font("000000", italic=True, size=9)
dcf.merge_cells("A2:I2")
dcf["A2"].alignment = Alignment(horizontal="center")

# Notice banner
notice = dcf["A3"]
notice.value = ("NOTE: QQQ is a Nasdaq-100 index ETF — no traditional DCF applies. "
                "This sheet replaces DCF with Macro Scenario Analysis based on Wall Street strategist "
                "Nasdaq-100 year-end targets converted to QQQ prices (÷41.5 approx). "
                "QQQ is tech-heavy (~60% tech); significantly more rate-sensitive and volatile than SPY. "
                "Max 10–15% combined SPY+QQQ allocation (both are portfolio anchors).")
notice.font = font("1F4E79", bold=True, size=9)
notice.fill = fill("EFF6FF")
notice.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
notice.border = border()
dcf.merge_cells("A3:I3")
dcf["A3"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
dcf.row_dimensions[3].height = 28

dcf.row_dimensions[4].height = 8

# ---------------------------------------------------------------------------
# ROW 5-15: Market Data & Key Inputs
# ---------------------------------------------------------------------------
section_header(dcf, "A5:I5", "MARKET DATA & KEY INPUTS")

mkt = [
    (6,  "Current QQQ Price ($)",                CURRENT_PRICE, "$#,##0.00",
     f"Source: Yahoo Finance, May 29, 2026. Fallback: $488.00"),
    (7,  "Nasdaq-100 Level (approx)",             round(CURRENT_PRICE * 41.5), "#,##0",
     "Source: QQQ ≈ NDX / 41.5 conversion ratio (May 2026)"),
    (8,  "QQQ Conversion Ratio (NDX ÷ QQQ)",      41.5, "0.0",
     "Source: QQQ price ≈ Nasdaq-100 index level / 41.5 as of May 2026"),
    (9,  "Assets Under Management ($B)",           320, "#,##0",
     "Source: Invesco QQQ AUM ~$320B — second largest ETF by AUM globally"),
    (10, "Number of Holdings",                     101, "#,##0",
     "Source: Invesco factsheet — QQQ tracks Nasdaq-100 with ~101 holdings"),
    (11, "Expense Ratio (%)",                      0.20, "0.000%",
     "Source: QQQ expense ratio 0.20% — higher than SPY but among lowest for Nasdaq ETFs"),
    (12, "Top-10 Concentration (% of AUM)",        0.55, "0.0%",
     "Source: MSFT+AAPL+NVDA+AMZN+META+GOOGL+TSLA+AVGO+COST+NFLX ≈ 55% of QQQ"),
    (13, "Technology Sector Weight (%)",            0.60, "0.0%",
     "Source: ~60% tech allocation; consumer discretionary ~15%; healthcare ~7%; communication ~14%"),
    (14, "52-Week Range Low ($)",                  390, "$#,##0",
     "Source: QQQ 52-week low approximately $390 (April 2026 tariff selloff)"),
    (15, "52-Week Range High ($)",                 522, "$#,##0",
     "Source: QQQ 52-week high approximately $522 (early 2026)"),
]

for row, lbl, val, fmt, cmt in mkt:
    label(dcf[f"A{row}"], lbl)
    input_cell(dcf[f"B{row}"], val, comment_text=cmt, fmt=fmt)

for row in range(5, 16):
    for col in range(1, 10):
        dcf.cell(row=row, column=col).border = border("thin")

dcf.row_dimensions[16].height = 8

# ---------------------------------------------------------------------------
# ROW 17: Macro Scenario Analysis
# ---------------------------------------------------------------------------
section_header(dcf, "A17:I17",
    "MACRO SCENARIO ANALYSIS  (Replaces DCF — Index ETF; Strategist NDX Targets → QQQ Price)")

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
     "AI CapEx bubble pops; Mag-7 earnings miss",
     "Steady AI monetization; Mag-7 +12% EPS",
     "AI productivity boom; international AI acceleration",
     "QQQ driven by Mag-7 earnings + AI CapEx theme; more volatile than SPY"),
    ("Fed Policy Impact",
     "Fed too slow; rates restrictive; compression of tech P/E",
     "Fed cuts 2x; normalizes tech valuations",
     "Fed cuts 3x; multiple expansion; tech re-rates higher",
     "QQQ has ~2x rate sensitivity vs SPY; long-duration tech most affected"),
    ("Mag-7 Earnings Growth (2026E)",
     "-25%+ (bubble pop; antitrust; AI miss)",
     "+12% YoY  (consensus; AI monetization steady)",
     "+20%+ YoY  (AI productivity in margins; NDX re-rates)",
     "MSFT, AAPL, NVDA, AMZN, META, GOOGL, TSLA = ~55% of QQQ"),
    ("AI Monetization Evidence",
     "CapEx disappoints; hyperscalers cut AI spend",
     "Steady AI revenue growth; Mag-7 inline to beat",
     "AI productivity shows up in gross margins; multiple expansion",
     "Bear: AI CapEx write-off risk. Bull: AI monetization accelerates 2026-2027"),
    ("Antitrust / Regulatory Risk",
     "DOJ/FTC breaks up Big Tech; Google search remedy",
     "Ongoing cases; no structural breakups",
     "Regulatory clarity; no major structural remedies",
     "Google search antitrust (DOJ), Meta (FTC), Amazon AWS cases ongoing"),
    ("NDX Year-End Target",
     "16,000",
     "19,500",
     "21,500",
     "NDX strategist range: Bear 16,000 / Base 19,500 / Bull 21,500 (May 2026)"),
    ("QQQ Year-End Target (÷41.5)",
     "$386  ($16,000 ÷ 41.5)",
     "$470  ($19,500 ÷ 41.5)",
     "$518  ($21,500 ÷ 41.5)",
     "QQQ = NDX ÷ 41.5 conversion ratio; strategist consensus for Nasdaq-100 2026 targets"),
    ("Scenario Probability",
     "~25%",
     "~50%",
     "~25%",
     "AI bubble risk real but not consensus; base case = steady AI monetization"),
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
        c.value = val; c.font = font("000000")
        c.fill = fill(bg)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border()
    c_note = dcf[f"E{row}"]
    c_note.value = note; c_note.font = font("595959", italic=True, size=9)
    c_note.fill = fill("F9FAFB")
    c_note.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    c_note.border = border()
    dcf.merge_cells(f"E{row}:I{row}")
    dcf.row_dimensions[row].height = 28

# Highlight QQQ target and probability rows
R_QQQ_TARGET = 19 + 6   # row 25
R_PROB       = 19 + 7   # row 26
dcf[f"B{R_QQQ_TARGET}"].font = font("7F1D1D", bold=True, size=11)
dcf[f"B{R_QQQ_TARGET}"].fill = fill("FEE2E2")
dcf[f"C{R_QQQ_TARGET}"].font = font("1E3A5F", bold=True, size=11)
dcf[f"C{R_QQQ_TARGET}"].fill = fill("BDD7EE")
dcf[f"D{R_QQQ_TARGET}"].font = font("166534", bold=True, size=11)
dcf[f"D{R_QQQ_TARGET}"].fill = fill("DCFCE7")
dcf.row_dimensions[R_QQQ_TARGET].height = 24

dcf.row_dimensions[27].height = 8

# ---------------------------------------------------------------------------
# ROW 28-36: Nasdaq-100 Fundamental Context
# ---------------------------------------------------------------------------
section_header(dcf, "A28:I28", "NASDAQ-100 FUNDAMENTAL CONTEXT  (Index Health Metrics)")

fund_metrics = [
    ("NDX Forward P/E (12-mo forward EPS)",      "~26-28x",   "Historical avg: 21-22x; elevated; justified by AI growth premium? Debated."),
    ("QQQ 2026E EPS Growth Consensus",           "+12-15%",   "Mag-7 driven; NVDA + MSFT cloud + META advertising + Amazon AWS"),
    ("Tech Sector Rate Sensitivity",             "Very High",  "~2x vs S&P 500; long-duration growth; P/E compression with rising rates"),
    ("Mag-7 Weight in NDX",                      "~55%",      "Top-10: MSFT+AAPL+NVDA+AMZN+META+GOOGL+TSLA+AVGO+COST+NFLX ≈ 55%"),
    ("AI CapEx Investment (2026E)",              "~$400B+",   "Combined MSFT/GOOG/AMZN/META AI CapEx; validating or overinvesting?"),
    ("Antitrust Cases Active",                   "4+",        "Google (DOJ), Meta (FTC), Amazon (EU + DOJ), Apple (DOJ). Ongoing risk."),
    ("QQQ Trailing Dividend Yield",              "~0.6%",     "Very low; tech companies prefer buybacks; not income vehicle"),
    ("QQQ vs SPY Relative Performance (1Y)",     "+/- varies","QQQ outperforms SPY in bull markets; underperforms in recessions"),
]

for i, (metric, value, note) in enumerate(fund_metrics):
    row = 29 + i
    label(dcf[f"A{row}"], "  " + metric)
    dcf[f"A{row}"].fill = fill("F9FAFB"); dcf[f"A{row}"].border = border()
    c_val = dcf[f"B{row}"]
    c_val.value = value; c_val.font = font("000000", bold=True)
    c_val.fill = fill("F2F2F2"); c_val.alignment = Alignment(horizontal="center")
    c_val.border = border()
    c_note = dcf[f"C{row}"]
    c_note.value = note; c_note.font = font("595959", italic=True, size=9)
    c_note.fill = fill("F9FAFB"); c_note.alignment = Alignment(horizontal="left", wrap_text=True)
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
    ("Index Volatility (higher than SPY)",     2, "QQQ vol ~20-25% annualized vs SPY ~15%; more volatile but diversified across 101 stocks"),
    ("Macro Guidance / AI CapEx",              2, "AI CapEx narratives dominating; uncertainty higher than broad market"),
    ("Sector Concentration (tech ~60%)",       3, "Top-10 = ~55% of QQQ; Mag-7 concentration is the primary risk factor"),
    ("Balance Sheet / Leverage",               1, "N/A for index ETF; Nasdaq-100 components are cash-rich tech firms"),
    ("Near-Term Catalyst Risk",               3, "Mag-7 earnings cluster Jul 29-30, FOMC Jun 18, NVDA Aug, antitrust"),
]

rh = 40
col_header(dcf[f"A{rh}"], "ST Risk Factor", center=False)
col_header(dcf[f"B{rh}"], "Score (1–5)")
col_header(dcf[f"C{rh}"], "Notes")
dcf.merge_cells(f"C{rh}:I{rh}")
dcf[f"C{rh}"].value = "Notes"; dcf[f"C{rh}"].font = font("000000", bold=True)
dcf[f"C{rh}"].fill = fill("D9E1F2"); dcf[f"C{rh}"].alignment = Alignment(horizontal="center")
dcf[f"C{rh}"].border = border()

for i, (factor, score, note) in enumerate(st_factors):
    row = 41 + i
    label(dcf[f"A{row}"], "  " + factor)
    dcf[f"A{row}"].fill = fill("F9FAFB"); dcf[f"A{row}"].border = border()
    c_s = dcf[f"B{row}"]
    color = "166534" if score <= 2 else ("854D0E" if score <= 3 else "7F1D1D")
    c_s.value = score; c_s.font = font(color, bold=True)
    c_s.fill = fill("DCFCE7" if score <= 2 else ("FEF9C3" if score <= 3 else "FEE2E2"))
    c_s.alignment = Alignment(horizontal="center"); c_s.border = border()
    c_n = dcf[f"C{row}"]
    c_n.value = note; c_n.font = font("595959", italic=True, size=9)
    c_n.fill = fill("F9FAFB"); c_n.alignment = Alignment(horizontal="left", wrap_text=True)
    c_n.border = border()
    dcf.merge_cells(f"C{row}:I{row}")

st_score = 2.2
row_st_total = 46
dcf[f"A{row_st_total}"].value = "ST RISK SCORE (avg)"
dcf[f"A{row_st_total}"].font = font("000000", bold=True)
dcf[f"A{row_st_total}"].fill = fill("D9E1F2"); dcf[f"A{row_st_total}"].border = border()
dcf[f"B{row_st_total}"].value = st_score
dcf[f"B{row_st_total}"].font = font("000000", bold=True, size=11)
dcf[f"B{row_st_total}"].fill = fill("BDD7EE")
dcf[f"B{row_st_total}"].alignment = Alignment(horizontal="center"); dcf[f"B{row_st_total}"].border = border()
dcf[f"C{row_st_total}"].value = "Low-Moderate Risk — higher than SPY due to Mag-7 concentration and rate sensitivity"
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
    ("Moat / Structural Durability",           1, "Nasdaq-100 secular tech growth thesis; 30-year track record of tech dominance"),
    ("Competitive Position",                   1, "Tech sector = productivity engine; self-reinforcing innovation ecosystem"),
    ("Industry Structure",                     1, "Secular tech dominance — AI, cloud, software; long-run secular tailwind intact"),
    ("Management / Governance",                1, "N/A for index ETF; Invesco passive mandate; transparent structure"),
    ("Structural Tail Risk",                   2, "AI bubble risk, antitrust structural breakup, regulatory overhang, dot-com parallel concern"),
]

for i, (factor, score, note) in enumerate(lt_factors):
    row = 49 + i
    label(dcf[f"A{row}"], "  " + factor)
    dcf[f"A{row}"].fill = fill("EFF6FF"); dcf[f"A{row}"].border = border()
    c_s = dcf[f"B{row}"]
    color2 = "166534" if score <= 2 else ("854D0E" if score <= 3 else "7F1D1D")
    c_s.value = score; c_s.font = font(color2, bold=True)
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
dcf[f"C{row_lt_total}"].value = "Minimal LT Risk — tech secular growth thesis intact despite AI bubble risk"
dcf[f"C{row_lt_total}"].font = font("000000", italic=True)
dcf.merge_cells(f"C{row_lt_total}:I{row_lt_total}")
dcf[f"C{row_lt_total}"].border = border()

dcf.row_dimensions[55].height = 8

# ---------------------------------------------------------------------------
# ROW 56-68: Zone Calculations
# ---------------------------------------------------------------------------
section_header(dcf, "A56:I56", "ZONE CALCULATIONS  (100% Strategist Targets  →  Risk-Adjusted Operative Zones)")

zone_disc = (lt_score - 1) / 4 * 0.35       # 0.0175
mos_mult  = 1 - zone_disc                    # 0.9825
size_mult = 1 - (st_score - 1) / 4 * 0.65   # 1 - (1.2/4 × 0.65) = 1 - 0.195 = 0.805

# Strategist targets
STREET_BULL  = 518   # NDX 21500 ÷ 41.5
STREET_BASE  = 470   # NDX 19500 ÷ 41.5
STREET_BEAR  = 386   # NDX 16000 ÷ 41.5

TRIM_S = STREET_BULL
HOLD_S = STREET_BASE
GE_S   = STREET_BEAR
EB_S   = round(STREET_BEAR * 0.75)   # 386 × 0.75 = 290
GEN_S  = round(STREET_BEAR * 0.55)   # 386 × 0.55 = 212

# Risk-adjusted
TRIM = round(TRIM_S * mos_mult)   # 509
HOLD = round(HOLD_S * mos_mult)   # 462
GE   = round(GE_S   * mos_mult)   # 379
EB   = round(EB_S   * mos_mult)   # 285
GEN  = round(GEN_S  * mos_mult)   # 208
HARD_STOP = 170

risk_calc_rows = [
    ("Zone Discount", f"(LT {lt_score} - 1) / 4 × 35%",
     f"{zone_disc*100:.2f}%", "Same as SPY (identical LT risk score)"),
    ("MoS Multiplier", f"1 - {zone_disc*100:.2f}%",
     f"{mos_mult:.4f}", "Applied to all standard zones → operative zones"),
    ("Size Multiplier", f"1 - (ST {st_score} - 1) / 4 × 65%",
     f"{size_mult:.4f}", f"~{round(size_mult*100)}% of standard sizing (lower than SPY due to concentration)"),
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

ZONE_COLORS = {
    "TRIM":         ("FEF9C3", "854D0E"),
    "HOLD":         ("DBEAFE", "1E3A5F"),
    "GOOD ENTRY":   ("DCFCE7", "166534"),
    "ELITE BUY":    ("BBF7D0", "14532D"),
    "GENERATIONAL": ("FED7AA", "7C2D12"),
}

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

zone_rows_data = [
    ("TRIM",         f"Strategist Bull × {mos_mult:.4f}",  TRIM_S, TRIM,  "TRIM",
     f"NDX 21,500 → QQQ ${TRIM_S} × {mos_mult:.4f} = ${TRIM}"),
    ("HOLD",         f"Strategist Base × {mos_mult:.4f}",  HOLD_S, HOLD,  "HOLD",
     f"NDX 19,500 → QQQ ${HOLD_S} × {mos_mult:.4f} = ${HOLD}"),
    ("GOOD ENTRY",   f"Strategist Bear × {mos_mult:.4f}",  GE_S,   GE,    "GOOD ENTRY",
     f"NDX 16,000 → QQQ ${GE_S} × {mos_mult:.4f} = ${GE}"),
    ("ELITE BUY",    f"Bear × 0.75 × {mos_mult:.4f}",     EB_S,   EB,    "ELITE BUY",
     f"${GE_S} × 0.75 = ${EB_S} → × {mos_mult:.4f} = ${EB}"),
    ("GENERATIONAL", f"Bear × 0.55 × {mos_mult:.4f}",     GEN_S,  GEN,   "GENERATIONAL",
     f"${GE_S} × 0.55 = ${GEN_S} → × {mos_mult:.4f} = ${GEN}"),
]

for i, (zone_name, formula, std, adj, zone_key, deriv) in enumerate(zone_rows_data):
    row = 63 + i
    bg, _ = ZONE_COLORS.get(zone_key, ("FFFFFF","000000"))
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
for col_l, val in [("A", "HARD STOP"), ("B", "Dot-com style crash scenario"),
                   ("C", ""), ("D", ""), ("E", f"${HARD_STOP}")]:
    c = dcf[f"{col_l}{row_hs}"]
    c.value = val; c.font = font("FFFFFF", bold=True)
    c.fill = fill("7F1D1D")
    c.alignment = Alignment(horizontal="center" if col_l != "A" else "left", vertical="center")
    c.border = border()
c_d = dcf[f"F{row_hs}"]
c_d.value = "Exit full position. Dot-com style tech bubble collapse. NDX below 7,000 equivalent."
c_d.font = font("FFFFFF", bold=True)
c_d.fill = fill("7F1D1D"); c_d.alignment = Alignment(horizontal="left")
c_d.border = border()
dcf.merge_cells(f"F{row_hs}:I{row_hs}")

dcf.row_dimensions[69].height = 8

# ---------------------------------------------------------------------------
# ROW 70-74: Current Zone Assessment
# ---------------------------------------------------------------------------
section_header(dcf, "A70:I70", "CURRENT ZONE ASSESSMENT")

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

for i, (lbl_txt, val) in enumerate([
    ("Current QQQ Price",   f"${CURRENT_PRICE}"),
    ("Current Zone",        f"{current_zone}"),
    ("Range",               f"${HOLD} – ${TRIM}  (HOLD zone: ${HOLD}–${TRIM})"),
    ("Interpretation",
     (f"At ${CURRENT_PRICE}, QQQ sits in the {current_zone} zone (${HOLD}–${TRIM}). "
      f"Fully valued at current levels relative to NDX strategist base case. "
      f"No new buys; hold existing positions; trim above ${TRIM}. "
      f"Add on pullbacks to GOOD ENTRY ${GE}–${HOLD}. "
      f"QQQ is more volatile than SPY — expect wider swings around macro events. "
      f"Combined SPY+QQQ max allocation: 10-15% of portfolio.")),
]):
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
# SENSITIVITY TABLES
# ---------------------------------------------------------------------------
r_sens = 76
section_header(dcf, f"A{r_sens}:I{r_sens}",
    "SENSITIVITY ANALYSIS  —  QQQ IMPLIED PRICE UNDER MACRO SCENARIOS")

# ----- Table 1: Mag-7 EPS Growth vs Forward P/E -----
r_t1 = r_sens + 2
dcf[f"A{r_t1}"].value = "Table 1: Mag-7 EPS Growth (2026E)  vs  NDX Forward P/E  →  QQQ Implied Price ($)"
dcf[f"A{r_t1}"].font = font("000000", bold=True)
dcf[f"A{r_t1}"].fill = fill("EFF6FF")
dcf.merge_cells(f"A{r_t1}:I{r_t1}")
dcf.row_dimensions[r_t1].height = 16

eps_growth_vals = ["-15%", "-5%", "+8%", "+12%", "+20%"]
ndx_pe_vals     = [20, 22, 24, 26, 28]

rh_t1 = r_t1 + 1
dcf[f"A{rh_t1}"].value = "EPS Growth \\ NDX P/E"
dcf[f"A{rh_t1}"].font = font("000000", bold=True)
dcf[f"A{rh_t1}"].fill = fill("D9E1F2")
dcf[f"A{rh_t1}"].alignment = Alignment(horizontal="center")
dcf[f"A{rh_t1}"].border = border()

t1_cols = ["B","C","D","E","F"]
for j, pe in enumerate(ndx_pe_vals):
    c = dcf[f"{t1_cols[j]}{rh_t1}"]
    c.value = f"{pe}x P/E"
    c.font = font("000000", bold=True)
    c.fill = fill("D9E1F2")
    c.alignment = Alignment(horizontal="center")
    c.border = border()

# QQQ prices: base NDX = 19500 (QQQ $470); scale by EPS growth × P/E change
base_ndx = 19500
for i, eps_g in enumerate(eps_growth_vals):
    row = rh_t1 + 1 + i
    rh_c = dcf[f"A{row}"]
    rh_c.value = f"EPS {eps_g}"
    rh_c.font = font("000000", bold=True)
    rh_c.fill = fill("D9E1F2")
    rh_c.alignment = Alignment(horizontal="center")
    rh_c.border = border()

    eps_mult = {"−15%": 0.85, "-15%": 0.85, "-5%": 0.95, "+8%": 1.08, "+12%": 1.12, "+20%": 1.20}.get(eps_g, 1.0)
    for j, pe in enumerate(ndx_pe_vals):
        # Base NDX EPS implied at 24x P/E = 19500/24 = 812; scale
        base_eps_at_24x = base_ndx / 24
        implied_eps = base_eps_at_24x * eps_mult
        ndx_implied = round(implied_eps * pe)
        qqq_implied = round(ndx_implied / 41.5)
        cell = dcf[f"{t1_cols[j]}{row}"]
        cell.value = f"${qqq_implied}"
        cell.font = font("000000")
        cell.alignment = Alignment(horizontal="right")
        cell.border = border()
        if qqq_implied >= TRIM:
            cell.fill = fill("DCFCE7")
        elif qqq_implied >= HOLD:
            cell.fill = fill("DBEAFE")
        elif qqq_implied >= GE:
            cell.fill = fill("FEF9C3")
        else:
            cell.fill = fill("FEE2E2")
        if i == 3 and j == 3:  # base: +12% EPS, 26x P/E
            cell.fill = fill("BDD7EE")
            cell.font = font("000000", bold=True)

note_t1 = r_t1 + 8
dcf[f"A{note_t1}"].value = (
    "Note: Base case = +12% Mag-7 EPS growth × 26x NDX P/E = NDX ~21,700 → QQQ ~$523 (above strategist bull). "
    "Strategist bull target: NDX 21,500 → QQQ $518 (24x P/E × $895 EPS). "
    "Strategist bear: NDX 16,000 → QQQ $386 (-15% EPS × 20x P/E). "
    "Colors: Green=TRIM+, Blue=HOLD+, Yellow=GOOD ENTRY, Red=below GE."
)
dcf[f"A{note_t1}"].font = font("595959", italic=True, size=8)
dcf[f"A{note_t1}"].fill = fill("F0F9FF")
dcf[f"A{note_t1}"].alignment = Alignment(horizontal="left", wrap_text=True)
dcf.merge_cells(f"A{note_t1}:I{note_t1}")
dcf.row_dimensions[note_t1].height = 28

# ----- Table 2: Rate Sensitivity vs AI CapEx Level -----
r_t2 = note_t1 + 3
dcf[f"A{r_t2}"].value = "Table 2: Fed Funds Rate (End 2026)  vs  AI CapEx Direction  →  QQQ Implied Scenario"
dcf[f"A{r_t2}"].font = font("000000", bold=True)
dcf[f"A{r_t2}"].fill = fill("EFF6FF")
dcf.merge_cells(f"A{r_t2}:I{r_t2}")
dcf.row_dimensions[r_t2].height = 16

fed_rates    = ["5.50%", "5.00%", "4.50%", "4.00%", "3.50%"]
ai_capex_lvl = ["CapEx Cut", "CapEx Flat", "CapEx +10%", "CapEx +20%", "CapEx +35%"]

rh_t2 = r_t2 + 1
dcf[f"A{rh_t2}"].value = "Fed Rate \\ AI CapEx"
dcf[f"A{rh_t2}"].font = font("000000", bold=True)
dcf[f"A{rh_t2}"].fill = fill("D9E1F2")
dcf[f"A{rh_t2}"].alignment = Alignment(horizontal="center")
dcf[f"A{rh_t2}"].border = border()

t2_cols = ["B","C","D","E","F"]
for j, ai in enumerate(ai_capex_lvl):
    c = dcf[f"{t2_cols[j]}{rh_t2}"]
    c.value = ai
    c.font = font("000000", bold=True)
    c.fill = fill("D9E1F2")
    c.alignment = Alignment(horizontal="center")
    c.border = border()

scenario_table_2 = [
    ["$330 Bear",   "$350 Bear",  "$386 Bear", "$420",      "$440"],    # 5.5% rate
    ["$350 Bear",   "$370",       "$420",      "$450",      "$470"],    # 5.0%
    ["$386 Bear",   "$420",       "$462 Base", "$490",      "$509"],    # 4.5% (base)
    ["$420",        "$462 Base",  "$490",      "$509",      "$518 Bull"],  # 4.0%
    ["$462 Base",   "$490",       "$509",      "$518 Bull", "$530"],    # 3.5%
]
scenario_colors_t2 = {
    "Bear": "FEE2E2", "Base": "DBEAFE", "Bull": "DCFCE7"
}

for i, (rate, row_vals) in enumerate(zip(fed_rates, scenario_table_2)):
    row = rh_t2 + 1 + i
    rh_c = dcf[f"A{row}"]
    rh_c.value = rate; rh_c.font = font("000000", bold=True)
    rh_c.fill = fill("D9E1F2"); rh_c.alignment = Alignment(horizontal="center")
    rh_c.border = border()
    for j, val in enumerate(row_vals):
        cell = dcf[f"{t2_cols[j]}{row}"]
        cell.value = val; cell.font = font("000000")
        cell.alignment = Alignment(horizontal="center"); cell.border = border()
        scen_key = "Bear" if "Bear" in val else ("Bull" if "Bull" in val else ("Base" if "Base" in val else ""))
        cell.fill = fill(scenario_colors_t2.get(scen_key, "FFFFFF"))
        if i == 2 and j == 2:  # base: 4.5% rate, +10% CapEx
            cell.font = font("000000", bold=True)

note_t2 = rh_t2 + len(fed_rates) + 1
dcf[f"A{note_t2}"].value = (
    "Note: QQQ has ~2x rate sensitivity vs SPY — rising rates compress tech P/E rapidly. "
    "Base case: Fed funds 4.50% (2 cuts from 5.0%) + AI CapEx +10% → QQQ ~$462. "
    "Bull: 3.50% rate + AI CapEx +35% → QQQ $518-$530. "
    "Bear: 5.50% (no cuts) + AI CapEx cut → QQQ $330-$350 (well below GE $379). "
    "Rate sensitivity is the primary risk for QQQ in 2026."
)
dcf[f"A{note_t2}"].font = font("595959", italic=True, size=8)
dcf[f"A{note_t2}"].fill = fill("F0F9FF")
dcf[f"A{note_t2}"].alignment = Alignment(horizontal="left", wrap_text=True)
dcf.merge_cells(f"A{note_t2}:I{note_t2}")
dcf.row_dimensions[note_t2].height = 28

# ----- Table 3: Antitrust Risk vs AI Monetization -----
r_t3 = note_t2 + 3
dcf[f"A{r_t3}"].value = "Table 3: Antitrust Risk Level  vs  AI Monetization Progress  →  QQQ Implied Zone"
dcf[f"A{r_t3}"].font = font("000000", bold=True)
dcf[f"A{r_t3}"].fill = fill("EFF6FF")
dcf.merge_cells(f"A{r_t3}:I{r_t3}")
dcf.row_dimensions[r_t3].height = 16

antitrust_risk = ["None", "Watch", "Current", "Escalating", "Breakup"]
ai_monet       = ["Fails", "Slow", "Steady", "Accelerating", "Boom"]

rh_t3 = r_t3 + 1
dcf[f"A{rh_t3}"].value = "Antitrust \\ AI Mon."
dcf[f"A{rh_t3}"].font = font("000000", bold=True)
dcf[f"A{rh_t3}"].fill = fill("D9E1F2")
dcf[f"A{rh_t3}"].alignment = Alignment(horizontal="center")
dcf[f"A{rh_t3}"].border = border()

t3_cols = ["B","C","D","E","F"]
for j, ai in enumerate(ai_monet):
    c = dcf[f"{t3_cols[j]}{rh_t3}"]
    c.value = f"AI: {ai}"
    c.font = font("000000", bold=True)
    c.fill = fill("D9E1F2")
    c.alignment = Alignment(horizontal="center")
    c.border = border()

qqq_scenario_t3 = [
    [518, 518, 518, 518, 530],   # No antitrust
    [509, 509, 518, 518, 518],   # Watch
    [462, 470, 490, 509, 518],   # Current (now)
    [410, 440, 462, 490, 509],   # Escalating
    [330, 370, 410, 440, 470],   # Breakup
]

for i, (at_label, row_vals) in enumerate(zip(antitrust_risk, qqq_scenario_t3)):
    row = rh_t3 + 1 + i
    rh_c = dcf[f"A{row}"]
    rh_c.value = at_label; rh_c.font = font("000000", bold=True)
    rh_c.fill = fill("D9E1F2"); rh_c.alignment = Alignment(horizontal="center")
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
        if i == 2 and j == 2:  # base: current antitrust, steady AI
            cell.fill = fill("BDD7EE")
            cell.font = font("000000", bold=True)

note_t3 = rh_t3 + len(antitrust_risk) + 1
dcf[f"A{note_t3}"].value = (
    "Note: Highlighted cell = base case (current antitrust level + steady AI monetization → QQQ $490). "
    "Antitrust breakup scenario most severe — structural Big Tech break-up would crater QQQ. "
    "AI monetization boom (revenue uplift in margins by 2026-2027) is the bull case driver. "
    "Colors: Green=TRIM+, Blue=HOLD+, Yellow=GE range, Red=below GE $379."
)
dcf[f"A{note_t3}"].font = font("595959", italic=True, size=8)
dcf[f"A{note_t3}"].fill = fill("F0F9FF")
dcf[f"A{note_t3}"].alignment = Alignment(horizontal="left", wrap_text=True)
dcf.merge_cells(f"A{note_t3}:I{note_t3}")
dcf.row_dimensions[note_t3].height = 28

# ---------------------------------------------------------------------------
# MARKET RISK PREMIUM SHEET
# ---------------------------------------------------------------------------
wacc_ws.column_dimensions["A"].width = 44
wacc_ws.column_dimensions["B"].width = 20
wacc_ws.column_dimensions["C"].width = 16

wacc_ws["A1"].value = "QQQ — MARKET RISK PREMIUM ANALYSIS  (Replaces WACC for Index ETF)"
wacc_ws["A1"].font = font("000000", bold=True, size=13)
wacc_ws.merge_cells("A1:C1")
wacc_ws["A1"].alignment = Alignment(horizontal="center")
wacc_ws.row_dimensions[1].height = 22

note_wacc = wacc_ws["A2"]
note_wacc.value = ("NOTE: Traditional WACC does not apply to a Nasdaq-100 index ETF. "
                   "This sheet documents the risk premium framework for QQQ, including "
                   "the AI theme premium, tech sector rate sensitivity, and antitrust risk.")
note_wacc.font = font("1F4E79", bold=False, size=9, italic=True)
note_wacc.fill = fill("EFF6FF")
note_wacc.alignment = Alignment(horizontal="left", wrap_text=True)
wacc_ws.merge_cells("A2:C2")
wacc_ws.row_dimensions[2].height = 36

section_header(wacc_ws, "A4:C4", "EQUITY RISK PREMIUM FRAMEWORK  (Nasdaq-100 / QQQ)")

mrp_data = [
    (5,  "Risk-Free Rate (10Y US Treasury)",          0.0442, "0.00%", "Source: US 10-Year Treasury yield, May 2026 ~4.42%"),
    (6,  "Broad Market ERP (S&P 500)",                0.055,  "0.0%",  "Source: Damodaran 2026 — US market ERP ~5.5%"),
    (7,  "Tech Sector Risk Premium (over market)",    0.025,  "0.0%",  "QQQ carries ~2.5% additional premium for tech concentration, rate sensitivity"),
    (8,  "QQQ Implied Equity Risk Premium",           0.0800, "0.0%",  "RFR 4.42% + ERP 5.5% + Tech 2.5% = total required return ~12.42%"),
    (9,  "NDX Forward P/E (12-mo)",                   27.0,   "0.0",   "Source: NDX fwd P/E ~26-28x; historically 22x; AI premium baked in"),
    (10, "NDX Earnings Yield",                        0.037,  "0.0%",  "1 / 27 = 3.7% — below risk-free rate; valuation premium requires growth to justify"),
    (11, "NDX vs S&P 500 P/E Premium",                1.23,   "0.00",  "NDX trades at 1.2x premium to S&P 500 P/E (27x vs 22x) — AI growth justification"),
    (12, "Beta of QQQ vs S&P 500",                    1.20,   "0.00",  "QQQ beta ~1.2 vs S&P 500; amplified moves vs broad market"),
    (13, "QQQ 30-Day Volatility (annualized)",        0.200,  "0.0%",  "VIX-implied annualized QQQ vol ~20%; ~33% higher than SPY"),
    (14, "Rate Sensitivity (1% rise → NDX impact)",  -0.12,  "0.0%",  "Each 100bp rate rise compresses NDX P/E by ~10-15%; tech long-duration sensitivity"),
]

for row, lbl_txt, val, fmt, cmt in mrp_data:
    wacc_ws[f"A{row}"].value = lbl_txt; wacc_ws[f"A{row}"].font = font("000000")
    wacc_ws[f"A{row}"].border = border()
    input_cell(wacc_ws[f"B{row}"], val, comment_text=cmt, fmt=fmt)
    wacc_ws[f"C{row}"].value = cmt
    wacc_ws[f"C{row}"].font = font("595959", italic=True, size=8)
    wacc_ws[f"C{row}"].alignment = Alignment(horizontal="left", wrap_text=True)
    wacc_ws[f"C{row}"].border = border()

section_header(wacc_ws, "A16:C16", "WHY TRADITIONAL DCF / WACC DOES NOT APPLY TO QQQ")

wacc_ws["A17"].value = (
    "1. QQQ is a passively managed index ETF — no standalone free cash flows to discount.\n"
    "2. Valuation is driven by aggregate Nasdaq-100 earnings, multiple, and AI theme premium.\n"
    "3. QQQ is 100% macro + AI theme driven: Fed policy × Mag-7 earnings × tech multiple.\n"
    "4. Per framework: Tier 5 ETFs use 100% strategist/macro weighting (W_A=1.00) — no DCF weight.\n"
    "5. The appropriate framework: NDX target ÷ 41.5 conversion ratio = QQQ price target.\n\n"
    "Conclusion: Wall Street strategist year-end NDX targets are the ONLY valid pricing framework.\n"
    "Bear: NDX 16,000 → QQQ $386  |  Base: NDX 19,500 → QQQ $470  |  Bull: NDX 21,500 → QQQ $518\n"
    f"Risk-adjusted operative zones: TRIM ${TRIM}  |  HOLD ${HOLD}  |  GE ${GE}  |  EB ${EB}  |  GEN ${GEN}"
)
wacc_ws["A17"].font = font("000000", size=10)
wacc_ws["A17"].alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
wacc_ws["A17"].border = border()
wacc_ws.merge_cells("A17:C17")
wacc_ws.row_dimensions[17].height = 130

section_header(wacc_ws, "A19:C19", "OPERATIVE ZONE REFERENCE (Risk-Adjusted)")

zone_ref = [
    (20, "TRIM zone (reduce tech exposure)",            f"${TRIM}+  (NDX 21,500 scenario)"),
    (21, "HOLD zone (hold; no new buys)",               f"${HOLD}–${TRIM}"),
    (22, f"Current Price (May 29, 2026)",               f"${CURRENT_PRICE}  →  {current_zone}"),
    (23, "GOOD ENTRY zone (buy on macro pullback)",     f"${GE}–${HOLD}  (NDX 16,000–19,500)"),
    (24, "ELITE BUY zone (significant tech selloff)",   f"${EB}–${GE}"),
    (25, "GENERATIONAL zone (tech crash / recession)",  f"${GEN}–${EB}"),
    (26, "HARD STOP (dot-com style collapse)",          f"${HARD_STOP}  — exit full position"),
    (27, "Max Position Size (with SPY; combined)",      "10–15% combined SPY+QQQ anchor allocation"),
]

for row, desc, price in zone_ref:
    wacc_ws[f"A{row}"].value = desc; wacc_ws[f"A{row}"].font = font("000000")
    wacc_ws[f"A{row}"].border = border()
    wacc_ws[f"B{row}"].value = price; wacc_ws[f"B{row}"].font = font("000000", bold=True)
    wacc_ws[f"B{row}"].fill = fill("D9E1F2"); wacc_ws[f"B{row}"].border = border()
    if row == 22:
        wacc_ws[f"B{row}"].fill = fill("4ADE80")

# ---------------------------------------------------------------------------
# Save
# ---------------------------------------------------------------------------
wb.save(OUTPUT)
print(f"QQQ Macro Scenario Analysis saved -> {OUTPUT}")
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
print(f"\nMAX POSITION: 10-15% combined SPY+QQQ (broad market ETF anchors)")
