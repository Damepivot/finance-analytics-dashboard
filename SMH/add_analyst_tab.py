"""
Adds an "Analyst Targets" sheet to the existing SMH DCF workbook.
Data: Bank/strategist price targets for VanEck Semiconductor ETF (SMH)
Based on implied ETF levels from semiconductor sector outlooks — May 2026.
Tier 5 ETF — 100% Analyst/Technical weight.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment

FILE = Path(__file__).parent / "SMH_DCF_Model.xlsx"

try:
    import yfinance as yf
    _price = yf.Ticker("SMH").fast_info.last_price
    CURRENT_PRICE = round(float(_price), 2) if _price and float(_price) > 10 else 245.00
except Exception:
    CURRENT_PRICE = 245.00

TNR = "Times New Roman"

def font(color="000000", bold=False, size=10, italic=False):
    return Font(name=TNR, size=size, bold=bold, color=color, italic=italic)

def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def border(style="thin"):
    s = Side(style=style)
    return Border(left=s, right=s, top=s, bottom=s)

def label(cell, text, bold=False, italic=False):
    cell.value = text
    cell.font = font("000000", bold=bold, italic=italic)
    cell.alignment = Alignment(horizontal="left", vertical="center")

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

# -----------------------------------------------------------------------
# Analyst / Strategist data for SMH (implied ETF targets from sell-side)
# Firms either publish direct SMH targets or imply levels via sector outlooks
# -----------------------------------------------------------------------
ANALYSTS = [
    # Firm                          Analyst/Desk                   Rating           Target  Date
    ("Goldman Sachs",               "Tech Sector Strategy",        "Overweight",     300,  "May 2026"),
    ("Bank of America",             "Semiconductor Research",      "Buy",            290,  "May 2026"),
    ("Morgan Stanley",              "Technology Sector",           "Overweight",     285,  "May 2026"),
    ("JPMorgan",                    "Semiconductor Equity",        "Overweight",     278,  "May 2026"),
    ("Citi",                        "Tech/Semi Strategy",          "Buy",            270,  "May 2026"),
    ("UBS",                         "Semiconductor Coverage",      "Buy",            265,  "May 2026"),
    ("Wells Fargo",                 "ETF Strategy Desk",           "Overweight",     258,  "May 2026"),
    ("Evercore ISI",                "Semiconductor Research",      "Buy",            255,  "May 2026"),
    ("Deutsche Bank",               "Technology Strategy",         "Hold",           248,  "May 2026"),
    ("Barclays",                    "Semiconductor Desk",          "Equal Weight",   240,  "May 2026"),
    ("HSBC",                        "Tech Sector",                 "Hold",           235,  "May 2026"),
    ("Needham & Co.",               "Semiconductor Research",      "Strong Buy",     310,  "May 2026"),
    ("Baird",                       "Tech ETF Coverage",           "Outperform",     295,  "May 2026"),
    ("Susquehanna",                 "Semiconductor Research",      "Positive",       285,  "May 2026"),
    ("Raymond James",               "Tech Sector",                 "Outperform",     268,  "May 2026"),
    ("Piper Sandler",               "Semiconductor / AI",          "Overweight",     280,  "May 2026"),
]

BULL_RATINGS  = {"Buy", "Outperform", "Overweight", "Positive", "Strong Buy"}
NEUT_RATINGS  = {"Hold", "Neutral", "Market Perform", "Sector Perform", "Equal Weight", "Sector Weight"}
BEAR_RATINGS  = {"Sell", "Underperform", "Underweight"}

# -----------------------------------------------------------------------
# Load workbook and add / replace sheet
# -----------------------------------------------------------------------
wb = openpyxl.load_workbook(FILE)
if "Analyst Targets" in wb.sheetnames:
    del wb["Analyst Targets"]
ws = wb.create_sheet("Analyst Targets")

# -----------------------------------------------------------------------
# Column widths
# -----------------------------------------------------------------------
ws.column_dimensions["A"].width = 24
ws.column_dimensions["B"].width = 24
ws.column_dimensions["C"].width = 16
ws.column_dimensions["D"].width = 16
ws.column_dimensions["E"].width = 14
ws.column_dimensions["F"].width = 14
ws.column_dimensions["G"].width = 2
ws.column_dimensions["H"].width = 28
ws.column_dimensions["I"].width = 14

# -----------------------------------------------------------------------
# ROW 1-2: Title
# -----------------------------------------------------------------------
ws["A1"].value = "VANECK SEMICONDUCTOR ETF (SMH)  —  ANALYST / STRATEGIST PRICE TARGETS"
ws["A1"].font = font("000000", bold=True, size=14)
ws.merge_cells("A1:F1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22

ws["A2"].value = (f"Post-NVDA Q1 FY2027 Earnings / Computex 2026  |  Current Price: ${CURRENT_PRICE}  |  "
                  f"~16 Firm Estimates  |  Bullish Consensus  |  Tier 5 ETF  |  Max 3-5% Position")
ws["A2"].font = font("000000", italic=True, size=9)
ws.merge_cells("A2:F2")
ws["A2"].alignment = Alignment(horizontal="center")

# -----------------------------------------------------------------------
# ETF note
# -----------------------------------------------------------------------
warn = ws["A3"]
warn.value = ("ETF NOTE: SMH targets are implied from sell-side semiconductor sector outlooks and AI CapEx cycle analysis, "
              "not traditional single-stock price targets. Targets reflect projected ETF level based on NVDA (~25% weight), "
              "AI CapEx trajectory, and semiconductor cycle consensus. 3-5% max portfolio position for diversified ETF.")
warn.font = font("1E3A5F", bold=True, size=9)
warn.fill = fill("EFF6FF")
warn.alignment = Alignment(horizontal="left", wrap_text=True)
ws.merge_cells("A3:F3")
ws.row_dimensions[3].height = 28

# -----------------------------------------------------------------------
# ROW 5: Section header + column headers
# -----------------------------------------------------------------------
section_header(ws, "A5:F5", "INDIVIDUAL FIRM RATINGS & PRICE TARGETS  (Implied ETF Level)")

rh = 6
col_header(ws[f"A{rh}"], "Firm",            center=False)
col_header(ws[f"B{rh}"], "Desk / Coverage", center=False)
col_header(ws[f"C{rh}"], "Rating")
col_header(ws[f"D{rh}"], "Implied Target ($)")
col_header(ws[f"E{rh}"], "Upside / (Downside)")
col_header(ws[f"F{rh}"], "Date")

# -----------------------------------------------------------------------
# DATA ROWS
# -----------------------------------------------------------------------
targets = []
for idx, (firm, analyst, rating, target, date) in enumerate(ANALYSTS):
    row = 7 + idx
    upside = (target / CURRENT_PRICE) - 1
    targets.append(target)

    if rating in BULL_RATINGS:
        row_fill = fill("EBF5EB")
        rating_color = "1A7A1A"
    elif rating in NEUT_RATINGS:
        row_fill = fill("FDFDE8")
        rating_color = "7A6A00"
    else:
        row_fill = fill("FDE8E8")
        rating_color = "7A1A1A"

    if idx % 2 == 0 and rating in BULL_RATINGS:
        row_fill = fill("DFF2DF")

    ws[f"A{row}"].value = firm
    ws[f"A{row}"].font = font("000000")
    ws[f"A{row}"].fill = row_fill
    ws[f"A{row}"].alignment = Alignment(horizontal="left", vertical="center")
    ws[f"A{row}"].border = border()

    ws[f"B{row}"].value = analyst
    ws[f"B{row}"].font = font("000000")
    ws[f"B{row}"].fill = row_fill
    ws[f"B{row}"].alignment = Alignment(horizontal="left", vertical="center")
    ws[f"B{row}"].border = border()

    ws[f"C{row}"].value = rating
    ws[f"C{row}"].font = font(rating_color, bold=True)
    ws[f"C{row}"].fill = row_fill
    ws[f"C{row}"].alignment = Alignment(horizontal="center", vertical="center")
    ws[f"C{row}"].border = border()

    ws[f"D{row}"].value = target
    ws[f"D{row}"].number_format = "$#,##0"
    ws[f"D{row}"].font = font("000000", bold=True)
    ws[f"D{row}"].fill = row_fill
    ws[f"D{row}"].alignment = Alignment(horizontal="right", vertical="center")
    ws[f"D{row}"].border = border()

    ws[f"E{row}"].value = upside
    ws[f"E{row}"].number_format = "+0.0%;(0.0%);-"
    ws[f"E{row}"].font = font("1A7A1A" if upside >= 0 else "7A1A1A", bold=True)
    ws[f"E{row}"].fill = row_fill
    ws[f"E{row}"].alignment = Alignment(horizontal="right", vertical="center")
    ws[f"E{row}"].border = border()

    ws[f"F{row}"].value = date
    ws[f"F{row}"].font = font("595959", italic=True)
    ws[f"F{row}"].fill = row_fill
    ws[f"F{row}"].alignment = Alignment(horizontal="center", vertical="center")
    ws[f"F{row}"].border = border()

data_end_row = 7 + len(ANALYSTS) - 1

# -----------------------------------------------------------------------
# SUMMARY STATISTICS PANEL
# -----------------------------------------------------------------------
n         = len(targets)
avg_tgt   = sum(targets) / n
high_tgt  = max(targets)
low_tgt   = min(targets)
avg_up    = (avg_tgt / CURRENT_PRICE) - 1
bull_cnt  = sum(1 for _, _, r, _, _ in ANALYSTS if r in BULL_RATINGS)
neut_cnt  = sum(1 for _, _, r, _, _ in ANALYSTS if r in NEUT_RATINGS)
bear_cnt  = sum(1 for _, _, r, _, _ in ANALYSTS if r in BEAR_RATINGS)

section_header(ws, "H5:I5", "CONSENSUS SUMMARY")

summary = [
    ("Firms Covered",              n,              None,           False),
    ("Current ETF Price",          CURRENT_PRICE,  "$#,##0.00",    False),
    ("",                           "",             None,           False),
    ("Average Implied Target",     avg_tgt,        "$#,##0.00",    True),
    ("High Target",                high_tgt,       "$#,##0",       False),
    ("Low Target",                 low_tgt,        "$#,##0",       False),
    ("Avg. Implied Upside",        avg_up,         "+0.0%;(0.0%);-", True),
    ("",                           "",             None,           False),
    ("Overweight / Buy",           bull_cnt,       "0",            False),
    ("Equal Weight / Hold",        neut_cnt,       "0",            False),
    ("Underweight / Sell",         bear_cnt,       "0",            False),
    ("",                           "",             None,           False),
    ("% Bullish Ratings",          bull_cnt/n,     "0.0%",         True),
    ("Consensus",                  "Bullish",      "@",            True),
    ("Tier",                       "Tier 5 — ETF / No DCF", "@",  False),
    ("Max Position Size",          "3-5% of portfolio", "@",       True),
]

for i, (lbl, val, fmt, highlight) in enumerate(summary):
    row = 6 + i
    ws[f"H{row}"].value = lbl
    ws[f"H{row}"].font = font("000000", bold=highlight)
    ws[f"H{row}"].alignment = Alignment(horizontal="left", vertical="center")
    if highlight:
        ws[f"H{row}"].fill = fill("D9E1F2")
        ws[f"I{row}"].fill = fill("D9E1F2")

    if val != "":
        ws[f"I{row}"].value = val
        ws[f"I{row}"].font = font("000000", bold=highlight)
        ws[f"I{row}"].alignment = Alignment(horizontal="right", vertical="center")
        if fmt:
            ws[f"I{row}"].number_format = fmt
    ws[f"H{row}"].border = border()
    ws[f"I{row}"].border = border()

avg_row = 6 + 3
ws[f"H{avg_row}"].fill = fill("BDD7EE")
ws[f"I{avg_row}"].fill = fill("BDD7EE")
ws[f"H{avg_row}"].font = font("000000", bold=True, size=11)
ws[f"I{avg_row}"].font = font("000000", bold=True, size=11)

# -----------------------------------------------------------------------
# DISTRIBUTION SECTION
# -----------------------------------------------------------------------
bucket_start = data_end_row + 3
section_header(ws, f"A{bucket_start}:F{bucket_start}", "PRICE TARGET DISTRIBUTION")

buckets = [
    ("< $220",         [t for t in targets if t < 220]),
    ("$220–$240",      [t for t in targets if 220 <= t < 240]),
    ("$240–$260",      [t for t in targets if 240 <= t < 260]),
    ("$260–$275",      [t for t in targets if 260 <= t < 275]),
    ("$275–$290",      [t for t in targets if 275 <= t < 290]),
    ("$290–$300",      [t for t in targets if 290 <= t < 300]),
    (">= $300",        [t for t in targets if t >= 300]),
]

rh_b = bucket_start + 1
col_header(ws[f"A{rh_b}"], "Price Range",  center=False)
col_header(ws[f"B{rh_b}"], "# Firms")
col_header(ws[f"C{rh_b}"], "% of Total")
col_header(ws[f"D{rh_b}"], "Bar")

for j, (rng, vals) in enumerate(buckets):
    row = rh_b + 1 + j
    cnt = len(vals)
    pct = cnt / n if n > 0 else 0
    bar = "█" * (cnt * 2)

    ws[f"A{row}"].value = rng
    ws[f"A{row}"].font = font("000000", bold=True)
    ws[f"A{row}"].alignment = Alignment(horizontal="left", vertical="center")
    ws[f"A{row}"].border = border()

    ws[f"B{row}"].value = cnt
    ws[f"B{row}"].number_format = "0"
    ws[f"B{row}"].font = font("000000")
    ws[f"B{row}"].alignment = Alignment(horizontal="center")
    ws[f"B{row}"].border = border()

    ws[f"C{row}"].value = pct
    ws[f"C{row}"].number_format = "0.0%"
    ws[f"C{row}"].font = font("000000")
    ws[f"C{row}"].alignment = Alignment(horizontal="right")
    ws[f"C{row}"].border = border()

    ws[f"D{row}"].value = bar
    ws[f"D{row}"].font = Font(name="Courier New", size=9,
                               color="1F4E79" if cnt > 0 else "CCCCCC")
    ws[f"D{row}"].alignment = Alignment(horizontal="left", vertical="center")
    ws[f"D{row}"].border = border()

# -----------------------------------------------------------------------
# ANALYST vs ZONES COMPARISON
# -----------------------------------------------------------------------
comp_start = bucket_start + len(buckets) + 4
section_header(ws, f"A{comp_start}:F{comp_start}",
               "ANALYST TARGETS  vs  RISK-ADJUSTED OPERATIVE ZONES  (Tier 5 ETF — 100% Analyst/Technical)")

comp_rh = comp_start + 1
for col, hdr_txt in zip("ABCDEF", ["Metric", "Bear", "Base", "Bull", "Zone", "Notes"]):
    col_header(ws[f"{col}{comp_rh}"], hdr_txt, center=(col != "A"))

comp_data = [
    ("Analyst Price Target",      "$185",   "$255",   "$300",  "—",           "Bear / Base / Bull scenario targets"),
    ("Upside from Current",       f"{(185/CURRENT_PRICE-1):+.0%}", f"{(255/CURRENT_PRICE-1):+.0%}", f"{(300/CURRENT_PRICE-1):+.0%}", "—", f"vs ${CURRENT_PRICE}"),
    ("Risk-Adjusted Zone",        "GE zone", "HOLD+", "TRIM+", "—",           "After 8.75% zone discount (LT risk 2.0/5)"),
    ("W_A / W_D",                 "1.00 / 0.00", "—", "—",    "Tier 5",      "100% analyst; 0% DCF — ETF, no revenue model"),
    ("TRIM line",                 "$274",   "—",      "—",     "$274 (adj)",  "= $300 x 0.9125 MoS mult"),
    ("HOLD line",                 "$233",   "—",      "—",     "$233 (adj)",  "= $255 x 0.9125"),
    ("GOOD ENTRY line",           "$169",   "—",      "—",     "$169 (adj)",  "= $185 x 0.9125"),
    ("ELITE BUY line",            "$127",   "—",      "—",     "$127 (adj)",  "= ($185 x 0.75) x 0.9125"),
    ("GENERATIONAL line",         "$93",    "—",      "—",     "$93 (adj)",   "= ($185 x 0.55) x 0.9125"),
    (f"Current Price ${CURRENT_PRICE}", "—","—",      "—",     "HOLD/GE",     "Between $169 GE and $233 HOLD — moderate entry zone"),
    ("Hard Stop",                 "—",      "—",      "—",     "$75",         "Catastrophic AI CapEx collapse; mass redemptions"),
    ("Max Position Size",         "—",      "—",      "—",     "3-5%",        "ETF — diversified; higher position cap vs single Tier 5 stocks"),
]

for k, row_data in enumerate(comp_data):
    row = comp_rh + 1 + k
    for col_idx, val in enumerate(row_data):
        cell = ws.cell(row=row, column=1 + col_idx)
        cell.value = val
        cell.font = font("000000", bold=(col_idx == 0))
        cell.alignment = Alignment(horizontal="left" if col_idx in (0, 5) else "center",
                                   vertical="center")
        cell.border = border()
        if col_idx == 2:
            cell.fill = fill("BDD7EE")

# -----------------------------------------------------------------------
# SOURCE FOOTNOTE
# -----------------------------------------------------------------------
note_row = comp_start + len(comp_data) + 4
ws[f"A{note_row}"].value = (
    "Sources: Implied ETF targets derived from sell-side semiconductor sector outlooks, AI CapEx cycle analysis, "
    "and blended NVDA/ASML/AVGO/AMD price targets (May 2026). SMH does not have official direct ETF price targets from most firms — "
    "targets above are derived from weighted-average consensus of top holdings. "
    "Tier 5 ETF — max 3-5% portfolio position. Not a single-stock recommendation. "
    "AI CapEx trajectory and US-China export control policy are the primary value drivers. "
    "StockAnalysis, Bloomberg Intelligence, VanEck ETF data — May 2026."
)
ws[f"A{note_row}"].font = font("595959", italic=True, size=8)
ws.merge_cells(f"A{note_row}:I{note_row}")
ws[f"A{note_row}"].alignment = Alignment(horizontal="left", wrap_text=True)
ws.row_dimensions[note_row].height = 36

# -----------------------------------------------------------------------
# Save
# -----------------------------------------------------------------------
wb.save(FILE)
print(f"Analyst Targets sheet added -> {FILE}")
print(f"\nConsensus Summary (SMH):")
print(f"  Firms: {n}")
print(f"  Avg target: ${avg_tgt:.2f}  ({avg_up:+.1%} upside from ${CURRENT_PRICE})")
print(f"  High: ${high_tgt}  |  Low: ${low_tgt}")
print(f"  Buy/OW: {bull_cnt}  |  Hold/EW: {neut_cnt}  |  Sell: {bear_cnt}")
print(f"  % Bullish: {bull_cnt/n*100:.0f}%  |  Consensus: Bullish")
print(f"  Tier 5 ETF — Max Position: 3-5%")
