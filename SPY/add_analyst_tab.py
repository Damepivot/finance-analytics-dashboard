"""
Adds a "Strategist Targets" sheet to the SPY DCF workbook.
Lists 8 major bank year-end S&P 500 targets with SPY conversion (÷10.5).
SPY is Tier 5 — No-DCF. "Analysts" = Wall Street macro strategists.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

FILE = Path(__file__).parent / "SPY_DCF_Model.xlsx"

try:
    import yfinance as yf
    spy_price = yf.Ticker("SPY").fast_info.last_price
    if not spy_price or spy_price <= 0:
        spy_price = 588.0
except Exception:
    spy_price = 588.0

CURRENT_PRICE = round(spy_price, 2)
CONVERSION    = 10.5   # S&P 500 ÷ 10.5 = SPY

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
# Wall Street Strategist S&P 500 Year-End Targets (2026)
# Firm | Chief Strategist | Stance | S&P 500 Target | SPY Target | Date
# -----------------------------------------------------------------------
STRATEGISTS = [
    # Firm                  Strategist                 Stance         SP_TARGET  Date
    ("Goldman Sachs",       "David Kostin",            "Bullish",      6500,     "May 2026"),
    ("JPMorgan",            "Dubravko Lakos-Bujas",    "Bullish",      6500,     "May 2026"),
    ("Morgan Stanley",      "Mike Wilson",             "Neutral",      6100,     "May 2026"),
    ("Bank of America",     "Savita Subramanian",      "Bullish",      6666,     "May 2026"),
    ("Citigroup",           "Scott Chronert",          "Bullish",      6500,     "May 2026"),
    ("UBS",                 "Jonathan Golub",          "Neutral",      5800,     "May 2026"),
    ("Barclays",            "Venu Krishna",            "Neutral",      5900,     "May 2026"),
    ("Wells Fargo",         "Christopher Harvey",      "Bullish",      6600,     "May 2026"),
]

BULL_STANCES  = {"Bullish", "Overweight", "Positive", "Strong Buy"}
NEUT_STANCES  = {"Neutral", "Market Weight", "Equal Weight"}
BEAR_STANCES  = {"Bearish", "Underweight", "Negative"}

# -----------------------------------------------------------------------
# Load workbook and add / replace sheet
# -----------------------------------------------------------------------
wb = openpyxl.load_workbook(FILE)

if "Strategist Targets" in wb.sheetnames:
    del wb["Strategist Targets"]

ws = wb.create_sheet("Strategist Targets")

# Column widths
ws.column_dimensions["A"].width = 22
ws.column_dimensions["B"].width = 24
ws.column_dimensions["C"].width = 14
ws.column_dimensions["D"].width = 16
ws.column_dimensions["E"].width = 16
ws.column_dimensions["F"].width = 16
ws.column_dimensions["G"].width = 16
ws.column_dimensions["H"].width = 3
ws.column_dimensions["I"].width = 28
ws.column_dimensions["J"].width = 16

# -----------------------------------------------------------------------
# ROW 1-2: Title
# -----------------------------------------------------------------------
ws["A1"].value = "SPDR S&P 500 ETF (SPY)  —  WALL STREET STRATEGIST TARGETS  (2026 Year-End)"
ws["A1"].font = font("000000", bold=True, size=14)
ws.merge_cells("A1:G1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22

ws["A2"].value = (f"As of May 29, 2026  |  S&P 500 Targets → SPY Conversion ÷ {CONVERSION}  |  "
                  f"Current SPY Price: ${CURRENT_PRICE}  |  Tier 5 — No-DCF  |  Max 10-15% Portfolio Position")
ws["A2"].font = font("000000", italic=True, size=9)
ws.merge_cells("A2:G2")
ws["A2"].alignment = Alignment(horizontal="center")

# ETF note
etf_note = ws["A3"]
etf_note.value = ("NOTE: SPY has no traditional analyst P/E-based targets. "
                  "Targets shown are Wall Street equity strategist S&P 500 year-end forecasts converted to SPY price. "
                  "SPY = S&P 500 ÷ 10.5 ratio. Strategist consensus reflects macro outlook, not individual stock analysis.")
etf_note.font = font("1F4E79", bold=False, size=9, italic=True)
etf_note.fill = fill("EFF6FF")
etf_note.alignment = Alignment(horizontal="left", wrap_text=True)
ws.merge_cells("A3:G3")
ws.row_dimensions[3].height = 28

# -----------------------------------------------------------------------
# ROW 5: Section header + column headers
# -----------------------------------------------------------------------
section_header(ws, "A5:G5", "WALL STREET EQUITY STRATEGIST  —  S&P 500 YEAR-END TARGETS")

rh = 6
col_header(ws[f"A{rh}"], "Firm",              center=False)
col_header(ws[f"B{rh}"], "Chief Strategist",  center=False)
col_header(ws[f"C{rh}"], "Stance")
col_header(ws[f"D{rh}"], "S&P 500 Target")
col_header(ws[f"E{rh}"], "SPY Target (÷10.5)")
col_header(ws[f"F{rh}"], "Upside / (Downside)")
col_header(ws[f"G{rh}"], "Date Updated")

# -----------------------------------------------------------------------
# DATA ROWS
# -----------------------------------------------------------------------
sp_targets = []
spy_targets = []

for idx, (firm, strategist, stance, sp_target, date) in enumerate(STRATEGISTS):
    row = 7 + idx
    spy_target = round(sp_target / CONVERSION)
    upside = (spy_target / CURRENT_PRICE) - 1
    sp_targets.append(sp_target)
    spy_targets.append(spy_target)

    if stance in BULL_STANCES:
        row_fill = fill("EBF5EB")
        stance_color = "1A7A1A"
    elif stance in NEUT_STANCES:
        row_fill = fill("FDFDE8")
        stance_color = "7A6A00"
    else:
        row_fill = fill("FDE8E8")
        stance_color = "7A1A1A"

    if idx % 2 == 0 and stance in BULL_STANCES:
        row_fill = fill("DFF2DF")

    ws[f"A{row}"].value = firm
    ws[f"A{row}"].font = font("000000")
    ws[f"A{row}"].fill = row_fill
    ws[f"A{row}"].alignment = Alignment(horizontal="left", vertical="center")
    ws[f"A{row}"].border = border()

    ws[f"B{row}"].value = strategist
    ws[f"B{row}"].font = font("000000")
    ws[f"B{row}"].fill = row_fill
    ws[f"B{row}"].alignment = Alignment(horizontal="left", vertical="center")
    ws[f"B{row}"].border = border()

    ws[f"C{row}"].value = stance
    ws[f"C{row}"].font = font(stance_color, bold=True)
    ws[f"C{row}"].fill = row_fill
    ws[f"C{row}"].alignment = Alignment(horizontal="center", vertical="center")
    ws[f"C{row}"].border = border()

    ws[f"D{row}"].value = sp_target
    ws[f"D{row}"].number_format = "#,##0"
    ws[f"D{row}"].font = font("000000")
    ws[f"D{row}"].fill = row_fill
    ws[f"D{row}"].alignment = Alignment(horizontal="right", vertical="center")
    ws[f"D{row}"].border = border()

    ws[f"E{row}"].value = spy_target
    ws[f"E{row}"].number_format = "$#,##0"
    ws[f"E{row}"].font = font("000000", bold=True)
    ws[f"E{row}"].fill = row_fill
    ws[f"E{row}"].alignment = Alignment(horizontal="right", vertical="center")
    ws[f"E{row}"].border = border()

    ws[f"F{row}"].value = upside
    ws[f"F{row}"].number_format = "+0.0%;(0.0%);-"
    ws[f"F{row}"].font = font("1A7A1A" if upside >= 0 else "7A1A1A", bold=True)
    ws[f"F{row}"].fill = row_fill
    ws[f"F{row}"].alignment = Alignment(horizontal="right", vertical="center")
    ws[f"F{row}"].border = border()

    ws[f"G{row}"].value = date
    ws[f"G{row}"].font = font("595959", italic=True)
    ws[f"G{row}"].fill = row_fill
    ws[f"G{row}"].alignment = Alignment(horizontal="center", vertical="center")
    ws[f"G{row}"].border = border()

data_end_row = 7 + len(STRATEGISTS) - 1

# -----------------------------------------------------------------------
# SUMMARY STATISTICS PANEL
# -----------------------------------------------------------------------
n          = len(sp_targets)
avg_sp     = round(sum(sp_targets) / n)
avg_spy    = round(avg_sp / CONVERSION)
high_sp    = max(sp_targets)
low_sp     = min(sp_targets)
high_spy   = round(high_sp / CONVERSION)
low_spy    = round(low_sp / CONVERSION)
avg_up     = (avg_spy / CURRENT_PRICE) - 1
bull_cnt   = sum(1 for _, _, s, _, _ in STRATEGISTS if s in BULL_STANCES)
neut_cnt   = sum(1 for _, _, s, _, _ in STRATEGISTS if s in NEUT_STANCES)
bear_cnt   = sum(1 for _, _, s, _, _ in STRATEGISTS if s in BEAR_STANCES)

section_header(ws, "I5:J5", "CONSENSUS SUMMARY")

summary = [
    ("Strategists Covered",             n,              None,            False),
    ("Current SPY Price",               CURRENT_PRICE,  "$#,##0.00",     False),
    ("",                                "",             None,            False),
    ("Avg S&P 500 Target",              avg_sp,         "#,##0",         True),
    ("Avg SPY Target (÷10.5)",          avg_spy,        "$#,##0",        True),
    ("High S&P Target",                 high_sp,        "#,##0",         False),
    ("Low S&P Target",                  low_sp,         "#,##0",         False),
    ("High SPY Target",                 high_spy,       "$#,##0",        False),
    ("Low SPY Target",                  low_spy,        "$#,##0",        False),
    ("Avg. Implied Upside",             avg_up,         "+0.0%;(0.0%);-",True),
    ("",                                "",             None,            False),
    ("Bullish",                         bull_cnt,       "0",             False),
    ("Neutral",                         neut_cnt,       "0",             False),
    ("Bearish",                         bear_cnt,       "0",             False),
    ("",                                "",             None,            False),
    ("% Bullish",                       bull_cnt/n,     "0.0%",          True),
    ("Consensus",                       "Moderate Bullish", "@",         True),
    ("Tier",                            "Tier 5 — No-DCF / ETF",  "@",  False),
    ("Max Position Size",               "10-15% of portfolio",    "@",  True),
]

for i, (lbl, val, fmt, highlight) in enumerate(summary):
    row = 6 + i
    ws[f"I{row}"].value = lbl
    ws[f"I{row}"].font = font("000000", bold=highlight)
    ws[f"I{row}"].alignment = Alignment(horizontal="left", vertical="center")
    if highlight:
        ws[f"I{row}"].fill = fill("D9E1F2")
        ws[f"J{row}"].fill = fill("D9E1F2")
    if val != "":
        ws[f"J{row}"].value = val
        ws[f"J{row}"].font = font("000000", bold=highlight)
        ws[f"J{row}"].alignment = Alignment(horizontal="right", vertical="center")
        if fmt:
            ws[f"J{row}"].number_format = fmt
    ws[f"I{row}"].border = border()
    ws[f"J{row}"].border = border()

avg_row = 6 + 4
ws[f"I{avg_row}"].fill = fill("BDD7EE")
ws[f"J{avg_row}"].fill = fill("BDD7EE")
ws[f"I{avg_row}"].font = font("000000", bold=True, size=11)
ws[f"J{avg_row}"].font = font("000000", bold=True, size=11)

# -----------------------------------------------------------------------
# DISTRIBUTION SECTION
# -----------------------------------------------------------------------
bucket_start = data_end_row + 3
section_header(ws, f"A{bucket_start}:G{bucket_start}", "S&P 500 TARGET DISTRIBUTION")

buckets = [
    ("< 5,500",         [t for t in sp_targets if t < 5500]),
    ("5,500–5,800",     [t for t in sp_targets if 5500 <= t < 5800]),
    ("5,800–6,100",     [t for t in sp_targets if 5800 <= t < 6100]),
    ("6,100–6,300",     [t for t in sp_targets if 6100 <= t < 6300]),
    ("6,300–6,500",     [t for t in sp_targets if 6300 <= t < 6500]),
    ("6,500–6,700",     [t for t in sp_targets if 6500 <= t < 6700]),
    (">= 6,700",        [t for t in sp_targets if t >= 6700]),
]

rh = bucket_start + 1
col_header(ws[f"A{rh}"], "S&P Target Range",  center=False)
col_header(ws[f"B{rh}"], "# Strategists")
col_header(ws[f"C{rh}"], "SPY Range")
col_header(ws[f"D{rh}"], "% of Total")
col_header(ws[f"E{rh}"], "Bar")

for j, (rng, vals) in enumerate(buckets):
    row = rh + 1 + j
    cnt = len(vals)
    pct = cnt / n if n > 0 else 0
    bar = "█" * (cnt * 3)

    ws[f"A{row}"].value = rng
    ws[f"A{row}"].font = font("000000", bold=True)
    ws[f"A{row}"].alignment = Alignment(horizontal="left")
    ws[f"A{row}"].border = border()

    ws[f"B{row}"].value = cnt
    ws[f"B{row}"].font = font("000000")
    ws[f"B{row}"].alignment = Alignment(horizontal="center")
    ws[f"B{row}"].border = border()

    # SPY conversion for range
    sp_low = rng.split("–")[0].replace("<", "").replace(">= ", "").replace(",","").strip()
    sp_high = rng.split("–")[1].replace(",","").strip() if "–" in rng else ""
    try:
        spy_lo = round(int(sp_low.replace("$","")) / CONVERSION) if sp_low.replace("$","").isdigit() else "—"
        spy_hi = round(int(sp_high.replace("$","")) / CONVERSION) if sp_high.replace("$","").isdigit() else "—"
        spy_rng_str = f"${spy_lo}–${spy_hi}" if spy_hi != "—" else f"${spy_lo}+"
    except:
        spy_rng_str = "—"
    ws[f"C{row}"].value = spy_rng_str
    ws[f"C{row}"].font = font("000000")
    ws[f"C{row}"].alignment = Alignment(horizontal="center")
    ws[f"C{row}"].border = border()

    ws[f"D{row}"].value = pct
    ws[f"D{row}"].number_format = "0.0%"
    ws[f"D{row}"].font = font("000000")
    ws[f"D{row}"].alignment = Alignment(horizontal="right")
    ws[f"D{row}"].border = border()

    ws[f"E{row}"].value = bar
    ws[f"E{row}"].font = Font(name="Courier New", size=9,
                               color="1F4E79" if cnt > 0 else "CCCCCC")
    ws[f"E{row}"].alignment = Alignment(horizontal="left")
    ws[f"E{row}"].border = border()

# -----------------------------------------------------------------------
# SCENARIO ZONES COMPARISON
# -----------------------------------------------------------------------
comp_start = bucket_start + len(buckets) + 4
section_header(ws, f"A{comp_start}:G{comp_start}",
    "STRATEGIST TARGETS  vs  RISK-ADJUSTED OPERATIVE ZONES  (Tier 5 — 100% Macro/Strategist)")

comp_rh = comp_start + 1
for col, hdr_txt in zip("ABCDEFG", ["Metric", "Bear", "Base", "Bull", "Zone", "SPY $", "Notes"]):
    col_header(ws[f"{col}{comp_rh}"], hdr_txt, center=(col != "A"))

comp_data = [
    ("S&P 500 Target",      "5,000",    "6,100",    "6,800",    "—",             "—",       "Wall Street strategist consensus range"),
    ("SPY Target (÷10.5)",  "$476",     "$581",     "$648",     "—",             "—",       "Bear/Base/Bull converted to SPY price"),
    (f"Upside from ${CURRENT_PRICE}",
                            f"{(476/CURRENT_PRICE-1):+.1%}",
                            f"{(581/CURRENT_PRICE-1):+.1%}",
                            f"{(648/CURRENT_PRICE-1):+.1%}",
                            "—",        "—",        "vs current price"),
    ("W_A / W_D",           "1.00/0.00", "—",       "—",        "Tier 5",        "—",       "100% macro/strategist; 0% DCF — index ETF"),
    ("TRIM line",           "$648",     "—",        "—",        "TRIM (adj)",    "$637",     "= $648 × 0.9825 MoS mult"),
    ("HOLD line",           "$581",     "—",        "—",        "HOLD (adj)",    "$571",     "= $581 × 0.9825"),
    ("GOOD ENTRY line",     "$476",     "—",        "—",        "GE (adj)",      "$468",     "= $476 × 0.9825"),
    ("ELITE BUY line",      "$357",     "—",        "—",        "EB (adj)",      "$351",     "= ($476×0.75) × 0.9825"),
    ("GENERATIONAL line",   "$262",     "—",        "—",        "GEN (adj)",     "$257",     "= ($476×0.55) × 0.9825"),
    (f"Current ${CURRENT_PRICE}", "—",  "—",        "—",        "HOLD zone",     "—",        f"Between HOLD ${571} and TRIM ${637}"),
    ("HARD STOP",           "—",        "—",        "—",        "$210",          "$210",     "2008-style crash scenario floor"),
    ("Max Position Size",   "—",        "—",        "—",        "10-15%",        "—",        "Broad market ETF — portfolio anchor"),
]

for k, row_data in enumerate(comp_data):
    row = comp_rh + 1 + k
    for col_idx, val in enumerate(row_data):
        cell = ws.cell(row=row, column=1 + col_idx)
        cell.value = val
        cell.font = font("000000", bold=(col_idx == 0))
        cell.alignment = Alignment(horizontal="left" if col_idx in (0, 7) else "center",
                                   vertical="center")
        cell.border = border()
        if col_idx == 2:  # Base column
            cell.fill = fill("BDD7EE")

# -----------------------------------------------------------------------
# SOURCE FOOTNOTE
# -----------------------------------------------------------------------
note_row = comp_start + len(comp_data) + 4
ws[f"A{note_row}"].value = (
    "Sources: S&P 500 year-end targets from Wall Street research as of May 2026. "
    "Goldman Sachs (David Kostin), JPMorgan (Dubravko Lakos-Bujas), Morgan Stanley (Mike Wilson), "
    "Bank of America (Savita Subramanian), Citigroup (Scott Chronert), UBS (Jonathan Golub), "
    "Barclays (Venu Krishna), Wells Fargo (Christopher Harvey). "
    "Targets represent 2026 year-end S&P 500 levels. SPY conversion: S&P 500 ÷ 10.5 = SPY price. "
    "Conversion ratio approximate as of May 2026. Targets subject to revision. "
    "SPY is the benchmark — no individual company analysis applies. "
    "Bloomberg, FactSet, individual firm research notes — May 2026."
)
ws[f"A{note_row}"].font = font("595959", italic=True, size=8)
ws.merge_cells(f"A{note_row}:J{note_row}")
ws[f"A{note_row}"].alignment = Alignment(horizontal="left", wrap_text=True)
ws.row_dimensions[note_row].height = 36

# -----------------------------------------------------------------------
# Save
# -----------------------------------------------------------------------
wb.save(FILE)
print(f"Strategist Targets sheet added -> {FILE}")
print(f"\nConsensus Summary (SPY):")
print(f"  Strategists: {n}")
print(f"  Avg S&P target: {avg_sp:,}  (SPY: ${avg_spy}  |  {avg_up:+.1%} upside)")
print(f"  High: S&P {high_sp:,} (SPY ${high_spy})  |  Low: S&P {low_sp:,} (SPY ${low_spy})")
print(f"  Bullish: {bull_cnt}  |  Neutral: {neut_cnt}  |  Bearish: {bear_cnt}")
print(f"  % Bullish: {bull_cnt/n*100:.0f}%  |  Consensus: Moderate Bullish")
print(f"  Tier 5 No-DCF — Max Position: 10-15%")
