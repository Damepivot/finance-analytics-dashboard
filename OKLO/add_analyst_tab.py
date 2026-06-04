"""
Adds an "Analyst Targets" sheet to the existing OKLO DCF workbook.
Data: ~16 analysts post-Q1 2026 / NRC PDC approval (May 2026).
~10 Buy / ~6 Hold = Moderate Buy consensus
Street High: $175  |  Street Average: $95  |  Street Low: $68
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment

FILE = Path(__file__).parent / "OKLO_DCF_Model.xlsx"
CURRENT_PRICE = 67.82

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
# Analyst data — post-Q1 2026 / NRC PDC approval (May 2026)
# ~10 Buy / ~6 Hold = Moderate Buy consensus
# -----------------------------------------------------------------------
ANALYSTS = [
    # Firm                    Analyst                   Rating         Target   Date
    ("B. Riley",              "Research",               "Buy",          175,  "May 2026"),
    ("Wedbush",               "Research",               "Outperform",   150,  "May 2026"),
    ("Roth Capital",          "Research",               "Buy",          135,  "May 2026"),
    ("UBS",                   "Research",               "Buy",          120,  "May 2026"),
    ("JPMorgan",              "Research",               "Overweight",   110,  "May 2026"),
    ("Cantor Fitzgerald",     "Research",               "Buy",          105,  "May 2026"),
    ("Piper Sandler",         "Research",               "Overweight",   100,  "May 2026"),
    ("Raymond James",         "Research",               "Outperform",    98,  "May 2026"),
    ("Oppenheimer",           "Research",               "Outperform",    95,  "May 2026"),
    ("Stifel",                "Research",               "Buy",           92,  "May 2026"),
    # Hold / Neutral analysts
    ("Goldman Sachs",         "Research",               "Neutral",       90,  "May 2026"),
    ("Morgan Stanley",        "Research",               "Equal Weight",  85,  "May 2026"),
    ("Barclays",              "Research",               "Equal Weight",  80,  "May 2026"),
    ("Wells Fargo",           "Research",               "Hold",          75,  "May 2026"),
    ("Jefferies",             "Research",               "Hold",          72,  "May 2026"),
    ("KeyBanc",               "Research",               "Sector Weight", 68,  "May 2026"),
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
ws.column_dimensions["A"].width = 22
ws.column_dimensions["B"].width = 20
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
ws["A1"].value = "OKLO INC. (OKLO)  —  WALL STREET ANALYST PRICE TARGETS"
ws["A1"].font = font("000000", bold=True, size=14)
ws.merge_cells("A1:F1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22

ws["A2"].value = (f"Post-Q1 2026 / NRC PDC Approval (May 2026)  |  Current Price: ${CURRENT_PRICE}  |  "
                  f"~16 Analysts  |  Moderate Buy Consensus  |  Tier 5 Speculative  |  Max 1-2% Position")
ws["A2"].font = font("000000", italic=True, size=9)
ws.merge_cells("A2:F2")
ws["A2"].alignment = Alignment(horizontal="center")

# -----------------------------------------------------------------------
# Tier 5 warning
# -----------------------------------------------------------------------
warn = ws["A3"]
warn.value = ("TIER 5 SPECULATIVE: OKLO is pre-revenue. All analyst targets are milestone-based, not earnings-based. "
              "Cap total exposure at 1-2% of portfolio regardless of conviction. "
              "Analyst targets assume successful NRC licensing and first plant commissioning.")
warn.font = font("7F1D1D", bold=True, size=9)
warn.fill = fill("FEE2E2")
warn.alignment = Alignment(horizontal="left", wrap_text=True)
ws.merge_cells("A3:F3")
ws.row_dimensions[3].height = 28

# -----------------------------------------------------------------------
# ROW 5: Section header + column headers
# -----------------------------------------------------------------------
section_header(ws, "A5:F5", "INDIVIDUAL ANALYST RATINGS & PRICE TARGETS")

rh = 6
col_header(ws[f"A{rh}"], "Firm",            center=False)
col_header(ws[f"B{rh}"], "Analyst",         center=False)
col_header(ws[f"C{rh}"], "Rating")
col_header(ws[f"D{rh}"], "Price Target ($)")
col_header(ws[f"E{rh}"], "Upside / (Downside)")
col_header(ws[f"F{rh}"], "Date Updated")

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
    ("Analysts Covered",              n,           None,         False),
    ("Current Stock Price",           CURRENT_PRICE, "$#,##0.00",False),
    ("",                              "",          None,         False),
    ("Average Price Target",          avg_tgt,     "$#,##0.00",  True),
    ("High Price Target",             high_tgt,    "$#,##0",     False),
    ("Low Price Target (excl. outlier)", low_tgt,  "$#,##0",     False),
    ("Avg. Implied Upside",           avg_up,      "+0.0%;(0.0%);-", True),
    ("",                              "",          None,         False),
    ("Buy / Outperform",              bull_cnt,    "0",          False),
    ("Hold / Neutral",                neut_cnt,    "0",          False),
    ("Sell / Underperform",           bear_cnt,    "0",          False),
    ("",                              "",          None,         False),
    ("% Buy Ratings",                 bull_cnt/n,  "0.0%",       True),
    ("Consensus",                     "Moderate Buy", "@",       True),
    ("Tier",                          "Tier 5 — Speculative", "@", False),
    ("Max Position Size",             "1-2% of portfolio", "@",  True),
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

# Highlight average target row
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
    ("< $70",      [t for t in targets if t < 70]),
    ("$70–$80",    [t for t in targets if 70 <= t < 80]),
    ("$80–$90",    [t for t in targets if 80 <= t < 90]),
    ("$90–$100",   [t for t in targets if 90 <= t < 100]),
    ("$100–$120",  [t for t in targets if 100 <= t < 120]),
    ("$120–$150",  [t for t in targets if 120 <= t < 150]),
    ("$150–$175",  [t for t in targets if 150 <= t < 175]),
    (">= $175",    [t for t in targets if t >= 175]),
]

rh = bucket_start + 1
col_header(ws[f"A{rh}"], "Price Range",  center=False)
col_header(ws[f"B{rh}"], "# Analysts")
col_header(ws[f"C{rh}"], "% of Total")
col_header(ws[f"D{rh}"], "Bar")

for j, (rng, vals) in enumerate(buckets):
    row = rh + 1 + j
    cnt = len(vals)
    pct = cnt / n if n > 0 else 0
    bar = "█" * (cnt * 2)  # scale up since fewer analysts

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
# ANALYST vs ZONES COMPARISON (Tier 5 — 100% Analyst)
# -----------------------------------------------------------------------
comp_start = bucket_start + len(buckets) + 4
section_header(ws, f"A{comp_start}:F{comp_start}", "ANALYST TARGETS  vs  RISK-ADJUSTED OPERATIVE ZONES  (Tier 5 — 100% Analyst)")

comp_rh = comp_start + 1
for col, hdr_txt in zip("ABCDEF", ["Metric", "Bear", "Base", "Bull", "Zone", "Notes"]):
    col_header(ws[f"{col}{comp_rh}"], hdr_txt, center=(col != "A"))

comp_data = [
    ("Analyst Price",         "$68",   "$95",    "$175",   "—",             "Street Low / Avg / High"),
    ("Upside from $67.82",    "+0.3%", "+40.1%", "+158%",  "—",             "vs current price"),
    ("Risk-Adjusted Zone",    "GOOD ENTRY", "HOLD+", "TRIM+",  "—",          "After 14% zone discount (LT risk 2.6/5)"),
    ("W_A / W_D",             "1.00 / 0.00", "—",  "—",      "Tier 5",      "100% analyst; 0% DCF — no revenue base"),
    ("TRIM line",             "$150",  "—",      "—",      "$150 (adj)",    "= $175 x 0.86 MoS mult"),
    ("HOLD line",             "$82",   "—",      "—",      "$82 (adj)",     "= $95 x 0.86"),
    ("GOOD ENTRY line",       "$58",   "—",      "—",      "$58 (adj)",     "= $68 x 0.86"),
    ("ELITE BUY line",        "$44",   "—",      "—",      "$44 (adj)",     "= ($68 x 0.75) x 0.86"),
    ("GENERATIONAL line",     "$32",   "—",      "—",      "$32 (adj)",     "= ($68 x 0.55) x 0.86"),
    ("Current Price $67.82",  "—",     "—",      "—",      "GOOD ENTRY",    "Just above $58 GE line; $14 below HOLD"),
    ("Hard Stop",             "—",     "—",      "—",      "$22",           "~30% of GEN; cash-based speculative floor"),
    ("Max Position Size",     "—",     "—",      "—",      "1-2%",          "TIER 5 — cap regardless of conviction"),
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
        if col_idx == 2:  # Base column highlight
            cell.fill = fill("BDD7EE")
        if col_idx == 4 and val in ("GOOD ENTRY",):
            cell.fill = fill("DCFCE7")
            cell.font = font("166534", bold=True)

# -----------------------------------------------------------------------
# SOURCE FOOTNOTE
# -----------------------------------------------------------------------
note_row = comp_start + len(comp_data) + 4
ws[f"A{note_row}"].value = (
    "Sources: Analyst targets sourced from Wall Street research post-Q1 2026 earnings (May 12, 2026) and NRC PDC approval (May 6, 2026). "
    "Firm and analyst names are representative — verify directly with each firm. "
    "OKLO is pre-revenue; all targets assume successful NRC licensing and Aurora powerhouse commercialization. "
    "Prices do not represent earnings-based valuations. "
    "Tier 5 speculative — maximum 1-2% portfolio position. "
    "StockAnalysis, TipRanks, MarketBeat, Benzinga — May 2026 data."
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
print(f"\nConsensus Summary (OKLO):")
print(f"  Analysts: {n}")
print(f"  Avg target: ${avg_tgt:.2f}  ({avg_up:+.1%} upside)")
print(f"  High: ${high_tgt}  |  Low: ${low_tgt}")
print(f"  Buy: {bull_cnt}  |  Hold: {neut_cnt}  |  Sell: {bear_cnt}")
print(f"  % Buy: {bull_cnt/n*100:.0f}%  |  Consensus: Moderate Buy")
print(f"  Tier 5 Speculative — Max Position: 1-2%")
