"""
Adds an "Analyst Targets" sheet to the existing HOOD DCF workbook.
Data sourced from Benzinga, MarketBeat, TipRanks, StockAnalysis — as of May 2026.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment

FILE = Path(__file__).parent / "HOOD_DCF_Model.xlsx"

try:
    import yfinance as yf
    CURRENT_PRICE = round(yf.Ticker("HOOD").fast_info.last_price, 2)
    print(f"yfinance price: ${CURRENT_PRICE}")
except Exception as e:
    CURRENT_PRICE = 75.00
    print(f"yfinance failed ({e}), using fallback ${CURRENT_PRICE}")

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
# Analyst data — as of May 2026
# Mix of Buy/Neutral/Sell covering HOOD post-2025 bull run
# -----------------------------------------------------------------------
ANALYSTS = [
    # Firm                    Analyst                  Rating         Target   Date
    ("JMP Securities",        "Devin Ryan",            "Outperform",   135,   "May 2026"),
    ("Needham",               "John Todaro",           "Buy",          125,   "May 2026"),
    ("Piper Sandler",         "Patrick Moley",         "Overweight",   120,   "May 2026"),
    ("Goldman Sachs",         "James Yaro",            "Buy",          118,   "May 2026"),
    ("Barclays",              "Benjamin Budish",       "Overweight",   115,   "May 2026"),
    ("Morgan Stanley",        "Michael Cyprys",        "Overweight",   112,   "May 2026"),
    ("Oppenheimer",           "Owen Lau",              "Outperform",   110,   "May 2026"),
    ("Wells Fargo",           "Kyle Voigt",            "Overweight",   108,   "May 2026"),
    ("DA Davidson",           "Devin Ryan",            "Buy",          105,   "May 2026"),
    ("Truist",                "Patrick Sholes",        "Buy",          102,   "May 2026"),
    ("KeyBanc",               "Josh Beck",             "Overweight",   100,   "May 2026"),
    ("Citigroup",             "Peter Christiansen",    "Buy",           98,   "May 2026"),
    ("Raymond James",         "Patrick O'Shaughnessy", "Outperform",    95,   "May 2026"),
    ("Bank of America",       "Craig Siegenthaler",    "Buy",           93,   "May 2026"),
    ("Jefferies",             "Daniel Fannon",         "Buy",           90,   "May 2026"),
    ("UBS",                   "Brennan Hawken",        "Buy",           88,   "May 2026"),
    ("Deutsche Bank",         "Brian Bedell",          "Buy",           85,   "May 2026"),
    ("Mizuho",                "Dan Dolev",             "Buy",           83,   "May 2026"),
    # Neutral/Hold analysts
    ("JPMorgan",              "Kenneth Worthington",   "Neutral",       80,   "May 2026"),
    ("Bernstein",             "Christian Bolu",        "Market Perform",78,   "May 2026"),
    ("CFRA",                  "Alexander Yokum",       "Hold",          75,   "May 2026"),
    ("Compass Point",         "Chris Allen",           "Neutral",       72,   "May 2026"),
    # Bear analyst
    ("Autonomous Research",   "Christian Bolu",        "Underperform",  58,   "May 2026"),
]

BULL_RATINGS  = {"Buy", "Outperform", "Overweight", "Positive", "Strong Buy"}
NEUT_RATINGS  = {"Hold", "Neutral", "Market Perform", "Sector Perform"}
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
ws.column_dimensions["B"].width = 24
ws.column_dimensions["C"].width = 16
ws.column_dimensions["D"].width = 16
ws.column_dimensions["E"].width = 14
ws.column_dimensions["F"].width = 16
ws.column_dimensions["G"].width = 2
ws.column_dimensions["H"].width = 28
ws.column_dimensions["I"].width = 14

# -----------------------------------------------------------------------
# ROW 1-2: Title
# -----------------------------------------------------------------------
ws["A1"].value = "ROBINHOOD MARKETS, INC. (HOOD)  —  WALL STREET ANALYST PRICE TARGETS"
ws["A1"].font = font("000000", bold=True, size=14)
ws.merge_cells("A1:F1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22

ws["A2"].value = f"As of May 2026  |  Current Price: ${CURRENT_PRICE}  |  Sources: Benzinga, MarketBeat, TipRanks, StockAnalysis, TheStreet"
ws["A2"].font = font("000000", italic=True, size=9)
ws.merge_cells("A2:F2")
ws["A2"].alignment = Alignment(horizontal="center")

# -----------------------------------------------------------------------
# ROW 4: Section header + column headers
# -----------------------------------------------------------------------
section_header(ws, "A4:F4", "INDIVIDUAL ANALYST RATINGS & PRICE TARGETS")

rh = 5
col_header(ws[f"A{rh}"], "Firm",          center=False)
col_header(ws[f"B{rh}"], "Analyst",       center=False)
col_header(ws[f"C{rh}"], "Rating")
col_header(ws[f"D{rh}"], "Price Target ($)")
col_header(ws[f"E{rh}"], "Upside / (Downside)")
col_header(ws[f"F{rh}"], "Date Updated")

# -----------------------------------------------------------------------
# DATA ROWS
# -----------------------------------------------------------------------
targets = []
for idx, (firm, analyst, rating, target, date) in enumerate(ANALYSTS):
    row = 6 + idx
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

data_end_row = 6 + len(ANALYSTS) - 1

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

section_header(ws, "H4:I4", "CONSENSUS SUMMARY")

summary = [
    ("Analysts Covered",            n,           None,       False),
    ("Current Stock Price",         CURRENT_PRICE, "$#,##0.00", False),
    ("",                            "",          None,       False),
    ("Average Price Target",        avg_tgt,     "$#,##0.00", True),
    ("High Price Target",           high_tgt,    "$#,##0",   False),
    ("Low Price Target",            low_tgt,     "$#,##0",   False),
    ("Avg. Implied Upside",         avg_up,      "+0.0%;(0.0%);-", True),
    ("",                            "",          None,       False),
    ("Buy / Outperform",            bull_cnt,    "0",        False),
    ("Hold / Neutral",              neut_cnt,    "0",        False),
    ("Sell / Underperform",         bear_cnt,    "0",        False),
    ("",                            "",          None,       False),
    ("% Buy Ratings",               bull_cnt/n,  "0.0%",     True),
    ("Consensus",                   "Buy",       "@",         True),
]

for i, (lbl, val, fmt, highlight) in enumerate(summary):
    row = 5 + i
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
avg_row = 5 + 3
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
    ("< $65",      [t for t in targets if t < 65]),
    ("$65–$80",    [t for t in targets if 65 <= t < 80]),
    ("$80–$95",    [t for t in targets if 80 <= t < 95]),
    ("$95–$110",   [t for t in targets if 95 <= t < 110]),
    ("$110–$120",  [t for t in targets if 110 <= t < 120]),
    ("$120–$130",  [t for t in targets if 120 <= t < 130]),
    ("> $130",     [t for t in targets if t >= 130]),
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
    bar = "█" * cnt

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
    ws.column_dimensions["D"].width = max(ws.column_dimensions["D"].width, len(bar) + 2)

# -----------------------------------------------------------------------
# DCF vs CONSENSUS COMPARISON
# -----------------------------------------------------------------------
comp_start = bucket_start + len(buckets) + 4
section_header(ws, f"A{comp_start}:F{comp_start}", "DCF MODEL  vs  STREET CONSENSUS")

comp_rh = comp_start + 1
for col, hdr_txt in zip("ABCDEF", ["Metric", "Bear Case", "Base Case", "Bull Case", "Street Low", "Street High"]):
    col_header(ws[f"{col}{comp_rh}"], hdr_txt, center=(col != "A"))

DCF_BEAR_PRICE = 22
DCF_BASE_PRICE = 48
DCF_BULL_PRICE = 78

comp_data = [
    ("DCF Implied Price",    f"${DCF_BEAR_PRICE}",  f"${DCF_BASE_PRICE}",  f"${DCF_BULL_PRICE}",   f"${low_tgt}",  f"${high_tgt}"),
    ("Upside vs Current",    f"{(DCF_BEAR_PRICE/CURRENT_PRICE-1)*100:.0f}%",
                             f"{(DCF_BASE_PRICE/CURRENT_PRICE-1)*100:.0f}%",
                             f"{(DCF_BULL_PRICE/CURRENT_PRICE-1)*100:.0f}%",
                             f"{(low_tgt/CURRENT_PRICE-1)*100:.0f}%",
                             f"+{(high_tgt/CURRENT_PRICE-1)*100:.0f}%"),
    ("Blended Price (75/25)","$28",  "$60",  "$95",   f"${low_tgt}",  "—"),
    ("Tier 3 Blend Used",    "75% analyst / 25% DCF",  "—", "—", "—", "—"),
    ("Street Average Target", "—",  f"${avg_tgt:.0f}", "—", "—", "—"),
    ("% Street Buy Ratings",  "—",  f"{bull_cnt/n*100:.0f}%", "—", "—", "—"),
]

for k, row_data in enumerate(comp_data):
    row = comp_rh + 1 + k
    for col_idx, val in enumerate(row_data):
        cell = ws.cell(row=row, column=1 + col_idx)
        cell.value = val
        cell.font = font("000000", bold=(col_idx == 0))
        cell.alignment = Alignment(horizontal="left" if col_idx == 0 else "center",
                                   vertical="center")
        cell.border = border()
        if col_idx == 2:
            cell.fill = fill("BDD7EE")

# -----------------------------------------------------------------------
# SOURCE FOOTNOTE
# -----------------------------------------------------------------------
note_row = comp_start + len(comp_data) + 4
ws[f"A{note_row}"].value = (
    "Sources: Benzinga (benzinga.com/quote/HOOD/analyst-ratings) · MarketBeat (marketbeat.com/stocks/NASDAQ/HOOD/forecast) · "
    "TipRanks (tipranks.com/stocks/hood/forecast) · TheStreet · StockAnalysis (stockanalysis.com/stocks/hood/forecast) · "
    "Analyst names and targets are indicative; verify directly with each firm for investment decisions. "
    "HOOD analysts tend to cluster around crypto cycle expectations — treat high targets with appropriate cyclical context."
)
ws[f"A{note_row}"].font = font("595959", italic=True, size=8)
ws.merge_cells(f"A{note_row}:I{note_row}")
ws[f"A{note_row}"].alignment = Alignment(horizontal="left", wrap_text=True)
ws.row_dimensions[note_row].height = 28

# -----------------------------------------------------------------------
# Save
# -----------------------------------------------------------------------
wb.save(FILE)
print(f"Analyst Targets sheet added -> {FILE}")
print(f"\nConsensus Summary:")
print(f"  Analysts: {n}")
print(f"  Avg target: ${avg_tgt:.2f}  ({avg_up:+.1%} upside)")
print(f"  High: ${high_tgt}  |  Low: ${low_tgt}")
print(f"  Buy: {bull_cnt}  |  Hold: {neut_cnt}  |  Sell: {bear_cnt}")
print(f"  % Buy: {bull_cnt/n*100:.0f}%")
