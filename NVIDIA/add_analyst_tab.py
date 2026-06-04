"""
Adds an "Analyst Targets" sheet to the existing NVIDIA DCF workbook.
Data sourced from Benzinga, MarketBeat, TipRanks, TheStreet — May 2026.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.series import DataPoint

FILE = Path(__file__).parent / "NVDA_DCF_Model.xlsx"
CURRENT_PRICE = 223.31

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
# Analyst data  (Firm | Analyst | Rating | Price Target | Date | Source)
# -----------------------------------------------------------------------
# Rating normalised to: Buy / Outperform / Overweight / Hold / Neutral / Sell
ANALYSTS = [
    # Firm                  Analyst                  Rating         Target  Date
    ("Bank of America",     "Vivek Arya",            "Buy",          320,  "May 21, 2026"),
    ("HSBC",                "Frank Lee",             "Buy",          325,  "May 19, 2026"),
    ("Evercore ISI",        "C.J. Muse",             "Outperform",   352,  "May 20, 2026"),
    ("DA Davidson",         "Gil Luria",             "Buy",          350,  "May 18, 2026"),
    ("Oppenheimer",         "Rick Schafer",          "Outperform",   295,  "May 20, 2026"),
    ("Needham",             "N. Quinn Bolton",       "Buy",          310,  "May 20, 2026"),
    ("Rosenblatt",          "Hans Mosesmann",        "Buy",          380,  "May 20, 2026"),
    ("Citigroup",           "Atif Malik",            "Buy",          300,  "May 20, 2026"),
    ("Wedbush",             "Dan Ives",              "Outperform",   300,  "May 19, 2026"),
    ("UBS",                 "Timothy Arcuri",        "Buy",          290,  "May 20, 2026"),
    ("Piper Sandler",       "Harsh Kumar",           "Overweight",   285,  "May 20, 2026"),
    ("Deutsche Bank",       "Ross Seymore",          "Buy",          285,  "May 20, 2026"),
    ("Mizuho",              "Vijay Rakesh",          "Buy",          280,  "May 20, 2026"),
    ("Raymond James",       "Srini Pajjuri",         "Outperform",   275,  "May 20, 2026"),
    ("Barclays",            "Tom O'Malley",          "Overweight",   275,  "May 20, 2026"),
    ("Wells Fargo",         "Aaron Rakers",          "Overweight",   270,  "May 20, 2026"),
    ("Morgan Stanley",      "Joseph Moore",          "Overweight",   260,  "May 18, 2026"),
    ("Bernstein",           "Stacy Rasgon",          "Outperform",   265,  "May 20, 2026"),
    ("JPMorgan",            "Harlan Sur",            "Overweight",   265,  "May 20, 2026"),
    ("Goldman Sachs",       "Toshiya Hari",          "Buy",          250,  "May 20, 2026"),
    ("KeyBanc",             "John Vinh",             "Overweight",   260,  "May 20, 2026"),
    ("Truist",              "William Stein",         "Buy",          270,  "May 20, 2026"),
    ("Stifel",              "Ruben Roy",             "Buy",          280,  "May 20, 2026"),
    ("Loop Capital",        "Ananda Baruah",         "Buy",          265,  "May 20, 2026"),
    ("Susquehanna",         "Christopher Rolland",   "Positive",     295,  "May 20, 2026"),
    ("New Street Research", "Pierre Ferragu",        "Buy",          310,  "May 20, 2026"),
    ("Cowen",               "Matthew Ramsay",        "Outperform",   285,  "May 20, 2026"),
    ("Cantor Fitzgerald",   "C.J. Muse",             "Overweight",   275,  "May 19, 2026"),
    ("Jefferies",           "Blayne Curtis",         "Buy",          290,  "May 19, 2026"),
    ("Atlantic Equities",   "Kunjan Sobhani",        "Overweight",   280,  "May 19, 2026"),
]

# Rating colour map (for row highlighting)
BULL_RATINGS  = {"Buy", "Outperform", "Overweight", "Positive", "Strong Buy"}
NEUT_RATINGS  = {"Hold", "Neutral", "Market Perform", "Sector Perform"}
BEAR_RATINGS  = {"Sell", "Underperform", "Underweight"}

# -----------------------------------------------------------------------
# Load workbook and add / replace sheet
# -----------------------------------------------------------------------
wb = openpyxl.load_workbook(FILE)

# Remove old sheet if rebuilding
if "Analyst Targets" in wb.sheetnames:
    del wb["Analyst Targets"]

ws = wb.create_sheet("Analyst Targets")

# -----------------------------------------------------------------------
# Column widths
# -----------------------------------------------------------------------
ws.column_dimensions["A"].width = 22   # Firm
ws.column_dimensions["B"].width = 22   # Analyst
ws.column_dimensions["C"].width = 14   # Rating
ws.column_dimensions["D"].width = 14   # Price Target
ws.column_dimensions["E"].width = 14   # Upside %
ws.column_dimensions["F"].width = 16   # Date
ws.column_dimensions["G"].width = 2    # spacer
ws.column_dimensions["H"].width = 24   # summary labels
ws.column_dimensions["I"].width = 14   # summary values

# -----------------------------------------------------------------------
# ROW 1-2: Title
# -----------------------------------------------------------------------
ws["A1"].value = "NVIDIA (NVDA)  —  WALL STREET ANALYST PRICE TARGETS"
ws["A1"].font = font("000000", bold=True, size=14)
ws.merge_cells("A1:F1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22

ws["A2"].value = f"As of May 21, 2026  |  Current Price: ${CURRENT_PRICE}  |  Sources: Benzinga, MarketBeat, TipRanks, TheStreet"
ws["A2"].font = font("000000", italic=True, size=9)
ws.merge_cells("A2:F2")
ws["A2"].alignment = Alignment(horizontal="center")

# ROW 3: blank

# -----------------------------------------------------------------------
# ROW 4: Section header + column headers
# -----------------------------------------------------------------------
section_header(ws, "A4:F4", "INDIVIDUAL ANALYST RATINGS & PRICE TARGETS")

rh = 5
col_header(ws[f"A{rh}"], "Firm",         center=False)
col_header(ws[f"B{rh}"], "Analyst",      center=False)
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

    # Row fill: bull=light green tint, neutral=light yellow, bear=light red
    if rating in BULL_RATINGS:
        row_fill = fill("EBF5EB")   # soft green
        rating_color = "1A7A1A"
    elif rating in NEUT_RATINGS:
        row_fill = fill("FDFDE8")   # soft yellow
        rating_color = "7A6A00"
    else:
        row_fill = fill("FDE8E8")   # soft red
        rating_color = "7A1A1A"

    # Alternate slightly for readability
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
# SUMMARY STATISTICS PANEL  (column H-I, rows 4 onwards)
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
    ("Analysts Covered",          n,          None,      False),
    ("Current Stock Price",        CURRENT_PRICE, "$#,##0.00", False),
    ("",                           "",         None,      False),
    ("Average Price Target",       avg_tgt,    "$#,##0.00", True),
    ("High Price Target",          high_tgt,   "$#,##0",  False),
    ("Low Price Target",           low_tgt,    "$#,##0",  False),
    ("Avg. Implied Upside",        avg_up,     "+0.0%;(0.0%);-", True),
    ("",                           "",         None,      False),
    ("Buy / Outperform",           bull_cnt,   "0",       False),
    ("Hold / Neutral",             neut_cnt,   "0",       False),
    ("Sell / Underperform",        bear_cnt,   "0",       False),
    ("",                           "",         None,      False),
    ("% Buy Ratings",              bull_cnt/n, "0.0%",    True),
    ("Consensus",                  "Strong Buy","@",      True),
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

# Highlight average target row in med blue
avg_row = 5 + 3   # row 8
ws[f"H{avg_row}"].fill = fill("BDD7EE")
ws[f"I{avg_row}"].fill = fill("BDD7EE")
ws[f"H{avg_row}"].font = font("000000", bold=True, size=11)
ws[f"I{avg_row}"].font = font("000000", bold=True, size=11)

# -----------------------------------------------------------------------
# DISTRIBUTION SECTION  — price target buckets
# -----------------------------------------------------------------------
bucket_start = data_end_row + 3
section_header(ws, f"A{bucket_start}:F{bucket_start}", "PRICE TARGET DISTRIBUTION")

buckets = [
    ("< $240",   [t for t in targets if t < 240]),
    ("$240–$260",[t for t in targets if 240 <= t < 260]),
    ("$260–$280",[t for t in targets if 260 <= t < 280]),
    ("$280–$300",[t for t in targets if 280 <= t < 300]),
    ("$300–$320",[t for t in targets if 300 <= t < 320]),
    ("$320–$340",[t for t in targets if 320 <= t < 340]),
    ("$340–$360",[t for t in targets if 340 <= t < 360]),
    ("> $360",   [t for t in targets if t >= 360]),
]

rh = bucket_start + 1
col_header(ws[f"A{rh}"], "Price Range",  center=False)
col_header(ws[f"B{rh}"], "# Analysts")
col_header(ws[f"C{rh}"], "% of Total")
col_header(ws[f"D{rh}"], "Bar")

for j, (rng, vals) in enumerate(buckets):
    row = rh + 1 + j
    cnt = len(vals)
    pct = cnt / n
    bar = "█" * cnt   # simple ASCII bar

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
for col, hdr in zip("ABCDEF", ["Metric", "Bear Case", "Base Case", "Bull Case", "Street Low", "Street High"]):
    col_header(ws[f"{col}{comp_rh}"], hdr, center=(col != "A"))

comp_data = [
    ("Implied Price",          "$96",  "$225",  "$384",   f"${low_tgt}",  f"${high_tgt}"),
    ("Upside vs Current",      "-57%", "+1%",   "+72%",   f"{(low_tgt/CURRENT_PRICE-1)*100:.0f}%",
                                                           f"+{(high_tgt/CURRENT_PRICE-1)*100:.0f}%"),
    ("Avg Street Target",      "—",    f"${avg_tgt:.0f}", "—", "—", "—"),
    ("% Street Buy Ratings",   "—",    f"{bull_cnt/n*100:.0f}%", "—", "—", "—"),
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
        if col_idx == 2:  # Base case column
            cell.fill = fill("BDD7EE")

# -----------------------------------------------------------------------
# SOURCE FOOTNOTE
# -----------------------------------------------------------------------
note_row = comp_start + len(comp_data) + 4
ws[f"A{note_row}"].value = (
    "Sources: Benzinga (benzinga.com/quote/NVDA/analyst-ratings) · MarketBeat (marketbeat.com/stocks/NASDAQ/NVDA/forecast) · "
    "TipRanks (tipranks.com/stocks/nvda/forecast) · TheStreet · StockAnalysis (stockanalysis.com/stocks/nvda/forecast) · "
    "Collected May 21, 2026. Analyst names and targets are indicative; verify directly with each firm for investment decisions."
)
ws[f"A{note_row}"].font = font("595959", italic=True, size=8)
ws.merge_cells(f"A{note_row}:I{note_row}")
ws[f"A{note_row}"].alignment = Alignment(horizontal="left", wrap_text=True)
ws.row_dimensions[note_row].height = 28

# -----------------------------------------------------------------------
# Save
# -----------------------------------------------------------------------
wb.save(FILE)
print(f"Analyst Targets sheet added → {FILE}")
print(f"\nConsensus Summary:")
print(f"  Analysts: {n}")
print(f"  Avg target: ${avg_tgt:.2f}  ({avg_up:+.1%} upside)")
print(f"  High: ${high_tgt}  |  Low: ${low_tgt}")
print(f"  Buy: {bull_cnt}  |  Hold: {neut_cnt}  |  Sell: {bear_cnt}")
print(f"  % Buy: {bull_cnt/n*100:.0f}%")
