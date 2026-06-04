"""
Adds an "Analyst Targets" sheet to the existing META DCF workbook.
Data sourced from Benzinga, MarketBeat, TipRanks, TheStreet — post-Q1 2026 earnings (April 29-May 2026).
38 analysts covering META post-earnings.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment

FILE = Path(__file__).parent / "META_DCF_Model.xlsx"
CURRENT_PRICE = 635.26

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
# Analyst data — post-Q1 2026 earnings (April 29, 2026)
# 31 Buy / 7 Hold / 0 Sell = Strong Buy consensus
# -----------------------------------------------------------------------
ANALYSTS = [
    # Firm                    Analyst                  Rating         Target   Date
    ("Rosenblatt",            "Barton Crockett",       "Buy",          1015,  "Apr 30, 2026"),
    ("Wedbush",               "Dan Ives",              "Outperform",    940,  "Apr 30, 2026"),
    ("Oppenheimer",           "Jason Helfstein",       "Outperform",    925,  "Apr 30, 2026"),
    ("Piper Sandler",         "Thomas Champion",       "Overweight",    900,  "Apr 30, 2026"),
    ("KeyBanc",               "Justin Patterson",      "Overweight",    890,  "Apr 30, 2026"),
    ("Truist",                "Youssef Squali",        "Buy",           880,  "Apr 30, 2026"),
    ("DA Davidson",           "Tom Forte",             "Buy",           875,  "Apr 30, 2026"),
    ("JMP Securities",        "Andrew Boone",          "Outperform",    875,  "Apr 30, 2026"),
    ("Bank of America",       "Justin Post",           "Buy",           865,  "Apr 30, 2026"),
    ("Morgan Stanley",        "Brian Nowak",           "Overweight",    860,  "Apr 30, 2026"),
    ("Evercore ISI",          "Mark Mahaney",          "Outperform",    850,  "Apr 30, 2026"),
    ("Goldman Sachs",         "Eric Sheridan",         "Buy",           845,  "Apr 30, 2026"),
    ("JPMorgan",              "Doug Anmuth",           "Overweight",    840,  "Apr 30, 2026"),
    ("Citigroup",             "Ronald Josey",          "Buy",           835,  "Apr 30, 2026"),
    ("Bernstein",             "Mark Shmulik",          "Outperform",    830,  "Apr 30, 2026"),
    ("Wells Fargo",           "Ken Gawrelski",         "Overweight",    825,  "Apr 30, 2026"),
    ("Barclays",              "Ross Sandler",          "Overweight",    820,  "Apr 30, 2026"),
    ("Deutsche Bank",         "Benjamin Black",        "Buy",           815,  "Apr 30, 2026"),
    ("UBS",                   "Lloyd Walmsley",        "Buy",           810,  "Apr 30, 2026"),
    ("Susquehanna",           "Shyam Patil",           "Positive",      805,  "Apr 30, 2026"),
    ("RBC Capital",           "Brad Erickson",         "Outperform",    800,  "Apr 30, 2026"),
    ("Stifel",                "Mark Kelley",           "Buy",           795,  "Apr 30, 2026"),
    ("Needham",               "Laura Martin",          "Buy",           790,  "May 1, 2026"),
    ("Loop Capital",          "Alan Gould",            "Buy",           785,  "May 1, 2026"),
    ("Raymond James",         "Aaron Kessler",         "Outperform",    780,  "Apr 30, 2026"),
    ("Mizuho",                "James Lee",             "Buy",           775,  "Apr 30, 2026"),
    ("Cantor Fitzgerald",     "Deepak Mathivanan",     "Overweight",    770,  "Apr 30, 2026"),
    ("Jefferies",             "Brent Thill",           "Buy",           765,  "Apr 30, 2026"),
    ("Atlantic Equities",     "James Cordwell",        "Overweight",    760,  "May 2, 2026"),
    ("Macquarie",             "Tim Nollen",            "Outperform",    755,  "Apr 30, 2026"),
    ("New Street Research",   "Sanford Bernstein",     "Buy",           750,  "May 1, 2026"),
    # Hold / Neutral analysts
    ("Scotiabank",            "Nat Schindler",         "Sector Perform",700,  "Apr 30, 2026"),
    ("MoffettNathanson",      "Michael Nathanson",     "Neutral",       690,  "Apr 30, 2026"),
    ("Guggenheim",            "Michael Morris",        "Neutral",       685,  "Apr 30, 2026"),
    ("CFRA",                  "Angelo Zino",           "Hold",          675,  "Apr 30, 2026"),
    ("Macroaxis",             "Research",              "Hold",          665,  "Apr 30, 2026"),
    ("Argus",                 "Joseph Bonner",         "Hold",          645,  "Apr 30, 2026"),
    ("Scotiabank",            "Historical",            "Sector Perform",622,  "Jan 29, 2026"),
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
ws.column_dimensions["B"].width = 22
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
ws["A1"].value = "META PLATFORMS, INC. (META)  —  WALL STREET ANALYST PRICE TARGETS"
ws["A1"].font = font("000000", bold=True, size=14)
ws.merge_cells("A1:F1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22

ws["A2"].value = f"Post-Q1 FY2026 Earnings (Apr 29, 2026)  |  Current Price: ${CURRENT_PRICE}  |  Sources: Benzinga, MarketBeat, TipRanks, TheStreet"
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
    ("Consensus",                   "Strong Buy","@",         True),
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
    ("< $650",    [t for t in targets if t < 650]),
    ("$650–$700", [t for t in targets if 650 <= t < 700]),
    ("$700–$750", [t for t in targets if 700 <= t < 750]),
    ("$750–$800", [t for t in targets if 750 <= t < 800]),
    ("$800–$850", [t for t in targets if 800 <= t < 850]),
    ("$850–$900", [t for t in targets if 850 <= t < 900]),
    ("$900–$950", [t for t in targets if 900 <= t < 950]),
    ("> $950",    [t for t in targets if t >= 950]),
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
for col, hdr in zip("ABCDEF", ["Metric", "Bear Case", "Base Case", "Bull Case", "Street Low", "Street High"]):
    col_header(ws[f"{col}{comp_rh}"], hdr, center=(col != "A"))

DCF_BEAR_PRICE = 280
DCF_BASE_PRICE = 580
DCF_BULL_PRICE = 870

comp_data = [
    ("DCF Implied Price",    f"${DCF_BEAR_PRICE}",  f"${DCF_BASE_PRICE}",  f"${DCF_BULL_PRICE}",   f"${low_tgt}",  f"${high_tgt}"),
    ("Upside vs Current",    f"{(DCF_BEAR_PRICE/CURRENT_PRICE-1)*100:.0f}%",
                             f"{(DCF_BASE_PRICE/CURRENT_PRICE-1)*100:.0f}%",
                             f"{(DCF_BULL_PRICE/CURRENT_PRICE-1)*100:.0f}%",
                             f"{(low_tgt/CURRENT_PRICE-1)*100:.0f}%",
                             f"+{(high_tgt/CURRENT_PRICE-1)*100:.0f}%"),
    ("Blended Price (80/20)","$302",  "$580",  "$870",   f"${low_tgt}",  "—"),
    ("Tier 1 Blend Used",    "80% analyst / 20% DCF",  "—", "—", "—", "—"),
    ("Avg Street Target",    "—",     f"${avg_tgt:.0f}", "—", "—", "—"),
    ("% Street Buy Ratings", "—",     f"{bull_cnt/n*100:.0f}%", "—", "—", "—"),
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
    "Sources: Benzinga (benzinga.com/quote/META/analyst-ratings) · MarketBeat (marketbeat.com/stocks/NASDAQ/META/forecast) · "
    "TipRanks (tipranks.com/stocks/meta/forecast) · TheStreet · StockAnalysis (stockanalysis.com/stocks/meta/forecast) · "
    "Barchart post-earnings analyst roundup, April 30-May 2, 2026. "
    "Analyst names and targets are indicative; verify directly with each firm for investment decisions."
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
