"""
GOOGL — Add / Replace Analyst Targets sheet
Appends to GOOGL_DCF_Model_2026-05-28.xlsx
Times New Roman font throughout
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment

OUTPUT = Path(__file__).parent / "GOOGL_DCF_Model.xlsx"
SHEET  = "Analyst Targets"

TNR = "Times New Roman"

def font(color="000000", bold=False, size=10, italic=False):
    return Font(name=TNR, size=size, bold=bold, color=color, italic=italic)

def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def border(style="thin"):
    s = Side(style=style)
    return Border(left=s, right=s, top=s, bottom=s)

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

def label(cell, text, bold=False):
    cell.value = text
    cell.font = font("000000", bold=bold)
    cell.alignment = Alignment(horizontal="left", vertical="center")

def data_cell(cell, value, fmt=None, bold=False, bg=None):
    cell.value = value
    cell.font = font("000000", bold=bold)
    cell.alignment = Alignment(horizontal="right")
    cell.border = border()
    if fmt:
        cell.number_format = fmt
    if bg:
        cell.fill = fill(bg)

wb = openpyxl.load_workbook(OUTPUT)

# Remove existing sheet if present
if SHEET in wb.sheetnames:
    del wb[SHEET]

ws = wb.create_sheet(SHEET)

# Column widths
ws.column_dimensions["A"].width = 28
ws.column_dimensions["B"].width = 20
ws.column_dimensions["C"].width = 16
ws.column_dimensions["D"].width = 14
ws.column_dimensions["E"].width = 16
ws.column_dimensions["F"].width = 50

# Title
ws["A1"].value = "ALPHABET INC. (GOOGL) — ANALYST PRICE TARGETS"
ws["A1"].font = font("000000", bold=True, size=14)
ws.merge_cells("A1:F1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22

ws["A2"].value = "Post-Q1 FY2026 Earnings (Reported April 29, 2026)  |  As of May 28, 2026  |  Current Price: ~$390"
ws["A2"].font = font("000000", italic=True, size=9)
ws.merge_cells("A2:F2")
ws["A2"].alignment = Alignment(horizontal="center")

# Key stats box
section_header(ws, "A4:F4", "CONSENSUS SUMMARY")

stats_headers = ["Metric", "Value", "", "", "", "Notes"]
for i, h in enumerate(stats_headers):
    if h:
        col_header(ws.cell(row=5, column=i+1), h)

stats_data = [
    ("Street High",        "$515.00",    "", "", "", "TipRanks / MarketBeat — most bullish post-Q1 analyst"),
    ("Street Average",     "$428.00",    "", "", "", "32-analyst consensus post-Q1 2026 earnings"),
    ("Street Low",         "$350.00",    "", "", "", "Most bearish analyst — macro/AI disruption concerns"),
    ("Rating",             "Strong Buy", "", "", "", "27 Buy / 5 Hold / 0 Sell — unanimously constructive"),
    ("# Analysts",         "32",         "", "", "", "Post-Q1 2026 coverage universe"),
    ("Current Price",      "~$390",      "", "", "", "May 28, 2026 — near ATH of $408.61"),
    ("52-Week Range",      "$162–$408.61","","", "", "ATH hit May 13, 2026 at ~$402.62"),
    ("Upside to Avg",      "+9.7%",      "", "", "", "($428 / $390) − 1"),
    ("Upside to High",     "+32.1%",     "", "", "", "($515 / $390) − 1"),
]
for i, row_data in enumerate(stats_data):
    r = 6 + i
    label(ws[f"A{r}"], row_data[0], bold=True)
    ws[f"B{r}"].value = row_data[1]
    ws[f"B{r}"].font = font("000000", bold=True)
    ws[f"B{r}"].alignment = Alignment(horizontal="right")
    ws[f"B{r}"].border = border()
    ws[f"F{r}"].value = row_data[5]
    ws[f"F{r}"].font = font("595959", italic=True, size=9)
    ws[f"F{r}"].alignment = Alignment(horizontal="left")
    ws[f"F{r}"].border = border()

# Individual Analyst Targets
section_header(ws, "A16:F16", "INDIVIDUAL ANALYST TARGETS  (Post-Q1 2026)")

headers = ["Firm / Analyst", "Rating", "Target", "Prev. Target", "Date", "Thesis / Notes"]
for i, h in enumerate(headers):
    col_header(ws.cell(row=17, column=i+1), h)

analyst_data = [
    # (Firm, Rating, Target, Prev, Date, Notes)
    ("Goldman Sachs",         "Buy",          515, 480, "Apr 30, 2026", "Cloud backlog $462B = sustained hyperscaler acceleration; Search AI Mode monetization underappreciated"),
    ("Morgan Stanley",        "Overweight",   500, 465, "Apr 30, 2026", "Google Cloud achieving escape velocity — $20B/quarter run rate ahead of schedule; Waymo optionality unmodeled"),
    ("JPMorgan",              "Overweight",   490, 450, "Apr 30, 2026", "Cloud AI solutions +800% YoY; 800% growth rate signals enterprise AI capex cycle in early innings"),
    ("Evercore ISI",          "Outperform",   480, 445, "Apr 30, 2026", "AI Overviews proving search is not disrupted — it's enhanced; ad monetization expanding in AI results"),
    ("UBS",                   "Buy",          475, 440, "Apr 30, 2026", "Strong beat across all segments; raising Cloud estimates; YouTube subscription 350M milestone undervalued"),
    ("Bank of America",       "Buy",          470, 430, "Apr 30, 2026", "Cloud $462B backlog = 5+ years of visibility; competitive moat reinforced vs. AWS/Azure in enterprise AI"),
    ("Piper Sandler",         "Overweight",   460, 420, "Apr 30, 2026", "Subscription revenue acceleration — 350M paid users growing faster than ad revenue is a structural positive"),
    ("Mizuho",                "Buy",          455, 415, "May 1, 2026",  "Waymo $16B raise at $126B valuation embedded in GOOGL at near-zero cost; Other Bets value recognition catalyst"),
    ("Bernstein",             "Outperform",   450, 410, "May 1, 2026",  "Search +19% proves AI Overviews are additive not substitutive; queries at ATH destroys bear thesis"),
    ("Citi",                  "Buy",          445, 405, "Apr 30, 2026", "Google Cloud outperformed by $1.6B vs estimate; customer wins doubling YoY signals share gains vs. AWS"),
    ("Baird",                 "Outperform",   440, 395, "May 2, 2026",  "CapEx guidance raise signals demand exceeds supply — healthy constraint. Not over-investing like prior cycles"),
    ("Needham",               "Buy",          435, 390, "May 1, 2026",  "YouTube Shorts monetization + 350M subscriptions = $50B+ non-Search revenue growing faster than core"),
    ("Wedbush",               "Outperform",   430, 385, "May 1, 2026",  "Consensus target; diversified revenue engines all accelerating simultaneously — rare broad-based beat"),
    ("Deutsche Bank",         "Buy",          425, 380, "Apr 30, 2026", "Cloud operating leverage improving; CapEx will scale down as % of revenue as backlog converts to revenue"),
    ("Wells Fargo",           "Overweight",   420, 375, "Apr 30, 2026", "AI Mode 75M+ users; 800% AI solutions growth in Cloud = $10B+ incremental cloud AI revenue opportunity"),
    ("Stifel",                "Buy",          415, 370, "May 2, 2026",  "Strong across the board; EU DMA and DOJ risks are known/priced but warrant monitoring at TRIM levels"),
    ("RBC Capital Markets",   "Outperform",   410, 365, "Apr 30, 2026", "Near ATH territory; valuation fair given growth acceleration but upside depends on Cloud multiple expansion"),
    ("Jefferies",             "Buy",          408, 360, "May 1, 2026",  "Search revenue beat despite AI disruption narrative; bears wrong on Search — AI is a tailwind not headwind"),
    ("Cowen",                 "Outperform",   405, 358, "May 2, 2026",  "YouTube NFL Sunday Ticket + Shorts monetization + Premium subscriptions = multi-year revenue diversification"),
    ("Oppenheimer",           "Outperform",   400, 355, "May 1, 2026",  "DCF-focused; near fair value on conservative assumptions; upside only materializes if Cloud beats continue"),
    # Bears / Low targets
    ("Barclays",              "Equal Weight", 375, 360, "Apr 30, 2026", "CapEx escalation risk — $180-190B in 2026, 'significantly more' in 2027; ROI timeline unclear"),
    ("Macquarie",             "Neutral",      370, 355, "May 2, 2026",  "DOJ remedy appeal and EU DMA fine risk not fully priced; Apple deal (~$20B/year) at risk if exclusivity ruled anti-competitive"),
    ("HSBC",                  "Hold",         365, 345, "May 1, 2026",  "AI search market share erosion is slow but real; ChatGPT + Perplexity taking informational query share"),
    ("Canaccord",             "Hold",         355, 335, "May 2, 2026",  "Premium valuation relative to peers; need 2-3 more quarters of Cloud acceleration to justify multiple"),
    ("Atlantic Equities",     "Neutral",      350, 330, "May 2, 2026",  "Lowest target; regulatory overhang + slowing Search growth in mature markets = range-bound near-term"),
]

for i, (firm, rating, target, prev, dt, notes) in enumerate(analyst_data):
    r = 18 + i
    bg = "E2EFDA" if rating in ("Buy", "Overweight", "Outperform") else "FFF2CC" if rating in ("Neutral", "Hold", "Equal Weight") else "FCE4D6"
    ws[f"A{r}"].value = firm
    ws[f"A{r}"].font = font("000000")
    ws[f"A{r}"].border = border()
    ws[f"A{r}"].alignment = Alignment(horizontal="left")
    data_cell(ws[f"B{r}"], rating, bold=True, bg=bg)
    data_cell(ws[f"C{r}"], target, fmt="$#,##0", bold=True)
    data_cell(ws[f"D{r}"], prev, fmt="$#,##0")
    ws[f"E{r}"].value = dt
    ws[f"E{r}"].font = font("000000")
    ws[f"E{r}"].border = border()
    ws[f"E{r}"].alignment = Alignment(horizontal="center")
    ws[f"F{r}"].value = notes
    ws[f"F{r}"].font = font("595959", italic=True, size=9)
    ws[f"F{r}"].border = border()
    ws[f"F{r}"].alignment = Alignment(horizontal="left", wrap_text=True)
    ws.row_dimensions[r].height = 30

# Summary footer
last_r = 18 + len(analyst_data)
section_header(ws, f"A{last_r+1}:F{last_r+1}", "DCF SCENARIO REFERENCE")
headers2 = ["Scenario", "DCF Implied Price", "WACC", "Term. Growth", "Key Assumption", ""]
for i, h in enumerate(headers2):
    if h:
        col_header(ws.cell(row=last_r+2, column=i+1), h)

dcf_data = [
    ("Bull Case", "$510", "9.0%", "3.5%", "25%→9% growth, margins to 38%, Cloud/Search dual acceleration, Waymo commercialization"),
    ("Base Case", "$345", "9.5%", "3.0%", "18%→7% growth, stable 35-36% margins, Cloud steady, Search holds 16-18%"),
    ("Bear Case", "$160", "12.1%", "2.5%", "AI disrupts Search, 10%→5% growth, margin compression to 28%, DOJ/DMA structural remedies"),
]
for i, (scen, price, wacc, tg, note) in enumerate(dcf_data):
    r = last_r + 3 + i
    bg = "E2EFDA" if "Bull" in scen else "FFF2CC" if "Base" in scen else "FCE4D6"
    ws[f"A{r}"].value = scen
    ws[f"A{r}"].font = font("000000", bold=True)
    ws[f"A{r}"].fill = fill(bg)
    ws[f"A{r}"].border = border()
    for col, val in zip("BCDE", [price, wacc, tg, note]):
        ws[f"{col}{r}"].value = val
        ws[f"{col}{r}"].font = font("000000", bold=(col == "B"))
        ws[f"{col}{r}"].border = border()
        ws[f"{col}{r}"].alignment = Alignment(horizontal="center" if col != "E" else "left")

wb.save(OUTPUT)
print(f"Analyst Targets tab saved → {OUTPUT}")
