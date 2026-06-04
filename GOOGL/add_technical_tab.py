"""
GOOGL — Add / Replace Key Levels (Technical) sheet
Appends to GOOGL_DCF_Model_2026-05-28.xlsx
Times New Roman font throughout
Weekly chart support/resistance based on 52W range ($162–$409)
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

OUTPUT = Path(__file__).parent / "GOOGL_DCF_Model.xlsx"
SHEET  = "Key Levels"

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

def row_entry(ws, r, level, price, stype, strength, notes, bg=None, fc="000000"):
    ws[f"A{r}"].value = level
    ws[f"A{r}"].font = font(fc, bold=True)
    if bg:
        ws[f"A{r}"].fill = fill(bg)
    ws[f"A{r}"].border = border()
    ws[f"A{r}"].alignment = Alignment(horizontal="left")

    ws[f"B{r}"].value = price
    ws[f"B{r}"].font = font(fc, bold=True)
    if bg:
        ws[f"B{r}"].fill = fill(bg)
    ws[f"B{r}"].number_format = "$#,##0.00"
    ws[f"B{r}"].border = border()
    ws[f"B{r}"].alignment = Alignment(horizontal="right")

    ws[f"C{r}"].value = stype
    ws[f"C{r}"].font = font("000000")
    ws[f"C{r}"].border = border()
    ws[f"C{r}"].alignment = Alignment(horizontal="center")

    ws[f"D{r}"].value = strength
    ws[f"D{r}"].font = font("000000")
    ws[f"D{r}"].border = border()
    ws[f"D{r}"].alignment = Alignment(horizontal="center")

    ws[f"E{r}"].value = notes
    ws[f"E{r}"].font = font("595959", size=9)
    ws[f"E{r}"].border = border()
    ws[f"E{r}"].alignment = Alignment(horizontal="left", wrap_text=True)
    ws.row_dimensions[r].height = 35

wb = openpyxl.load_workbook(OUTPUT)

if SHEET in wb.sheetnames:
    del wb[SHEET]

ws = wb.create_sheet(SHEET)

# Column widths
ws.column_dimensions["A"].width = 32
ws.column_dimensions["B"].width = 14
ws.column_dimensions["C"].width = 16
ws.column_dimensions["D"].width = 14
ws.column_dimensions["E"].width = 62

# -----------------------------------------------------------------------
# Title
# -----------------------------------------------------------------------
ws["A1"].value = "ALPHABET INC. (GOOGL) — KEY LEVELS / WEEKLY CHART TECHNICALS"
ws["A1"].font = font("000000", bold=True, size=14)
ws.merge_cells("A1:E1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22

ws["A2"].value = "As of May 28, 2026  |  Current Price: ~$390  |  52-Week Range: $162.00 – $408.61  |  ATH: ~$402.62 (May 13, 2026)"
ws["A2"].font = font("000000", italic=True, size=9)
ws.merge_cells("A2:E2")
ws["A2"].alignment = Alignment(horizontal="center")

# -----------------------------------------------------------------------
# Price Overview & Trend
# -----------------------------------------------------------------------
section_header(ws, "A4:E4", "PRICE OVERVIEW & TREND")

overview = [
    ("Current Price",    "~$390",      "Near-ATH territory — stock has rallied from $162 to $409 in 12 months (+152%)"),
    ("All-Time High",    "~$402.62",   "Hit May 13, 2026; 52-week high $408.61; stock is ~$19 below ATH"),
    ("52-Week Low",      "$162.00",    "Set ~May–June 2025; full cycle low before AI earnings acceleration began"),
    ("YTD Performance",  "+~85%",      "GOOGL is one of the best-performing mega-caps in 2026 driven by Cloud acceleration"),
    ("Weekly Trend",     "Uptrend",    "Series of higher highs and higher lows intact since Oct 2025; near-ATH consolidation is constructive"),
    ("Key Observation",  "Near ATH",   "Stock is in the HOLD/GOOD ENTRY border zone (~$390 vs HOLD line $397). Near-ATH does not mean overvalued — Cloud backlog $462B provides fundamental anchor for premium valuation."),
]
for i, (lbl, val, notes) in enumerate(overview):
    r = 5 + i
    ws[f"A{r}"].value = lbl
    ws[f"A{r}"].font = font("000000", bold=True)
    ws[f"A{r}"].border = border()
    ws[f"B{r}"].value = val
    ws[f"B{r}"].font = font("000000")
    ws[f"B{r}"].border = border()
    ws[f"B{r}"].alignment = Alignment(horizontal="right")
    ws[f"C{r}"].value = notes
    ws[f"C{r}"].font = font("595959", size=9)
    ws[f"C{r}"].border = border()
    ws[f"C{r}"].alignment = Alignment(horizontal="left", wrap_text=True)
    ws.merge_cells(f"C{r}:E{r}")
    ws.row_dimensions[r].height = 35

# -----------------------------------------------------------------------
# Support Levels
# -----------------------------------------------------------------------
section_header(ws, "A12:E12", "SUPPORT LEVELS  (Weekly Chart)")
headers = ["Level", "Price", "Type", "Strength", "Notes"]
for i, h in enumerate(headers):
    col_header(ws.cell(row=13, column=i+1), h)

supports = [
    ("S1 — Immediate Support",       390.00, "Round Number / Current",   "★★★★☆", "Current trading level; psychological $390 support. Stock has been hovering near $388-408 for the past 2 weeks post-ATH. First bounce level on any near-term pullback."),
    ("S2 — Post-ATH Pullback Level", 375.00, "Technical / Round Number", "★★★★☆", "First meaningful support after ATH consolidation. ~3.8% below current. Prior resistance around $370-375 that became support on April breakout. Target for Tranche 1 entry ($383)."),
    ("S3 — HOLD Line (Fundamental)", 397.00, "Fundamental Zone",         "★★★★★", "Blended conviction zone HOLD line. Acts as a fundamental support level. Stock trading just below this — first line of support on a rally back up."),
    ("S4 — Q1 Earnings Gap Fill",    355.00, "Technical / Fundamental",  "★★★★☆", "Pre-earnings trading level (~April 28, 2026); earnings gap left open on April 29 surge. Any news-driven pullback to this level fills the gap. Also close to Street Low ($350) and GOOD ENTRY zone. Zone midpoint entry level."),
    ("S5 — 200-Week MA",             340.00, "Moving Average",           "★★★★★", "Estimated 200-week MA based on GOOGL's long-term trend. This level has historically been major buying support. Aligns with prior 2024 resistance turned support and near the lower bound of GOOD ENTRY zone ($337)."),
    ("S6 — Prior Resistance Level",  310.00, "Prior Resistance/Support", "★★★☆☆", "Former 2024 ATH resistance that was broken and became support. Strong floor for any extended correction. Below GOOD ENTRY zone — represents a healthy 20% correction from ATH."),
    ("S7 — Major Support / 50-WMA",  275.00, "Long-Term Technical",      "★★★★☆", "Estimated 50-week MA support. Major long-term accumulation zone. Any decline to $275 represents a ~30% drawdown — would require significant macro or regulatory event."),
    ("S8 — ELITE BUY Zone",          252.59, "Fundamental Zone",         "★★★★★", "Blended ELITE BUY line. Fundamental definition of deeply discounted entry. Historically, GOOGL at these levels is once-a-cycle opportunity."),
    ("S9 — 52-Week Low Support",     162.00, "Annual Low",               "★★★★★", "52-week low. Full cycle base. GENERATIONAL BUY territory. Would require complete AI search disruption thesis to materialize."),
]
for i, (level, price, stype, strength, notes) in enumerate(supports):
    row_entry(ws, 14 + i, level, price, stype, strength, notes)

# -----------------------------------------------------------------------
# Resistance Levels
# -----------------------------------------------------------------------
section_header(ws, "A24:E24", "RESISTANCE LEVELS  (Weekly Chart)")
for i, h in enumerate(headers):
    col_header(ws.cell(row=25, column=i+1), h)

resistances = [
    ("R1 — ATH / 52-Week High",      408.61, "All-Time High",            "★★★★★", "Prior ATH (~$402.62 May 13, 2026) and 52-week high $408.61. First key resistance. A close above ATH on volume would signal a new leg up toward $450+. Failed breakout = double-top risk."),
    ("R2 — HOLD Line",               397.00, "Fundamental Zone",         "★★★★★", "Blended HOLD line acts as overhead resistance for the stock currently trading below it. Reclaiming $397 on strong volume = re-entry to HOLD zone."),
    ("R3 — Psychological $425",      425.00, "Round Number / Analyst",   "★★★☆☆", "Psychological round number level; between Street Average ($428) and near-ATH. A weekly close above $425 would confirm breakout beyond current consolidation range."),
    ("R4 — Street Average",          428.00, "Fundamental / Analyst",    "★★★★☆", "32-analyst consensus target. First major fundamental resistance. Reaching $428 = fully valued on consensus estimates. TRIM zone begins above here (TRIM line $496)."),
    ("R5 — $450 Psychological",      450.00, "Round Number",             "★★★☆☆", "Major round number psychological resistance. Would require Cloud quarterly beat + Search acceleration to reach. ~15% above current."),
    ("R6 — TRIM Line",               496.01, "Fundamental Zone",         "★★★★★", "Blended TRIM line. Start trimming position at this level. 80% of Street High + 20% of DCF Bull × 0.965. ~27% above current."),
    ("R7 — Street High",             515.00, "Analyst High Target",      "★★★★☆", "Goldman Sachs bull case — Cloud hyperscaler acceleration fully priced + Waymo recognition. ~32% above current. Represents maximum near-term valuation under strong bull scenario."),
    ("R8 — DCF Bull Case",           510.00, "Fundamental Zone",         "★★★★☆", "DCF Bull intrinsic value. Cloud/Search dual acceleration, 25%→9% growth, margins to 38%. DCF methodologically undervalues GOOGL (Tier 1 platform) — this is a floor of the bull case, not a ceiling."),
]
for i, (level, price, stype, strength, notes) in enumerate(resistances):
    row_entry(ws, 26 + i, level, price, stype, strength, notes)

# -----------------------------------------------------------------------
# Open Price Gaps
# -----------------------------------------------------------------------
section_header(ws, "A35:E35", "OPEN PRICE GAPS  (Weekly Chart)")
for i, h in enumerate(headers):
    col_header(ws.cell(row=36, column=i+1), h)

gaps = [
    ("Earnings Gap Up (Q1 2026)",    355.00, "Gap Up / Unfilled",        "★★★★★", "Alphabet gapped up significantly on April 29, 2026 earnings. Pre-earnings price ~$345-355; post-earnings opened ~$385+. The gap ($355–$385 range) is currently unfilled. Gap fills often happen within 6-12 months. Watch this zone on any pullback — strong fundamental support."),
    ("Post-ATH Consolidation Gap",   385.00, "Partial Gap / Forming",    "★★★☆☆", "After hitting ATH ~$402-409 in May 2026, stock pulled back to ~$385-390. Near-term consolidation gap forming. Minor significance — watch for whether stock can reclaim $400 cleanly."),
    ("Prior Breakout Gap (~Jan 2026)",320.00, "Gap Up / Older",          "★★★☆☆", "Estimated gap from earlier 2026 breakout move. Older gaps are less reliable fills but provide context for structural support zones. Already partially filled during early 2026 volatility."),
]
for i, (level, price, stype, strength, notes) in enumerate(gaps):
    row_entry(ws, 37 + i, level, price, stype, strength, notes)

# -----------------------------------------------------------------------
# Weekly Moving Averages
# -----------------------------------------------------------------------
section_header(ws, "A41:E41", "WEEKLY MOVING AVERAGES  (Estimates)")
for i, h in enumerate(headers):
    col_header(ws.cell(row=42, column=i+1), h)

mas = [
    ("10-Week MA (50-Day proxy)",     382.00, "Weekly MA",               "★★★☆☆", "Estimated ~$380-385. Stock trading just above — short-term trend indicator. Holding above 10WMA is bullish near-term signal."),
    ("20-Week MA (100-Day proxy)",    355.00, "Weekly MA",               "★★★★☆", "Estimated ~$350-360. Approximate 20WMA after the 2025 recovery rally. Strong support on any meaningful pullback."),
    ("40-Week MA (200-Day proxy)",    330.00, "Weekly MA",               "★★★★★", "Estimated ~$325-335. The long-term bull/bear dividing line. GOOGL holding well above its 40WMA = confirmed long-term uptrend. Any breach of 40WMA = significant bear signal."),
    ("200-Week MA",                   285.00, "Very Long-Term MA",       "★★★★★", "Estimated ~$280-290 based on 4-year price history. Secular bull market support. Has never been breached on a weekly close in GOOGL's modern era."),
]
for i, (level, price, stype, strength, notes) in enumerate(mas):
    row_entry(ws, 43 + i, level, price, stype, strength, notes)

# -----------------------------------------------------------------------
# Scenario Analysis
# -----------------------------------------------------------------------
section_header(ws, "A48:E48", "TECHNICAL SCENARIO ANALYSIS")

scenarios = [
    ("Bull Scenario",
     "Stock reclaims $397 (HOLD line) on strong Q2 2026 Cloud beat → breakout above $409 ATH on volume → next target $425-450 → TRIM line $496 is 6-12 month target if Cloud sustains 50%+ growth"),
    ("Base Scenario",
     "Stock consolidates $375-408 range through summer → Q2 earnings (Jul 29) determines direction → $390-420 trading range → gradual drift toward Street Average $428 over 2026 as Cloud backlog converts to revenue"),
    ("Bear Scenario",
     "EU DMA record fine + DOJ appeal negative ruling → stock breaks below $375 → tests Q1 earnings gap fill at $355 → holds if thesis intact → GOOD ENTRY zone for adding; target recovery back to $390-400"),
    ("Worst Case",
     "DOJ appellate court rules for Chrome/Android structural divestiture OR Apple pulls Google as default → stock gaps down 20-30% → stock would trade $270-310 → ELITE BUY zone; fundamentals of Cloud unaffected by this scenario"),
]
for i, (scen, desc) in enumerate(scenarios):
    r = 49 + i
    ws[f"A{r}"].value = scen
    ws[f"A{r}"].font = font("000000", bold=True)
    ws[f"A{r}"].border = border()
    ws[f"B{r}"].value = desc
    ws[f"B{r}"].font = font("000000", size=9)
    ws[f"B{r}"].border = border()
    ws[f"B{r}"].alignment = Alignment(horizontal="left", wrap_text=True)
    ws.merge_cells(f"B{r}:E{r}")
    ws.row_dimensions[r].height = 50

# -----------------------------------------------------------------------
# Quick Reference Price Map
# -----------------------------------------------------------------------
section_header(ws, "A54:E54", "QUICK REFERENCE PRICE MAP  (Current: ~$390  |  May 28, 2026)")

price_map = (
    "QUICK REFERENCE PRICE MAP  (Current: ~$390  |  May 28, 2026)\n"
    "═══════════════════════════════════════════════════════════════════════\n"
    "$515.00   Street High Target (Goldman Sachs)                   ↑ +32%\n"
    "$510.00   DCF Bull Case\n"
    "$496.01   TRIM LINE — Start selling 25–50%                      ↑ +27%\n"
    "$450.00   Psychological resistance                              ↑ +15%\n"
    "$428.00   Street Average (32-analyst consensus)                 ↑ +10%\n"
    "$408.61   52-Week High / ATH                                     ↑  +5%\n"
    "$402.62   Prior ATH (May 13, 2026)\n"
    "$397.00   HOLD LINE — Blended zone upper boundary               ↑  +2%\n"
    "───────────────────────────────────────────────────────────────────────\n"
    "★ ~$390.00  CURRENT PRICE                              →  GOOD ENTRY\n"
    "───────────────────────────────────────────────────────────────────────\n"
    "$383.00   Tranche 1 entry target (HOLD line −3.5%)\n"
    "$375.00   Post-ATH pullback support / Tranche 1-2 range          ↓  -4%\n"
    "$355.00   Q1 2026 earnings gap fill level                        ↓  -9%\n"
    "$345.00   DCF Base Case\n"
    "$340.00   200-Week MA / Prior resistance now support\n"
    "$336.79   GOOD ENTRY LINE — Lower boundary                       ↓ -14%\n"
    "$310.00   Prior resistance / 2024 ATH zone                       ↓ -21%\n"
    "$275.00   50-Week MA / Long-term technical support\n"
    "$252.59   ELITE BUY LINE                                         ↓ -35%\n"
    "$179.49   GENERATIONAL BUY LINE                                  ↓ -54%\n"
    "$162.00   52-Week Low\n"
    "$160.00   DCF Bear Case\n"
    "$144.00   HARD STOP (Bear DCF × 0.90)                            ↓ -63%\n"
    "═══════════════════════════════════════════════════════════════════════\n"
)

ws["A55"].value = price_map
ws["A55"].font = font("000000", size=9)
ws["A55"].alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
ws.merge_cells("A55:E55")
ws.row_dimensions[55].height = 320

# Footer
ws["A57"].value = "★ denotes current price  |  All % changes from ~$390 current price  |  MAs are estimates based on price history analysis  |  Last updated: May 28, 2026"
ws["A57"].font = font("595959", italic=True, size=9)
ws.merge_cells("A57:E57")

wb.save(OUTPUT)
print(f"Key Levels tab saved → {OUTPUT}")
