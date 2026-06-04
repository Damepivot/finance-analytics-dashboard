"""
GOOGL — Add / Replace Buying Entries sheet
Appends to GOOGL_DCF_Model_2026-05-28.xlsx
Times New Roman font throughout
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment

OUTPUT = Path(__file__).parent / "GOOGL_DCF_Model.xlsx"
SHEET  = "Buying Entries"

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

def label(cell, text, bold=False, color="000000", size=10):
    cell.value = text
    cell.font = font(color, bold=bold, size=size)
    cell.alignment = Alignment(horizontal="left", vertical="center")

def data_cell(cell, value, fmt=None, bold=False, bg=None, align="right"):
    cell.value = value
    cell.font = font("000000", bold=bold)
    cell.alignment = Alignment(horizontal=align)
    cell.border = border()
    if fmt:
        cell.number_format = fmt
    if bg:
        cell.fill = fill(bg)

wb = openpyxl.load_workbook(OUTPUT)

if SHEET in wb.sheetnames:
    del wb[SHEET]

ws = wb.create_sheet(SHEET)

# Column widths
ws.column_dimensions["A"].width = 38
ws.column_dimensions["B"].width = 18
ws.column_dimensions["C"].width = 18
ws.column_dimensions["D"].width = 18
ws.column_dimensions["E"].width = 22
ws.column_dimensions["F"].width = 55

# -----------------------------------------------------------------------
# Title
# -----------------------------------------------------------------------
ws["A1"].value = "ALPHABET INC. (GOOGL) — BUYING ENTRIES & CONVICTION ZONES"
ws["A1"].font = font("000000", bold=True, size=14)
ws.merge_cells("A1:F1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22

ws["A2"].value = "Date: May 28, 2026  |  Current Price: ~$390  |  Rating: HOLD"
ws["A2"].font = font("000000", italic=True, size=9)
ws.merge_cells("A2:F2")
ws["A2"].alignment = Alignment(horizontal="center")

# -----------------------------------------------------------------------
# Blending Framework
# -----------------------------------------------------------------------
section_header(ws, "A4:F4", "BLENDING FRAMEWORK")
ws["A5"].value = "Tier: Tier 1 — Platform/Ecosystem (80% Analyst / 20% DCF)"
ws["A5"].font = font("000000", bold=True)
ws.merge_cells("A5:F5")
ws["A6"].value = ("Rationale: Alphabet's DCF significantly undervalues Google Cloud AI optionality ($462B backlog), Waymo "
                  "($126B valuation embedded at near-zero cost), AI Overviews/Mode monetization TAM expansion, and "
                  "YouTube subscription flywheel. Analyst targets capture ecosystem value and long-duration growth that a "
                  "7-year DCF cannot fully model. 80/20 heavily favors analyst consensus over DCF intrinsic value.")
ws["A6"].font = font("595959", italic=True, size=9)
ws["A6"].alignment = Alignment(horizontal="left", wrap_text=True)
ws.merge_cells("A6:F6")
ws.row_dimensions[6].height = 45

# -----------------------------------------------------------------------
# Risk Profile
# -----------------------------------------------------------------------
section_header(ws, "A8:F8", "RISK PROFILE")

col_header(ws["A9"], "ST Factor (1–5)")
col_header(ws["B9"], "ST Score")
col_header(ws["C9"], "")
col_header(ws["D9"], "LT Factor (1–5)")
col_header(ws["E9"], "LT Score")
col_header(ws["F9"], "Notes")

risk_data = [
    ("Earnings consistency",     1, "", "Moat width",          1, "Swept Q1 beat — Search +19%, Cloud +63% vs est // Search dominance (90% share), Cloud flywheel, 350M subscriptions"),
    ("Guidance trend",           1, "", "Competitive position", 2, "Raised CapEx = growth conviction signal // OpenAI/Microsoft/AWS all attacking GOOGL's core; ChatGPT 60.7% AI search traffic"),
    ("Revenue concentration",    1, "", "Industry structure",   1, "Diversified: Search/Cloud/YouTube/Subs // Digital advertising + AI cloud are structural growth markets"),
    ("Balance sheet",            1, "", "Management quality",   1, "Net cash $80B+; AA+ credit; $31B notes issued at favorable rates // Pichai/DeepMind leadership; long-term capital allocators"),
    ("Near-term catalyst risk",  2, "", "Structural tail risk", 2, "AI search disruption risk is real but not materializing // DOJ appeal (Chrome/Android forced divestiture at risk); EU DMA record fine imminent"),
    ("ST Score",                 1.2,"","LT Score",             1.4, "ST: (1+1+1+1+2)/5 = 1.2 (Minimal)  |  LT: (1+2+1+1+2)/5 = 1.4 (Low-Moderate)"),
]
for i, (sf, ss, _, lf, ls, notes) in enumerate(risk_data):
    r = 10 + i
    bold_row = (i == 5)
    bg = "D9E1F2" if bold_row else None
    ws[f"A{r}"].value = sf
    ws[f"A{r}"].font = font("000000", bold=bold_row)
    ws[f"A{r}"].border = border()
    ws[f"A{r}"].alignment = Alignment(horizontal="left")
    data_cell(ws[f"B{r}"], ss, fmt="0.0", bold=bold_row, bg=bg)
    ws[f"D{r}"].value = lf
    ws[f"D{r}"].font = font("000000", bold=bold_row)
    ws[f"D{r}"].border = border()
    ws[f"D{r}"].alignment = Alignment(horizontal="left")
    data_cell(ws[f"E{r}"], ls, fmt="0.0", bold=bold_row, bg=bg)
    ws[f"F{r}"].value = notes
    ws[f"F{r}"].font = font("595959", italic=True, size=9)
    ws[f"F{r}"].border = border()
    ws[f"F{r}"].alignment = Alignment(horizontal="left", wrap_text=True)
    ws.row_dimensions[r].height = 30

# Risk formula derivation
r_risk = 17
ws[f"A{r_risk}"].value = "Zone Discount Formula:"
ws[f"A{r_risk}"].font = font("000000", bold=True)
ws[f"B{r_risk}"].value = "(LT Score − 1) / 4 × 35%  =  (1.4 − 1) / 4 × 35%  =  3.5%"
ws[f"B{r_risk}"].font = font("000000")
ws.merge_cells(f"B{r_risk}:F{r_risk}")

ws[f"A{r_risk+1}"].value = "MoS Multiplier:"
ws[f"A{r_risk+1}"].font = font("000000", bold=True)
ws[f"B{r_risk+1}"].value = "1 − 3.5%  =  0.965"
ws[f"B{r_risk+1}"].font = font("1F4E79", bold=True)
ws.merge_cells(f"B{r_risk+1}:F{r_risk+1}")

ws[f"A{r_risk+2}"].value = "Size Multiplier Formula:"
ws[f"A{r_risk+2}"].font = font("000000", bold=True)
ws[f"B{r_risk+2}"].value = "1 − (ST Score − 1) / 4 × 0.65  =  1 − (1.2 − 1) / 4 × 0.65  =  1 − 0.0325  =  0.9675  ≈  97%"
ws[f"B{r_risk+2}"].font = font("000000")
ws.merge_cells(f"B{r_risk+2}:F{r_risk+2}")

# -----------------------------------------------------------------------
# Key Price Anchors
# -----------------------------------------------------------------------
section_header(ws, "A21:F21", "KEY PRICE ANCHORS")

col_header(ws["A22"], "Input")
col_header(ws["B22"], "Value")
col_header(ws["C22"], "")
col_header(ws["D22"], "")
col_header(ws["E22"], "")
col_header(ws["F22"], "Source / Notes")

anchor_data = [
    ("Street High",  515.00, "Goldman Sachs Buy (Apr 30, 2026) — Cloud backlog $462B = sustained hyperscaler acceleration"),
    ("Street Average", 428.00, "32-analyst consensus post-Q1 2026 earnings (27 Buy / 5 Hold / 0 Sell)"),
    ("Street Low",   350.00, "Atlantic Equities Neutral — regulatory overhang + mature market Search growth concern"),
    ("DCF Bull",     510.00, "9.0% WACC, 3.5% TG, 25%→9% growth, margins to 38% — Cloud/Search dual acceleration"),
    ("DCF Base",     345.00, "9.5% WACC, 3.0% TG, 18%→7% growth, margins stable 35-36%"),
    ("DCF Bear",     160.00, "12.1% WACC, 2.5% TG, AI disrupts Search, 10%→5% growth, margins compress to 28%"),
    ("Current Price", 390.00, "~May 28, 2026 — near 52-week high ($408.61) / ATH ~$402.62 on May 13, 2026"),
    ("52-Week High", 408.61, "All-time high territory; hit May 13, 2026"),
    ("52-Week Low",  162.00, "52-week low"),
]
for i, (lbl, val, notes) in enumerate(anchor_data):
    r = 23 + i
    ws[f"A{r}"].value = lbl
    ws[f"A{r}"].font = font("000000", bold=True)
    ws[f"A{r}"].border = border()
    ws[f"B{r}"].value = val
    ws[f"B{r}"].font = font("000000", bold=True)
    ws[f"B{r}"].number_format = "$#,##0.00"
    ws[f"B{r}"].border = border()
    ws[f"B{r}"].alignment = Alignment(horizontal="right")
    ws[f"F{r}"].value = notes
    ws[f"F{r}"].font = font("595959", italic=True, size=9)
    ws[f"F{r}"].border = border()
    ws[f"F{r}"].alignment = Alignment(horizontal="left", wrap_text=True)
    ws.row_dimensions[r].height = 30

# -----------------------------------------------------------------------
# Zone Calculations
# -----------------------------------------------------------------------
section_header(ws, "A33:F33", "ZONE PRICE CALCULATIONS  (Tier 1: 80% Analyst / 20% DCF  ×  MoS Multiplier 0.965)")

col_header(ws["A34"], "Zone")
col_header(ws["B34"], "Formula")
col_header(ws["C34"], "Raw Blended")
col_header(ws["D34"], "Operative Price")
col_header(ws["E34"], "Description")
col_header(ws["F34"], "Calculation Detail")

# TRIM: 0.80×$515 + 0.20×$510 = $413 + $102 = $515 (raw) × 0.965
trim_raw    = 0.80*515 + 0.20*510   # = $514.00
trim_op     = trim_raw * 0.965       # = $496.01
# HOLD: 0.80×$428 + 0.20×$345 = $342.40 + $69.00 = $411.40 × 0.965
hold_raw    = 0.80*428 + 0.20*345   # = $411.40
hold_op     = hold_raw * 0.965       # = $397.00 (approx)
# GOOD ENTRY: 0.80×$350 + 0.20×$345 = $280 + $69 = $349.00 × 0.965
good_raw    = 0.80*350 + 0.20*345   # = $349.00
good_op     = good_raw * 0.965       # = $336.79
# ELITE BUY: 0.80×($350×0.75) + 0.20×($345×0.75) = 0.80×$262.50 + 0.20×$258.75 = $210+$51.75 = $261.75 × 0.965
elite_raw   = 0.80*(350*0.75) + 0.20*(345*0.75)  # = $261.75
elite_op    = elite_raw * 0.965       # = $252.59
# GENERATIONAL: 0.80×($350×0.55) + 0.20×$160 = 0.80×$192.50 + $32 = $154+$32 = $186.00 × 0.965
gen_raw     = 0.80*(350*0.55) + 0.20*160  # = $186.00
gen_op      = gen_raw * 0.965         # = $179.49
# Hard Stop: DCF Bear × 0.90
hard_stop   = 160 * 0.90              # = $144.00

zone_data = [
    ("TRIM",            f"(0.80×$515 + 0.20×$510) × 0.965",          f"${trim_raw:.2f}",    f"${trim_op:.2f}",   "Sell 25–50%",    f"0.80×515={0.80*515:.2f}, 0.20×510={0.20*510:.2f}, raw={trim_raw:.2f}×0.965={trim_op:.2f}"),
    ("HOLD",            f"(0.80×$428 + 0.20×$345) × 0.965",          f"${hold_raw:.2f}",    f"${hold_op:.2f}",   "No new buys",    f"0.80×428={0.80*428:.2f}, 0.20×345={0.20*345:.2f}, raw={hold_raw:.2f}×0.965={hold_op:.2f}"),
    ("GOOD ENTRY",      f"(0.80×$350 + 0.20×$345) × 0.965",          f"${good_raw:.2f}",    f"${good_op:.2f}",   "30% standard / 29% risk-adj", f"0.80×350={0.80*350:.2f}, 0.20×345={0.20*345:.2f}, raw={good_raw:.2f}×0.965={good_op:.2f}"),
    ("ELITE BUY",       f"(0.80×($350×0.75) + 0.20×($345×0.75)) × 0.965", f"${elite_raw:.2f}", f"${elite_op:.2f}", "50% standard / 48% risk-adj", f"0.80×262.50={0.80*262.5:.2f}, 0.20×258.75={0.20*258.75:.2f}, raw={elite_raw:.2f}×0.965={elite_op:.2f}"),
    ("GENERATIONAL",    f"(0.80×($350×0.55) + 0.20×$160) × 0.965",  f"${gen_raw:.2f}",     f"${gen_op:.2f}",    "70% standard / 68% risk-adj", f"0.80×192.50={0.80*192.5:.2f}, 0.20×160={0.20*160:.2f}, raw={gen_raw:.2f}×0.965={gen_op:.2f}"),
    ("HARD STOP",       f"DCF Bear × 0.90",                           f"$160.00",            f"${hard_stop:.2f}", "Exit — verify thesis", f"Bear DCF $160 × 0.90 = {hard_stop:.2f}"),
]

zone_colors = {
    "TRIM": "FCE4D6", "HOLD": "FFF2CC", "GOOD ENTRY": "E2EFDA",
    "ELITE BUY": "DDEBF7", "GENERATIONAL": "EAD1DC", "HARD STOP": "FF0000"
}
for i, (zone, formula, raw, op, desc, detail) in enumerate(zone_data):
    r = 35 + i
    bg = zone_colors.get(zone, "FFFFFF")
    fc = "FFFFFF" if zone == "HARD STOP" else "000000"
    ws[f"A{r}"].value = zone
    ws[f"A{r}"].font = font(fc, bold=True)
    ws[f"A{r}"].fill = fill(bg)
    ws[f"A{r}"].border = border()
    ws[f"B{r}"].value = formula
    ws[f"B{r}"].font = font("000000", size=9)
    ws[f"B{r}"].border = border()
    ws[f"B{r}"].alignment = Alignment(horizontal="left")
    ws[f"C{r}"].value = raw
    ws[f"C{r}"].font = font("000000")
    ws[f"C{r}"].border = border()
    ws[f"C{r}"].alignment = Alignment(horizontal="right")
    ws[f"D{r}"].value = op
    ws[f"D{r}"].font = font(fc, bold=True)
    ws[f"D{r}"].fill = fill(bg)
    ws[f"D{r}"].border = border()
    ws[f"D{r}"].alignment = Alignment(horizontal="right")
    ws[f"E{r}"].value = desc
    ws[f"E{r}"].font = font("000000")
    ws[f"E{r}"].border = border()
    ws[f"E{r}"].alignment = Alignment(horizontal="left")
    ws[f"F{r}"].value = detail
    ws[f"F{r}"].font = font("595959", italic=True, size=9)
    ws[f"F{r}"].border = border()
    ws[f"F{r}"].alignment = Alignment(horizontal="left")

# -----------------------------------------------------------------------
# Price Anchor Map (text)
# -----------------------------------------------------------------------
section_header(ws, "A42:F42", "PRICE ANCHOR MAP  (Current: ~$390  |  May 28, 2026)")

map_text = (
    "PRICE ANCHOR MAP  (Current: ~$390  |  May 28, 2026)\n"
    "──────────────────────────────────────────────────────────────────\n"
    f"${trim_op:.2f}   TRIM line  (0.80×$515 + 0.20×$510) × 0.965              →  TRIM\n"
    "$515.00  Street High (Goldman Sachs — Cloud backlog $462B thesis)\n"
    "$428.00  Street Average (32-analyst consensus)\n"
    f"${hold_op:.2f}   HOLD line  (0.80×$428 + 0.20×$345) × 0.965              →  HOLD\n"
    "$408.61  52-Week High / ATH (May 13, 2026 ~$402.62)\n"
    "- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -\n"
    "★ ~$390.00  CURRENT PRICE  (below HOLD line of $397.00)              →  GOOD ENTRY\n"
    "- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -\n"
    "$350.00  Street Low (Atlantic Equities — Neutral; regulatory concern)\n"
    f"${good_op:.2f}   GOOD ENTRY line  (0.80×$350 + 0.20×$345) × 0.965        →  GOOD ENTRY\n"
    "- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -\n"
    f"${elite_op:.2f}   ELITE BUY line  (0.80×($350×0.75) + 0.20×($345×0.75)) × 0.965  →  ELITE BUY\n"
    f"${gen_op:.2f}    GENERATIONAL line  (0.80×($350×0.55) + 0.20×$160) × 0.965      →  GENERATIONAL\n"
    "$160.00  DCF Bear Case                                                     →  PUT YOUR LIFE SAVINGS\n"
    "──────────────────────────────────────────────────────────────────\n"
)

ws["A43"].value = map_text
ws["A43"].font = font("000000", size=9)
ws["A43"].alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
ws.merge_cells("A43:F43")
ws.row_dimensions[43].height = 200

# -----------------------------------------------------------------------
# Conviction Zone Table
# -----------------------------------------------------------------------
section_header(ws, "A45:F45", "CONVICTION ZONE TABLE")

col_header(ws["A46"], "Rating")
col_header(ws["B46"], "Price Range")
col_header(ws["C46"], "Std Size")
col_header(ws["D46"], "Risk-Adj Size (×0.97)")
col_header(ws["E46"], "Trigger")
col_header(ws["F46"], "Notes")

conv_data = [
    ("TRIM",         f"≥ ${trim_op:.2f}",                           "Sell 25–50%", "—",   "At or above blended bull ceiling",           "Re-underwrite if held above TRIM; strong Cloud beat could justify holding"),
    ("HOLD",         f"${good_op:.2f} – ${trim_op:.2f}",            "No new buys", "—",   "Fairly to fully valued",                     "Current price ~$390 is just below HOLD line ($397) — GOOD ENTRY zone by $7"),
    ("GOOD ENTRY",   f"${good_op:.2f} – ${hold_op:.2f}",            "30%",         "29%", "Below blended Street Low + DCF Base",        "Stock at ~$390 is technically in GOOD ENTRY zone; tranche in carefully"),
    ("ELITE BUY",    f"${elite_op:.2f} – ${good_op:.2f}",           "50%",         "48%", "Deep discount to all analyst targets",       "Would require significant market selloff or negative regulatory ruling"),
    ("GENERATIONAL", f"${gen_op:.2f} – ${elite_op:.2f}",            "70%",         "68%", "Major market dislocation / thesis breach",   "Forced Google breakup + deep recession — extreme low-probability event"),
    ("PUT LIFE SAVINGS", f"≤ ${gen_op:.2f}",                        "100%",        "97%", "Panic selloff; verify thesis first",         "DCF Bear + maximum position; requires thesis verification before entry"),
]

conv_colors = {
    "TRIM": "FCE4D6", "HOLD": "FFF2CC", "GOOD ENTRY": "E2EFDA",
    "ELITE BUY": "DDEBF7", "GENERATIONAL": "EAD1DC", "PUT LIFE SAVINGS": "FF0000"
}
for i, (rating, rng, std, adj, trigger, notes) in enumerate(conv_data):
    r = 47 + i
    bg = conv_colors.get(rating, "FFFFFF")
    fc = "FFFFFF" if rating == "PUT LIFE SAVINGS" else "000000"
    for col, val in zip("ABCDEF", [rating, rng, std, adj, trigger, notes]):
        ws[f"{col}{r}"].value = val
        ws[f"{col}{r}"].font = font(fc, bold=(col == "A"))
        if col == "A":
            ws[f"{col}{r}"].fill = fill(bg)
        ws[f"{col}{r}"].border = border()
        ws[f"{col}{r}"].alignment = Alignment(horizontal="left" if col in "AF" else "center", wrap_text=True)
    ws.row_dimensions[r].height = 30

# -----------------------------------------------------------------------
# Current Rating
# -----------------------------------------------------------------------
section_header(ws, "A54:F54", "CURRENT RATING")
ws["A55"].value = ("Current Price: ~$390  (May 28, 2026 | 52w: $162.00–$408.61)\n"
                   f"Current Rating: GOOD ENTRY  (~$390 is ${hold_op - 390:.2f} below HOLD line of ${hold_op:.2f})\n"
                   "Rationale: Alphabet is trading ~$7 below the HOLD line ($397.00), placing it just inside the "
                   "GOOD ENTRY zone. The stock is near all-time highs ($408.61) but the HOLD line has moved up "
                   "to $397 due to the post-Q1 analyst target upgrades. Q1 2026 was a historic broad beat — "
                   "Cloud +63%, Search +19%, EPS +82%. Cloud backlog $462B (nearly doubled QoQ) provides "
                   "multi-year revenue visibility. Thesis is intact and upgraded. Consider a small starter "
                   "position given GOOD ENTRY designation, but wait for a more meaningful pullback for size. "
                   "Tranche 1 at ~$375 (zone midpoint) is the first real size entry.")
ws["A55"].font = font("000000", size=10)
ws["A55"].alignment = Alignment(horizontal="left", wrap_text=True)
ws.merge_cells("A55:F55")
ws.row_dimensions[55].height = 100

# -----------------------------------------------------------------------
# Staged Entry Plan
# -----------------------------------------------------------------------
section_header(ws, "A57:F57", "STAGED ENTRY PLAN  (GOOD ENTRY ZONE: $336.79 – $397.00)")

col_header(ws["A58"], "Tranche")
col_header(ws["B58"], "Price Target")
col_header(ws["C58"], "Size (% of Max)")
col_header(ws["D58"], "Cumulative")
col_header(ws["E58"], "Notes")
col_header(ws["F58"], "")

entry_data = [
    ("1st (initiate)", f"~$383  (HOLD line −3.5%)",            "12%",  "12%", "Small starter — stock is near ATH; wait for confirmation of pullback"),
    ("2nd (add)",      f"~$366  (zone midpoint)",               "12%",  "24%", "Add on continued weakness; watch for Cloud quarterly commentary"),
    ("3rd (load)",     f"~$341  (near lower boundary)",         "6%",   "30%", "Near full GOOD ENTRY position; monitor DOJ/DMA developments"),
    ("(Optional 4th)", f"~${elite_op:.0f}  (ELITE BUY trigger)", "18%", "48%", "Only if thesis intact AND macro selloff OR regulatory ruling overreaction"),
]
for i, (tranche, price, size, cum, notes) in enumerate(entry_data):
    r = 59 + i
    ws[f"A{r}"].value = tranche
    ws[f"A{r}"].font = font("000000", bold=True)
    ws[f"A{r}"].border = border()
    for col, val in zip("BCDE", [price, size, cum, notes]):
        ws[f"{col}{r}"].value = val
        ws[f"{col}{r}"].font = font("000000")
        ws[f"{col}{r}"].border = border()
        ws[f"{col}{r}"].alignment = Alignment(horizontal="center" if col in "BCD" else "left")

# -----------------------------------------------------------------------
# Exit Targets
# -----------------------------------------------------------------------
section_header(ws, "A64:F64", "EXIT TARGETS")

col_header(ws["A65"], "Exit")
col_header(ws["B65"], "Price")
col_header(ws["C65"], "Action")
col_header(ws["D65"], "")
col_header(ws["E65"], "")
col_header(ws["F65"], "Rationale")

exit_data = [
    ("First trim",     "$428",         "Sell 25% of position", "", "", "Street Average — reward unlocked; re-evaluate"),
    ("Second trim",    "$515 / $510",  "Sell 50% of remaining","", "", "Street High / DCF Bull — major rerating territory"),
    ("Full reassess",  f">${trim_op:.0f}",    "Re-underwrite before holding", "", "", "Above TRIM line; justify continued hold vs. taking profits"),
]
for i, (exit_type, price, action, _, __, rationale) in enumerate(exit_data):
    r = 66 + i
    for col, val in zip("ABCF", [exit_type, price, action, rationale]):
        ws[f"{col}{r}"].value = val
        ws[f"{col}{r}"].font = font("000000", bold=(col == "A"))
        ws[f"{col}{r}"].border = border()
        ws[f"{col}{r}"].alignment = Alignment(horizontal="left" if col in "ACF" else "right")

ws["A70"].value = "Hold through trims if: Cloud acceleration sustained (>50% YoY), Search queries continue at ATH, AI Overviews ad coverage expanding, Waymo weekly rides trajectory toward 1M/week"
ws["A70"].font = font("595959", italic=True, size=9)
ws.merge_cells("A70:F70")

ws["A71"].value = ("Full exit triggers (any price): Two consecutive Cloud growth quarters below 35% YoY | "
                   "Search revenue growth turns negative for any reason | DOJ/court orders structural breakup of Chrome or Android | "
                   "AI Overviews monetize at materially below traditional search rates for 2+ quarters")
ws["A71"].font = font("595959", italic=True, size=9)
ws["A71"].alignment = Alignment(horizontal="left", wrap_text=True)
ws.merge_cells("A71:F71")
ws.row_dimensions[71].height = 45

# -----------------------------------------------------------------------
# Stop Loss
# -----------------------------------------------------------------------
section_header(ws, "A73:F73", "STOP LOSS")
stops = [
    ("Hard Stop",    f"${hard_stop:.2f}  (DCF Bear × 0.90)",          "Represents ~63% drawdown from current — catastrophic scenario (AI destroys Search + forced breakup)"),
    ("Thesis Stop",  "Exit if 2+ of 5 checklist items flip red",       "Independent of price — execute thesis stop before hard stop triggers"),
    ("Time Stop",    "Full reassessment if Cloud < 30% growth by Q4 2027", "CapEx cycle must generate visible Cloud revenue ROI by FY2027"),
]
for i, (stype, level, notes) in enumerate(stops):
    r = 74 + i
    ws[f"A{r}"].value = stype
    ws[f"A{r}"].font = font("000000", bold=True)
    ws[f"A{r}"].border = border()
    ws[f"B{r}"].value = level
    ws[f"B{r}"].font = font("000000")
    ws[f"B{r}"].border = border()
    ws[f"B{r}"].alignment = Alignment(horizontal="left")
    ws.merge_cells(f"B{r}:C{r}")
    ws[f"F{r}"].value = notes
    ws[f"F{r}"].font = font("595959", italic=True, size=9)
    ws[f"F{r}"].border = border()
    ws[f"F{r}"].alignment = Alignment(horizontal="left", wrap_text=True)
    ws.row_dimensions[r].height = 30

# -----------------------------------------------------------------------
# Thesis Monitoring Checklist
# -----------------------------------------------------------------------
section_header(ws, "A78:F78", "THESIS MONITORING CHECKLIST")

col_header(ws["A79"], "#")
col_header(ws["B79"], "Metric")
col_header(ws["C79"], "Green (Intact)")
col_header(ws["D79"], "")
col_header(ws["E79"], "Red (Breaking)")
col_header(ws["F79"], "Q1 2026 Status")

checklist = [
    (1, "Google Cloud revenue growth", "≥ 40% YoY", "", "< 30% for 2 quarters", "✅ +63% YoY — exceeded"),
    (2, "Cloud backlog growth", "Backlog growing QoQ", "", "Backlog flat/declining = demand signal broken", "✅ Nearly doubled QoQ to $462B"),
    (3, "Search revenue growth", "≥ 12% YoY", "", "< 8% YoY — AI substitution materializing", "✅ +19% YoY — queries at ATH"),
    (4, "AI Overviews ad monetization", "Ads in ≥ 20% of AI results; monetizing near parity", "", "Monetization rate persistently below traditional search", "✅ 25.5% of AI results have ads"),
    (5, "CapEx ROI signal", "Cloud revenue growing faster than CapEx spend", "", "CapEx growing faster than Cloud revenue for 2+ years", "⚠️ Watch — $180-190B CapEx in FY2026; Cloud at $80B run rate"),
]
for i, (num, metric, green, _, red, status) in enumerate(checklist):
    r = 80 + i
    ws[f"A{r}"].value = num
    ws[f"A{r}"].font = font("000000", bold=True)
    ws[f"A{r}"].border = border()
    ws[f"A{r}"].alignment = Alignment(horizontal="center")
    ws[f"B{r}"].value = metric
    ws[f"B{r}"].font = font("000000")
    ws[f"B{r}"].border = border()
    ws[f"C{r}"].value = green
    ws[f"C{r}"].font = font("375623")
    ws[f"C{r}"].border = border()
    ws.merge_cells(f"C{r}:D{r}")
    ws[f"E{r}"].value = red
    ws[f"E{r}"].font = font("C00000")
    ws[f"E{r}"].border = border()
    ws[f"F{r}"].value = status
    ws[f"F{r}"].font = font("000000", size=9)
    ws[f"F{r}"].border = border()
    ws[f"F{r}"].alignment = Alignment(horizontal="left", wrap_text=True)
    ws.row_dimensions[r].height = 30

ws[f"A{86}"].value = "Review after every quarterly earnings release. If 2+ flip red simultaneously, exit regardless of price."
ws[f"A{86}"].font = font("595959", italic=True, size=9)
ws.merge_cells(f"A{86}:F{86}")

wb.save(OUTPUT)
print(f"Buying Entries tab saved → {OUTPUT}")
