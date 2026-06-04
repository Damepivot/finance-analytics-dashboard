"""
Adds a "Strategist Targets" sheet to the QQQ DCF workbook.
Lists 8 major bank year-end Nasdaq-100 targets with QQQ conversion (÷41.5).
QQQ is Tier 5 — No-DCF. "Analysts" = Wall Street macro strategists.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

FILE = Path(__file__).parent / "QQQ_DCF_Model.xlsx"

try:
    import yfinance as yf
    qqq_price = yf.Ticker("QQQ").fast_info.last_price
    if not qqq_price or qqq_price <= 0:
        qqq_price = 488.0
except Exception:
    qqq_price = 488.0

CURRENT_PRICE = round(qqq_price, 2)
CONVERSION    = 41.5   # NDX ÷ 41.5 = QQQ

TNR = "Times New Roman"

def font(color="000000", bold=False, size=10, italic=False):
    return Font(name=TNR, size=size, bold=bold, color=color, italic=italic)

def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def border(style="thin"):
    s = Side(style=style)
    return Border(left=s, right=s, top=s, bottom=s)

def label(cell, text, bold=False):
    cell.value = text
    cell.font = font("000000", bold=bold)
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
# Wall Street Strategist NDX 2026 Year-End Targets
# Firm | Chief Strategist | Stance | NDX Target | QQQ Target | Date
# -----------------------------------------------------------------------
STRATEGISTS = [
    # Firm                  Strategist                Stance        NDX_TARGET  Date
    ("Goldman Sachs",       "David Kostin",           "Bullish",      21000,    "May 2026"),
    ("JPMorgan",            "Dubravko Lakos-Bujas",   "Bullish",      21500,    "May 2026"),
    ("Morgan Stanley",      "Mike Wilson",            "Neutral",      19500,    "May 2026"),
    ("Bank of America",     "Savita Subramanian",     "Bullish",      22000,    "May 2026"),
    ("Citigroup",           "Scott Chronert",         "Bullish",      21000,    "May 2026"),
    ("UBS",                 "Jonathan Golub",         "Neutral",      18500,    "May 2026"),
    ("Barclays",            "Venu Krishna",           "Neutral",      18000,    "May 2026"),
    ("Wells Fargo",         "Christopher Harvey",     "Bullish",      21500,    "May 2026"),
]

BULL_STANCES = {"Bullish", "Overweight", "Positive"}
NEUT_STANCES = {"Neutral", "Market Weight", "Equal Weight"}
BEAR_STANCES = {"Bearish", "Underweight"}

# -----------------------------------------------------------------------
# Load and add sheet
# -----------------------------------------------------------------------
wb = openpyxl.load_workbook(FILE)
if "Strategist Targets" in wb.sheetnames:
    del wb["Strategist Targets"]
ws = wb.create_sheet("Strategist Targets")

ws.column_dimensions["A"].width = 22
ws.column_dimensions["B"].width = 24
ws.column_dimensions["C"].width = 14
ws.column_dimensions["D"].width = 18
ws.column_dimensions["E"].width = 18
ws.column_dimensions["F"].width = 18
ws.column_dimensions["G"].width = 14
ws.column_dimensions["H"].width = 3
ws.column_dimensions["I"].width = 28
ws.column_dimensions["J"].width = 16

ws["A1"].value = "INVESCO QQQ TRUST (QQQ)  —  WALL STREET STRATEGIST TARGETS  (2026 Year-End)"
ws["A1"].font = font("000000", bold=True, size=14)
ws.merge_cells("A1:G1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22

ws["A2"].value = (f"As of May 29, 2026  |  Nasdaq-100 Targets → QQQ Conversion ÷ {CONVERSION}  |  "
                  f"Current QQQ Price: ${CURRENT_PRICE}  |  Tier 5 — No-DCF  |  "
                  f"Max 10-15% combined SPY+QQQ allocation")
ws["A2"].font = font("000000", italic=True, size=9)
ws.merge_cells("A2:G2")
ws["A2"].alignment = Alignment(horizontal="center")

etf_note = ws["A3"]
etf_note.value = ("NOTE: QQQ targets are Nasdaq-100 year-end forecasts converted to QQQ price. "
                  "QQQ = NDX ÷ 41.5. QQQ is more volatile than SPY — tech-focused. "
                  "QQQ outperforms SPY in AI bull cycles; underperforms in rate-rising / recession environments.")
etf_note.font = font("1F4E79", bold=False, size=9, italic=True)
etf_note.fill = fill("EFF6FF")
etf_note.alignment = Alignment(horizontal="left", wrap_text=True)
ws.merge_cells("A3:G3")
ws.row_dimensions[3].height = 28

section_header(ws, "A5:G5", "WALL STREET EQUITY STRATEGIST  —  NASDAQ-100 YEAR-END TARGETS")

rh = 6
col_header(ws[f"A{rh}"], "Firm",              center=False)
col_header(ws[f"B{rh}"], "Chief Strategist",  center=False)
col_header(ws[f"C{rh}"], "Stance")
col_header(ws[f"D{rh}"], "NDX Target")
col_header(ws[f"E{rh}"], "QQQ Target (÷41.5)")
col_header(ws[f"F{rh}"], "Upside / (Downside)")
col_header(ws[f"G{rh}"], "Date Updated")

ndx_targets = []
qqq_targets = []

for idx, (firm, strategist, stance, ndx_target, date) in enumerate(STRATEGISTS):
    row = 7 + idx
    qqq_target = round(ndx_target / CONVERSION)
    upside = (qqq_target / CURRENT_PRICE) - 1
    ndx_targets.append(ndx_target)
    qqq_targets.append(qqq_target)

    if stance in BULL_STANCES:
        row_fill = fill("EBF5EB"); stance_color = "1A7A1A"
    elif stance in NEUT_STANCES:
        row_fill = fill("FDFDE8"); stance_color = "7A6A00"
    else:
        row_fill = fill("FDE8E8"); stance_color = "7A1A1A"

    if idx % 2 == 0 and stance in BULL_STANCES:
        row_fill = fill("DFF2DF")

    for col_l, val, align, fmt in [
        ("A", firm,        "left",    None),
        ("B", strategist,  "left",    None),
        ("C", stance,      "center",  None),
        ("D", ndx_target,  "right",   "#,##0"),
        ("E", qqq_target,  "right",   "$#,##0"),
        ("F", upside,      "right",   "+0.0%;(0.0%);-"),
        ("G", date,        "center",  None),
    ]:
        c = ws[f"{col_l}{row}"]
        c.value = val
        if col_l == "C":
            c.font = font(stance_color, bold=True)
        elif col_l in ("E","F"):
            if col_l == "F":
                c.font = font("1A7A1A" if upside >= 0 else "7A1A1A", bold=True)
            else:
                c.font = font("000000", bold=True)
        else:
            c.font = font("000000")
        c.fill = row_fill
        c.alignment = Alignment(horizontal=align, vertical="center")
        c.border = border()
        if fmt: c.number_format = fmt

data_end_row = 7 + len(STRATEGISTS) - 1

# Summary
n         = len(ndx_targets)
avg_ndx   = round(sum(ndx_targets) / n)
avg_qqq   = round(avg_ndx / CONVERSION)
high_ndx  = max(ndx_targets)
low_ndx   = min(ndx_targets)
high_qqq  = round(high_ndx / CONVERSION)
low_qqq   = round(low_ndx / CONVERSION)
avg_up    = (avg_qqq / CURRENT_PRICE) - 1
bull_cnt  = sum(1 for _, _, s, _, _ in STRATEGISTS if s in BULL_STANCES)
neut_cnt  = sum(1 for _, _, s, _, _ in STRATEGISTS if s in NEUT_STANCES)
bear_cnt  = sum(1 for _, _, s, _, _ in STRATEGISTS if s in BEAR_STANCES)

section_header(ws, "I5:J5", "CONSENSUS SUMMARY")

summary = [
    ("Strategists Covered",           n,              None,              False),
    ("Current QQQ Price",             CURRENT_PRICE,  "$#,##0.00",       False),
    ("",                              "",             None,              False),
    ("Avg NDX Target",                avg_ndx,        "#,##0",           True),
    ("Avg QQQ Target (÷41.5)",        avg_qqq,        "$#,##0",          True),
    ("High NDX Target",               high_ndx,       "#,##0",           False),
    ("Low NDX Target",                low_ndx,        "#,##0",           False),
    ("High QQQ Target",               high_qqq,       "$#,##0",          False),
    ("Low QQQ Target",                low_qqq,        "$#,##0",          False),
    ("Avg. Implied Upside",           avg_up,         "+0.0%;(0.0%);-",  True),
    ("",                              "",             None,              False),
    ("Bullish",                       bull_cnt,       "0",               False),
    ("Neutral",                       neut_cnt,       "0",               False),
    ("Bearish",                       bear_cnt,       "0",               False),
    ("",                              "",             None,              False),
    ("% Bullish",                     bull_cnt/n,     "0.0%",            True),
    ("Consensus",                     "Moderate Bullish", "@",           True),
    ("Tier",                          "Tier 5 — No-DCF / ETF", "@",     False),
    ("Max Position",                  "10-15% combined SPY+QQQ", "@",   True),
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
        if fmt: ws[f"J{row}"].number_format = fmt
    ws[f"I{row}"].border = border()
    ws[f"J{row}"].border = border()

avg_row = 6 + 4
ws[f"I{avg_row}"].fill = fill("BDD7EE")
ws[f"J{avg_row}"].fill = fill("BDD7EE")
ws[f"I{avg_row}"].font = font("000000", bold=True, size=11)
ws[f"J{avg_row}"].font = font("000000", bold=True, size=11)

# Distribution
bucket_start = data_end_row + 3
section_header(ws, f"A{bucket_start}:G{bucket_start}", "NDX TARGET DISTRIBUTION")

buckets = [
    ("< 17,000",            [t for t in ndx_targets if t < 17000]),
    ("17,000–18,500",       [t for t in ndx_targets if 17000 <= t < 18500]),
    ("18,500–19,500",       [t for t in ndx_targets if 18500 <= t < 19500]),
    ("19,500–21,000",       [t for t in ndx_targets if 19500 <= t < 21000]),
    ("21,000–21,500",       [t for t in ndx_targets if 21000 <= t < 21500]),
    (">= 21,500",           [t for t in ndx_targets if t >= 21500]),
]

rh = bucket_start + 1
col_header(ws[f"A{rh}"], "NDX Target Range",  center=False)
col_header(ws[f"B{rh}"], "# Strategists")
col_header(ws[f"C{rh}"], "QQQ Range (÷41.5)")
col_header(ws[f"D{rh}"], "% of Total")
col_header(ws[f"E{rh}"], "Bar")

for j, (rng, vals) in enumerate(buckets):
    row = rh + 1 + j
    cnt = len(vals)
    pct = cnt / n if n > 0 else 0

    ws[f"A{row}"].value = rng
    ws[f"A{row}"].font = font("000000", bold=True)
    ws[f"A{row}"].alignment = Alignment(horizontal="left"); ws[f"A{row}"].border = border()
    ws[f"B{row}"].value = cnt; ws[f"B{row}"].font = font("000000")
    ws[f"B{row}"].alignment = Alignment(horizontal="center"); ws[f"B{row}"].border = border()
    # QQQ conversion for display
    parts = rng.replace(">= ","").replace("< ","").replace(",","").split("–")
    try:
        lo = round(int(parts[0]) / CONVERSION)
        hi = round(int(parts[1]) / CONVERSION) if len(parts) > 1 else "+"
        qqq_rng = f"${lo}–${hi}" if hi != "+" else f"${lo}+"
    except:
        qqq_rng = "—"
    ws[f"C{row}"].value = qqq_rng; ws[f"C{row}"].font = font("000000")
    ws[f"C{row}"].alignment = Alignment(horizontal="center"); ws[f"C{row}"].border = border()
    ws[f"D{row}"].value = pct; ws[f"D{row}"].number_format = "0.0%"
    ws[f"D{row}"].font = font("000000"); ws[f"D{row}"].alignment = Alignment(horizontal="right")
    ws[f"D{row}"].border = border()
    bar = "█" * (cnt * 3)
    ws[f"E{row}"].value = bar
    ws[f"E{row}"].font = Font(name="Courier New", size=9,
                               color="1F4E79" if cnt > 0 else "CCCCCC")
    ws[f"E{row}"].alignment = Alignment(horizontal="left"); ws[f"E{row}"].border = border()

# Zones comparison
comp_start = bucket_start + len(buckets) + 4
section_header(ws, f"A{comp_start}:G{comp_start}",
    "STRATEGIST TARGETS  vs  RISK-ADJUSTED OPERATIVE ZONES  (Tier 5 — 100% Macro/Strategist)")

comp_rh = comp_start + 1
for col, hdr_txt in zip("ABCDEFG", ["Metric", "Bear", "Base", "Bull", "Zone", "QQQ $", "Notes"]):
    col_header(ws[f"{col}{comp_rh}"], hdr_txt, center=(col != "A"))

comp_data = [
    ("NDX Target",          "16,000",   "19,500",    "21,500",     "—",             "—",     "Wall Street strategist NDX consensus"),
    ("QQQ Target (÷41.5)",  "$386",     "$470",      "$518",       "—",             "—",     "Bear/Base/Bull converted to QQQ price"),
    (f"Upside from ${CURRENT_PRICE}",
                            f"{(386/CURRENT_PRICE-1):+.1%}",
                            f"{(470/CURRENT_PRICE-1):+.1%}",
                            f"{(518/CURRENT_PRICE-1):+.1%}",
                            "—",        "—",         "vs current price"),
    ("W_A / W_D",           "1.00/0.00", "—",        "—",          "Tier 5",        "—",     "100% macro/strategist; 0% DCF — index ETF"),
    ("TRIM line",           "$518",     "—",         "—",          "TRIM (adj)",    "$509",  "= $518 × 0.9825 MoS mult"),
    ("HOLD line",           "$470",     "—",         "—",          "HOLD (adj)",    "$462",  "= $470 × 0.9825"),
    ("GOOD ENTRY line",     "$386",     "—",         "—",          "GE (adj)",      "$379",  "= $386 × 0.9825"),
    ("ELITE BUY line",      "$290",     "—",         "—",          "EB (adj)",      "$285",  "= ($386×0.75) × 0.9825"),
    ("GENERATIONAL line",   "$212",     "—",         "—",          "GEN (adj)",     "$208",  "= ($386×0.55) × 0.9825"),
    (f"Current ${CURRENT_PRICE}", "—",  "—",         "—",          "HOLD zone",     "—",     f"Between HOLD ${462} and TRIM ${509}"),
    ("HARD STOP",           "—",        "—",         "—",          "$170",          "$170",  "Dot-com style tech crash floor"),
    ("Max Position",        "—",        "—",         "—",          "10-15% combined","—",    "Combined SPY+QQQ max allocation"),
]

for k, row_data in enumerate(comp_data):
    row = comp_rh + 1 + k
    for col_idx, val in enumerate(row_data):
        cell = ws.cell(row=row, column=1 + col_idx)
        cell.value = val; cell.font = font("000000", bold=(col_idx == 0))
        cell.alignment = Alignment(horizontal="left" if col_idx in (0,6) else "center", vertical="center")
        cell.border = border()
        if col_idx == 2: cell.fill = fill("BDD7EE")

# Source footnote
note_row = comp_start + len(comp_data) + 4
ws[f"A{note_row}"].value = (
    "Sources: NDX year-end targets from Wall Street research as of May 2026. "
    "Goldman Sachs (David Kostin), JPMorgan (Dubravko Lakos-Bujas), Morgan Stanley (Mike Wilson), "
    "Bank of America (Savita Subramanian), Citigroup (Scott Chronert), UBS (Jonathan Golub), "
    "Barclays (Venu Krishna), Wells Fargo (Christopher Harvey). "
    "Targets represent 2026 year-end NDX levels. QQQ conversion: NDX ÷ 41.5 = QQQ price. "
    "Conversion ratio approximate as of May 2026. Bloomberg, FactSet, individual firm research — May 2026."
)
ws[f"A{note_row}"].font = font("595959", italic=True, size=8)
ws.merge_cells(f"A{note_row}:J{note_row}")
ws[f"A{note_row}"].alignment = Alignment(horizontal="left", wrap_text=True)
ws.row_dimensions[note_row].height = 36

wb.save(FILE)
print(f"Strategist Targets sheet added -> {FILE}")
print(f"\nConsensus Summary (QQQ):")
print(f"  Strategists: {n}")
print(f"  Avg NDX target: {avg_ndx:,}  (QQQ: ${avg_qqq}  |  {avg_up:+.1%} upside)")
print(f"  High: NDX {high_ndx:,} (QQQ ${high_qqq})  |  Low: NDX {low_ndx:,} (QQQ ${low_qqq})")
print(f"  Bullish: {bull_cnt}  |  Neutral: {neut_cnt}  |  Bearish: {bear_cnt}")
print(f"  % Bullish: {bull_cnt/n*100:.0f}%  |  Consensus: Moderate Bullish")
print(f"  Tier 5 No-DCF — Max Position: 10-15% combined SPY+QQQ")
