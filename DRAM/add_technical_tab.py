#!/usr/bin/env python3
"""
DRAM add_technical_tab.py
Adds / replaces the "Key Levels" sheet in DRAM_Holdings_Model_2026-05-24.xlsx.
NOTE: ETF launched April 2, 2026 — only ~7 weeks of price history.
All levels are since-inception analysis; traditional long-term MAs not yet computable.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

WORKBOOK   = Path(__file__).parent / "DRAM_Holdings_Model.xlsx"
SHEET_NAME = "Key Levels"
TNR        = "Times New Roman"

CURRENT_PRICE   = 52.82
INCEPTION_PRICE = 27.00
ATH             = 56.38   # all-time high = 52W high
ATL             = 26.14   # all-time low ≈ inception ≈ 52W low
DATE            = "May 24, 2026"
INCEPTION_DATE  = "April 2, 2026"

# ── Style Helpers ─────────────────────────────────────────────────────────────
def font(color="000000", bold=False, size=10, italic=False):
    return Font(name=TNR, size=size, bold=bold, color=color, italic=italic)

def _fill(h):
    return PatternFill("solid", fgColor=h)

def _bd():
    s = Side(style="thin")
    return Border(left=s, right=s, top=s, bottom=s)

def sec(ws, r, text, cols=7):
    c = ws.cell(row=r, column=1, value=text)
    c.font = Font(name=TNR, bold=True, size=11, color="FFFFFF")
    c.fill = _fill("1F4E79")
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=cols)
    ws.row_dimensions[r].height = 18

def hdr(ws, r, labels):
    for j, txt in enumerate(labels, start=1):
        c = ws.cell(row=r, column=j, value=txt)
        c.font = Font(name=TNR, bold=True, size=10)
        c.fill = _fill("D9E1F2")
        c.alignment = Alignment(horizontal="center")
        c.border = _bd()

def row_data(ws, r, cols_vals, bg=None):
    for j, vv in enumerate(cols_vals, start=1):
        c = ws.cell(row=r, column=j, value=vv)
        c.font = Font(name=TNR, size=10)
        c.alignment = Alignment(horizontal="left" if j in (2, 5) else "center",
                                 wrap_text=(j == 5))
        c.border = _bd()
        if bg:
            c.fill = _fill(bg)

# ── Build / Replace Sheet ─────────────────────────────────────────────────────
wb = openpyxl.load_workbook(WORKBOOK)
if SHEET_NAME in wb.sheetnames:
    del wb[SHEET_NAME]

idx = min(4, len(wb.sheetnames))
ws = wb.create_sheet(SHEET_NAME, idx)

ws.column_dimensions["A"].width = 22
ws.column_dimensions["B"].width = 12
ws.column_dimensions["C"].width = 12
ws.column_dimensions["D"].width = 16
ws.column_dimensions["E"].width = 55
ws.column_dimensions["F"].width = 8
ws.column_dimensions["G"].width = 8

ws["A1"].value = "ROUNDHILL MEMORY ETF (DRAM) — KEY LEVELS (SINCE-INCEPTION CHART ANALYSIS)"
ws["A1"].font = font("000000", bold=True, size=13)
ws.merge_cells("A1:G1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22

ws["A2"].value = (f"Date: {DATE}  |  Current: ${CURRENT_PRICE:.2f}  |  ATH: ${ATH:.2f}  |  "
                  f"ATL: ${ATL:.2f}  |  Inception: ${INCEPTION_PRICE:.2f} ({INCEPTION_DATE})  |  "
                  f"⚠ Only 7 weeks of price history — all levels are since-inception analysis")
ws["A2"].font = font("000000", italic=True, size=9)
ws.merge_cells("A2:G2")
ws["A2"].alignment = Alignment(horizontal="center")

# ── Section 1: Price Overview ──────────────────────────────────────────────────
sec(ws, 4, "PRICE OVERVIEW & TREND", 7)
hdr(ws, 5, ["Metric", "Value", "", "Metric", "Value", "", ""])
overview = [
    ("Current Price",   f"${CURRENT_PRICE:.2f}",  "Since Inception",  f"+{(CURRENT_PRICE/INCEPTION_PRICE-1)*100:.1f}%"),
    ("ATH (All-Time High)", f"${ATH:.2f}",         "vs ATH",           f"{(CURRENT_PRICE/ATH-1)*100:.1f}%  ({(ATH - CURRENT_PRICE):.2f} below ATH)"),
    ("ATL (All-Time Low)",  f"${ATL:.2f}",          "vs ATL",           f"+{(CURRENT_PRICE/ATL-1)*100:.1f}%  ({(CURRENT_PRICE - ATL):.2f} above ATL)"),
    ("Inception Price", f"${INCEPTION_PRICE:.2f}",  "Inception Date",   INCEPTION_DATE),
    ("Fund Age",        "7 weeks",                  "Exchange",         "CBOE (NYSEARCA)"),
    ("AUM",             "$10.47B",                  "Trend (7W)",       "Strong uptrend from inception — near ATH"),
]
for i, (l1, v1, l2, v2) in enumerate(overview):
    r = 6 + i
    c1 = ws.cell(row=r, column=1, value=l1)
    c1.font = font("000000", bold=True)
    c1.fill = _fill("F2F2F2")
    c1.border = _bd()
    c1.alignment = Alignment(horizontal="left")
    c2 = ws.cell(row=r, column=2, value=v1)
    c2.font = font("000000", bold=True)
    c2.fill = _fill("F2F2F2")
    c2.border = _bd()
    c2.alignment = Alignment(horizontal="center")
    ws.cell(row=r, column=3).border = _bd()
    ws.cell(row=r, column=3).fill = _fill("F2F2F2")
    c3 = ws.cell(row=r, column=4, value=l2)
    c3.font = font("000000", bold=True)
    c3.fill = _fill("F2F2F2")
    c3.border = _bd()
    c3.alignment = Alignment(horizontal="left")
    c4 = ws.cell(row=r, column=5, value=v2)
    c4.font = font("000000")
    c4.fill = _fill("F2F2F2")
    c4.border = _bd()
    c4.alignment = Alignment(horizontal="left")
    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=7)
    for col in [6, 7]:
        ws.cell(row=r, column=col).fill = _fill("F2F2F2")
        ws.cell(row=r, column=col).border = _bd()

# ── Section 2: Support Levels ──────────────────────────────────────────────────
r_sup = 6 + len(overview) + 2
sec(ws, r_sup, "SUPPORT LEVELS  (since-inception analysis — 7 weeks of price history)", 7)
hdr(ws, r_sup+1, ["Level", "Price", "Type", "Strength", "Notes / Context", "", ""])
ws.merge_cells(start_row=r_sup+1, start_column=5, end_row=r_sup+1, end_column=7)

supports = [
    ("Current price floor", 52.82, "Price",        "Real-time", "Current price — S3 level from technical analysis ($52.83); holding current consolidation area", "FEF9C3"),
    ("$50 round number",    50.00, "Psychological","Moderate",  "First major round number below current; likely buy-the-dip target on any pullback", "D1FAE5"),
    ("~$48 consolidation",  48.00, "Chart",        "Moderate",  "Brief consolidation zone from early-to-mid May 2026; prior resistance turned support", "D1FAE5"),
    ("~$44 May low",        44.00, "Chart",        "Moderate",  "Early May pullback level; represents first meaningful correction from the initial surge", "D1FAE5"),
    ("~$38 April high",     38.00, "Chart",        "Moderate",  "Late-April resistance area; now potential support from Apr move. First test of buying conviction.", "FEF9C3"),
    ("$35 bear scenario",   35.00, "Fundamental",  "Strong",    "Bear cycle scenario floor; round number + bears would step in near inception return level", "FED7AA"),
    ("$30 psychological",   30.00, "Psychological","Moderate",  "10% above inception; strong psychological floor; significant discount to current", "FED7AA"),
    ("$27 inception",       27.00, "Inception",    "Ultimate",  "IPO / inception price (April 2, 2026). Ultimate support — below here is complete cycle failure", "FEE2E2"),
]

for i, (level, price, ltype, strength, notes, bg) in enumerate(supports):
    r = r_sup + 2 + i
    is_current = abs(price - CURRENT_PRICE) < 1
    row_data(ws, r, [level, f"${price:.2f}", ltype, strength, notes, "", ""], bg=bg)
    if is_current:
        ws.cell(row=r, column=1).font = font("000000", bold=True)
        ws.cell(row=r, column=2).font = font("000000", bold=True)
    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=7)
    for col in [5, 6, 7]:
        ws.cell(row=r, column=col).fill = _fill(bg)
        ws.cell(row=r, column=col).border = _bd()

# ── Section 3: Resistance Levels ──────────────────────────────────────────────
r_res = r_sup + 2 + len(supports) + 2
sec(ws, r_res, "RESISTANCE LEVELS", 7)
hdr(ws, r_res+1, ["Level", "Price", "Type", "Strength", "Notes / Context", "", ""])
ws.merge_cells(start_row=r_res+1, start_column=5, end_row=r_res+1, end_column=7)

resistances = [
    ("R1 technical",     54.92, "Technical",     "Near-term",  "R1 from short-term technical analysis; first resistance above current", "FEF9C3"),
    ("R2 technical",     55.30, "Technical",     "Near-term",  "R2 technical level; cluster with R1 and ATH creates strong resistance zone", "FEF9C3"),
    ("R3 technical",     55.97, "Technical",     "Near-term",  "R3 technical level — just below all-time high; breakout would be bullish signal", "FEF9C3"),
    ("All-Time High",    56.38, "ATH",           "Strong",     "All-time high (also 52W high). Breakout above here = price discovery mode", "FEE2E2"),
    ("$60 psychological",60.00, "Psychological", "Moderate",   "Round number resistance; aligns with HOLD line from buying entries framework", "FEE2E2"),
    ("$65 base scenario",65.00, "Fundamental",   "Strong",     "Base scenario fair value (before risk-adj). Analyst-implied ETF price at base cycle", "FEE2E2"),
    ("$70 HOLD line",    70.00, "Fundamental",   "Strong",     "Risk-adjusted HOLD line from buying entries — full base scenario valuation", "FEE2E2"),
    ("$75 mid-bull",     75.00, "Fundamental",   "Moderate",   "Mid-point between base and bull; represents meaningful appreciation from current", "FEE2E2"),
    ("$87.75 TRIM line", 87.75, "Fundamental",   "Key target", "Risk-adjusted TRIM line — bull scenario ceiling; consider reducing at this level", "FCA5A5"),
    ("$100 bull target", 100.00,"Fundamental",   "Bull case",  "Bull scenario: HBM super-cycle 2028+; ETF 4× from inception at this level", "FCA5A5"),
]

for i, (level, price, ltype, strength, notes, bg) in enumerate(resistances):
    r = r_res + 2 + i
    row_data(ws, r, [level, f"${price:.2f}", ltype, strength, notes, "", ""], bg=bg)
    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=7)
    for col in [5, 6, 7]:
        ws.cell(row=r, column=col).fill = _fill(bg)
        ws.cell(row=r, column=col).border = _bd()

# ── Section 4: Moving Averages (Limited — 7 weeks only) ───────────────────────
r_ma = r_res + 2 + len(resistances) + 2
sec(ws, r_ma, "MOVING AVERAGES  (⚠ Limited — ETF only 7 weeks old; traditional MAs require more data)", 7)
hdr(ws, r_ma+1, ["MA", "Est. Level", "Status vs Price", "Notes", "", "", ""])
ws.merge_cells(start_row=r_ma+1, start_column=4, end_row=r_ma+1, end_column=7)

mas = [
    ("10-Day MA",  "~$51.50", "Price above ↑", "Short-term momentum; price holding above 10D — bullish near-term trend intact"),
    ("20-Day MA",  "~$49.00", "Price above ↑", "Medium-term trend; price comfortably above 20D — bullish. Pullback to 20D = normal"),
    ("50-Day MA",  "~$42.00", "Price above ↑", "Est. only — ETF has ~35 trading days; 50D approximated from price history"),
    ("100-Day MA", "N/A",     "Cannot compute", "ETF only 7 weeks old (35 trading days) — 100D MA requires ~5 months of data"),
    ("200-Day MA", "N/A",     "Cannot compute", "Cannot compute — ETF requires ~10 months of data. Check back Q1 2027"),
    ("Since-Inception VWAP", "~$41.00", "Price above ↑", "Est. based on +95% gain from $27. VWAP anchors institutional basis; strong support"),
]

for i, (ma, level, status, note) in enumerate(mas):
    r = r_ma + 2 + i
    bg = "D1FAE5" if "above" in status else ("FEE2E2" if "below" in status else "F3F4F6")
    row_data(ws, r, [ma, level, status, note, "", "", ""], bg=bg)
    ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=7)
    for col in [4, 5, 6, 7]:
        ws.cell(row=r, column=col).fill = _fill(bg)
        ws.cell(row=r, column=col).border = _bd()

# ── Section 5: Chart Patterns / Price Structure ───────────────────────────────
r_cp = r_ma + 2 + len(mas) + 2
sec(ws, r_cp, "PRICE STRUCTURE (SINCE INCEPTION)  —  7-WEEK ANALYSIS", 7)
hdr(ws, r_cp+1, ["Phase", "Approximate Dates", "Price Range", "Description", "", "", ""])
ws.merge_cells(start_row=r_cp+1, start_column=4, end_row=r_cp+1, end_column=7)

phases = [
    ("Phase 1: Launch",   "Apr 2–11, 2026",  "$27 → $38", "Initial launch surge; strong inflows. ETF gained $1B AUM in 10 days. Rapid momentum buying from launch", "DBEAFE"),
    ("Phase 2: Surge",    "Apr 11–28, 2026", "$38 → $50", "Continued momentum driven by SK Hynix Q1 2026 earnings (+405% YoY op profit, Apr 23) and MU guidance", "D1FAE5"),
    ("Phase 3: Pause",    "Late Apr – May 5","$50 → $46", "Brief consolidation; profit-taking. Normal pause after rapid 85%+ gain in 3 weeks. Held above $44", "FEF9C3"),
    ("Phase 4: Recovery", "May 5–15, 2026",  "$46 → $53", "Resumed uptrend on continued HBM/memory bullish news. Approaching ATH zone $54-56", "D1FAE5"),
    ("Phase 5: Current",  "May 15–24, 2026", "~$53",      "Near ATH consolidation. Trying to break $54.92–$56.38 resistance. Key technical inflection", "FEF9C3"),
]

for i, (phase, dates, price_range, desc, bg) in enumerate(phases):
    r = r_cp + 2 + i
    row_data(ws, r, [phase, dates, price_range, desc, "", "", ""], bg=bg)
    ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=7)
    for col in [4, 5, 6, 7]:
        ws.cell(row=r, column=col).fill = _fill(bg)
        ws.cell(row=r, column=col).border = _bd()
    ws.row_dimensions[r].height = 30

# ── Section 6: Scenarios ───────────────────────────────────────────────────────
r_sc = r_cp + 2 + len(phases) + 2
sec(ws, r_sc, "PRICE SCENARIOS", 7)
hdr(ws, r_sc+1, ["Scenario", "Trigger", "Price Target", "Key Level", "Notes", "", ""])
ws.merge_cells(start_row=r_sc+1, start_column=5, end_row=r_sc+1, end_column=7)

scenarios = [
    ("Bull — ATH Breakout",
     "Micron Q3 beat + guide raise (June 2026)",
     "$60–$75",
     f"Break above ATH ${ATH:.2f}",
     "Clear ATH $56.38 → price discovery. Next logical target $60 (round), then $65 (base scenario fair value). "
     "Bull catalyst: MU Q3 FY26 earnings beat with $35B+ revenue and raised FY26 guide.",
     "DBEAFE"),
    ("Base — Consolidation Near ATH",
     "Memory cycle data remains positive; no new negative catalysts",
     "$48–$56",
     "Support $50; Resistance $56.38",
     "ETF consolidates in $48–$56 range for 4-6 weeks. Healthy digestion of 95% gains. "
     "SK Hynix Q2 2026 earnings (July) provides next catalyst for breakout.",
     "D1FAE5"),
    ("Bear — Pullback to Support",
     "MU guides below $33.5B or margin compression signal",
     "$38–$46",
     "50D MA support ~$42",
     "Meaningful pullback (15-25%) to re-test early May levels and 50D MA. "
     "Not a thesis break at these levels — just digestion. GOOD ENTRY zone becomes relevant.",
     "FEF9C3"),
    ("Ultra-Bear — Cycle Concern",
     "Multiple simultaneous: MU miss + AI capex cut + Samsung HBM4 cert",
     "$27–$35",
     "Hard Stop $31.50; inception $27",
     "Deep pullback toward bear scenario floor. Memory cycle concerns materializing. "
     "Hard stop at $31.50 (90% of $35 bear scenario). Below inception = full thesis re-evaluation.",
     "FEE2E2"),
]

for i, (scen, trigger, target, key_level, notes, bg) in enumerate(scenarios):
    r = r_sc + 2 + i
    row_data(ws, r, [scen, trigger, target, key_level, notes, "", ""], bg=bg)
    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=7)
    for col in [5, 6, 7]:
        ws.cell(row=r, column=col).fill = _fill(bg)
        ws.cell(row=r, column=col).border = _bd()
    ws.row_dimensions[r].height = 48

# ── Section 7: Quick Reference Price Map ─────────────────────────────────────
r_qr = r_sc + 2 + len(scenarios) + 2
sec(ws, r_qr, "QUICK REFERENCE PRICE MAP", 7)

price_map = [
    ("$100.00", "Bull scenario — HBM super-cycle 2028+",         "BULL",      "FCA5A5"),
    ("$87.75",  "TRIM line (risk-adjusted bull ceiling)",         "TRIM",      "FCA5A5"),
    ("$75.00",  "Mid-bull level — intermediate bull target",      "BULL MID",  "FEE2E2"),
    ("$70.00",  "Base scenario / HOLD line (risk-adj)",           "HOLD",      "DBEAFE"),
    ("$65.00",  "Base fair value (pre-risk-adj)",                 "BASE",      "DBEAFE"),
    ("$61.43",  "Risk-adj HOLD lower bound (buying entries)",     "HOLD LINE", "DBEAFE"),
    ("$56.38",  "ALL-TIME HIGH / 52W HIGH / Key breakout",        "ATH",       "FEE2E2"),
    ("$54.92",  "R1 — first resistance above current",           "R1",        "FEF9C3"),
    ("$52.82",  "★ CURRENT PRICE",                                "CURRENT",   "A7F3D0"),
    ("$50.00",  "Round number support",                           "SUPPORT",   "D1FAE5"),
    ("$48.00",  "May consolidation support",                      "SUPPORT",   "D1FAE5"),
    ("$44.00",  "Early May pullback low",                         "SUPPORT",   "D1FAE5"),
    ("$38.00",  "Late April resistance-turned-support",           "SUPPORT",   "D1FAE5"),
    ("$35.00",  "Bear scenario floor / round number",             "BEAR",      "FED7AA"),
    ("$31.50",  "Hard stop (Bear × 0.90)",                        "HARD STOP", "FEE2E2"),
    ("$27.00",  "Inception price / all-time low",                 "INCEPTION", "FEE2E2"),
]

hdr(ws, r_qr+1, ["Price", "Level Name", "", "Zone", "", "", ""])
ws.merge_cells(start_row=r_qr+1, start_column=3, end_row=r_qr+1, end_column=5)
ws.merge_cells(start_row=r_qr+1, start_column=6, end_row=r_qr+1, end_column=7)

for i, (price, name, zone, bg) in enumerate(price_map):
    r = r_qr + 2 + i
    is_current = "CURRENT" in zone
    c1 = ws.cell(row=r, column=1, value=price)
    c1.font = Font(name=TNR, size=10, bold=is_current)
    c1.fill = _fill(bg)
    c1.border = _bd()
    c1.alignment = Alignment(horizontal="center")
    c2 = ws.cell(row=r, column=2, value=name)
    c2.font = Font(name=TNR, size=10, bold=is_current)
    c2.fill = _fill(bg)
    c2.border = _bd()
    c2.alignment = Alignment(horizontal="left")
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
    for col in [3, 4, 5]:
        ws.cell(row=r, column=col).fill = _fill(bg)
        ws.cell(row=r, column=col).border = _bd()
    c3 = ws.cell(row=r, column=6, value=zone)
    c3.font = Font(name=TNR, size=10, bold=is_current)
    c3.fill = _fill(bg)
    c3.border = _bd()
    c3.alignment = Alignment(horizontal="center")
    ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=7)
    ws.cell(row=r, column=7).fill = _fill(bg)
    ws.cell(row=r, column=7).border = _bd()

wb.save(WORKBOOK)
print(f"Key Levels tab added → {WORKBOOK}")
