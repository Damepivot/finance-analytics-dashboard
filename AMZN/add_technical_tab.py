#!/usr/bin/env python3
"""
AMZN add_technical_tab.py
Adds a "Key Levels" tab to the AMZN DCF workbook.
Focus: weekly chart — support, resistance, open gaps, moving averages, scenarios.
Post-Q1 2026 earnings gap-up: stock surged from ~$237 pre-earnings to ATH $278.56 (May 6, 2026).
Current: near ATH after record Q1 beat (EPS $2.78 vs $1.64 est, AWS +28%, 13.1% OI margin).
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
import os

WORKBOOK   = Path(__file__).parent / "AMZN_DCF_Model.xlsx"
SHEET_NAME = "Key Levels"

TICKER        = "AMZN"
CURRENT_PRICE = 273.50
DATE          = "May 24, 2026"
WEEK_52_HIGH  = 278.56   # All-time high close (May 6, 2026) post-Q1 beat
WEEK_52_LOW   = 196.00   # 52-week low (late 2025 pullback; macro/tariff fears)
TREND         = "Near ATH / Post-Q1 earnings rally consolidation"
TREND_DETAIL  = ("Stock rallied from 52W low of $196 to ATH $278.56 (May 6) after record Q1 2026 results "
                 "(Apr 29): EPS $2.78 vs $1.64 est (+69%), AWS +28% (15-quarter high), 13.1% OI margin (all-time). "
                 "Now consolidating ~$265-278 below ATH. "
                 "Next catalyst: Q2 2026 earnings expected late July 2026.")

# Weekly MAs (approximate, May 2026)
MA_10W  = 255.0   # 10-week MA — pulled higher by Q1 earnings gap-up
MA_20W  = 243.0   # 20-week MA — intermediate trend support
MA_40W  = 228.0   # 40-week (~50W) MA — structural support
MA_200W = 192.0   # 200-week MA — long-term structural support (near 52W low)

# Support levels (descending from current)
SUPPORTS = [
    (265.0,  "Post-ATH consolidation base",
     "Stock consolidating $265-278 below ATH. First support after any ATH rejection. Watch weekly close below."),
    (255.0,  "10-week MA / Q1 earnings gap-up zone",
     "10W MA ~$255. Also the bottom of the Apr 29 earnings gap-up. Key support — break signals momentum reversal."),
    (247.0,  "Pre-Q2 guidance confidence level",
     "Multiple analyst clusters $245-250. Natural buyer support if Q2 guide confidence wavers."),
    (243.0,  "20-week MA",
     "20W MA ~$243. Intermediate-term trend support. Weekly close below signals correction underway."),
    (237.0,  "Pre-Q1 earnings trading base / gap fill lower edge",
     "Pre-earnings base. Q1 earnings gap-up from ~$237 to ~$255+. Gap fill zone $237-$255 still partially open."),
    (228.0,  "40-week MA / GOOD ENTRY zone upper",
     "40W MA ~$228 converges with risk-adjusted GOOD ENTRY zone. Structural support + valuation support."),
    (220.0,  "DA Davidson (Neutral) target / Strong GOOD ENTRY",
     "Street Low $220. DA Davidson Neutral — most cautious target. Strong technical + fundamental support."),
    (196.0,  "52-week low",
     "Annual structural floor. Break here = long-term bearish technical signal. Also near 200W MA support."),
]

# Resistance levels (ascending from current)
RESISTANCES = [
    (278.56, "52-week high / All-Time High",
     "ATH from May 6, 2026 post-Q1 beat. Next major test: Q2 2026 earnings (July 2026). "
     "Weekly close above ATH = breakout signal; confirms new technical uptrend."),
    (290.0,  "Goldman Sachs / Barclays / Wolfe targets",
     "Cluster of analyst targets at $288-295 (Goldman $290, Barclays $290, Wolfe $288, Raymond James $285). "
     "First major supply zone above ATH. Requires beat+raise in Q2 to sustain."),
    (295.0,  "Street consensus average",
     "35-analyst consensus average $295.06. Full fair value per consensus. "
     "Major supply — catalysts needed to sustain above this level."),
    (310.0,  "JPMorgan / Canaccord / KeyBanc cluster",
     "Multiple analysts $308-315 (JPM $330, Canaccord $330, KeyBanc $310, BTIG $308, Piper $315). "
     "Strong resistance; gap to current price requires multiple quarters of execution."),
    (330.0,  "JPMorgan / Canaccord / UBS top targets",
     "JPMorgan $330, Canaccord $330, UBS $333 — most aggressive post-Q1 targets. "
     "Bull case fair value for near-term. Requires continued AWS acceleration + AI monetization."),
    (370.0,  "Benchmark Street High",
     "Benchmark $370 (Buy) — AWS custom silicon (Trainium/Inferentia) + full AI platform monetization thesis. "
     "Long-term bull case; requires 2-3 years of execution on current AI investment cycle."),
]

# Open price gaps (weekly chart)
GAPS = [
    {
        "name":      "Q1 FY2026 Earnings Gap-Up",
        "date":      "Apr 29, 2026",
        "direction": "UP",
        "from_":     237.0,
        "to_":       257.0,
        "size_pct":  8.4,
        "status":    "OPEN (partially unfilled — lower portion)",
        "note":      ("Q1 FY2026 record beat drove gap-up from ~$237 pre-earnings to ~$257+ post-market. "
                      "Stock then continued to ATH $278.56 (May 6). "
                      "Gap zone $237-$257 is partially open — lower half remains technical support/target for any pullback. "
                      "Full gap fill unlikely unless macro deterioration; partial test ($255) possible in consolidation."),
    },
    {
        "name":      "Late 2025 Macro Selloff Gap-Down",
        "date":      "Nov-Dec 2025 (approx)",
        "direction": "DOWN",
        "from_":     240.0,
        "to_":       218.0,
        "size_pct":  9.2,
        "status":    "FILLED (rally through this zone in Q1 2026 recovery)",
        "note":      ("Tariff fears and macro uncertainty drove selling in late 2025, creating the $196 52W low. "
                      "The $218-240 zone was resistance on the way back up and is now support. "
                      "GOOD ENTRY zone ($234-$282) straddles this area — confirmed buyer support from recovery."),
    },
]

# ── Style helpers ─────────────────────────────────────────────────────────────
TNR = "Times New Roman"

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

def v(ws, r, col, value, fmt=None, bold=False, bg=None, align="center", wrap=False):
    c = ws.cell(row=r, column=col, value=value)
    c.font = Font(name=TNR, size=10, bold=bold)
    c.alignment = Alignment(horizontal=align, wrap_text=wrap)
    c.border = _bd()
    if fmt:
        c.number_format = fmt
    if bg:
        c.fill = _fill(bg)

# ── Build / replace sheet ─────────────────────────────────────────────────────
wb = openpyxl.load_workbook(WORKBOOK)
if SHEET_NAME in wb.sheetnames:
    del wb[SHEET_NAME]

idx = min(4, len(wb.sheetnames))
ws = wb.create_sheet(SHEET_NAME, idx)

ws.column_dimensions["A"].width = 32
ws.column_dimensions["B"].width = 14
ws.column_dimensions["C"].width = 16
ws.column_dimensions["D"].width = 10
ws.column_dimensions["E"].width = 10
ws.column_dimensions["F"].width = 10
ws.column_dimensions["G"].width = 38

# Title
ws["A1"].value = "AMAZON.COM, INC. (AMZN) — KEY LEVELS (WEEKLY CHART)"
ws["A1"].font = font("000000", bold=True, size=13)
ws.merge_cells("A1:G1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22

ws["A2"].value = (f"Date: {DATE}  |  Current: ${CURRENT_PRICE:.2f}  |  "
                  f"52W High: ${WEEK_52_HIGH:.2f}  |  52W Low: ${WEEK_52_LOW:.2f}  |  "
                  f"Trend: {TREND}")
ws["A2"].font = font("000000", italic=True, size=9)
ws.merge_cells("A2:G2")
ws["A2"].alignment = Alignment(horizontal="center")

# ── Section 1: Price Overview ─────────────────────────────────────────────────
sec(ws, 4, "PRICE OVERVIEW & TREND", 7)
hdr(ws, 5, ["Metric", "Value", "Context", "", "", "", ""])
ws.merge_cells(start_row=5, start_column=3, end_row=5, end_column=7)

overview = [
    ("Current Price",       f"${CURRENT_PRICE:.2f}",  TREND_DETAIL),
    ("52-Week High (ATH)",  f"${WEEK_52_HIGH:.2f}",   "May 6, 2026 — post-Q1 2026 record earnings rally. +42.1% from 52W low."),
    ("52-Week Low",         f"${WEEK_52_LOW:.2f}",    "Late 2025 selloff on tariff/macro fears. Full recovery since then."),
    ("From 52W High",       f"-{(1 - CURRENT_PRICE/WEEK_52_HIGH)*100:.1f}%", "Just below ATH; consolidating after record quarter. Minimal drawdown."),
    ("From 52W Low",        f"+{(CURRENT_PRICE/WEEK_52_LOW - 1)*100:.1f}%", "Strong recovery from lows; Q1 beat was the catalyst for final leg to ATH."),
    ("10-Week MA",          f"~${MA_10W:.0f}",        "Immediate support. Post-Q1 gap-up pulled 10W MA significantly higher."),
    ("20-Week MA",          f"~${MA_20W:.0f}",        "Intermediate support. Uptrending; stock well above 20W MA."),
    ("40-Week MA",          f"~${MA_40W:.0f}",        "~50W MA — structural support. Aligns with upper GOOD ENTRY zone."),
    ("200-Week MA",         f"~${MA_200W:.0f}",       "Long-term secular support. Near 52W low. Max fear zone."),
]
for i, (metric, val_txt, context) in enumerate(overview):
    r = 6 + i
    v(ws, r, 1, metric,  align="left", bold=True)
    v(ws, r, 2, val_txt, align="center", bold=True)
    ws.cell(row=r, column=3, value=context).font = font("595959", italic=True, size=9)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=7)

# ── Section 2: Support Levels ─────────────────────────────────────────────────
r_sup = 6 + len(overview) + 2
sec(ws, r_sup, "SUPPORT LEVELS  (descending from current)", 7)
hdr(ws, r_sup+1, ["Level", "Price", "Type", "Distance", "Strength", "", "Note"])

for i, (price, label_txt, note) in enumerate(SUPPORTS):
    r = r_sup + 2 + i
    dist = (price - CURRENT_PRICE) / CURRENT_PRICE
    is_current = abs(price - CURRENT_PRICE) < 5.0
    if price >= 250:
        strength = "Near-term"
    elif price >= 228:
        strength = "Strong"
    else:
        strength = "Critical"
    bg = "FFF9C4" if is_current else "FFFFFF"
    v(ws, r, 1, label_txt, align="left", bold=is_current, bg=bg)
    v(ws, r, 2, price, fmt="$#,##0.00", bold=True, bg=bg)
    v(ws, r, 3, "Support", bg=bg)
    v(ws, r, 4, dist, fmt="0.0%", bg=bg)
    v(ws, r, 5, strength, bold=is_current, bg=bg)
    ws.cell(row=r, column=6, value="").border = _bd()
    ws.cell(row=r, column=6).fill = _fill(bg)
    ws.cell(row=r, column=7, value=note).font = font("595959", italic=True, size=9)
    ws.cell(row=r, column=7).alignment = Alignment(horizontal="left", wrap_text=True)
    ws.cell(row=r, column=7).border = _bd()
    ws.cell(row=r, column=7).fill = _fill(bg)
    ws.row_dimensions[r].height = 30

# ── Section 3: Resistance Levels ─────────────────────────────────────────────
r_res = r_sup + 2 + len(SUPPORTS) + 2
sec(ws, r_res, "RESISTANCE LEVELS  (ascending from current)", 7)
hdr(ws, r_res+1, ["Level", "Price", "Type", "Distance", "Significance", "", "Note"])

for i, (price, label_txt, note) in enumerate(RESISTANCES):
    r = r_res + 2 + i
    dist = (price - CURRENT_PRICE) / CURRENT_PRICE
    if price <= 285:
        sig = "Near-term"
    elif price <= 310:
        sig = "Key"
    elif price <= 340:
        sig = "Strong"
    else:
        sig = "Long-term"
    v(ws, r, 1, label_txt, align="left")
    v(ws, r, 2, price, fmt="$#,##0.00", bold=True)
    v(ws, r, 3, "Resistance")
    v(ws, r, 4, dist, fmt="+0.0%")
    v(ws, r, 5, sig)
    ws.cell(row=r, column=6, value="").border = _bd()
    ws.cell(row=r, column=7, value=note).font = font("595959", italic=True, size=9)
    ws.cell(row=r, column=7).alignment = Alignment(horizontal="left", wrap_text=True)
    ws.cell(row=r, column=7).border = _bd()
    ws.row_dimensions[r].height = 30

# ── Section 4: Open Price Gaps ────────────────────────────────────────────────
r_gap = r_res + 2 + len(RESISTANCES) + 2
sec(ws, r_gap, "OPEN PRICE GAPS  (weekly chart)", 7)
hdr(ws, r_gap+1, ["Name", "Date", "Direction", "From", "To", "Size %", "Status / Note"])

for i, g in enumerate(GAPS):
    r = r_gap + 2 + i
    bg = "FEE2E2" if g["direction"] == "DOWN" else "DCFCE7"
    v(ws, r, 1, g["name"],       align="left",   bg=bg, bold=True)
    v(ws, r, 2, g["date"],       align="center", bg=bg)
    v(ws, r, 3, g["direction"],  align="center", bg=bg, bold=True)
    v(ws, r, 4, g["from_"],      fmt="$#,##0.00", bg=bg)
    v(ws, r, 5, g["to_"],        fmt="$#,##0.00", bg=bg)
    v(ws, r, 6, g["size_pct"]/100, fmt="0.0%",   bg=bg)
    ws.cell(row=r, column=7, value=g["note"]).font = font("595959", italic=True, size=9)
    ws.cell(row=r, column=7).alignment = Alignment(horizontal="left", wrap_text=True)
    ws.cell(row=r, column=7).border = _bd()
    ws.cell(row=r, column=7).fill = _fill(bg)
    ws.row_dimensions[r].height = 50

# ── Section 5: Scenarios ──────────────────────────────────────────────────────
r_sc = r_gap + 2 + len(GAPS) + 2
sec(ws, r_sc, "WEEKLY CHART SCENARIOS", 7)
hdr(ws, r_sc+1, ["Scenario", "Trigger", "Price Target", "Rating", "", "", "Key Watch"])
ws.merge_cells(start_row=r_sc+1, start_column=5, end_row=r_sc+1, end_column=6)

scenarios = [
    ("Bull: ATH Breakout",
     "Weekly close above $278.56 (current ATH); Q2 2026 beat+raise",
     "$295–$330",     "HOLD → approaching TRIM", "DCFCE7",
     "Q2 2026 earnings (July 2026): AWS sustains 25%+ growth, advertising $18B+, OI guidance raised. "
     "Stock breaks ATH to analyst consensus and beyond."),
    ("Base: ATH Consolidation",
     "Stock consolidates $255–$278; mild pullback then new highs on Q2 beat",
     "$265–$295",     "GOOD ENTRY → HOLD",       "FEF9C3",
     "Base case: Q2 meets guidance ($194-199B rev, $20-24B OI), AWS stays 25%+. "
     "Steady grind toward $295 consensus target over H2 2026."),
    ("Bear: Tariff-Driven Pullback",
     "Weekly close below $255 (10W MA); tariff escalation hits retail cost structure",
     "$234–$243",     "GOOD ENTRY zone",          "FEE2E2",
     "If tariffs materially compress retail margins (NA OI < 6%), stock revisits GOOD ENTRY floor $234. "
     "AWS story intact — this is a retail headwind, not a structural bear case."),
    ("Ultra-Bear: AWS Deceleration",
     "Weekly close below $220 (DA Davidson target); AWS growth < 20% for 2 quarters",
     "$150–$180 (ELITE BUY)", "Consider ELITE BUY zone", "FCA5A5",
     "If both AWS decelerates AND CapEx ROI disappoints, stock revisits ELITE BUY zone. "
     "Hard stop $61.20 (DCF Bear × 0.90) only activates in structural thesis break."),
]

for i, (name, trigger, target, rating, bg, watch) in enumerate(scenarios):
    r = r_sc + 2 + i
    v(ws, r, 1, name,    align="left",  bold=True, bg=bg)
    v(ws, r, 2, trigger, align="left",  bg=bg, wrap=True)
    v(ws, r, 3, target,  align="center", bold=True, bg=bg)
    v(ws, r, 4, rating,  align="center", bg=bg)
    ws.cell(row=r, column=5, value="").border = _bd()
    ws.cell(row=r, column=5).fill = _fill(bg)
    ws.cell(row=r, column=6, value="").border = _bd()
    ws.cell(row=r, column=6).fill = _fill(bg)
    ws.cell(row=r, column=7, value=watch).font = font("595959", italic=True, size=9)
    ws.cell(row=r, column=7).alignment = Alignment(horizontal="left", wrap_text=True)
    ws.cell(row=r, column=7).border = _bd()
    ws.cell(row=r, column=7).fill = _fill(bg)
    ws.row_dimensions[r].height = 45

# ── Section 6: Quick Reference Price Map ─────────────────────────────────────
r_qr = r_sc + 2 + len(scenarios) + 2
sec(ws, r_qr, "QUICK REFERENCE PRICE MAP", 7)
qr_items = [
    (370.00,       "Benchmark Street High",          "FEE2E2"),
    (333.00,       "UBS target",                     "FECACA"),
    (330.00,       "JPMorgan / Canaccord targets",   "FECACA"),
    (310.00,       "BTIG / KeyBanc cluster",         "FCA5A5"),
    (295.06,       "Street consensus avg ($295)",    "FCD34D"),
    (290.00,       "Goldman / Barclays targets",     "FCD34D"),
    (281.90,       "HOLD line (risk-adj)",           "93C5FD"),
    (278.56,       "★ 52-Week High / ATH",           "BFDBFE"),
    (CURRENT_PRICE,"★ CURRENT PRICE",               "86EFAC"),
    (265.00,       "Post-ATH base / consolidation",  "D1FAE5"),
    (255.00,       "10W MA / Q1 gap-up bottom",      "FEF3C7"),
    (243.00,       "20W MA",                         "FEF3C7"),
    (233.50,       "GOOD ENTRY floor (RA)",          "D1FAE5"),
    (228.00,       "~40W MA / GOOD ENTRY upper",     "A7F3D0"),
    (220.00,       "DA Davidson target / Street Low","A7F3D0"),
    (196.00,       "52-Week Low",                    "6EE7B7"),
    (192.00,       "~200W MA",                       "34D399"),
    (175.10,       "ELITE BUY floor (RA)",           "059669"),
    (119.70,       "GENERATIONAL line (RA)",         "065F46"),
    (68.00,        "DCF Bear Case",                  "064E3B"),
    (61.20,        "Hard Stop (Bear×0.90)",          "022C22"),
]

hdr(ws, r_qr+1, ["Price", "Level", "Zone", "", "", "", ""])
ws.merge_cells(start_row=r_qr+1, start_column=4, end_row=r_qr+1, end_column=7)

for i, (price, level, bg) in enumerate(
        sorted(qr_items, key=lambda x: x[0], reverse=True)):
    r = r_qr + 2 + i
    is_curr = abs(price - CURRENT_PRICE) < 0.01
    v(ws, r, 1, price, fmt="$#,##0.00", bold=is_curr, bg=bg)
    v(ws, r, 2, level, align="left",    bold=is_curr, bg=bg)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=7)
    ws.cell(row=r, column=3).fill = _fill(bg)
    ws.cell(row=r, column=3).border = _bd()

wb.save(WORKBOOK)
print(f"Key Levels tab added → {WORKBOOK}")
