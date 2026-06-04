#!/usr/bin/env python3
"""
NOW add_technical_tab.py
Adds a "Key Levels" tab to the NOW DCF workbook.
Focus: weekly chart — support, resistance, open gaps, moving averages, scenarios.
Post-Q1 FY2026 earnings gap-down: stock fell ~17% from ~$123 to ~$101 (Apr 23, 2026).
5-for-1 stock split (2025); all price data on post-split basis.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
import os

WORKBOOK   = Path(__file__).parent / "NOW_DCF_Model.xlsx"
SHEET_NAME = "Key Levels"

TICKER        = "NOW"
CURRENT_PRICE = 101.81
DATE          = "May 23, 2026"
WEEK_52_HIGH  = 211.48   # Post 5:1 split all-time high (~Jun/Jul 2025)
WEEK_52_LOW   =  81.24   # 52-week low (Feb 2026 bottom, pre-Q1 recovery)
TREND         = "Recovery from lows / Post-earnings consolidation"
TREND_DETAIL  = ("Stock fell ~17% on Apr 23, 2026 after Q1 FY2026 earnings: Q2 guidance below street consensus + "
                 "DOGE federal spending uncertainty. Pre-earnings recovery from $81 low to $123 was erased. "
                 "Now consolidating ~$101-105. Recovery requires: weekly close above 10W MA (~$107) "
                 "and reclaim of the earnings gap zone (fill above $115-123).")

# Weekly MAs (approximate, post-split basis, May 2026)
MA_10W  = 107.0   # 10-week MA — first overhead resistance post gap-down
MA_20W  = 113.0   # 20-week MA — intermediate trend resistance
MA_40W  = 128.0   # 40-week (approx 50W) MA — incorporates 52W high decline
MA_200W =  78.0   # 200-week MA — long-term structural support

# Support levels (descending from current)
SUPPORTS = [
    (101.81, "Post-earnings base",
     "Apr 23 earnings gap-down settled ~$101-103. Immediate floor. Watch for weekly close below."),
    (95.0,   "Prior consolidation + UBS target",
     "Dense trading Nov-Dec 2025. UBS Neutral target $100; natural buyer support ~$95-100."),
    (90.0,   "Psychological + GOOD ENTRY zone",
     "Round number; aligns with risk-adjusted GOOD ENTRY floor ($90.49). Strong technical + fundamental support."),
    (85.0,   "KeyCorp bear target / prior base",
     "KeyCorp Underweight target. Feb 2026 recovery launch area. Critical support — break = bearish signal."),
    (81.24,  "52-week low",
     "Annual structural floor (Feb 2026 low). Break here = long-term bearish technical signal."),
    (78.0,   "200-week MA",
     "200W MA — long-term secular support. Aligns with PUT LIFE SAVINGS entry territory near DCF Bear."),
]

# Resistance levels (ascending from current)
RESISTANCES = [
    (107.0,  "10-week MA",
     "First major resistance. Weekly close above required to signal trend recovery beginning."),
    (113.0,  "20-week MA",
     "20W MA — intermediate overhead. Declining from higher levels. Key resistance cluster with $115."),
    (115.0,  "Needham / BMO target cluster",
     "Multiple analysts at $115 (Needham Buy, BMO Outperform). Supply zone. Watch for consolidation here."),
    (120.0,  "4-analyst cluster: Capital One, FBN, Stifel, Truist",
     "Heavy analyst concentration at $120. Strong supply. Pre-earnings this was support — now resistance."),
    (123.0,  "Pre-earnings base (gap fill lower edge)",
     "Stock traded ~$120-125 before Q1 earnings. Bottom of Apr 23 gap-down zone. Must close above to begin gap fill."),
    (128.0,  "40W MA / HOLD line",
     "40W MA (~$128) converges with risk-adjusted HOLD line ($128.86). Major resistance + valuation ceiling."),
    (135.0,  "Jefferies / Deutsche Bank / Argus / Barclays targets",
     "Heavy analyst cluster $130-135 (BofA, Raymond James, Oppenheimer, Jefferies, Deutsche, Argus, Barclays)."),
    (139.0,  "Analyst consensus average",
     "35-analyst average $138.83. Full fair value per consensus. Supply zone; catalysts needed to sustain above."),
    (150.0,  "Evercore / BTIG targets",
     "Evercore + BTIG at $150 (Outperform/Buy). Upper bound of reasonable near-term target range."),
    (211.48, "52-week high",
     "All-time post-split high (approx Jun/Jul 2025). Reclaiming this requires multiple quarters of AI inflection."),
]

# Open price gaps (weekly chart)
GAPS = [
    {
        "name":      "Q1 FY2026 Earnings Gap-Down",
        "date":      "Apr 23, 2026",
        "direction": "DOWN",
        "from_":     123.0,
        "to_":       103.0,
        "size_pct":  16.3,
        "status":    "OPEN (unfilled)",
        "note":      ("Q1 FY2026: Beat on revenue/raised FY guide but Q2 guidance below street consensus. "
                      "DOGE federal IT uncertainty + macro. Stock gapped from ~$123 to ~$103 overnight. "
                      "Gap zone $103–$123 is the key overhead resistance to fill. "
                      "Close above $123 = gap fill + technical recovery confirmed."),
    },
    {
        "name":      "Post-Q4 FY2025 Recovery Gap-Up",
        "date":      "Feb 2026 (approx)",
        "direction": "UP",
        "from_":     88.0,
        "to_":       98.0,
        "size_pct":  11.4,
        "status":    "PARTIALLY FILLED (consolidated)",
        "note":      ("Q4 FY2025 beat drove gap-up recovery from $81 low. Area $88–$98 "
                      "served as foundation for the $81→$123 recovery. The Apr 2026 gap-down "
                      "has partially reverted into this prior gap-up zone."),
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
ws["A1"].value = f"SERVICENOW, INC. (NOW) — KEY LEVELS (WEEKLY CHART)"
ws["A1"].font = font("000000", bold=True, size=13)
ws.merge_cells("A1:G1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22

ws["A2"].value = (f"Date: {DATE}  |  Current: ${CURRENT_PRICE:.2f}  |  "
                  f"52W High: ${WEEK_52_HIGH:.2f}  |  52W Low: ${WEEK_52_LOW:.2f}  |  "
                  f"Trend: {TREND}  |  Post-split (5-for-1, 2025)")
ws["A2"].font = font("000000", italic=True, size=9)
ws.merge_cells("A2:G2")
ws["A2"].alignment = Alignment(horizontal="center")

# ── Section 1: Price Overview ─────────────────────────────────────────────────
sec(ws, 4, "PRICE OVERVIEW & TREND", 7)
hdr(ws, 5, ["Metric", "Value", "Context", "", "", "", ""])
ws.merge_cells(start_row=5, start_column=3, end_row=5, end_column=7)

overview = [
    ("Current Price",       f"${CURRENT_PRICE:.2f}",  TREND_DETAIL),
    ("52-Week High",        f"${WEEK_52_HIGH:.2f}",   "Post-5:1 split ATH (~Jun/Jul 2025). Stock -51.9% from peak."),
    ("52-Week Low",         f"${WEEK_52_LOW:.2f}",    "Feb 2026 bottom; recovery from $81 to $123 before Q1 earnings."),
    ("From 52W High",       f"-{(1 - CURRENT_PRICE/WEEK_52_HIGH)*100:.1f}%", "Deep drawdown from peak; significant multiple compression."),
    ("From 52W Low",        f"+{(CURRENT_PRICE/WEEK_52_LOW - 1)*100:.1f}%", "Above the Feb 2026 floor; Q1 earnings gap-down partially reversed recovery."),
    ("10-Week MA",          f"~${MA_10W:.0f}",        "Overhead resistance. Weekly close above = recovery signal."),
    ("20-Week MA",          f"~${MA_20W:.0f}",        "Intermediate resistance. Declining from highs."),
    ("40-Week MA",          f"~${MA_40W:.0f}",        "~50W MA. Aligns with HOLD line (~$129). Major overhead."),
    ("200-Week MA",         f"~${MA_200W:.0f}",       "Long-term secular support. Below 52W low. Max fear entry zone."),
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
    is_current = abs(price - CURRENT_PRICE) < 1.0
    strength = "CURRENT BASE" if is_current else ("Strong" if price > 90 else "Critical")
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
    if price <= 115:
        sig = "Near-term"
    elif price <= 135:
        sig = "Key"
    elif price <= 150:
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
    ws.row_dimensions[r].height = 28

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
    ws.row_dimensions[r].height = 45

# ── Section 5: Scenarios ──────────────────────────────────────────────────────
r_sc = r_gap + 2 + len(GAPS) + 2
sec(ws, r_sc, "WEEKLY CHART SCENARIOS", 7)
hdr(ws, r_sc+1, ["Scenario", "Trigger", "Price Target", "Rating", "", "", "Key Watch"])
ws.merge_cells(start_row=r_sc+1, start_column=5, end_row=r_sc+1, end_column=6)

scenarios = [
    ("Bull: Gap Fill + Recovery",
     "Weekly close above $123; cRPO reacceleration in Q2 FY2026",
     "$135–$150",     "HOLD → approaching TRIM", "DCFCE7",
     "Q2 FY2026 earnings (Jul 2026): beat + guide raise confirming DOGE was timing only."),
    ("Base: Range-Bound Consolidation",
     "Stock holds $95–$113 range; AI ACV milestones on track",
     "$113–$128",     "GOOD ENTRY → HOLD",       "FEF9C3",
     "Each earnings quarter that confirms Now Assist trajectory pushes stock to HOLD zone."),
    ("Bear: Federal Revenue Cut",
     "Weekly close below $85; material federal contract cancellations confirmed",
     "$66–$81",       "ELITE BUY zone",           "FEE2E2",
     "If DOGE cuts are structural (cancellations, not delays), DCF Bear ($66) becomes relevant."),
    ("Ultra-Bear: Competitive Displacement",
     "Weekly close below $78 (200W MA); MSFT displaces at key accounts",
     "$59 (hard stop)", "EXIT if 2+ thesis items flip", "FCA5A5",
     "Hard stop at $59.40 (DCF Bear × 0.90). Below 200W MA = structural thesis break."),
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
    ws.row_dimensions[r].height = 40

# ── Section 6: Quick Reference Price Map ─────────────────────────────────────
r_qr = r_sc + 2 + len(scenarios) + 2
sec(ws, r_qr, "QUICK REFERENCE PRICE MAP", 7)
qr_items = [
    (WEEK_52_HIGH, "52-Week High / ATH",     "FEE2E2"),
    (211.48,       "Pre-split ATH equivalent","FEE2E2"),
    (180.00,       "Morgan Stanley target",   "FECACA"),
    (150.00,       "Evercore / BTIG",         "FCA5A5"),
    (139.00,       "Street consensus avg",    "FCD34D"),
    (128.86,       "HOLD line (risk-adj)",    "93C5FD"),
    (128.00,       "~40W MA",                 "BFDBFE"),
    (123.00,       "Gap fill upper edge",     "FEF9C3"),
    (113.00,       "20W MA",                  "FEF3C7"),
    (107.00,       "10W MA",                  "FEF3C7"),
    (CURRENT_PRICE,"★ CURRENT PRICE",         "86EFAC"),
    (90.49,        "GOOD ENTRY floor (RA)",   "D1FAE5"),
    (85.00,        "KeyCorp target / support","A7F3D0"),
    (81.24,        "52-Week Low",             "6EE7B7"),
    (78.00,        "~200W MA",                "34D399"),
    (67.87,        "ELITE BUY floor (RA)",    "059669"),
    (66.00,        "DCF Bear Case",           "065F46"),
    (59.40,        "Hard Stop (Bear×0.90)",   "064E3B"),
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
