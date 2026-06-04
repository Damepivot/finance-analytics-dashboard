#!/usr/bin/env python3
"""
NFLX add_technical_tab.py
Adds a "Key Levels" tab to the NFLX DCF workbook.
Focus: weekly chart — support, resistance, gaps, moving averages, scenarios.
Post-Q1 2026 earnings gap-down: stock fell -10% from ~$97 to ~$88.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
import os

WORKBOOK   = Path(__file__).parent / "NFLX_DCF_Model.xlsx"
SHEET_NAME = "Key Levels"

# ── Data ──────────────────────────────────────────────────────────────────────
TICKER        = "NFLX"
CURRENT_PRICE = 88.09
DATE          = "May 21, 2026"
WEEK_52_HIGH  = 134.12   # June 2025 peak (post 10-for-1 split)
WEEK_52_LOW   =  75.01   # 52-week low (late 2025 trough)
TREND         = "Downtrend (post-earnings selloff)"
TREND_DETAIL  = ("Stock fell -10% on Apr 17 on Q2 guide miss + Reed Hastings board exit. "
                 "Trading below all major weekly MAs. Recovery requires: weekly close above "
                 "10W MA ($93) and gap fill above $97.")

# Weekly MAs (approximate, post-split basis, May 2026)
MA_10W  =  93.0    # 10-week MA — first overhead resistance after drop
MA_20W  = 100.0    # 20-week MA — intermediate trend line
MA_50W  = 107.0    # 50-week MA — incorporates $134 52W high
MA_200W =  78.0    # 200-week MA — long-term structural support

# Support levels (descending from current)
SUPPORTS = [
    (88.09, "Post-earnings base",         "Apr 17 gap-down settled here. Now acts as immediate support. Watch for weekly close below."),
    (85.0,  "Prior consolidation zone",    "Dense trading from Dec 2025-Jan 2026. High-volume support. Hold = downtrend intact."),
    (80.0,  "Psychological + prior base",  "Round number. Pre-Q4 2025 earnings base. Key for determining bear vs. bull regime."),
    (78.0,  "200-week MA",                 "200W MA — major long-term support. Aligns with GOOD ENTRY buying zone. Highest-conviction entry."),
    (75.01, "52-week low",                 "Annual structural floor. Prior low from late 2025. Break here = bearish long-term signal."),
]

# Resistance levels (ascending from current)
RESISTANCES = [
    ( 93.0, "10-week MA (overhead)",       "First major resistance. Stock needs weekly close above to signal trend recovery."),
    ( 97.0, "Earnings gap-fill: lower edge","Bottom of Apr 17 gap-down. Must clear to begin gap fill. Key resistance."),
    (100.0, "Psychological + 20W MA",      "Round number + 20W MA ($100). Double resistance. Significant supply overhead."),
    (107.0, "50-week MA",                  "50W MA — major overhead resistance. Break above signals recovery of primary uptrend."),
    (114.0, "Analyst consensus target",    "34-analyst average target. Strong supply at consensus. Catalysts needed to clear."),
    (125.0, "B of A / high-end targets",   "B of A $125 target (May 2026). Multiple analyst targets $120-128 cluster here."),
    (134.12,"52-week high",                "Annual high (Jun 2025). Major resistance. New all-time territory above here."),
]

# Open gaps (weekly chart)
GAPS = [
    {
        "name":      "Earnings Gap-Down",
        "date":      "Apr 17, 2026",
        "direction": "DOWN",
        "from_":     97.0,
        "to_":       88.0,
        "size_pct":  9.3,
        "status":    "OPEN (unfilled)",
        "note":      ("Q1 2026 earnings: beat on revenue/EPS but Q2 guide missed all 3 metrics. "
                      "Reed Hastings announced board exit. Stock fell -10% overnight. "
                      "Gap zone $88–$97 is the key overhead resistance to fill. "
                      "Close above $97 = gap fill + recovery signal."),
    },
    {
        "name":      "Post-Q4 2025 Earnings Gap-Up",
        "date":      "Feb 2026 (est.)",
        "direction": "UP",
        "from_":     82.0,
        "to_":       90.0,
        "size_pct":  9.8,
        "status":    "FILLED (current consolidation)",
        "note":      ("Q4 2025 earnings beat drove gap-up. Area ($82-$90) now serves as "
                      "support/resistance. The Apr 2026 gap-down partially filled this prior gap-up."),
    },
    {
        "name":      "Late-2025 Recovery Gap-Up",
        "date":      "Oct/Nov 2025 (est.)",
        "direction": "UP",
        "from_":     75.0,
        "to_":       82.0,
        "size_pct":  9.3,
        "status":    "FILLED (well below current)",
        "note":      "Recovery from 52W low. Support zone at $75-$82 is now the major floor.",
    },
]

# Weekly scenarios
SCENARIOS = [
    {
        "name":  "Bull Case — Gap Fill & MA Recovery",
        "prob":  30,
        "color": "DCFCE7",
        "desc":  (f"NFLX holds above $88 support, reclaims 10W MA (${MA_10W:.0f}), "
                  f"fills earnings gap to $97, then grinds to 20W MA (${MA_20W:.0f}). "
                  f"Requires: strong Q2 2026 execution, no further guidance cuts, "
                  f"smooth Hastings governance transition."),
        "target":     1,
        "target_val": 107,
        "inv_level":  85,
    },
    {
        "name":  "Base Case — Range-Bound Recovery",
        "prob":  45,
        "color": "DBEAFE",
        "desc":  (f"Stock consolidates in $85–$97 range. Partially fills gap but stalls at "
                  f"10W MA (${MA_10W:.0f})–20W MA (${MA_20W:.0f}) cluster. "
                  f"Q2 2026 earnings (July 2026) is the next catalyst. "
                  f"Support: $88 post-earnings base. Resistance: $93-$100 MA band."),
        "target":     1,
        "target_val": 97,
        "inv_level":  80,
    },
    {
        "name":  "Bear Case — Trend Break",
        "prob":  25,
        "color": "FEF9C3",
        "desc":  (f"Weekly close below $85 support triggers further selling to 200W MA "
                  f"(${MA_200W:.0f}) = GOOD ENTRY buying zone. Further downside to $75 "
                  f"(52W low) if Q2 earnings disappoint or Hastings transition creates uncertainty. "
                  f"200W MA at ${MA_200W:.0f} aligns with GOOD ENTRY zone — highest-conviction add."),
        "target":     0,
        "target_val": 78,
        "inv_level":  93,
    },
]

# ── Style helpers ─────────────────────────────────────────────────────────────
TNR = "Times New Roman"

def font(color="000000", bold=False, size=10, italic=False):
    return Font(name=TNR, size=size, bold=bold, color=color, italic=italic)

def _fill(h):
    return PatternFill("solid", fgColor=h)

def _bd(color="D1D5DB"):
    s = Side(style="thin", color=color)
    return Border(left=s, right=s, top=s, bottom=s)

def sec(ws, r, text, cols=7):
    c = ws.cell(row=r, column=1, value=text)
    c.font = Font(name=TNR, bold=True, size=11, color="FFFFFF")
    c.fill = _fill("1F4E79")
    c.alignment = Alignment(horizontal="left", vertical="center")
    c.border = _bd()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=cols)
    ws.row_dimensions[r].height = 18

def hdr(ws, r, labels):
    for j, txt in enumerate(labels, start=1):
        c = ws.cell(row=r, column=j, value=txt)
        c.font = Font(name=TNR, bold=True, size=10)
        c.fill = _fill("D9E1F2")
        c.alignment = Alignment(horizontal="center")
        c.border = _bd()

def cel(ws, r, col, v, fmt=None, bold=False, bg=None, align="center"):
    c = ws.cell(row=r, column=col, value=v)
    c.font = Font(name=TNR, size=10, bold=bold)
    c.alignment = Alignment(horizontal=align)
    c.border = _bd()
    if fmt:
        c.number_format = fmt
    if bg:
        c.fill = _fill(bg)

def price_color(price, current=CURRENT_PRICE):
    diff = abs(price - current) / current
    if diff <= 0.03:
        return "FEF3C7"   # amber — within 3%
    if price < current:
        return "F0FDF4"   # green — support
    return "FFF1F2"       # red — resistance

# ── Build / replace sheet ─────────────────────────────────────────────────────
wb = openpyxl.load_workbook(WORKBOOK)
if SHEET_NAME in wb.sheetnames:
    del wb[SHEET_NAME]
ws = wb.create_sheet(SHEET_NAME)

for col, w in zip("ABCDEFG", [20, 14, 14, 40, 12, 12, 12]):
    ws.column_dimensions[col].width = w

# Title
ws["A1"].value = f"NETFLIX INC. (NFLX) — KEY LEVELS (WEEKLY CHART)"
ws["A1"].font = font("000000", bold=True, size=13)
ws.merge_cells("A1:G1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22

ws["A2"].value = f"Date: {DATE}  |  Current Price: ${CURRENT_PRICE:.2f}  |  Trend: {TREND}  |  Post 10-for-1 split (Nov 2024)"
ws["A2"].font = font("000000", italic=True, size=9)
ws.merge_cells("A2:G2")
ws["A2"].alignment = Alignment(horizontal="center")

# ── Section 1: Price Overview ─────────────────────────────────────────────────
sec(ws, 4, "SECTION 1 — PRICE OVERVIEW & TREND")
hdr(ws, 5, ["Metric", "Value", "", "Detail", "", "", ""])
ws.merge_cells(start_row=5, start_column=3, end_row=5, end_column=3)
ws.merge_cells(start_row=5, start_column=4, end_row=5, end_column=7)

overview = [
    ("Current Price",  f"${CURRENT_PRICE:.2f}", TREND_DETAIL),
    ("52-Week High",   f"${WEEK_52_HIGH:.2f}",  "June 2025 peak (post 10:1 split). Stock down -34% from 52W high."),
    ("52-Week Low",    f"${WEEK_52_LOW:.2f}",   "Late 2025 trough. Recovery from here was ~+30% before Q1 2026 earnings reset."),
    ("Trend (Weekly)", TREND,                   "Stock below 10W/20W/50W MAs post-earnings. Recovery needs close above $93 (10W MA)."),
    ("10-Week MA",     f"${MA_10W:.0f}",         "Immediate overhead resistance. Must reclaim to signal trend recovery."),
    ("20-Week MA",     f"${MA_20W:.0f}",         "Intermediate trend line. Major resistance cluster with psychological $100."),
    ("50-Week MA",     f"${MA_50W:.0f}",         "Primary uptrend line. Break above signals recovery of main trend."),
    ("200-Week MA",    f"${MA_200W:.0f}",        "Long-term structural support. Aligns with GOOD ENTRY zone ($78). Buy zone."),
]
for i, (metric, value, detail) in enumerate(overview):
    r = 6 + i
    cel(ws, r, 1, metric, align="left", bold=True)
    cel(ws, r, 2, value,  align="center", bold=True, bg=price_color(float(value.replace("$",""))) if "$" in str(value) else None)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=3)
    ws.cell(row=r, column=4, value=detail).font = font("595959", size=9)
    ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=7)

# ── Section 2: Support Levels ─────────────────────────────────────────────────
sup_start = 6 + len(overview) + 2
sec(ws, sup_start, "SECTION 2 — SUPPORT LEVELS  (Weekly Chart, Descending from Current)")
hdr(ws, sup_start+1, ["Level ($)", "Type", "Strength", "Notes", "", "", ""])
ws.merge_cells(start_row=sup_start+1, start_column=4, end_row=sup_start+1, end_column=7)

strength_map = {88.09: "Moderate", 85.0: "Moderate", 80.0: "Strong",
                78.0: "Very Strong", 75.01: "Major"}
for i, (price, label_txt, note) in enumerate(SUPPORTS):
    r = sup_start + 2 + i
    strength = strength_map.get(price, "Moderate")
    cel(ws, r, 1, f"${price:.2f}", align="center", bold=True, bg=price_color(price))
    cel(ws, r, 2, label_txt,      align="left")
    cel(ws, r, 3, strength,       align="center",
        bold=(strength in ("Very Strong","Major")))
    ws.cell(row=r, column=4, value=note).font = font("000000", size=9)
    ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=7)

# ── Section 3: Resistance Levels ─────────────────────────────────────────────
res_start = sup_start + 2 + len(SUPPORTS) + 2
sec(ws, res_start, "SECTION 3 — RESISTANCE LEVELS  (Weekly Chart, Ascending from Current)")
hdr(ws, res_start+1, ["Level ($)", "Type", "Strength", "Notes", "", "", ""])
ws.merge_cells(start_row=res_start+1, start_column=4, end_row=res_start+1, end_column=7)

res_strength = {93.0: "Strong", 97.0: "Strong", 100.0: "Very Strong",
                107.0: "Strong", 114.0: "Moderate", 125.0: "Moderate", 134.12: "Major"}
for i, (price, label_txt, note) in enumerate(RESISTANCES):
    r = res_start + 2 + i
    strength = res_strength.get(price, "Moderate")
    cel(ws, r, 1, f"${price:.2f}", align="center", bold=True, bg=price_color(price))
    cel(ws, r, 2, label_txt,       align="left")
    cel(ws, r, 3, strength,        align="center",
        bold=(strength in ("Very Strong","Major")))
    ws.cell(row=r, column=4, value=note).font = font("000000", size=9)
    ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=7)

# ── Section 4: Open Price Gaps ────────────────────────────────────────────────
gap_start = res_start + 2 + len(RESISTANCES) + 2
sec(ws, gap_start, "SECTION 4 — OPEN PRICE GAPS  (Weekly Chart)")
hdr(ws, gap_start+1, ["Gap Name", "Date", "Direction", "Range", "Size %", "Status", "Notes"])

gap_colors = {"DOWN": "FEE2E2", "UP": "DCFCE7"}
for i, g in enumerate(GAPS):
    r = gap_start + 2 + i
    bg = gap_colors.get(g["direction"], None)
    cel(ws, r, 1, g["name"],                      align="left",   bg=bg)
    cel(ws, r, 2, g["date"],                      align="center", bg=bg)
    cel(ws, r, 3, g["direction"],                 align="center", bold=True, bg=bg)
    cel(ws, r, 4, f"${g['to_']:.0f}–${g['from_']:.0f}", align="center", bg=bg)
    cel(ws, r, 5, f"{g['size_pct']:.1f}%",         align="center", bg=bg)
    cel(ws, r, 6, g["status"],                    align="center", bold=("OPEN" in g["status"]), bg=bg)
    ws.cell(row=r, column=7, value=g["note"]).font = font("000000", size=9)

# ── Section 5: Weekly MAs ─────────────────────────────────────────────────────
ma_start = gap_start + 2 + len(GAPS) + 2
sec(ws, ma_start, "SECTION 5 — WEEKLY MOVING AVERAGES")
hdr(ws, ma_start+1, ["MA", "Level ($)", "vs Current", "Role", "", "", ""])
ws.merge_cells(start_row=ma_start+1, start_column=4, end_row=ma_start+1, end_column=7)

mas = [
    ("10-Week MA",  MA_10W,  "First overhead resistance — must reclaim for trend recovery"),
    ("20-Week MA",  MA_20W,  "Intermediate resistance — double resistance with $100 psychological"),
    ("50-Week MA",  MA_50W,  "Major overhead — primary uptrend recovery signal above here"),
    ("200-Week MA", MA_200W, "Long-term support — aligns with GOOD ENTRY zone ($78); highest-conviction buy"),
]
for i, (name, level, role) in enumerate(mas):
    r = ma_start + 2 + i
    vs = (level - CURRENT_PRICE) / CURRENT_PRICE
    vs_str = f"{vs:+.1%}"
    cel(ws, r, 1, name,    align="left", bold=True)
    cel(ws, r, 2, f"${level:.0f}", align="center", bold=True, bg=price_color(level))
    cel(ws, r, 3, vs_str,  align="center",
        bold=True,
        bg=("FEE2E2" if vs > 0 else "DCFCE7"))
    ws.cell(row=r, column=4, value=role).font = font("000000", size=9)
    ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=7)

# ── Section 6: Probability Scenarios ─────────────────────────────────────────
scen_start = ma_start + 2 + len(mas) + 2
sec(ws, scen_start, "SECTION 6 — WEEKLY CHART SCENARIOS")
hdr(ws, scen_start+1, ["Scenario", "Prob.", "Target", "Inv. Level", "Description", "", ""])
ws.merge_cells(start_row=scen_start+1, start_column=5, end_row=scen_start+1, end_column=7)

for i, s in enumerate(SCENARIOS):
    r = scen_start + 2 + i
    direction = "▲" if s["target"] else "▼"
    cel(ws, r, 1, s["name"],                  align="left",   bold=True, bg=s["color"])
    cel(ws, r, 2, f"{s['prob']}%",            align="center", bold=True, bg=s["color"])
    cel(ws, r, 3, f"{direction} ${s['target_val']:.0f}", align="center", bold=True, bg=s["color"])
    cel(ws, r, 4, f"${s['inv_level']:.0f}",   align="center", bg=s["color"])
    ws.cell(row=r, column=5, value=s["desc"]).font = font("000000", size=9)
    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=7)

# ── Section 7: Quick Reference Price Map ─────────────────────────────────────
map_start = scen_start + 2 + len(SCENARIOS) + 2
sec(ws, map_start, "SECTION 7 — QUICK REFERENCE PRICE MAP  (Descending)")
hdr(ws, map_start+1, ["Price", "Level / Description", "Zone / Action", "", "", "", ""])
ws.merge_cells(start_row=map_start+1, start_column=3, end_row=map_start+1, end_column=7)

price_map = [
    (134.12, "52-Week High",                    "TRIM (above model ceiling)"),
    (125.00, "B of A / analyst high cluster",   "TRIM zone"),
    (114.00, "Analyst consensus avg",           "TRIM zone lower edge"),
    (111.00, "TRIM line (risk-adjusted)",       "→ TRIM"),
    (107.00, "50-Week MA",                      "Major overhead resistance"),
    (100.00, "20-Week MA + Psychological",      "→ HOLD zone (resistance cluster)"),
    ( 99.00, "HOLD line (standard)",            "Standard HOLD upper"),
    ( 97.00, "Earnings gap-fill upper edge",    "Gap resistance — must clear for trend recovery"),
    ( 93.00, "10-Week MA",                      "First resistance overhead — recovery signal"),
    ( 91.00, "HOLD line (risk-adjusted)",       "→ HOLD"),
    ( 88.09, "★ CURRENT PRICE",                "→ GOOD ENTRY zone"),
    ( 85.00, "Prior consolidation support",     "Key support"),
    ( 85.00, "GOOD ENTRY line (standard)",      "Standard GOOD ENTRY"),
    ( 80.00, "Psychological + prior base",      "Support"),
    ( 78.00, "200-Week MA / GOOD ENTRY (RA)",   "→ GOOD ENTRY (risk-adjusted) — convergence with 200W MA"),
    ( 75.01, "52-Week Low",                     "Major support floor"),
    ( 64.00, "ELITE BUY line (standard)",       "Standard ELITE BUY"),
    ( 58.00, "ELITE BUY line (risk-adjusted)",  "→ ELITE BUY"),
    ( 48.00, "GENERATIONAL line (standard)",    "Standard GENERATIONAL"),
    ( 44.00, "GENERATIONAL line (risk-adj)",    "→ GENERATIONAL"),
    ( 36.00, "DCF Bear case",                   "→ PUT YOUR LIFE SAVINGS"),
    ( 32.00, "Hard stop",                       "DCF Bear × 0.90 — exit if reached"),
]

for i, (price, description, action) in enumerate(price_map):
    r = map_start + 2 + i
    is_current = "CURRENT PRICE" in description
    bg = "FEF3C7" if is_current else price_color(price)
    cel(ws, r, 1, f"${price:.2f}", align="center", bold=is_current, bg=bg)
    cel(ws, r, 2, description,     align="left",   bold=is_current, bg=bg)
    ws.cell(row=r, column=3, value=action).font = font("000000", bold=is_current, size=9)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=7)

# ── Key Technical Note ────────────────────────────────────────────────────────
note_r = map_start + 2 + len(price_map) + 1
ws.cell(row=note_r, column=1,
        value=("Key Technical Note: The 200-Week MA ($78) aligns precisely with the risk-adjusted GOOD ENTRY zone ($78). "
               "This convergence of technical support and fundamental valuation makes $78-$80 the highest-conviction "
               "entry point if the stock continues lower. The earnings gap ($88-$97) is the key near-term recovery target. "
               "Stop: weekly close below $85 support triggers test of 200W MA / GOOD ENTRY zone.")
       ).font = font("595959", italic=True, size=9)
ws.merge_cells(start_row=note_r, start_column=1, end_row=note_r+1, end_column=7)

wb.save(WORKBOOK)
print(f"Key Levels sheet → {WORKBOOK}")
print(f"\nKey levels summary:")
print(f"  Current: ${CURRENT_PRICE:.2f}")
print(f"  Immediate resistance: ${RESISTANCES[0][0]:.0f} ({RESISTANCES[0][1]})")
print(f"  Key resistance: ${RESISTANCES[2][0]:.0f} ({RESISTANCES[2][1]})")
print(f"  Immediate support: ${SUPPORTS[1][0]:.0f} ({SUPPORTS[1][1]})")
print(f"  Key support: ${MA_200W:.0f} (200W MA — aligns with GOOD ENTRY zone)")
print(f"  Open gap: ${GAPS[0]['to_']:.0f}–${GAPS[0]['from_']:.0f} ({GAPS[0]['name']})")
