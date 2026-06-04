#!/usr/bin/env python3
"""
NOW add_buying_entries_tab.py
Adds / replaces the Buying Entries sheet in NOW_DCF_Model_2026-05-23.xlsx.
Also writes NOW_Buying_Entries_2026-05-23.md.
Tier 3 Standard Growth (75/25 analyst/DCF blend). LT Score 1.6 / ST Score 2.0.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import os

WORKBOOK   = Path(__file__).parent / "NOW_DCF_Model.xlsx"
SHEET_NAME = "Buying Entries"
MD_OUTPUT  = Path(__file__).parent / "NOW_Buying_Entries.md"

# ── Inputs ────────────────────────────────────────────────────────────────────
TICKER        = "NOW"
DATE          = "May 23, 2026"

# Blending tier: Tier 3 Standard Growth (75/25)
W_A = 0.75
W_D = 0.25

# Street targets
STREET_HIGH = 236.00   # Bernstein (outlier, post-Analyst Day May 6)
STREET_AVG  = 138.83   # 35-analyst consensus average
STREET_LOW  =  85.00   # KeyCorp (only underweight)

# DCF scenario prices (from DCF model, base case = B4=2)
DCF_BULL = 199.00   # Bull: 9% WACC, 3.5% TG, 22%→8% growth, 34%→42% EBIT margins
DCF_BASE = 127.00   # Base: 10% WACC, 3.0% TG, 18%→7% growth, 33%→38% EBIT margins
DCF_BEAR =  66.00   # Bear: 12% WACC, 2.5% TG, 14%→6% growth, 31%→30% EBIT margins

CURRENT_PRICE = 101.81

# ── Risk scoring ──────────────────────────────────────────────────────────────
ST_FACTORS = {
    "Earnings consistency":           2,  # Consistent beat record; Q1 FY2026 in-line to slight beat
    "Guidance trend":                 2,  # FY2026 full-year raised by $205M; Q2 guide slightly light vs street
    "Revenue/customer concentration": 2,  # Diversified enterprise base; US federal ~15% (DOGE risk)
    "Balance sheet health":           1,  # Net cash $6.4B, FCF margin 36%, zero leverage concern
    "Near-term catalyst/regulatory":  3,  # DOGE federal IT cuts, tariff macro uncertainty, competition from MSFT Copilot
}

LT_FACTORS = {
    "Moat width":                     2,  # Deep workflow automation lock-in; switching cost = re-implementation + retraining
    "Competitive position":           2,  # Dominant in ITSM; MSFT/Salesforce compete at edges but can't displace platform
    "Industry structure":             1,  # Enterprise digital transformation secular; AI tailwind accelerating TAM
    "Management quality":             1,  # Bill McDermott elite track record; consistent beat+raise history
    "Structural/regulatory tail":     2,  # DOGE federal risk; some geopolitical exposure; minimal regulatory risk
}

ST_SCORE = sum(ST_FACTORS.values()) / len(ST_FACTORS)
LT_SCORE = sum(LT_FACTORS.values()) / len(LT_FACTORS)

ZONE_DISC  = (LT_SCORE - 1) / 4 * 0.35
MOS_MULT   = 1 - ZONE_DISC
SIZE_MULT  = 1 - (ST_SCORE - 1) / 4 * 0.65

# ── Zone boundary calculations (raw) ─────────────────────────────────────────
TRIM_S  = W_A * STREET_HIGH + W_D * DCF_BULL
HOLD_S  = W_A * STREET_AVG  + W_D * DCF_BASE
GE_S    = W_A * STREET_LOW  + W_D * DCF_BASE
EB_S    = W_A * (STREET_LOW * 0.75) + W_D * (DCF_BASE * 0.75)
GEN_S   = W_A * (STREET_LOW * 0.55) + W_D * DCF_BEAR

# ── Risk-adjusted zone boundaries ────────────────────────────────────────────
TRIM_R  = round(TRIM_S  * MOS_MULT, 2)
HOLD_R  = round(HOLD_S  * MOS_MULT, 2)
GE_R    = round(GE_S    * MOS_MULT, 2)
EB_R    = round(EB_S    * MOS_MULT, 2)
GEN_R   = round(GEN_S   * MOS_MULT, 2)

# ── Current zone ─────────────────────────────────────────────────────────────
if CURRENT_PRICE >= TRIM_R:
    CURRENT_ZONE = "TRIM"
    ZONE_COLOR   = "FEE2E2"
elif CURRENT_PRICE >= HOLD_R:
    CURRENT_ZONE = "HOLD"
    ZONE_COLOR   = "93C5FD"
elif CURRENT_PRICE >= GE_R:
    CURRENT_ZONE = "GOOD ENTRY"
    ZONE_COLOR   = "D1FAE5"
elif CURRENT_PRICE >= EB_R:
    CURRENT_ZONE = "ELITE BUY"
    ZONE_COLOR   = "BBF7D0"
elif CURRENT_PRICE >= GEN_R:
    CURRENT_ZONE = "GENERATIONAL"
    ZONE_COLOR   = "6EE7B7"
else:
    CURRENT_ZONE = "PUT YOUR LIFE SAVINGS"
    ZONE_COLOR   = "34D399"

# ── Adjusted position sizes ───────────────────────────────────────────────────
STD_SIZES = {"GOOD ENTRY": 0.30, "ELITE BUY": 0.50, "GENERATIONAL": 0.70, "PUT LIFE SAVINGS": 1.00}
ADJ_SIZES = {k: round(v * SIZE_MULT, 2) for k, v in STD_SIZES.items()}

HARD_STOP = round(DCF_BEAR * 0.90, 2)
THESIS_STOP = "Exit if 2+ of 5 thesis checklist items flip red in one quarter"

# ── Style helpers ─────────────────────────────────────────────────────────────
TNR = "Times New Roman"

def font(color="000000", bold=False, size=10, italic=False):
    return Font(name=TNR, size=size, bold=bold, color=color, italic=italic)

def _fill(h):
    return PatternFill("solid", fgColor=h)

def _bd():
    s = Side(style="thin")
    return Border(left=s, right=s, top=s, bottom=s)

def sec(ws, r, text, cols=8):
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

idx = min(3, len(wb.sheetnames))
ws = wb.create_sheet(SHEET_NAME, idx)

ws.column_dimensions["A"].width = 28
ws.column_dimensions["B"].width = 16
ws.column_dimensions["C"].width = 16
ws.column_dimensions["D"].width = 14
ws.column_dimensions["E"].width = 14
ws.column_dimensions["F"].width = 14
ws.column_dimensions["G"].width = 14
ws.column_dimensions["H"].width = 14

# Title
ws["A1"].value = "SERVICENOW, INC. (NOW) — BUYING ENTRIES & CONVICTION ZONES"
ws["A1"].font = font("000000", bold=True, size=13)
ws.merge_cells("A1:H1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22

ws["A2"].value = (f"Date: {DATE}  |  Tier 3 Standard Growth (75% analyst / 25% DCF)  |  "
                  f"Current: ${CURRENT_PRICE:.2f}  |  Zone: {CURRENT_ZONE}  |  "
                  f"LT Risk Score: {LT_SCORE:.1f}  |  ST Risk Score: {ST_SCORE:.1f}")
ws["A2"].font = font("000000", italic=True, size=9)
ws.merge_cells("A2:H2")
ws["A2"].alignment = Alignment(horizontal="center")

# ── Section 1: Key Inputs ─────────────────────────────────────────────────────
sec(ws, 4, "KEY INPUTS & RISK PROFILE", 8)
hdr(ws, 5, ["Item", "Value", "Note", "", "", "", "", ""])
ws.merge_cells(start_row=5, start_column=3, end_row=5, end_column=8)

inputs = [
    ("Blending Tier",           "Tier 3 (75/25)",  "Standard Growth — profitable platform, DCF reliable"),
    ("Street High",             f"${STREET_HIGH:.2f}", "Bernstein (Outperform, May 6, 2026 — post Analyst Day)"),
    ("Street Average",          f"${STREET_AVG:.2f}", "35-analyst consensus avg; +36% upside from current"),
    ("Street Low",              f"${STREET_LOW:.2f}", "KeyCorp Underweight — only sell-side bear"),
    ("DCF Bull",                f"${DCF_BULL:.2f}", "9% WACC, 3.5% TG, 22%→8% rev growth, 34%→42% EBIT"),
    ("DCF Base",                f"${DCF_BASE:.2f}", "10% WACC, 3.0% TG, 18%→7% rev growth, 33%→38% EBIT"),
    ("DCF Bear",                f"${DCF_BEAR:.2f}", "12% WACC, 2.5% TG, 14%→6% rev growth, 31%→30% EBIT"),
    ("LT Risk Score",           f"{LT_SCORE:.1f} (Low)", f"Zone Discount {ZONE_DISC:.1%} → MoS Multiplier {MOS_MULT:.3f}"),
    ("ST Risk Score",           f"{ST_SCORE:.1f} (Moderate)", f"Size Multiplier {SIZE_MULT:.3f} (applies to all position sizes)"),
]

for i, (item, value, note) in enumerate(inputs):
    r = 6 + i
    v(ws, r, 1, item,  align="left")
    v(ws, r, 2, value, bold=True)
    ws.cell(row=r, column=3, value=note).font = font("595959", italic=True, size=9)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=8)

# ── Section 2: Price Anchor Map ───────────────────────────────────────────────
r_map = 6 + len(inputs) + 2
sec(ws, r_map, "PRICE ANCHOR MAP", 8)
hdr(ws, r_map+1, ["Zone", "Price", "Basis", "Conviction", "", "", "", ""])
ws.merge_cells(start_row=r_map+1, start_column=5, end_row=r_map+1, end_column=8)

zone_colors = {
    "TRIM":                  "FEE2E2",
    "HOLD":                  "DBEAFE",
    "GOOD ENTRY":            "D1FAE5",
    "ELITE BUY":             "A7F3D0",
    "GENERATIONAL":          "6EE7B7",
    "PUT YOUR LIFE SAVINGS": "34D399",
}

anchor_rows = [
    ("TRIM line",                 TRIM_R,   f"0.75×${STREET_HIGH}+0.25×${DCF_BULL} × {MOS_MULT:.3f}",  "TRIM",                  "FEE2E2"),
    ("Street High (Bernstein)",   236.00,   "Bernstein Outperform target",                               "→ TRIM",                "FEE2E2"),
    ("Morgan Stanley target",     180.00,   "Overweight — most representative high-end target",          "→ TRIM",                "FEE2E2"),
    ("—————————————",             None,     "—",                                                         "—",                     "FFFFFF"),
    ("HOLD line",                 HOLD_R,   f"0.75×${STREET_AVG:.0f}+0.25×${DCF_BASE} × {MOS_MULT:.3f}","HOLD",                  "DBEAFE"),
    ("Street Average",            STREET_AVG, "35-analyst consensus average",                            "→ HOLD",                "DBEAFE"),
    ("Street Low (KeyCorp)",      STREET_LOW, "KeyCorp Underweight",                                     "→ HOLD",                "DBEAFE"),
    ("—————————————",             None,     "—",                                                         "—",                     "FFFFFF"),
    ("GOOD ENTRY line",           GE_R,     f"0.75×${STREET_LOW}+0.25×${DCF_BASE} × {MOS_MULT:.3f}",   "GOOD ENTRY",            "D1FAE5"),
    (f"★ CURRENT PRICE ${CURRENT_PRICE:.2f}", CURRENT_PRICE, "Post Q1 FY2026 earnings -17% gap-down",  CURRENT_ZONE,            ZONE_COLOR),
    ("—————————————",             None,     "—",                                                         "—",                     "FFFFFF"),
    ("ELITE BUY line",            EB_R,     f"0.75×(${STREET_LOW}×0.75)+0.25×(${DCF_BASE}×0.75) × {MOS_MULT:.3f}", "ELITE BUY", "A7F3D0"),
    ("GENERATIONAL line",         GEN_R,    f"0.75×(${STREET_LOW}×0.55)+0.25×${DCF_BEAR} × {MOS_MULT:.3f}", "GENERATIONAL",      "6EE7B7"),
    ("DCF Bear Case",             DCF_BEAR, "12% WACC, 2.5% terminal growth, DOGE + macro worst case",  "PUT LIFE SAVINGS",      "34D399"),
]

for i, (zone, price, basis, conviction, bg) in enumerate(anchor_rows):
    r = r_map + 2 + i
    v(ws, r, 1, zone, align="left", bold=(price == CURRENT_PRICE), bg=bg)
    if price is not None:
        v(ws, r, 2, price, fmt="$#,##0.00", bold=True, bg=bg)
    else:
        v(ws, r, 2, "—", bg=bg)
    ws.cell(row=r, column=3, value=basis).font = font("595959", italic=True, size=9)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=7)
    ws.cell(row=r, column=3).fill = _fill(bg)
    v(ws, r, 8, conviction, bold=True, bg=bg)
    for col in [3,4,5,6,7]:
        ws.cell(row=r, column=col).fill = _fill(bg)

# ── Section 3: Conviction Zone Table ──────────────────────────────────────────
r_zt = r_map + 2 + len(anchor_rows) + 2
sec(ws, r_zt, "CONVICTION ZONE TABLE  (risk-adjusted boundaries)", 8)
hdr(ws, r_zt+1, ["Rating", "Price Range", "Std Size", "Risk-Adj Size", "Trigger", "", "", ""])
ws.merge_cells(start_row=r_zt+1, start_column=5, end_row=r_zt+1, end_column=8)

zone_table = [
    ("TRIM",                 f"≥ ${TRIM_R:.2f}",                                       "Sell 25-50%",   "—",
     "At or above blended bull ceiling. Lock gains; keep core if thesis intact.",           "FEE2E2"),
    ("HOLD",                 f"${HOLD_R:.2f} – ${TRIM_R:.2f}",                          "No new buys",   "—",
     "Fairly to fully valued. Maintain existing; no new capital.",                          "DBEAFE"),
    ("GOOD ENTRY",           f"${GE_R:.2f} – ${HOLD_R:.2f}",                            "30%",           f"{ADJ_SIZES['GOOD ENTRY']:.0%}",
     "Stock at or below blended Street Low + DCF Base. Standard entry.",                   "D1FAE5"),
    ("ELITE BUY",            f"${EB_R:.2f} – ${GE_R:.2f}",                              "50%",           f"{ADJ_SIZES['ELITE BUY']:.0%}",
     "Below every analyst's practical floor. Meaningful discount to blended fair value.",   "A7F3D0"),
    ("GENERATIONAL",         f"${GEN_R:.2f} – ${EB_R:.2f}",                             "70%",           f"{ADJ_SIZES['GENERATIONAL']:.0%}",
     "Major market dislocation. Re-read earnings thesis before entering.",                  "6EE7B7"),
    ("PUT LIFE SAVINGS",     f"≤ ${GEN_R:.2f}",                                         "100%",          f"{ADJ_SIZES.get('PUT LIFE SAVINGS', 1.0):.0%}",
     "Panic selloff. Thesis must be intact — verify before buying.",                       "34D399"),
]

for i, (rating, price_range, std_sz, adj_sz, trigger, bg) in enumerate(zone_table):
    r = r_zt + 2 + i
    is_current = (CURRENT_ZONE == rating)
    v(ws, r, 1, rating,      align="left",   bold=is_current, bg=bg)
    v(ws, r, 2, price_range, align="center", bold=is_current, bg=bg)
    v(ws, r, 3, std_sz,      align="center", bg=bg)
    v(ws, r, 4, adj_sz,      align="center", bold=True, bg=bg)
    ws.cell(row=r, column=5, value=trigger).font = font("595959", italic=True, size=9)
    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
    for col in range(5, 9):
        ws.cell(row=r, column=col).fill = _fill(bg)
        ws.cell(row=r, column=col).border = _bd()

# ── Section 4: Current Rating ─────────────────────────────────────────────────
r_cr = r_zt + 2 + len(zone_table) + 2
sec(ws, r_cr, f"CURRENT RATING: {CURRENT_ZONE}", 8)
curr_items = [
    ("Current Price",    f"${CURRENT_PRICE:.2f}"),
    ("Current Rating",   CURRENT_ZONE),
    ("Zone Range",       f"${GE_R:.2f} – ${HOLD_R:.2f}"),
    ("Risk-Adj Size",    f"{ADJ_SIZES['GOOD ENTRY']:.0%} of max allocation"),
    ("Rationale",        f"Stock in GOOD ENTRY zone: ${CURRENT_PRICE:.2f} is above the risk-adj GOOD ENTRY floor "
                         f"(${GE_R:.2f}) but below the HOLD line (${HOLD_R:.2f}). "
                         f"Post-Q1 earnings selloff appears thesis-intact — beat+raise quarter, "
                         f"AI acceleration on track, DOGE risk is timing not structural."),
]
for i, (item, val_txt) in enumerate(curr_items):
    r = r_cr + 1 + i
    v(ws, r, 1, item,    align="left", bold=True, bg=ZONE_COLOR)
    ws.cell(row=r, column=2, value=val_txt).font = font("000000", size=10)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=8)
    for col in range(2, 9):
        ws.cell(row=r, column=col).fill = _fill(ZONE_COLOR)
        ws.cell(row=r, column=col).border = _bd()

# ── Section 5: Risk/Reward by Zone ────────────────────────────────────────────
r_rr = r_cr + 1 + len(curr_items) + 2
sec(ws, r_rr, "RISK / REWARD BY ZONE  (target = Street Average; hard stop = DCF Bear × 0.90)", 8)
hdr(ws, r_rr+1, ["Zone", "Entry (mid)", "Target", "Hard Stop", "Risk/Share", "Reward/Share", "R/R Ratio", "Flag"])

rr_zones = [
    ("GOOD ENTRY",   (GE_R + HOLD_R) / 2,  STREET_AVG, HARD_STOP),
    ("ELITE BUY",    (EB_R + GE_R) / 2,    STREET_AVG, HARD_STOP),
    ("GENERATIONAL", (GEN_R + EB_R) / 2,   STREET_AVG, HARD_STOP),
    ("PUT SAVINGS",  GEN_R * 0.80,          STREET_AVG, HARD_STOP),
]

for i, (zone, entry, target, stop) in enumerate(rr_zones):
    r = r_rr + 2 + i
    risk_sh   = round(entry - stop, 2)
    reward_sh = round(target - entry, 2)
    rr        = round(reward_sh / risk_sh, 2) if risk_sh > 0 else 0
    flag      = "⚠ R/R < 2x" if rr < 2.0 else "✓"
    bg        = zone_colors.get(zone.replace("PUT SAVINGS", "PUT YOUR LIFE SAVINGS"), "FFFFFF")
    v(ws, r, 1, zone,      align="left",  bold=True, bg=bg)
    v(ws, r, 2, entry,     fmt="$#,##0.00", bg=bg)
    v(ws, r, 3, target,    fmt="$#,##0.00", bg=bg)
    v(ws, r, 4, stop,      fmt="$#,##0.00", bg=bg)
    v(ws, r, 5, risk_sh,   fmt="$#,##0.00", bg=bg)
    v(ws, r, 6, reward_sh, fmt="$#,##0.00", bg=bg)
    v(ws, r, 7, rr,        fmt="0.00", bold=(rr >= 2.0), bg=bg)
    v(ws, r, 8, flag,      bg=bg)

# ── Section 6: Stop Loss ──────────────────────────────────────────────────────
r_sl = r_rr + 2 + len(rr_zones) + 2
sec(ws, r_sl, "STOP LOSS & EXIT FRAMEWORK", 8)
hdr(ws, r_sl+1, ["Type", "Level / Trigger", "Action", "", "", "", "", ""])
ws.merge_cells(start_row=r_sl+1, start_column=4, end_row=r_sl+1, end_column=8)

stops = [
    ("Hard Stop",         f"${HARD_STOP:.2f}  (DCF Bear × 0.90)",
     "Mechanical price exit. Don't average down below this level."),
    ("Thesis Stop",       "2+ of 5 checklist items flip red in one quarter",
     "Exit regardless of price. Re-underwrite before re-entering."),
    ("Time Stop",         "18 months from entry if thesis not playing out",
     "Full reassessment if AI monetization hasn't inflected by Q3 FY2027."),
    ("First Trim",        f"Street Average ${STREET_AVG:.0f}",
     "Sell 25% of position — reward unlocked."),
    ("Second Trim",       f"Street High ${STREET_HIGH} / DCF Bull ${DCF_BULL}",
     "Sell 50% of remaining — at full premium valuation."),
]

for i, (stop_type, level, action) in enumerate(stops):
    r = r_sl + 2 + i
    v(ws, r, 1, stop_type, align="left", bold=True)
    v(ws, r, 2, level,     align="left")
    ws.cell(row=r, column=3, value=action).font = font("595959", italic=True, size=9)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=8)

# ── Section 7: Thesis Monitoring Checklist ───────────────────────────────────
r_tm = r_sl + 2 + len(stops) + 2
sec(ws, r_tm, "THESIS MONITORING CHECKLIST  (review after every earnings release)", 8)
hdr(ws, r_tm+1, ["#", "Metric to Watch", "Green (Thesis Intact)", "Red (Thesis Breaking)", "", "", "", ""])
ws.merge_cells(start_row=r_tm+1, start_column=5, end_row=r_tm+1, end_column=8)

checklist = [
    ("1", "cRPO growth",
     "≥15% YoY — forward 12-month revenue backlog growing",
     "< 12% YoY — pipeline drying up"),
    ("2", "Now Assist ACV trajectory",
     "On track to $1.5B+ by year-end 2026",
     "Target reduced or delayed — AI story weakening"),
    ("3", "Non-GAAP operating margin",
     "≥ 30% guided for current fiscal year",
     "Guidance cut below 28% — cost escalation or pricing pressure"),
    ("4", "US Federal revenue (DOGE risk)",
     "Federal contracts stable; DOGE delays resolving in H2",
     "Material federal contract cancellations > 5% of total revenue"),
    ("5", "Competitive position vs Microsoft Copilot",
     "No displacement evidence; workflow breadth maintaining",
     "Major customer win announced by MSFT over NOW in ITSM"),
]

for i, (num, metric, green, red) in enumerate(checklist):
    r = r_tm + 2 + i
    v(ws, r, 1, num, align="center")
    v(ws, r, 2, metric, align="left", bold=True)
    ws.cell(row=r, column=3, value=green).font = font("166534", size=9)
    ws.cell(row=r, column=3).border = _bd()
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=5)
    ws.cell(row=r, column=6, value=red).font = font("991B1B", size=9)
    ws.cell(row=r, column=6).border = _bd()
    ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=8)

wb.save(WORKBOOK)
print(f"Buying Entries tab added → {WORKBOOK}")

# ── Write MD file ─────────────────────────────────────────────────────────────
md = f"""# ServiceNow, Inc. (NOW) — Buying Entries & Conviction Zones
## Date: {DATE} | Current Price: ${CURRENT_PRICE:.2f} | Rating: **{CURRENT_ZONE}**

---

## Blending Framework

- **Tier:** Tier 3 — Standard Growth (75% analyst / 25% DCF)
- **Rationale:** ServiceNow is a profitable, high-visibility platform; DCF is reliable; analyst consensus anchors fair value. Tier 3 chosen over Tier 2 given strong non-GAAP FCF profile (~36% margin).

---

## Risk Profile

| Factor | ST Score (1–5) | Factor | LT Score (1–5) |
|--------|---------------|--------|---------------|
| Earnings consistency | 2 | Moat width | 2 |
| Guidance trend | 2 | Competitive position | 2 |
| Revenue concentration | 2 | Industry structure | 1 |
| Balance sheet | 1 | Management quality | 1 |
| Near-term catalyst risk | 3 | Structural tail risk | 2 |
| **ST Score** | **{ST_SCORE:.1f} (Moderate)** | **LT Score** | **{LT_SCORE:.1f} (Low)** |

- **Zone Discount:** {ZONE_DISC:.1%} → **MoS Multiplier: {MOS_MULT:.3f}**
- **Size Multiplier:** {SIZE_MULT:.3f} (applied to all position sizes)

---

## Key Price Anchors

| Input | Value | Source |
|-------|-------|--------|
| Street High | ${STREET_HIGH:.2f} | Bernstein Outperform (post-Analyst Day, May 6, 2026) |
| Street Average | ${STREET_AVG:.2f} | 35-analyst consensus |
| Street Low | ${STREET_LOW:.2f} | KeyCorp Underweight |
| DCF Bull | ${DCF_BULL:.2f} | 9% WACC, 3.5% TG, 22%→8% rev growth |
| DCF Base | ${DCF_BASE:.2f} | 10% WACC, 3.0% TG, 18%→7% rev growth |
| DCF Bear | ${DCF_BEAR:.2f} | 12% WACC, 2.5% TG, 14%→6% rev growth |

---

## Price Anchor Map

```
PRICE ANCHOR MAP  (Current: ${CURRENT_PRICE:.2f})
──────────────────────────────────────────────────────────────
${TRIM_R:.2f}  TRIM line  (0.75×${STREET_HIGH}+0.25×${DCF_BULL}) × {MOS_MULT:.3f}       →  TRIM
${STREET_HIGH:.2f}  Street High (Bernstein — post-Analyst Day outlier)
${180:.2f}  Morgan Stanley target (Overweight — more typical high-end)
- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
${HOLD_R:.2f}  HOLD line  (0.75×${STREET_AVG:.0f}+0.25×${DCF_BASE}) × {MOS_MULT:.3f}    →  HOLD
${STREET_AVG:.2f}  Street Average (35-analyst consensus)
${STREET_LOW:.2f}  Street Low (KeyCorp Underweight)
- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
${GE_R:.2f}  GOOD ENTRY line  (0.75×${STREET_LOW}+0.25×${DCF_BASE}) × {MOS_MULT:.3f}  →  GOOD ENTRY
- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
★ ${CURRENT_PRICE:.2f}  CURRENT PRICE                                      →  {CURRENT_ZONE}
- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
${EB_R:.2f}  ELITE BUY line  (0.75×(${STREET_LOW}×0.75)+0.25×(${DCF_BASE}×0.75)) × {MOS_MULT:.3f}  →  ELITE BUY
${GEN_R:.2f}  GENERATIONAL line  (0.75×(${STREET_LOW}×0.55)+0.25×${DCF_BEAR}) × {MOS_MULT:.3f}      →  GENERATIONAL
${DCF_BEAR:.2f}  DCF Bear Case                                         →  PUT YOUR LIFE SAVINGS
──────────────────────────────────────────────────────────────
```

---

## Conviction Zone Table

| Rating | Price Range | Std Size | Risk-Adj Size | Trigger |
|--------|------------|---------|--------------|---------|
| **TRIM** | ≥ ${TRIM_R:.2f} | Sell 25–50% | — | At or above blended bull ceiling |
| **HOLD** | ${HOLD_R:.2f} – ${TRIM_R:.2f} | No new buys | — | Fairly to fully valued |
| **GOOD ENTRY** | ${GE_R:.2f} – ${HOLD_R:.2f} | 30% | {ADJ_SIZES['GOOD ENTRY']:.0%} | Below blended Street Low + DCF Base |
| **ELITE BUY** | ${EB_R:.2f} – ${GE_R:.2f} | 50% | {ADJ_SIZES['ELITE BUY']:.0%} | Below every analyst's practical floor |
| **GENERATIONAL** | ${GEN_R:.2f} – ${EB_R:.2f} | 70% | {ADJ_SIZES['GENERATIONAL']:.0%} | Major market dislocation |
| **PUT LIFE SAVINGS** | ≤ ${GEN_R:.2f} | 100% | {int(SIZE_MULT*100)}% | Panic selloff; verify thesis first |

---

## Current Rating

**Current Price: ${CURRENT_PRICE:.2f}**
**Current Rating: {CURRENT_ZONE}**
**Rationale:** Stock is between the risk-adjusted GOOD ENTRY floor (${GE_R:.2f}) and HOLD line (${HOLD_R:.2f}). Post-Q1 FY2026 earnings derating appears thesis-intact — beat + $205M full-year guidance raise, Now Assist AI accelerating to $1.5B ACV. The -17% selloff was driven by Q2 guide optics and DOGE macro uncertainty, not fundamental deterioration. Standard position size of {ADJ_SIZES['GOOD ENTRY']:.0%} of max allocation.

---

## Staged Entry Plan (GOOD ENTRY zone: ${GE_R:.2f} – ${HOLD_R:.2f})

| Tranche | Price | Size | Cumulative |
|---------|-------|------|-----------|
| 1st (initiate) | ~${HOLD_R*0.97:.2f} (upper boundary −3%) | {ADJ_SIZES['GOOD ENTRY']*0.4:.0%} of max | {ADJ_SIZES['GOOD ENTRY']*0.4:.0%} |
| 2nd (add) | ~${(GE_R + HOLD_R)/2:.2f} (zone midpoint) | {ADJ_SIZES['GOOD ENTRY']*0.4:.0%} of max | {ADJ_SIZES['GOOD ENTRY']*0.8:.0%} |
| 3rd (load) | ~${GE_R*1.02:.2f} (near lower boundary) | {ADJ_SIZES['GOOD ENTRY']*0.2:.0%} of max | {ADJ_SIZES['GOOD ENTRY']:.0%} |

*Do not chase if stock gaps above HOLD line before entry. Wait for pullback.*

---

## Exit Targets

| Exit | Price | Action |
|------|-------|--------|
| First trim | ${STREET_AVG:.0f} (Street Average) | Sell 25% — reward unlocked |
| Second trim | ${STREET_HIGH:.0f} / ${DCF_BULL:.0f} (Street High / DCF Bull) | Sell 50% of remaining |
| Full reassess | Above ${TRIM_R:.0f} (TRIM line) | Re-underwrite to justify holding |

**Hold through trims if:** cRPO accelerating, Now Assist ACV raising again, margin expansion continuing.

**Full exit triggers (any price):**
- Two consecutive earnings misses (cRPO + revenue both miss)
- Federal revenue cancellations >5% of total (structural DOGE cut, not timing)
- Microsoft displaces NOW at a major enterprise customer (competitive threat)

---

## Stop Loss

- **Hard Stop:** ${HARD_STOP:.2f} (DCF Bear × 0.90) — mechanical price exit
- **Thesis Stop:** Exit if 2+ of 5 checklist items flip red in one quarter
- **Time Stop:** Full reassessment if AI inflection (Now Assist) hasn't materialized by Q3 FY2027

---

## Thesis Monitoring Checklist

| # | Metric | Green (Intact) | Red (Breaking) |
|---|--------|----------------|----------------|
| 1 | cRPO growth | ≥15% YoY | <12% YoY |
| 2 | Now Assist ACV trajectory | On track to $1.5B+ by year-end | Target reduced |
| 3 | Non-GAAP operating margin | ≥30% guided | Cut below 28% |
| 4 | US Federal revenue (DOGE) | Timing delays resolving | Material cancellations >5% rev |
| 5 | vs Microsoft Copilot | No displacement evidence | Major ITSM customer loss |

*Review after every quarterly earnings release. If 2+ flip red simultaneously, exit.*

---

*Generated: {DATE} | Sources: ServiceNow Q1 FY2026 10-Q, earnings release, analyst research*
"""

with open(MD_OUTPUT, "w") as f:
    f.write(md)

print(f"Buying Entries MD saved → {MD_OUTPUT}")
print(f"\nKey zones (risk-adjusted):")
print(f"  TRIM:        ≥ ${TRIM_R:.2f}")
print(f"  HOLD:        ${HOLD_R:.2f} – ${TRIM_R:.2f}")
print(f"  GOOD ENTRY:  ${GE_R:.2f} – ${HOLD_R:.2f}  ← CURRENT (${CURRENT_PRICE:.2f})")
print(f"  ELITE BUY:   ${EB_R:.2f} – ${GE_R:.2f}")
print(f"  GENERATIONAL: ${GEN_R:.2f} – ${EB_R:.2f}")
print(f"  PUT SAVINGS: ≤ ${GEN_R:.2f}")
