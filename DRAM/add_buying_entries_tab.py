#!/usr/bin/env python3
"""
DRAM add_buying_entries_tab.py
Adds / replaces the Buying Entries sheet in DRAM_Holdings_Model_2026-05-24.xlsx.
Also writes DRAM_Buying_Entries_2026-05-24.md.
Tier 5 Speculative (100% holdings-based / 0% DCF). LT Score 2.4 / ST Score 3.4.
NOTE: Max portfolio allocation 3-5% (speculative ETF, new fund, high concentration).
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import os

WORKBOOK   = Path(__file__).parent / "DRAM_Holdings_Model.xlsx"
SHEET_NAME = "Buying Entries"
MD_OUTPUT  = Path(__file__).parent / "DRAM_Buying_Entries.md"

TICKER        = "DRAM"
DATE          = "May 24, 2026"

# ── Blending Tier: 5 Speculative (ETF — no DCF) ───────────────────────────────
W_A = 1.00    # 100% holdings-based scenario analysis
W_D = 0.00    # 0% DCF (not applicable for ETF)

# Scenario prices (from Holdings Analysis tab)
STREET_HIGH = 100.00   # Bull scenario: memory super-cycle to 2028+
STREET_AVG  =  70.00   # Base scenario: HBM shortage through 2027
STREET_LOW  =  35.00   # Bear scenario: cycle peaks H2 2026

# For zone formulas W_D=0 so DCF values don't affect output, but kept for formula consistency
DCF_BULL = 100.00
DCF_BASE  =  70.00
DCF_BEAR  =  35.00

CURRENT_PRICE = 52.82

# ── Risk Scoring ──────────────────────────────────────────────────────────────
ST_FACTORS = {
    "Concentration risk (73% top 3 names)":        4,   # Very high — a single-name event = ETF event
    "Momentum/volatility (100% gain in 7 weeks)":  3,   # High — reversal risk when momentum fades
    "Foreign underlying liquidity (SKH/Samsung)":  3,   # Moderate-High — Korean stocks via USD ETF
    "Memory cycle timing risk":                    4,   # Very high — notoriously difficult to time
    "New ETF / no track record":                   3,   # Moderate — Roundhill is a credible issuer
}

LT_FACTORS = {
    "Memory supercycle structural thesis":  2,   # AI demand underpins is genuine and long-term
    "Concentration / single-sector risk":   3,   # High — one sector, three names
    "Geographic / currency risk (KRW/JPY)": 2,   # SK Hynix, Samsung, Kioxia are non-USD
    "SK Hynix HBM competitive moat":        2,   # Strong near-term; Samsung may close gap by 2027
    "Memory cyclicality (historical risk)": 3,   # Memory has crashed 70-80% before; cycles are real
}

ST_SCORE = sum(ST_FACTORS.values()) / len(ST_FACTORS)
LT_SCORE = sum(LT_FACTORS.values()) / len(LT_FACTORS)

ZONE_DISC = (LT_SCORE - 1) / 4 * 0.35
MOS_MULT  = 1 - ZONE_DISC
SIZE_MULT = 1 - (ST_SCORE - 1) / 4 * 0.65

# ── Zone Boundary Calculations ────────────────────────────────────────────────
TRIM_S = W_A * STREET_HIGH + W_D * DCF_BULL
HOLD_S = W_A * STREET_AVG  + W_D * DCF_BASE
GE_S   = W_A * STREET_LOW  + W_D * DCF_BASE
EB_S   = W_A * (STREET_LOW * 0.75) + W_D * (DCF_BASE * 0.75)
GEN_S  = W_A * (STREET_LOW * 0.55) + W_D * DCF_BEAR

TRIM_R = round(TRIM_S * MOS_MULT, 2)
HOLD_R = round(HOLD_S * MOS_MULT, 2)
GE_R   = round(GE_S   * MOS_MULT, 2)
EB_R   = round(EB_S   * MOS_MULT, 2)
GEN_R  = round(GEN_S  * MOS_MULT, 2)

# ── Current Zone ──────────────────────────────────────────────────────────────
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

# ── Position Sizes (as % of ETF budget, max 3-5% total portfolio) ────────────
STD_SIZES = {"GOOD ENTRY": 0.30, "ELITE BUY": 0.50, "GENERATIONAL": 0.70, "PUT LIFE SAVINGS": 1.00}
ADJ_SIZES = {k: round(v * SIZE_MULT, 2) for k, v in STD_SIZES.items()}

HARD_STOP     = round(DCF_BEAR * 0.90, 2)
THESIS_STOP   = "Exit if 2+ of 5 thesis checklist items flip red in one quarter"

# ── Style Helpers ─────────────────────────────────────────────────────────────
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

def v(ws, r, col, value, fmt=None, bold=False, bg=None, align="center", wrap=False, span=None):
    c = ws.cell(row=r, column=col, value=value)
    c.font = Font(name=TNR, size=10, bold=bold)
    c.alignment = Alignment(horizontal=align, wrap_text=wrap)
    c.border = _bd()
    if fmt:
        c.number_format = fmt
    if bg:
        c.fill = _fill(bg)
    if span:
        ws.merge_cells(start_row=r, start_column=col, end_row=r, end_column=col + span - 1)
        for ec in range(col+1, col+span):
            ws.cell(row=r, column=ec).border = _bd()
            if bg:
                ws.cell(row=r, column=ec).fill = _fill(bg)
    return c

# ── Build / Replace Sheet ─────────────────────────────────────────────────────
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

ws["A1"].value = "ROUNDHILL MEMORY ETF (DRAM) — BUYING ENTRIES & CONVICTION ZONES"
ws["A1"].font = font("000000", bold=True, size=13)
ws.merge_cells("A1:H1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22

ws["A2"].value = (f"Date: {DATE}  |  Tier 5 Speculative (100% holdings-based / 0% DCF)  |  "
                  f"Current: ${CURRENT_PRICE:.2f}  |  Zone: {CURRENT_ZONE}  |  "
                  f"LT Risk: {LT_SCORE:.1f}  |  ST Risk: {ST_SCORE:.1f}  |  "
                  f"⚠ Max 3-5% total portfolio allocation (speculative ETF)")
ws["A2"].font = font("000000", italic=True, size=9)
ws.merge_cells("A2:H2")
ws["A2"].alignment = Alignment(horizontal="center")

# ── Section 1: Key Inputs ──────────────────────────────────────────────────────
sec(ws, 4, "KEY INPUTS & RISK PROFILE", 8)
hdr(ws, 5, ["Item", "Value", "Note", "", "", "", "", ""])
ws.merge_cells(start_row=5, start_column=3, end_row=5, end_column=8)

inputs = [
    ("Blending Tier",        "Tier 5 (100/0)",           "Speculative ETF — no single-company DCF applicable; 100% holdings-based scenarios"),
    ("⚠ Max Port. Allocation", "3–5% of total portfolio", "ETF is new (7 weeks), concentrated (73% top 3), cyclical — keep position speculative"),
    ("Bull Scenario",        f"${STREET_HIGH:.2f}",       "HBM super-cycle extends to 2028+; MU ~$900+; ETF 4× from inception"),
    ("Base Scenario",        f"${STREET_AVG:.2f}",        "HBM shortage through 2027; MU toward $800; ETF +32.5% from current"),
    ("Bear Scenario",        f"${STREET_LOW:.2f}",        "Memory cycle peaks H2 2026; oversupply 2027; ETF retraces near inception"),
    ("LT Risk Score",        f"{LT_SCORE:.1f} (Moderate-Low)", f"Zone Discount {ZONE_DISC:.1%} → MoS Multiplier {MOS_MULT:.3f}"),
    ("ST Risk Score",        f"{ST_SCORE:.1f} (High)",    f"Size Multiplier {SIZE_MULT:.3f} — high ST risk from concentration + cycle timing"),
]

for i, (item, value, note) in enumerate(inputs):
    r = 6 + i
    v(ws, r, 1, item,  align="left", bold=("⚠" in item))
    v(ws, r, 2, value, bold=True, bg=("FEF9C3" if "⚠" in item else None))
    ws.cell(row=r, column=3, value=note).font = font("595959", italic=True, size=9)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=8)

# ── Section 2: Price Anchor Map ───────────────────────────────────────────────
r_map = 6 + len(inputs) + 2
sec(ws, r_map, "PRICE ANCHOR MAP", 8)
hdr(ws, r_map+1, ["Zone / Level", "Price", "Basis", "Rating", "", "", "", ""])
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
    ("TRIM line",                  TRIM_R,        f"Bull scenario ${STREET_HIGH:.0f} × {MOS_MULT:.3f}",       "TRIM",                  "FEE2E2"),
    ("Bull scenario",              STREET_HIGH,   "HBM super-cycle 2028+; MU ~$900; ETF 4× from inception",  "→ TRIM",                "FEE2E2"),
    ("—————————————",              None,          "—",                                                         "—",                     "FFFFFF"),
    ("HOLD line",                  HOLD_R,        f"Base scenario ${STREET_AVG:.0f} × {MOS_MULT:.3f}",        "HOLD",                  "DBEAFE"),
    ("Base scenario",              STREET_AVG,    "HBM shortage through 2027; Micron/SK Hynix margins hold",  "→ HOLD",                "DBEAFE"),
    ("52W High (all-time high)",   56.38,         "All-time high — only 7 weeks of price history",            "→ HOLD",                "DBEAFE"),
    ("—————————————",              None,          "—",                                                         "—",                     "FFFFFF"),
    ("GOOD ENTRY line",            GE_R,          f"Bear scenario ${STREET_LOW:.0f} × {MOS_MULT:.3f}",        "GOOD ENTRY",            "D1FAE5"),
    (f"★ CURRENT ${CURRENT_PRICE:.2f}", CURRENT_PRICE, "May 24, 2026 — 7 weeks from inception",              CURRENT_ZONE,            ZONE_COLOR),
    ("—————————————",              None,          "—",                                                         "—",                     "FFFFFF"),
    ("ELITE BUY line",             EB_R,          f"Bear×0.75 × {MOS_MULT:.3f}",                              "ELITE BUY",             "A7F3D0"),
    ("GENERATIONAL line",          GEN_R,         f"Bear×0.55 × {MOS_MULT:.3f}",                              "GENERATIONAL",          "6EE7B7"),
    ("Inception price",            27.00,         "April 2, 2026 — all-time low; hard stop near here",        "PUT LIFE SAVINGS",      "34D399"),
    ("Bear scenario / Hard Stop",  HARD_STOP,     f"Bear ${STREET_LOW:.0f} × 0.90 — mechanical exit",         "HARD STOP",             "FEE2E2"),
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
    for col in [3, 4, 5, 6, 7]:
        ws.cell(row=r, column=col).fill = _fill(bg)
        ws.cell(row=r, column=col).border = _bd()
    v(ws, r, 8, conviction, bold=True, bg=bg)

# ── Section 3: Conviction Zone Table ──────────────────────────────────────────
r_zt = r_map + 2 + len(anchor_rows) + 2
sec(ws, r_zt, "CONVICTION ZONE TABLE  (risk-adjusted; sizes as % of ETF budget, NOT total portfolio)", 8)
hdr(ws, r_zt+1, ["Rating", "Price Range", "Std Size", "Risk-Adj Size", "Trigger", "", "", ""])
ws.merge_cells(start_row=r_zt+1, start_column=5, end_row=r_zt+1, end_column=8)

zone_table = [
    ("TRIM",             f"≥ ${TRIM_R:.2f}",               "Sell 25-50%",  "—",
     "At or above bull scenario ceiling. Lock gains; memory cycle approaching peak territory.", "FEE2E2"),
    ("HOLD",             f"${HOLD_R:.2f} – ${TRIM_R:.2f}", "No new buys",  "—",
     "Fairly-to-fully valued relative to base scenario. Maintain existing position.",           "DBEAFE"),
    ("GOOD ENTRY",       f"${GE_R:.2f} – ${HOLD_R:.2f}",  "30%",  f"{ADJ_SIZES['GOOD ENTRY']:.0%}",
     "Below base scenario risk-adj line. Standard entry for confirmed cycle positioning.",      "D1FAE5"),
    ("ELITE BUY",        f"${EB_R:.2f} – ${GE_R:.2f}",    "50%",  f"{ADJ_SIZES['ELITE BUY']:.0%}",
     "Significant selloff — re-read thesis before adding. Cycle intact? Then increase.",       "A7F3D0"),
    ("GENERATIONAL",     f"${GEN_R:.2f} – ${EB_R:.2f}",   "70%",  f"{ADJ_SIZES['GENERATIONAL']:.0%}",
     "Panic selloff near bear scenario. Verify AI capex and HBM demand are intact.",           "6EE7B7"),
    ("PUT LIFE SAVINGS", f"≤ ${GEN_R:.2f}",                "100%", f"{ADJ_SIZES.get('PUT LIFE SAVINGS', round(SIZE_MULT, 2)):.0%}",
     "Near-inception prices. Catastrophic selloff. Only enter if thesis completely intact.",   "34D399"),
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

# ── Section 4: Current Rating ──────────────────────────────────────────────────
r_cr = r_zt + 2 + len(zone_table) + 2
sec(ws, r_cr, f"CURRENT RATING: {CURRENT_ZONE}", 8)
curr_items = [
    ("Current Price",      f"${CURRENT_PRICE:.2f}"),
    ("Current Rating",     CURRENT_ZONE),
    ("Zone Range",         f"${GE_R:.2f} – ${HOLD_R:.2f}"),
    ("Risk-Adj Size",      f"{ADJ_SIZES['GOOD ENTRY']:.0%} of ETF budget  (ETF budget = max 3-5% of total portfolio)"),
    ("Rationale",          f"At ${CURRENT_PRICE:.2f}, DRAM is between the risk-adj GOOD ENTRY floor (${GE_R:.2f}) "
                           f"and HOLD line (${HOLD_R:.2f}). Memory supercycle thesis intact. "
                           f"Approaching HOLD line — do not chase above ${HOLD_R:.2f}. "
                           f"Key upcoming catalyst: Micron Q3 FY2026 earnings (~June 25, 2026)."),
]
for i, (item, val_txt) in enumerate(curr_items):
    r = r_cr + 1 + i
    v(ws, r, 1, item,    align="left", bold=True, bg=ZONE_COLOR)
    ws.cell(row=r, column=2, value=val_txt).font = font("000000", size=10)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=8)
    for col in range(2, 9):
        ws.cell(row=r, column=col).fill = _fill(ZONE_COLOR)
        ws.cell(row=r, column=col).border = _bd()

# ── Section 5: Risk / Reward by Zone ──────────────────────────────────────────
r_rr = r_cr + 1 + len(curr_items) + 2
sec(ws, r_rr, "RISK / REWARD BY ZONE  (target = base scenario $70; hard stop = $31.50)", 8)
hdr(ws, r_rr+1, ["Zone", "Entry (mid)", "Target", "Hard Stop", "Risk/Unit", "Reward/Unit", "R/R Ratio", "Flag"])

rr_zones = [
    ("GOOD ENTRY",   (GE_R + HOLD_R) / 2,   STREET_AVG, HARD_STOP),
    ("ELITE BUY",    (EB_R + GE_R) / 2,     STREET_AVG, HARD_STOP),
    ("GENERATIONAL", (GEN_R + EB_R) / 2,    STREET_AVG, HARD_STOP),
    ("PUT SAVINGS",  GEN_R * 0.80,           STREET_AVG, HARD_STOP),
]

for i, (zone, entry, target, stop) in enumerate(rr_zones):
    r = r_rr + 2 + i
    risk_sh   = round(entry - stop, 2)
    reward_sh = round(target - entry, 2)
    rr        = round(reward_sh / risk_sh, 2) if risk_sh > 0 else 0
    flag      = "⚠ R/R < 2x" if rr < 2.0 else "✓"
    bg        = zone_colors.get(zone.replace("PUT SAVINGS", "PUT YOUR LIFE SAVINGS"), "FFFFFF")
    v(ws, r, 1, zone,      align="left", bold=True, bg=bg)
    v(ws, r, 2, entry,     fmt="$#,##0.00", bg=bg)
    v(ws, r, 3, target,    fmt="$#,##0.00", bg=bg)
    v(ws, r, 4, stop,      fmt="$#,##0.00", bg=bg)
    v(ws, r, 5, risk_sh,   fmt="$#,##0.00", bg=bg)
    v(ws, r, 6, reward_sh, fmt="$#,##0.00", bg=bg)
    v(ws, r, 7, rr,        fmt="0.00", bold=(rr >= 2.0), bg=bg)
    v(ws, r, 8, flag,      bg=bg)

# ── Section 6: Stop Loss ───────────────────────────────────────────────────────
r_sl = r_rr + 2 + len(rr_zones) + 2
sec(ws, r_sl, "STOP LOSS & EXIT FRAMEWORK", 8)
hdr(ws, r_sl+1, ["Type", "Level / Trigger", "Action", "", "", "", "", ""])
ws.merge_cells(start_row=r_sl+1, start_column=4, end_row=r_sl+1, end_column=8)

stops = [
    ("Hard Stop",      f"${HARD_STOP:.2f}  (Bear ${STREET_LOW:.0f} × 0.90)",
     "Mechanical exit. Near inception price. If reached, memory cycle thesis has broken."),
    ("Thesis Stop",    "2+ of 5 checklist items flip red",
     "Exit regardless of price. Re-underwrite before re-entering."),
    ("Cycle Peak Stop","SK Hynix/Micron gross margins both decline QoQ for 2 consecutive quarters",
     "Cycle peak signal. Reduce position 50% and raise hard stop."),
    ("First Trim",     f"Base scenario ${STREET_AVG:.0f}",
     "Sell 30% of position at base — reward unlocked."),
    ("Second Trim",    f"Bull scenario ${STREET_HIGH:.0f}",
     "Sell 50% of remaining at bull scenario price."),
    ("Full Exit",      "Above TRIM line ${:.2f} — OR — thesis break".format(TRIM_R),
     "Re-underwrite completely at full bull valuation."),
]

for i, (stop_type, level, action) in enumerate(stops):
    r = r_sl + 2 + i
    v(ws, r, 1, stop_type, align="left", bold=True)
    v(ws, r, 2, level,     align="left")
    ws.cell(row=r, column=3, value=action).font = font("595959", italic=True, size=9)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=8)

# ── Section 7: Thesis Monitoring Checklist ────────────────────────────────────
r_tm = r_sl + 2 + len(stops) + 2
sec(ws, r_tm, "THESIS MONITORING CHECKLIST  (review after each major holding's earnings release)", 8)
hdr(ws, r_tm+1, ["#", "Metric to Watch", "Green (Thesis Intact)", "Red (Thesis Breaking)", "", "", "", ""])
ws.merge_cells(start_row=r_tm+1, start_column=5, end_row=r_tm+1, end_column=8)

checklist = [
    ("1", "Micron quarterly gross margin",
     "Holds ≥75% for Q3/Q4 FY2026; guidance maintained",
     "GM guidance cut below 65% — pricing headwinds starting"),
    ("2", "SK Hynix HBM market share",
     "Maintains ≥50% HBM revenue share; Q2 2026 margins ≥65%",
     "Share falls below 45% — Samsung HBM4 ramp faster than expected"),
    ("3", "AI capex / hyperscaler spend",
     "Microsoft/Google/Meta/Amazon AI infra spend growing or flat",
     "Major hyperscaler guides AI capex lower >20% — demand thesis break"),
    ("4", "Samsung HBM4 qualification timeline",
     "Samsung HBM4 not yet certified by NVIDIA by Q4 2026",
     "Samsung HBM4 certified + rapid ramp — SK Hynix pricing power hit"),
    ("5", "DRAM/NAND spot prices (TrendForce monthly)",
     "Spot prices flat-to-rising; no oversupply signals",
     "3 consecutive months of spot DRAM price decline — cycle peak signal"),
]

for i, (num, metric, green, red) in enumerate(checklist):
    r = r_tm + 2 + i
    v(ws, r, 1, num,    align="center")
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
md = f"""# Roundhill Memory ETF (DRAM) — Buying Entries & Conviction Zones
## Date: {DATE} | Current Price: ${CURRENT_PRICE:.2f} | Rating: **{CURRENT_ZONE}**

---

## Blending Framework

- **Tier:** Tier 5 — Speculative (100% holdings-based / 0% DCF)
- **Rationale:** DRAM is an actively managed ETF, not a single company. No standalone DCF is applicable. Scenario prices (Bear/Base/Bull) are derived from memory cycle analysis and holdings-weighted valuation. All weighting applied to cycle scenario prices.
- **⚠ Warning:** Max 3–5% of total portfolio. This is a concentrated, cyclical, 7-week-old ETF. Treat as speculative, not a core position.

---

## Risk Profile

| Factor | ST Score (1–5) | Factor | LT Score (1–5) |
|--------|---------------|--------|---------------|
| Concentration (73% top 3) | 4 | Memory supercycle thesis | 2 |
| Momentum/volatility | 3 | Concentration/sector risk | 3 |
| Foreign underlying liquidity | 3 | Geographic/currency risk | 2 |
| Memory cycle timing | 4 | SK Hynix HBM moat | 2 |
| New ETF / no track record | 3 | Memory cyclicality | 3 |
| **ST Score** | **{ST_SCORE:.1f} (High)** | **LT Score** | **{LT_SCORE:.1f} (Moderate)** |

- **Zone Discount:** {ZONE_DISC:.1%} → **MoS Multiplier: {MOS_MULT:.3f}**
- **Size Multiplier:** {SIZE_MULT:.3f} (applied to all position sizes within ETF budget)

---

## Scenario Price Anchors

| Scenario | Price | Basis |
|----------|-------|-------|
| Bull | ${STREET_HIGH:.2f} | Memory super-cycle 2028+; HBM4 monopoly; MU ~$900+ |
| Base | ${STREET_AVG:.2f} | HBM shortage through 2027; cycle intact; MU $800 |
| Bear | ${STREET_LOW:.2f} | Cycle peaks H2 2026; oversupply returns 2027 |

---

## Price Anchor Map

```
PRICE ANCHOR MAP  (Current: ${CURRENT_PRICE:.2f}  |  Inception: $27.00)
──────────────────────────────────────────────────────────────────
${TRIM_R:.2f}  TRIM line  (Bull ${STREET_HIGH:.0f} × {MOS_MULT:.3f})              →  TRIM
${STREET_HIGH:.2f}  Bull scenario  (HBM super-cycle 2028+)
- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
${HOLD_R:.2f}  HOLD line  (Base ${STREET_AVG:.0f} × {MOS_MULT:.3f})              →  HOLD
${STREET_AVG:.2f}  Base scenario  (HBM shortage through 2027)
${56.38:.2f}  52W / All-Time High                                →  HOLD
- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
${GE_R:.2f}  GOOD ENTRY line  (Bear ${STREET_LOW:.0f} × {MOS_MULT:.3f})         →  GOOD ENTRY
- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
★ ${CURRENT_PRICE:.2f}  CURRENT PRICE                                  →  {CURRENT_ZONE}
- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
${EB_R:.2f}  ELITE BUY line  (Bear×0.75 × {MOS_MULT:.3f})              →  ELITE BUY
${GEN_R:.2f}  GENERATIONAL line  (Bear×0.55 × {MOS_MULT:.3f})          →  GENERATIONAL
${27.00:.2f}  Inception price  (all-time low)                  →  PUT LIFE SAVINGS
${HARD_STOP:.2f}  Hard Stop  (Bear × 0.90)                        →  MECHANICAL EXIT
──────────────────────────────────────────────────────────────────
```

---

## Conviction Zone Table

| Rating | Price Range | Std Size | Risk-Adj Size | Trigger |
|--------|------------|---------|--------------|---------|
| **TRIM** | ≥ ${TRIM_R:.2f} | Sell 25–50% | — | Bull scenario ceiling |
| **HOLD** | ${HOLD_R:.2f} – ${TRIM_R:.2f} | No new buys | — | Base-to-bull range |
| **GOOD ENTRY** | ${GE_R:.2f} – ${HOLD_R:.2f} | 30% | {ADJ_SIZES['GOOD ENTRY']:.0%} | Below base scenario |
| **ELITE BUY** | ${EB_R:.2f} – ${GE_R:.2f} | 50% | {ADJ_SIZES['ELITE BUY']:.0%} | Significant selloff |
| **GENERATIONAL** | ${GEN_R:.2f} – ${EB_R:.2f} | 70% | {ADJ_SIZES['GENERATIONAL']:.0%} | Near-bear scenario |
| **PUT LIFE SAVINGS** | ≤ ${GEN_R:.2f} | 100% | {round(1.0 * SIZE_MULT, 2):.0%} | Near inception; thesis must be intact |

*All sizes as % of ETF budget (max 3–5% total portfolio).*

---

## Current Rating

**Current Price: ${CURRENT_PRICE:.2f}**
**Current Rating: {CURRENT_ZONE}**
**Zone Range:** ${GE_R:.2f} – ${HOLD_R:.2f}

Standard entry zone. ETF is below the base scenario risk-adj line but above the bear scenario floor. Memory supercycle thesis intact per SK Hynix (Q1 2026 record profits), Micron (Q3 guide $33.5B), and Samsung (record DS profits). Most critical upcoming catalyst: **Micron Q3 FY2026 earnings (~June 25, 2026)**.

Risk-adjusted size: **{ADJ_SIZES['GOOD ENTRY']:.0%} of ETF budget** (do NOT exceed 3–5% total portfolio for ETF budget itself).

---

## Staged Entry Plan (GOOD ENTRY zone: ${GE_R:.2f} – ${HOLD_R:.2f})

| Tranche | Price | Size | Cumulative |
|---------|-------|------|-----------|
| 1st (initiate) | ~${HOLD_R*0.97:.2f} (upper boundary −3%) | {ADJ_SIZES['GOOD ENTRY']*0.4:.0%} of budget | {ADJ_SIZES['GOOD ENTRY']*0.4:.0%} |
| 2nd (add) | ~${(GE_R + HOLD_R)/2:.2f} (zone midpoint) | {ADJ_SIZES['GOOD ENTRY']*0.4:.0%} of budget | {ADJ_SIZES['GOOD ENTRY']*0.8:.0%} |
| 3rd (load) | ~${GE_R*1.03:.2f} (near lower boundary) | {ADJ_SIZES['GOOD ENTRY']*0.2:.0%} of budget | {ADJ_SIZES['GOOD ENTRY']:.0%} |

*Do not chase if ETF gaps above HOLD line (${HOLD_R:.2f}) before entry.*

---

## Exit Targets

| Exit | Price | Action |
|------|-------|--------|
| First trim | ${STREET_AVG:.0f} (Base scenario) | Sell 30% — reward unlocked |
| Second trim | ${STREET_HIGH:.0f} (Bull scenario) | Sell 50% of remaining |
| Full reassess | Above ${TRIM_R:.2f} (TRIM line) | Re-underwrite cycle duration |

---

## Stop Loss

- **Hard Stop:** ${HARD_STOP:.2f} (Bear × 0.90 — near inception price; cycle thesis broken)
- **Thesis Stop:** Exit if 2+ of 5 checklist items flip red in one quarter
- **Cycle Peak Stop:** Reduce 50% if SK Hynix + Micron gross margins both decline QoQ for 2 consecutive quarters

---

## Thesis Monitoring Checklist

| # | Metric | Green (Intact) | Red (Breaking) |
|---|--------|----------------|----------------|
| 1 | Micron quarterly GM | ≥75% Q3/Q4 FY2026 | Cut below 65% |
| 2 | SK Hynix HBM market share | ≥50% HBM revenue share | Falls below 45% |
| 3 | AI capex / hyperscaler spend | Growing or flat | Major cut >20% |
| 4 | Samsung HBM4 qualification | Not yet certified by Q4 2026 | NVIDIA certifies Samsung HBM4 + rapid ramp |
| 5 | DRAM/NAND spot prices (TrendForce) | Flat-to-rising | 3 consecutive monthly declines |

*Review after every quarterly earnings from Micron, SK Hynix, and Samsung.*

---

*Generated: {DATE} | Sources: Roundhill DRAM ETF filings, Micron IR, SK Hynix IR, CNBC, TipRanks, Yahoo Finance*
"""

with open(MD_OUTPUT, "w") as f:
    f.write(md)

print(f"Buying Entries MD saved → {MD_OUTPUT}")
print(f"\nKey zones (risk-adjusted):")
print(f"  TRIM:          ≥ ${TRIM_R:.2f}")
print(f"  HOLD:          ${HOLD_R:.2f} – ${TRIM_R:.2f}")
print(f"  GOOD ENTRY:    ${GE_R:.2f} – ${HOLD_R:.2f}  ← CURRENT (${CURRENT_PRICE:.2f})")
print(f"  ELITE BUY:     ${EB_R:.2f} – ${GE_R:.2f}")
print(f"  GENERATIONAL:  ${GEN_R:.2f} – ${EB_R:.2f}")
print(f"  PUT SAVINGS:   ≤ ${GEN_R:.2f}")
print(f"  HARD STOP:     ${HARD_STOP:.2f}")
