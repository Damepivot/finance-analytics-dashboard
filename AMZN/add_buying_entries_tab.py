#!/usr/bin/env python3
"""
AMZN add_buying_entries_tab.py
Adds / replaces the Buying Entries sheet in AMZN_DCF_Model_2026-05-24.xlsx.
Also writes AMZN_Buying_Entries_2026-05-24.md.
Tier 1 Platform/Ecosystem (80/20 analyst/DCF blend). LT Score 1.4 / ST Score 1.2.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import os

WORKBOOK   = Path(__file__).parent / "AMZN_DCF_Model.xlsx"
SHEET_NAME = "Buying Entries"
MD_OUTPUT  = Path(__file__).parent / "AMZN_Buying_Entries.md"

# ── Inputs ────────────────────────────────────────────────────────────────────
TICKER        = "AMZN"
DATE          = "May 24, 2026"

# Blending tier: Tier 1 Platform/Ecosystem (80/20 per CLAUDE.md)
W_A = 0.80
W_D = 0.20

# Street targets (post-Q1 2026 earnings; all 35 analysts)
STREET_HIGH = 370.00   # Benchmark (Buy, Apr 30)
STREET_AVG  = 295.06   # 35-analyst average
STREET_LOW  = 220.00   # DA Davidson (Neutral — only non-Buy; most cautious)

# DCF scenario prices (from DCF model base case B4=2)
# Note: CapEx-heavy business model compresses near-term FCF vs EBIT
DCF_BULL = 400.00   # 9.5% WACC, 3.5% TG, 17%→7% growth, 14%→22% EBIT margins
DCF_BASE = 209.00   # 10.0% WACC, 3.0% TG, 14%→6% growth, 13%→17% EBIT margins
DCF_BEAR =  68.00   # 11.0% WACC, 2.5% TG, 12%→5% growth, 12%→10% EBIT margins

CURRENT_PRICE = 273.50

# ── Risk scoring ──────────────────────────────────────────────────────────────
ST_FACTORS = {
    "Earnings consistency":           1,  # Perfect beat record; Q1 2026 beat on every line
    "Guidance trend":                 1,  # Q2 guidance in-line to above; consistent beat+raise history
    "Revenue/customer concentration": 1,  # Extremely diversified: retail, AWS, ads, logistics, Prime
    "Balance sheet health":           1,  # Net cash $29B, $139.5B operating CF in FY2025
    "Near-term catalyst/regulatory":  2,  # Tariff risk on retail goods, antitrust scrutiny, CapEx ROI uncertainty
}

LT_FACTORS = {
    "Moat width":                     1,  # Exceptionally wide: AWS lock-in, Prime flywheel, 3P marketplace, logistics network
    "Competitive position":           2,  # Strong but GCP/Azure compete in cloud; Walmart/Target in retail; TikTok ads
    "Industry structure":             1,  # Cloud/AI/ads are secular growth; retail TAM massive; multiple expanding markets
    "Management quality":             1,  # Andy Jassy strong track record; company culture of long-term orientation
    "Structural/regulatory tail":     2,  # Antitrust risk (FTC); data privacy; geopolitical cloud competition; AI regulation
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
ws["A1"].value = "AMAZON.COM, INC. (AMZN) — BUYING ENTRIES & CONVICTION ZONES"
ws["A1"].font = font("000000", bold=True, size=13)
ws.merge_cells("A1:H1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22

ws["A2"].value = (f"Date: {DATE}  |  Tier 1 Platform/Ecosystem (80% analyst / 20% DCF)  |  "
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
    ("Blending Tier",           "Tier 1 (80/20)",  "Platform/Ecosystem — DCF significantly undervalues AWS/AI optionality; analyst targets anchor fair value"),
    ("Street High",             f"${STREET_HIGH:.2f}", "Benchmark (Buy, Apr 30, 2026) — most bullish; AWS custom silicon + full AI platform thesis"),
    ("Street Average",          f"${STREET_AVG:.2f}", f"35-analyst consensus avg; +{(STREET_AVG/CURRENT_PRICE-1):.1%} upside from current price"),
    ("Street Low",              f"${STREET_LOW:.2f}", "DA Davidson (Neutral — only non-Buy) — most cautious on macro/tariff headwinds"),
    ("DCF Bull",                f"${DCF_BULL:.2f}", "9.5% WACC, 3.5% TG, 17%→7% growth, 14%→22% EBIT; CapEx normalizes to 10%"),
    ("DCF Base",                f"${DCF_BASE:.2f}", "10.0% WACC, 3.0% TG, 14%→6% growth, 13%→17% EBIT; CapEx normalizes to 11%"),
    ("DCF Bear",                f"${DCF_BEAR:.2f}", "11.0% WACC, 2.5% TG, 12%→5% growth, 12%→10% EBIT; CapEx stays elevated — FCF crushed"),
    ("LT Risk Score",           f"{LT_SCORE:.1f} (Low-Moderate)", f"Zone Discount {ZONE_DISC:.1%} → MoS Multiplier {MOS_MULT:.3f}"),
    ("ST Risk Score",           f"{ST_SCORE:.1f} (Minimal)", f"Size Multiplier {SIZE_MULT:.3f} — near-pristine execution; minimal near-term risk"),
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
    ("TRIM line",                 TRIM_R,   f"0.80×${STREET_HIGH:.0f}+0.20×${DCF_BULL:.0f} × {MOS_MULT:.3f}",  "TRIM",                  "FEE2E2"),
    ("Street High (Benchmark)",   370.00,   "Benchmark Buy — most bullish AWS custom silicon thesis",             "→ TRIM",                "FEE2E2"),
    ("52-Week High (May 6)",       278.56,   "All-time high; post-Q1 beat rally peak",                            "→ approaching TRIM",    "FEE2E2"),
    ("—————————————",             None,     "—",                                                                  "—",                     "FFFFFF"),
    ("HOLD line",                 HOLD_R,   f"0.80×${STREET_AVG:.0f}+0.20×${DCF_BASE:.0f} × {MOS_MULT:.3f}",   "HOLD",                  "DBEAFE"),
    ("Street Average",            STREET_AVG, "35-analyst consensus average",                                    "→ HOLD",                "DBEAFE"),
    ("—————————————",             None,     "—",                                                                  "—",                     "FFFFFF"),
    (f"★ CURRENT PRICE ${CURRENT_PRICE:.2f}", CURRENT_PRICE, "Near 52W high; post-Q1 2026 earnings rally",      CURRENT_ZONE,            ZONE_COLOR),
    ("—————————————",             None,     "—",                                                                  "—",                     "FFFFFF"),
    ("GOOD ENTRY line",           GE_R,     f"0.80×${STREET_LOW:.0f}+0.20×${DCF_BASE:.0f} × {MOS_MULT:.3f}",   "GOOD ENTRY",            "D1FAE5"),
    ("Street Low (DA Davidson)",  STREET_LOW, "DA Davidson Neutral — only non-Buy analyst",                      "→ GOOD ENTRY",          "D1FAE5"),
    ("—————————————",             None,     "—",                                                                  "—",                     "FFFFFF"),
    ("ELITE BUY line",            EB_R,     f"0.80×(${STREET_LOW:.0f}×0.75)+0.20×(${DCF_BASE:.0f}×0.75) × {MOS_MULT:.3f}", "ELITE BUY", "A7F3D0"),
    ("GENERATIONAL line",         GEN_R,    f"0.80×(${STREET_LOW:.0f}×0.55)+0.20×${DCF_BEAR:.0f} × {MOS_MULT:.3f}", "GENERATIONAL",      "6EE7B7"),
    ("DCF Bear Case",             DCF_BEAR, "11% WACC, 2.5% TG — CapEx ROI fails, AWS growth stalls",            "PUT LIFE SAVINGS",      "34D399"),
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
     "At or above blended bull ceiling. Lock gains; keep core if AI thesis accelerating.",     "FEE2E2"),
    ("HOLD",                 f"${HOLD_R:.2f} – ${TRIM_R:.2f}",                          "No new buys",   "—",
     "Fairly to fully valued. Maintain existing; no new capital at these levels.",             "DBEAFE"),
    ("GOOD ENTRY",           f"${GE_R:.2f} – ${HOLD_R:.2f}",                            "30%",           f"{ADJ_SIZES['GOOD ENTRY']:.0%}",
     "At/below blended Street Low + DCF Base. Standard entry; stock below analyst consensus.", "D1FAE5"),
    ("ELITE BUY",            f"${EB_R:.2f} – ${GE_R:.2f}",                              "50%",           f"{ADJ_SIZES['ELITE BUY']:.0%}",
     "Deep discount to all analyst targets. Meaningful dislocation from fair value.",          "A7F3D0"),
    ("GENERATIONAL",         f"${GEN_R:.2f} – ${EB_R:.2f}",                             "70%",           f"{ADJ_SIZES['GENERATIONAL']:.0%}",
     "Major market dislocation. Re-read earnings thesis before entering.",                     "6EE7B7"),
    ("PUT LIFE SAVINGS",     f"≤ ${GEN_R:.2f}",                                         "100%",          f"{ADJ_SIZES.get('PUT LIFE SAVINGS', 1.0):.0%}",
     "Panic selloff near DCF Bear. Verify thesis still intact before maximum deployment.",     "34D399"),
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

zone_ranges = {
    "TRIM":                  (TRIM_R,  None,   "—"),
    "HOLD":                  (HOLD_R,  TRIM_R, "—"),
    "GOOD ENTRY":            (GE_R,    HOLD_R, f"{ADJ_SIZES['GOOD ENTRY']:.0%} of max allocation"),
    "ELITE BUY":             (EB_R,    GE_R,   f"{ADJ_SIZES['ELITE BUY']:.0%} of max allocation"),
    "GENERATIONAL":          (GEN_R,   EB_R,   f"{ADJ_SIZES['GENERATIONAL']:.0%} of max allocation"),
    "PUT YOUR LIFE SAVINGS": (None,    GEN_R,  f"{ADJ_SIZES.get('PUT LIFE SAVINGS', 1.0):.0%} of max allocation"),
}
z_lo, z_hi, z_size = zone_ranges.get(CURRENT_ZONE, (None, None, "—"))
z_range_str = (f"${z_lo:.2f} – ${z_hi:.2f}" if z_lo and z_hi
               else (f"≥ ${z_lo:.2f}" if z_lo else f"≤ ${z_hi:.2f}"))

if CURRENT_ZONE == "HOLD":
    rationale = (f"Amazon at ${CURRENT_PRICE:.2f} sits in HOLD territory — above the risk-adjusted GOOD ENTRY "
                 f"floor (${GE_R:.2f}) and below the TRIM line (${TRIM_R:.2f}). "
                 f"Stock is near all-time high after Q1 2026 record beat (EPS $2.78 vs $1.64 est). "
                 f"Analyst consensus ${STREET_AVG:.0f} implies +{(STREET_AVG/CURRENT_PRICE-1)*100:.0f}% upside but stock is "
                 f"fairly valued on blended basis. No new buying at these levels — maintain existing; "
                 f"add on pullback to GOOD ENTRY (${GE_R:.2f}–${HOLD_R:.2f}).")
elif CURRENT_ZONE == "GOOD ENTRY":
    rationale = (f"Amazon trades at ${CURRENT_PRICE:.2f}, between risk-adjusted GOOD ENTRY floor "
                 f"(${GE_R:.2f}) and HOLD line (${HOLD_R:.2f}). "
                 f"Analyst consensus of ${STREET_AVG:.0f} implies +{(STREET_AVG/CURRENT_PRICE-1)*100:.0f}% upside. "
                 f"DCF undervalues AWS/AI optionality; 80/20 blend correctly weights analyst targets. "
                 f"Tier 1 platform with secular AI tailwinds justifies GOOD ENTRY allocation.")
else:
    rationale = (f"Amazon at ${CURRENT_PRICE:.2f} is in {CURRENT_ZONE} zone ({z_range_str}). "
                 f"Analyst consensus ${STREET_AVG:.0f} (+{(STREET_AVG/CURRENT_PRICE-1)*100:.0f}% upside). "
                 f"Review thesis and scale position accordingly.")

curr_items = [
    ("Current Price",    f"${CURRENT_PRICE:.2f}"),
    ("Current Rating",   CURRENT_ZONE),
    ("Zone Range",       z_range_str),
    ("Risk-Adj Size",    z_size),
    ("Rationale",        rationale),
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
     "Mechanical price exit. This would represent a ~75% drawdown from current — catastrophic scenario only."),
    ("Thesis Stop",       "2+ of 5 checklist items flip red in one quarter",
     "Exit regardless of price. AWS growth deceleration + margin compression would qualify."),
    ("Time Stop",         "18 months from entry if AI CapEx cycle not generating visible returns",
     "Full reassessment if AWS margin expansion stalls despite $150B+ annual CapEx by FY2028."),
    ("First Trim",        f"Street Average ${STREET_AVG:.0f}",
     "Sell 25% — reward unlocked. This is analyst consensus fair value."),
    ("Second Trim",       f"Street High ${STREET_HIGH:.0f} / DCF Bull ${DCF_BULL:.0f}",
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
    ("1", "AWS revenue growth",
     "≥ 25% YoY — hyperscaler cycle sustained with AI workloads",
     "< 20% YoY for 2 consecutive quarters — hyperscaler saturation"),
    ("2", "AWS operating margin",
     "≥ 35% — premium cloud economics intact (Q1 2026: 37.7%)",
     "< 30% — pricing pressure or cost inflation in compute/networking"),
    ("3", "Advertising revenue growth",
     "≥ 18% YoY — second flywheel compounding",
     "< 12% YoY — macro ad spend pullback or TikTok/competitor share loss"),
    ("4", "CapEx productivity (OI$ growth > CapEx$ growth)",
     "Operating income dollars growing faster than CapEx dollars",
     "CapEx growing faster than OI for 2+ years — ROI thesis breaking"),
    ("5", "North America / International retail margins",
     "Combined retail OI margin > 6% — efficiency gains on track",
     "Retail margin < 4% for 2 quarters — tariff/logistics cost spiral"),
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
md = f"""# Amazon.com, Inc. (AMZN) — Buying Entries & Conviction Zones
## Date: {DATE} | Current Price: ${CURRENT_PRICE:.2f} | Rating: **{CURRENT_ZONE}**

---

## Blending Framework

- **Tier:** Tier 1 — Platform/Ecosystem (80% analyst / 20% DCF)
- **Rationale:** Amazon's DCF significantly undervalues AWS/AI optionality, advertising flywheel, and Prime ecosystem network effects. Analyst targets capture ecosystem value and long-duration growth that a 7-year DCF cannot fully model. 80/20 heavily favors analyst consensus over DCF intrinsic value.

---

## Risk Profile

| Factor | ST Score (1–5) | Factor | LT Score (1–5) |
|--------|---------------|--------|---------------|
| Earnings consistency | 1 | Moat width | 1 |
| Guidance trend | 1 | Competitive position | 2 |
| Revenue concentration | 1 | Industry structure | 1 |
| Balance sheet | 1 | Management quality | 1 |
| Near-term catalyst risk | 2 | Structural tail risk | 2 |
| **ST Score** | **{ST_SCORE:.1f} (Minimal)** | **LT Score** | **{LT_SCORE:.1f} (Low-Moderate)** |

- **Zone Discount:** {ZONE_DISC:.1%} → **MoS Multiplier: {MOS_MULT:.3f}**
- **Size Multiplier:** {SIZE_MULT:.3f} (applied to all position sizes — near-maximum; Amazon's execution track record is exceptional)

---

## Key Price Anchors

| Input | Value | Source |
|-------|-------|--------|
| Street High | ${STREET_HIGH:.2f} | Benchmark Buy (Apr 30, 2026) — AWS custom silicon thesis |
| Street Average | ${STREET_AVG:.2f} | 35-analyst consensus (post-Q1 2026 earnings) |
| Street Low | ${STREET_LOW:.2f} | DA Davidson Neutral — only non-Buy; macro/tariff concern |
| DCF Bull | ${DCF_BULL:.2f} | 9.5% WACC, 3.5% TG, 17%→7% growth, margins to 22% |
| DCF Base | ${DCF_BASE:.2f} | 10.0% WACC, 3.0% TG, 14%→6% growth, margins to 17% |
| DCF Bear | ${DCF_BEAR:.2f} | 11.0% WACC, 2.5% TG, 12%→5% growth, CapEx stays elevated |

---

## Price Anchor Map

```
PRICE ANCHOR MAP  (Current: ${CURRENT_PRICE:.2f})
──────────────────────────────────────────────────────────────
${TRIM_R:.2f}  TRIM line  (0.80×${STREET_HIGH:.0f}+0.20×${DCF_BULL:.0f}) × {MOS_MULT:.3f}     →  TRIM
${STREET_HIGH:.2f}  Street High (Benchmark — AWS custom silicon Bull)
$278.56  52-Week High / ATH (May 6, 2026)
- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
${HOLD_R:.2f}  HOLD line  (0.80×${STREET_AVG:.0f}+0.20×${DCF_BASE:.0f}) × {MOS_MULT:.3f}    →  HOLD
${STREET_AVG:.2f}  Street Average (35-analyst consensus)
- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
★ ${CURRENT_PRICE:.2f}  CURRENT PRICE                                       →  {CURRENT_ZONE}
- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
${GE_R:.2f}  GOOD ENTRY line  (0.80×${STREET_LOW:.0f}+0.20×${DCF_BASE:.0f}) × {MOS_MULT:.3f}  →  GOOD ENTRY
${STREET_LOW:.2f}  Street Low (DA Davidson — Neutral)
- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
${EB_R:.2f}  ELITE BUY line  (0.80×(${STREET_LOW:.0f}×0.75)+0.20×(${DCF_BASE:.0f}×0.75)) × {MOS_MULT:.3f}  →  ELITE BUY
${GEN_R:.2f}  GENERATIONAL line  (0.80×(${STREET_LOW:.0f}×0.55)+0.20×${DCF_BEAR:.0f}) × {MOS_MULT:.3f}     →  GENERATIONAL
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
| **ELITE BUY** | ${EB_R:.2f} – ${GE_R:.2f} | 50% | {ADJ_SIZES['ELITE BUY']:.0%} | Deep discount to all analyst targets |
| **GENERATIONAL** | ${GEN_R:.2f} – ${EB_R:.2f} | 70% | {ADJ_SIZES['GENERATIONAL']:.0%} | Major market dislocation |
| **PUT LIFE SAVINGS** | ≤ ${GEN_R:.2f} | 100% | {int(SIZE_MULT*100)}% | Panic selloff; verify thesis first |

---

## Current Rating

**Current Price: ${CURRENT_PRICE:.2f}**
**Current Rating: {CURRENT_ZONE}**
**Rationale:** {rationale}

---

## Staged Entry Plan

{"**Currently in HOLD zone — no new entries at current price.** Wait for pullback to GOOD ENTRY zone." if CURRENT_ZONE == "HOLD" else f"**Current zone: {CURRENT_ZONE}** (${z_range_str})"}

{"**GOOD ENTRY levels to watch for:**" if CURRENT_ZONE == "HOLD" else ""}

| Tranche | Price | Size | Cumulative |
|---------|-------|------|-----------|
| 1st (initiate) | ~${HOLD_R*0.97:.2f} (HOLD line −3%) | {ADJ_SIZES['GOOD ENTRY']*0.4:.0%} of max | {ADJ_SIZES['GOOD ENTRY']*0.4:.0%} |
| 2nd (add) | ~${(GE_R + HOLD_R)/2:.2f} (zone midpoint) | {ADJ_SIZES['GOOD ENTRY']*0.4:.0%} of max | {ADJ_SIZES['GOOD ENTRY']*0.8:.0%} |
| 3rd (load) | ~${GE_R*1.02:.2f} (near lower boundary) | {ADJ_SIZES['GOOD ENTRY']*0.2:.0%} of max | {ADJ_SIZES['GOOD ENTRY']:.0%} |

*{"Do not enter at current price ($" + f"{CURRENT_PRICE:.2f}" + "). Stock is above GOOD ENTRY floor ($" + f"{HOLD_R:.2f}" + "). Wait for pullback." if CURRENT_ZONE == "HOLD" else "Do not chase if stock gaps above HOLD line before entry. Wait for pullback."}*

---

## Exit Targets

| Exit | Price | Action |
|------|-------|--------|
| First trim | ${STREET_AVG:.0f} (Street Average) | Sell 25% — reward unlocked |
| Second trim | ${STREET_HIGH:.0f} / ${DCF_BULL:.0f} (Street High / DCF Bull) | Sell 50% of remaining |
| Full reassess | Above ${TRIM_R:.0f} (TRIM line) | Re-underwrite to justify holding |

**Hold through trims if:** AWS acceleration sustained, advertising approaching $100B run rate, international margins expanding consistently, AI CapEx generating measurable AWS revenue uplift.

**Full exit triggers (any price):**
- Two consecutive AWS growth quarters below 20%
- CapEx growing faster than operating income for 2+ years (ROI thesis breaks)
- North America retail margin sustained below 4% (tariff/cost spiral)

---

## Stop Loss

- **Hard Stop:** ${HARD_STOP:.2f} (DCF Bear × 0.90) — represents ~75% drawdown from current; catastrophic scenario
- **Thesis Stop:** Exit if 2+ of 5 checklist items flip red in one quarter
- **Time Stop:** Full reassessment if AI CapEx cycle hasn't shown ROI by Q4 2027

---

## Thesis Monitoring Checklist

| # | Metric | Green (Intact) | Red (Breaking) |
|---|--------|----------------|----------------|
| 1 | AWS revenue growth | ≥ 25% YoY | < 20% for 2 quarters |
| 2 | AWS operating margin | ≥ 35% (Q1 2026: 37.7%) | < 30% — pricing/cost pressure |
| 3 | Advertising growth | ≥ 18% YoY | < 12% YoY |
| 4 | CapEx productivity | OI$ growth > CapEx$ growth | CapEx outgrowing OI for 2+ years |
| 5 | Retail margins (NA + Int'l) | Combined > 6% | Combined < 4% for 2 quarters |

*Review after every quarterly earnings release. If 2+ flip red simultaneously, exit.*

---

*Generated: {DATE} | Sources: Amazon Q1 2026 earnings release (Apr 29, 2026), 10-Q, analyst research (MarketBeat, TipRanks, Benzinga)*
"""

if CURRENT_ZONE == "HOLD":
    md_entry_header = "**Currently in HOLD zone — no new entries at current price.** Wait for pullback to GOOD ENTRY zone."
    md_entry_note   = (f"Do not enter at current price (${CURRENT_PRICE:.2f}). "
                       f"Stock is above GOOD ENTRY floor (${HOLD_R:.2f}). Wait for pullback.")
else:
    md_entry_header = f"**Current zone: {CURRENT_ZONE}** ({z_range_str})"
    md_entry_note   = "Do not chase if stock gaps above HOLD line before entry. Wait for pullback."

md = md.replace(
    '{"**Currently in HOLD zone — no new entries at current price.** '
    'Wait for pullback to GOOD ENTRY zone." if CURRENT_ZONE == "HOLD" '
    f'else f"**Current zone: {{CURRENT_ZONE}}** (${{z_range_str}})"}}',
    md_entry_header,
)
md = md.replace(
    '*{"Do not enter at current price ($" + f"{CURRENT_PRICE:.2f}" + "). '
    'Stock is above GOOD ENTRY floor ($" + f"{HOLD_R:.2f}" + "). Wait for pullback." '
    'if CURRENT_ZONE == "HOLD" else "Do not chase if stock gaps above HOLD line before entry. '
    'Wait for pullback."}*',
    f"*{md_entry_note}*",
)

with open(MD_OUTPUT, "w") as f:
    f.write(md)

print(f"Buying Entries MD saved → {MD_OUTPUT}")
marker = lambda z: f"  ← CURRENT (${CURRENT_PRICE:.2f})" if CURRENT_ZONE == z else ""
print(f"\nKey zones (risk-adjusted):")
print(f"  TRIM:        ≥ ${TRIM_R:.2f}{marker('TRIM')}")
print(f"  HOLD:        ${HOLD_R:.2f} – ${TRIM_R:.2f}{marker('HOLD')}")
print(f"  GOOD ENTRY:  ${GE_R:.2f} – ${HOLD_R:.2f}{marker('GOOD ENTRY')}")
print(f"  ELITE BUY:   ${EB_R:.2f} – ${GE_R:.2f}{marker('ELITE BUY')}")
print(f"  GENERATIONAL: ${GEN_R:.2f} – ${EB_R:.2f}{marker('GENERATIONAL')}")
print(f"  PUT SAVINGS: ≤ ${GEN_R:.2f}{marker('PUT YOUR LIFE SAVINGS')}")
