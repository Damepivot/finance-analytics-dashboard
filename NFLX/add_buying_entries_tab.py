#!/usr/bin/env python3
"""
NFLX add_buying_entries_tab.py
Adds / replaces the Buying Entries sheet in NFLX_DCF_Model_2026-05-21.xlsx.
Standard tier (75/25 blend) — NFLX is not in the hyperscaler list.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import os

WORKBOOK   = Path(__file__).parent / "NFLX_DCF_Model.xlsx"
SHEET_NAME = "Buying Entries"

# ── Inputs ────────────────────────────────────────────────────────────────────
TICKER        = "NFLX"
DATE          = "May 21, 2026"

# Blending tier: Standard (NFLX is not hyperscaler)
W_A = 0.75   # analyst weight
W_D = 0.25   # DCF weight

# Street targets
STREET_HIGH = 135.00   # Evercore ISI
STREET_AVG  = 114.00   # 34-analyst consensus
STREET_LOW  =  95.00   # DA Davidson

# DCF scenario prices (from DCF tab — update after running model)
DCF_BULL =  83.00   # Bull case implied price
DCF_BASE =  55.00   # Base case implied price
DCF_BEAR =  36.00   # Bear case implied price

CURRENT_PRICE = 88.09

# ── Risk scoring ──────────────────────────────────────────────────────────────
ST_FACTORS = {
    "Earnings consistency":         2,  # Consistent beater; Q1 headline EPS inflated by $2.8B termination fee
    "Guidance trend":               3,  # Q2 2026 guide missed all 3 metrics; full year maintained, not raised
    "Revenue/customer concentration":2, # Global subscriber base 325M+; multiple revenue streams (streaming+ads)
    "Balance sheet health":         2,  # Investment-grade; $2.1B net debt modest vs $378B market cap; strong FCF
    "Near-term catalyst risk":      3,  # Reed Hastings leaving board June 2026; Q2 execution question
}

LT_FACTORS = {
    "Moat width":                   2,  # Global streaming brand, algorithm, content library, high switching costs
    "Competitive position":         2,  # Dominant streaming; Disney+/Max/Prime compete but NFLX leads globally
    "Industry structure":           2,  # Streaming secular; cord-cutting accelerating; ad-tier opens new market
    "Management quality":           2,  # Greg Peters solid CEO; Hastings departure is governance transition risk
    "Structural/regulatory tail":   2,  # No hardware dependency; content rights manageable; moderate reg risk
}

ST_SCORE = sum(ST_FACTORS.values()) / len(ST_FACTORS)
LT_SCORE = sum(LT_FACTORS.values()) / len(LT_FACTORS)

ZONE_DISC  = (LT_SCORE - 1) / 4 * 0.35
MOS_MULT   = 1 - ZONE_DISC
SIZE_MULT  = 1 - (ST_SCORE - 1) / 4 * 0.65

# ── Zone boundary calculations ────────────────────────────────────────────────
TRIM_S  = W_A * STREET_HIGH + W_D * DCF_BULL
HOLD_S  = W_A * STREET_AVG  + W_D * DCF_BASE
GE_S    = W_A * STREET_LOW  + W_D * DCF_BASE
EB_S    = W_A * (STREET_LOW * 0.75) + W_D * (DCF_BASE * 0.75)
GEN_S   = W_A * (STREET_LOW * 0.55) + W_D * DCF_BEAR

TRIM_R  = TRIM_S  * MOS_MULT
HOLD_R  = HOLD_S  * MOS_MULT
GE_R    = GE_S    * MOS_MULT
EB_R    = EB_S    * MOS_MULT
GEN_R   = GEN_S   * MOS_MULT

# ── Current zone ─────────────────────────────────────────────────────────────
if CURRENT_PRICE >= TRIM_R:
    CURRENT_ZONE  = "TRIM"
    ZONE_COLOR    = "FEE2E2"
elif CURRENT_PRICE >= HOLD_R:
    CURRENT_ZONE  = "HOLD"
    ZONE_COLOR    = "93C5FD"
elif CURRENT_PRICE >= GE_R:
    CURRENT_ZONE  = "GOOD ENTRY"
    ZONE_COLOR    = "D1FAE5"
elif CURRENT_PRICE >= EB_R:
    CURRENT_ZONE  = "ELITE BUY"
    ZONE_COLOR    = "BBF7D0"
elif CURRENT_PRICE >= GEN_R:
    CURRENT_ZONE  = "GENERATIONAL"
    ZONE_COLOR    = "6EE7B7"
else:
    CURRENT_ZONE  = "PUT YOUR LIFE SAVINGS"
    ZONE_COLOR    = "34D399"

# ── Adjusted position sizes ───────────────────────────────────────────────────
STD_SIZES  = {"GOOD ENTRY": 0.30, "ELITE BUY": 0.50, "GENERATIONAL": 0.70, "PUT LIFE SAVINGS": 1.00}
ADJ_SIZES  = {k: round(v * SIZE_MULT, 2) for k, v in STD_SIZES.items()}

# ── Style helpers ─────────────────────────────────────────────────────────────
TNR = "Times New Roman"

def font(color="000000", bold=False, size=10, italic=False):
    return Font(name=TNR, size=size, bold=bold, color=color, italic=italic)

def _fill(h):
    return PatternFill("solid", fgColor=h)

def _bd(color="D1D5DB"):
    s = Side(style="thin", color=color)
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

def _align(v):
    allowed = {"left","center","right","general","fill","justify","centerContinuous","distributed"}
    return v if v in allowed else "center"

def cel(ws, r, col, v, fmt=None, bold=False, bg=None, align="center"):
    c = ws.cell(row=r, column=col, value=v)
    c.font = Font(name=TNR, size=10, bold=bold)
    c.alignment = Alignment(horizontal=_align(align))
    c.border = _bd()
    if fmt:
        c.number_format = fmt
    if bg:
        c.fill = _fill(bg)

# ── Build / replace sheet ─────────────────────────────────────────────────────
wb = openpyxl.load_workbook(WORKBOOK)
if SHEET_NAME in wb.sheetnames:
    del wb[SHEET_NAME]

ins_idx = wb.sheetnames.index("Analyst Targets") + 1 if "Analyst Targets" in wb.sheetnames else len(wb.sheetnames)
ws = wb.create_sheet(SHEET_NAME, ins_idx)

for col, w in zip("ABCDEFGH", [28,14,14,14,14,14,16,16]):
    ws.column_dimensions[col].width = w

# Title
ws["A1"].value = f"NETFLIX INC. (NFLX) — BUYING ENTRIES PLAN"
ws["A1"].font = font("000000", bold=True, size=13)
ws.merge_cells("A1:H1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22

ws["A2"].value = f"Date: {DATE}  |  Standard Tier: 75/25 Blend  |  Step 3 of 3"
ws["A2"].font = font("000000", italic=True, size=9)
ws.merge_cells("A2:H2")
ws["A2"].alignment = Alignment(horizontal="center")

# ── Section 1: Risk Profile ───────────────────────────────────────────────────
sec(ws, 4, "RISK PROFILE")
hdr(ws, 5, ["Dimension", "Score", "Label", "Effect", "", "", "", ""])
ws.merge_cells(start_row=5, start_column=5, end_row=5, end_column=8)

risk_rows = [
    ("Short-Term Risk", f"{ST_SCORE:.2f} / 5", "Moderate",
     f"Size Multiplier: {SIZE_MULT:.2f} ({SIZE_MULT*100:.0f}% of standard sizes)"),
    ("Long-Term Risk",  f"{LT_SCORE:.2f} / 5", "Moderate-Low",
     f"Zone Discount: {ZONE_DISC*100:.2f}%  →  MoS Mult: {MOS_MULT:.4f}"),
]
for i, (dim, score, label, effect) in enumerate(risk_rows):
    r = 6 + i
    cel(ws, r, 1, dim,    align="left", bold=True)
    cel(ws, r, 2, score,  align="center", bold=True)
    cel(ws, r, 3, label,  align="center")
    ws.cell(row=r, column=4, value=effect).font = font("000000", size=9)
    ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)

# Short-term factors
sec(ws, 9, "SHORT-TERM RISK FACTORS  (affect position size)")
hdr(ws, 10, ["Factor", "Score", "Rationale", "", "", "", "", ""])
ws.merge_cells(start_row=10, start_column=3, end_row=10, end_column=8)

st_rationale = {
    "Earnings consistency":          "3 consecutive beats; Q1 headline EPS inflated by one-time $2.8B WBD termination fee",
    "Guidance trend":                "Q2 2026 guide missed revenue, EPS, and op-income estimates; full year maintained",
    "Revenue/customer concentration":"325M+ global subscribers; diversified across streaming + ad-supported tiers; 190 countries",
    "Balance sheet health":          "Investment-grade (Baa1/BBB+); $2.1B net debt modest; raised FCF guide to ~$12.5B FY2026",
    "Near-term catalyst risk":       "Reed Hastings not seeking re-election (June 2026 AGM); Q2 execution uncertainty post-guide miss",
}

for i, (factor, score) in enumerate(ST_FACTORS.items()):
    r = 11 + i
    cel(ws, r, 1, factor,             align="left")
    cel(ws, r, 2, score,              align="center", bold=True)
    ws.cell(row=r, column=3, value=st_rationale[factor]).font = font("000000", size=9)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=8)

avg_row = 11 + len(ST_FACTORS)
cel(ws, avg_row, 1, "Average", bold=True, align="left", bg="D9E1F2")
cel(ws, avg_row, 2, f"{ST_SCORE:.2f}", bold=True, align="center", bg="D9E1F2")
ws.merge_cells(start_row=avg_row, start_column=3, end_row=avg_row, end_column=8)

# Long-term factors
lt_start = avg_row + 2
sec(ws, lt_start, "LONG-TERM RISK FACTORS  (affect zone boundaries)")
hdr(ws, lt_start+1, ["Factor", "Score", "Rationale", "", "", "", "", ""])
ws.merge_cells(start_row=lt_start+1, start_column=3, end_row=lt_start+1, end_column=8)

lt_rationale = {
    "Moat width":               "Global streaming brand, proprietary recommendation algorithm, massive content library, high switching costs",
    "Competitive position":     "Dominant globally but Disney+, Max, Prime Video, and YouTube all competing for hours watched",
    "Industry structure":       "Streaming secular trend; cord-cutting accelerates; ad-tier opens $3B+ annual revenue opportunity",
    "Management quality":       "Greg Peters strong CEO; Hastings transition manageable; NFLX has deep management bench",
    "Structural/regulatory tail":"No hardware dependency; content rights globally manageable; EU/India regulatory risk moderate",
}

for i, (factor, score) in enumerate(LT_FACTORS.items()):
    r = lt_start + 2 + i
    cel(ws, r, 1, factor,            align="left")
    cel(ws, r, 2, score,             align="center", bold=True)
    ws.cell(row=r, column=3, value=lt_rationale[factor]).font = font("000000", size=9)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=8)

lt_avg_row = lt_start + 2 + len(LT_FACTORS)
cel(ws, lt_avg_row, 1, "Average", bold=True, align="left", bg="D9E1F2")
cel(ws, lt_avg_row, 2, f"{LT_SCORE:.2f}", bold=True, align="center", bg="D9E1F2")
ws.merge_cells(start_row=lt_avg_row, start_column=3, end_row=lt_avg_row, end_column=8)

# ── Section 2: Zone Boundaries ───────────────────────────────────────────────
z_start = lt_avg_row + 2
sec(ws, z_start, "ZONE BOUNDARY CALCULATIONS  (75/25 Analyst / DCF Blend)")

# Inputs table
hdr(ws, z_start+1, ["Input", "Value", "Source", "", "", "", "", ""])
ws.merge_cells(start_row=z_start+1, start_column=3, end_row=z_start+1, end_column=8)

inputs = [
    ("Street High",  f"${STREET_HIGH:.0f}",  "Evercore ISI — Mark Mahaney (Apr 2026)"),
    ("Street Avg",   f"${STREET_AVG:.0f}",   "34-analyst consensus, May 2026"),
    ("Street Low",   f"${STREET_LOW:.0f}",   "DA Davidson — Tom Forte (Hold, Apr 2026)"),
    ("DCF Bull",     f"~${DCF_BULL:.0f}",    "Bull case — see DCF tab (Case Selector = 3)"),
    ("DCF Base",     f"~${DCF_BASE:.0f}",    "Base case — see DCF tab (Case Selector = 2)"),
    ("DCF Bear",     f"~${DCF_BEAR:.0f}",    "Bear case — see DCF tab (Case Selector = 1)"),
]
for i, (inp, v, src) in enumerate(inputs):
    r = z_start + 2 + i
    cel(ws, r, 1, inp, align="left")
    cel(ws, r, 2, v,   align="center", bold=True)
    ws.cell(row=r, column=3, value=src).font = font("000000", size=9)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=8)

# Standard zones
std_start = z_start + 2 + len(inputs) + 1
hdr(ws, std_start, ["Boundary", "Formula", "Standard Price", "", "", "", "", ""])
ws.merge_cells(start_row=std_start, start_column=4, end_row=std_start, end_column=8)

std_zones = [
    ("TRIM line",         f"0.75 × ${STREET_HIGH:.0f} + 0.25 × ${DCF_BULL:.0f}", f"${TRIM_S:.0f}"),
    ("HOLD line",         f"0.75 × ${STREET_AVG:.0f} + 0.25 × ${DCF_BASE:.0f}",  f"${HOLD_S:.0f}"),
    ("GOOD ENTRY line",   f"0.75 × ${STREET_LOW:.0f} + 0.25 × ${DCF_BASE:.0f}",  f"${GE_S:.0f}"),
    ("ELITE BUY line",    f"0.75 × (${STREET_LOW:.0f}×0.75) + 0.25 × (${DCF_BASE:.0f}×0.75)", f"${EB_S:.0f}"),
    ("GENERATIONAL line", f"0.75 × (${STREET_LOW:.0f}×0.55) + 0.25 × ${DCF_BEAR:.0f}",        f"${GEN_S:.0f}"),
]
for i, (bnd, formula, price) in enumerate(std_zones):
    r = std_start + 1 + i
    cel(ws, r, 1, bnd,     align="left")
    cel(ws, r, 2, formula, align="left")
    cel(ws, r, 3, price,   align="center", bold=True, bg="BDD7EE")
    ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)

# Risk-adjusted zones
radj_start = std_start + len(std_zones) + 2
hdr(ws, radj_start, ["Boundary", "Standard", "Risk-Adjusted", "Zone Discount", "", "", "", ""])
ws.merge_cells(start_row=radj_start, start_column=5, end_row=radj_start, end_column=8)

radj_zones = [
    ("TRIM line",         TRIM_S,  TRIM_R),
    ("HOLD line",         HOLD_S,  HOLD_R),
    ("GOOD ENTRY line",   GE_S,    GE_R),
    ("ELITE BUY line",    EB_S,    EB_R),
    ("GENERATIONAL line", GEN_S,   GEN_R),
]
for i, (bnd, std, radj) in enumerate(radj_zones):
    r = radj_start + 1 + i
    disc_amt  = radj - std
    disc_pct  = disc_amt / std
    cel(ws, r, 1, bnd,      align="left")
    cel(ws, r, 2, f"${std:.0f}",  align="center")
    cel(ws, r, 3, f"${radj:.0f}", align="center", bold=True, bg="BDD7EE")
    cel(ws, r, 4, f"–${abs(disc_amt):.0f} ({abs(disc_pct):.1%})", align="center")
    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)

# ── Section 3: Current Rating ─────────────────────────────────────────────────
rating_start = radj_start + len(radj_zones) + 2
sec(ws, rating_start, "CURRENT RATING")

rating_bg = ZONE_COLOR
ws.cell(row=rating_start+1, column=1,
        value=f"Current Price: ${CURRENT_PRICE:.2f}").font = font("000000", bold=True, size=11)
ws.cell(row=rating_start+2, column=1,
        value=f"Current Rating: {CURRENT_ZONE}").font = font("000000", bold=True, size=12)
ws.cell(row=rating_start+2, column=1).fill = _fill(rating_bg)
ws.merge_cells(start_row=rating_start+2, start_column=1, end_row=rating_start+2, end_column=8)
ws.cell(row=rating_start+3, column=1,
        value=(f"${CURRENT_PRICE:.2f} sits in the GOOD ENTRY zone (${GE_R:.0f}–${HOLD_R:.0f} risk-adjusted). "
               f"Stock fell -10% on Q1 2026 earnings: Q2 guide miss across all 3 metrics + Reed Hastings board exit. "
               f"At ~7.4x forward revenue / 23x EV/EBIT, valuation is more reasonable than peak. "
               f"Street consensus of ${STREET_AVG:.0f} (+{(STREET_AVG/CURRENT_PRICE-1):.0%} upside) supports initiating a position. "
               f"DCF base case (~${DCF_BASE:.0f}) still well below current — market pricing in strong growth execution. "
               f"Use staged entries: start near ${GE_R:.0f}, add near ${EB_R:.0f}.")
       ).font = font("595959", italic=True, size=9)
ws.merge_cells(start_row=rating_start+3, start_column=1, end_row=rating_start+4, end_column=8)

# ── Section 4: Conviction Zone Table ─────────────────────────────────────────
conv_start = rating_start + 6
sec(ws, conv_start, "CONVICTION ZONE TABLE")
hdr(ws, conv_start+1, ["Rating", "Risk-Adj. Range", "Std. Range", "Position Size", "Trigger", "", "", ""])
ws.merge_cells(start_row=conv_start+1, start_column=6, end_row=conv_start+1, end_column=8)

zones = [
    ("TRIM",                f"≥ ${TRIM_R:.0f}",              f"≥ ${TRIM_S:.0f}",
     "Sell 25–50%",         "At/above blended bull ceiling"),
    ("HOLD",                f"${HOLD_R:.0f}–${TRIM_R:.0f}",  f"${HOLD_S:.0f}–${TRIM_S:.0f}",
     "0% new capital",      "Fairly to fully valued; 7x+ forward rev"),
    ("GOOD ENTRY ← Today",  f"${GE_R:.0f}–${HOLD_R:.0f}",   f"${GE_S:.0f}–${HOLD_S:.0f}",
     f"{ADJ_SIZES['GOOD ENTRY']*100:.0f}% of max", "Post-earnings dip; below analyst floor; Q2 guide miss absorbed"),
    ("ELITE BUY",           f"${EB_R:.0f}–${GE_R:.0f}",     f"${EB_S:.0f}–${GE_S:.0f}",
     f"{ADJ_SIZES['ELITE BUY']*100:.0f}% of max",  "Deep discount; below every analyst target"),
    ("GENERATIONAL",        f"${GEN_R:.0f}–${EB_R:.0f}",    f"${GEN_S:.0f}–${EB_S:.0f}",
     f"{ADJ_SIZES['GENERATIONAL']*100:.0f}% of max","Major dislocation; verify thesis intact"),
    ("PUT YOUR LIFE SAVINGS",f"≤ ${GEN_R:.0f}",              f"≤ ${GEN_S:.0f}",
     f"{ADJ_SIZES['PUT LIFE SAVINGS']*100:.0f}% of max", "Panic selloff; confirm thesis first"),
]

zone_colors_map = {
    "TRIM":                 "FEE2E2",
    "HOLD":                 "93C5FD",
    "GOOD ENTRY ← Today":  "D1FAE5",
    "ELITE BUY":            "BBF7D0",
    "GENERATIONAL":         "6EE7B7",
    "PUT YOUR LIFE SAVINGS":"34D399",
}
for i, (rating, radj_range, std_range, size, trigger) in enumerate(zones):
    r     = conv_start + 2 + i
    bg    = zone_colors_map.get(rating, None)
    is_now = "← Today" in rating
    cel(ws, r, 1, rating,     align="left", bold=is_now, bg=bg)
    cel(ws, r, 2, radj_range, align="center", bg=bg)
    cel(ws, r, 3, std_range,  align="center", bg=bg)
    cel(ws, r, 4, size,       align="center", bold=True, bg=bg)
    ws.cell(row=r, column=5, value=trigger).font = font("000000", size=9)
    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)

note_row = conv_start + 2 + len(zones) + 1
ws.cell(row=note_row, column=1,
        value=f"*Position sizes adjusted by Size Multiplier {SIZE_MULT:.2f} (Moderate ST Risk). Standard: 30/50/70/100%.").font = font("595959", italic=True, size=9)
ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=8)

# ── Section 4b: Staged Entry Plan ────────────────────────────────────────────
stage_start = note_row + 2
sec(ws, stage_start, "STAGED ENTRY PLAN")
hdr(ws, stage_start+1, ["Tranche", "Entry Price", "Size", "Cumulative", "Condition", "", "", ""])
ws.merge_cells(start_row=stage_start+1, start_column=6, end_row=stage_start+1, end_column=8)

staged = [
    ("1st", f"${HOLD_R:.0f}–${HOLD_R+3:.0f}",
     f"{round(ADJ_SIZES['GOOD ENTRY']*100*0.45):.0f}% of max",
     f"{round(ADJ_SIZES['GOOD ENTRY']*100*0.45):.0f}%",
     f"First weekly close below ${HOLD_R:.0f} HOLD line"),
    ("2nd", f"~${(GE_R+HOLD_R)/2:.0f}",
     f"{round(ADJ_SIZES['GOOD ENTRY']*100*0.35):.0f}% of max",
     f"{round(ADJ_SIZES['GOOD ENTRY']*100*0.80):.0f}%",
     f"Pullback to zone midpoint ~${(GE_R+HOLD_R)/2:.0f}"),
    ("3rd", f"${GE_R:.0f}–${GE_R+3:.0f}",
     f"{round(ADJ_SIZES['GOOD ENTRY']*100*0.20):.0f}% of max",
     f"{ADJ_SIZES['GOOD ENTRY']*100:.0f}%",
     f"Approaching ELITE BUY line (${EB_R:.0f})"),
]
for i, (tranche, entry, size, cum, cond) in enumerate(staged):
    r = stage_start + 2 + i
    cel(ws, r, 1, tranche, align="center", bold=True)
    cel(ws, r, 2, entry,   align="center")
    cel(ws, r, 3, size,    align="center", bold=True)
    cel(ws, r, 4, cum,     align="center")
    ws.cell(row=r, column=5, value=cond).font = font("000000", size=9)
    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)

add_rows = stage_start + 2 + len(staged) + 1
ws.cell(row=add_rows, column=1,
        value=(f"If drops to ELITE BUY (≤${EB_R:.0f}): add to {ADJ_SIZES['ELITE BUY']*100:.0f}% total.  "
               f"GENERATIONAL (≤${GEN_R:.0f}): add to {ADJ_SIZES['GENERATIONAL']*100:.0f}%.  "
               f"Verify Q2 results and Hastings transition at each lower zone.")
       ).font = font("000000", size=9)
ws.merge_cells(start_row=add_rows, start_column=1, end_row=add_rows, end_column=8)

# ── Section 5: Position Sizing ────────────────────────────────────────────────
size_start = add_rows + 2
sec(ws, size_start, "POSITION SIZING  (5% max portfolio allocation per stock)")
hdr(ws, size_start+1, ["Zone", "Std Size", "Risk-Adj Size", "Deploy ($100K / 5% = $5K full)", "", "", "", ""])
ws.merge_cells(start_row=size_start+1, start_column=5, end_row=size_start+1, end_column=8)

size_rows = [
    ("TRIM",                 "—",  "—",              "Sell 25–50%"),
    ("HOLD",                 "0%", "0%",              "No new capital"),
    ("GOOD ENTRY",           "30%",f"{ADJ_SIZES['GOOD ENTRY']*100:.0f}%",   f"~${5000*ADJ_SIZES['GOOD ENTRY']:.0f}"),
    ("ELITE BUY",            "50%",f"{ADJ_SIZES['ELITE BUY']*100:.0f}%",    f"~${5000*ADJ_SIZES['ELITE BUY']:.0f}"),
    ("GENERATIONAL",         "70%",f"{ADJ_SIZES['GENERATIONAL']*100:.0f}%", f"~${5000*ADJ_SIZES['GENERATIONAL']:.0f}"),
    ("PUT LIFE SAVINGS",    "100%",f"{ADJ_SIZES['PUT LIFE SAVINGS']*100:.0f}%",f"~${5000*ADJ_SIZES['PUT LIFE SAVINGS']:.0f}"),
]
for i, (zone, std, adj, deploy) in enumerate(size_rows):
    r = size_start + 2 + i
    cel(ws, r, 1, zone,   align="left")
    cel(ws, r, 2, std,    align="center")
    cel(ws, r, 3, adj,    align="center", bold=True)
    ws.cell(row=r, column=4, value=deploy).font = font("000000", size=10)
    ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)

# ── Section 6: Exit Targets ──────────────────────────────────────────────────
exit_start = size_start + 2 + len(size_rows) + 1
sec(ws, exit_start, "EXIT TARGETS")
hdr(ws, exit_start+1, ["Exit", "Price", "Action", "Hold-Through Condition", "", "", "", ""])
ws.merge_cells(start_row=exit_start+1, start_column=4, end_row=exit_start+1, end_column=8)

exits = [
    ("First Trim",    f"${TRIM_R:.0f} (risk-adj TRIM)", "Sell 25%",
     "Revenue growth still 10%+ YoY; Q2 execution confirms thesis; margins expanding"),
    ("Second Trim",   f"${STREET_HIGH:.0f} (Street High)", "Sell 50% of remaining",
     "Consecutive guidance raises; ad-tier hitting $3B+ target; international acceleration"),
    ("Full Reassess", f"Above ${STREET_HIGH:.0f}",       "Re-underwrite",
     "Hold only if FY2027+ thesis materially stronger"),
]
for i, (ex, price, action, cond) in enumerate(exits):
    r = exit_start + 2 + i
    cel(ws, r, 1, ex,     align="left")
    cel(ws, r, 2, price,  align="center", bold=True)
    cel(ws, r, 3, action, align="center")
    ws.cell(row=r, column=4, value=cond).font = font("000000", size=9)
    ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)

hold_row = exit_start + 2 + len(exits) + 1
ws.cell(row=hold_row, column=1,
        value=("Hold through trims if: Beat magnitude improving each quarter, "
               "guidance raises consecutive, gross margin approaching 35%+, "
               "ad-tier doubling on track.")
       ).font = font("000000", size=9)
ws.merge_cells(start_row=hold_row, start_column=1, end_row=hold_row, end_column=8)

# ── Section 7: Stop Loss ─────────────────────────────────────────────────────
stop_start = hold_row + 2
sec(ws, stop_start, "STOP LOSS")
stop_price = round(DCF_BEAR * 0.90, 2)
stops = [
    ("Hard stop:",    f"${stop_price:.2f}",
     f"DCF Bear ${DCF_BEAR:.0f} × 0.90"),
    ("Thesis stop:",  "Exit if 2+ thesis items flip red in one quarter",
     "Competition gaining material share OR revenue guidance cut >15%"),
    ("Time stop:",    "If thesis not playing out within 24 months",
     "By May 2028 — if growth stalls or margins contract, exit"),
]
for i, (label_txt, val_txt, note) in enumerate(stops):
    r = stop_start + 1 + i
    ws.cell(row=r, column=1, value=label_txt).font = font("000000", bold=True)
    ws.cell(row=r, column=2, value=val_txt).font = font("000000", bold=True)
    ws.cell(row=r, column=3, value=note).font = font("595959", italic=True, size=9)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=8)

stop_note = stop_start + 1 + len(stops) + 1
ws.cell(row=stop_note, column=1,
        value="Stop is thesis-driven, not percentage-driven. Update hard stop after every earnings release if DCF Bear case changes."
       ).font = font("595959", italic=True, size=9)
ws.merge_cells(start_row=stop_note, start_column=1, end_row=stop_note, end_column=8)

# ── Section 8: Thesis Checklist ───────────────────────────────────────────────
check_start = stop_note + 2
sec(ws, check_start, "THESIS MONITORING CHECKLIST")
hdr(ws, check_start+1, ["Metric", "Threshold", "Status", "Last Checked", "", "", "", ""])
ws.merge_cells(start_row=check_start+1, start_column=5, end_row=check_start+1, end_column=8)

checklist = [
    ("Revenue YoY growth",       "> 12% YoY",              "✅ +16% Q1 FY2026",     DATE),
    ("Operating margin",         "> 30%",                   "✅ 32.3% Q1 2026",      DATE),
    ("Q guidance vs consensus",  "Beat or in-line",         "⚠️ Q2 guide missed",    DATE),
    ("Subscriber growth",        "> 325M paid members",     "✅ 325M+ year-end 2025",DATE),
    ("Ad-tier revenue ramp",     "On track to ~$3B FY2026", "✅ Doubling guided",    DATE),
    ("Content cost discipline",  "Stable or declining %rev","✅ Margins expanding",  DATE),
    ("Management continuity",    "Greg Peters CEO stable",   "⚠️ Hastings board exit", DATE),
]
for i, (metric, threshold, status, checked) in enumerate(checklist):
    r = check_start + 2 + i
    cel(ws, r, 1, metric,    align="left")
    cel(ws, r, 2, threshold, align="center")
    cel(ws, r, 3, status,    align="center", bold=True)
    cel(ws, r, 4, checked,   align="center")
    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)

green = sum(1 for _, _, s, _ in checklist if "✅" in s)
warn  = sum(1 for _, _, s, _ in checklist if "⚠️" in s)
total = len(checklist)
summary_r = check_start + 2 + total + 1
ws.cell(row=summary_r, column=1,
        value=f"Current: {green}/{total} green, {warn} monitoring. Thesis intact but watch Q2 execution and Hastings governance transition."
       ).font = font("000000", bold=True)
ws.merge_cells(start_row=summary_r, start_column=1, end_row=summary_r, end_column=8)

# ── R/R by Zone ───────────────────────────────────────────────────────────────
rr_start = summary_r + 2
sec(ws, rr_start, "RISK / REWARD BY ZONE")
hdr(ws, rr_start+1, ["Zone", "Entry", "Target (Street Avg)", "Hard Stop", "R/R", "Note", "", ""])
ws.merge_cells(start_row=rr_start+1, start_column=7, end_row=rr_start+1, end_column=8)

rr_zones = [
    ("GOOD ENTRY", (GE_R+HOLD_R)/2,  STREET_AVG, stop_price),
    ("ELITE BUY",  (EB_R+GE_R)/2,    STREET_AVG, stop_price),
    ("GENERATIONAL",(GEN_R+EB_R)/2,  STREET_AVG, stop_price),
    ("PUT LIFE SAVINGS", GEN_R*0.70, STREET_AVG, stop_price),
]
for i, (zone, entry, target, stop) in enumerate(rr_zones):
    r = rr_start + 2 + i
    upside_rr = target - entry
    downside_rr = entry - stop
    rr = upside_rr / downside_rr if downside_rr > 0 else 0
    note = "Reasonable R/R; thesis must be intact" if rr >= 2 else "R/R < 2x; size accordingly"
    cel(ws, r, 1, zone,                align="left")
    cel(ws, r, 2, f"~${entry:.0f}",    align="center")
    cel(ws, r, 3, f"${target:.0f}",    align="center")
    cel(ws, r, 4, f"${stop:.2f}",      align="center")
    cel(ws, r, 5, f"~{rr:.1f}×",       align="center", bold=True)
    ws.cell(row=r, column=6, value=note).font = font("000000", size=9)
    ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=8)

# ── Save ──────────────────────────────────────────────────────────────────────
wb.save(WORKBOOK)
print(f"Buying Entries sheet → {WORKBOOK}")
print(f"\nRisk Profile:")
print(f"  ST Score: {ST_SCORE:.2f}/5  (Moderate)  → {SIZE_MULT*100:.0f}% of std sizing")
print(f"  LT Score: {LT_SCORE:.2f}/5  (Moderate-Low)  → {ZONE_DISC*100:.2f}% zone discount")
print(f"  MoS Multiplier: {MOS_MULT:.4f}")
print(f"\nRisk-adjusted zones:")
print(f"  TRIM:             ≥ ${TRIM_R:.0f}  (std ${TRIM_S:.0f})")
print(f"  HOLD:             ${HOLD_R:.0f}–${TRIM_R:.0f}  (std ${HOLD_S:.0f}–${TRIM_S:.0f})")
print(f"  {CURRENT_ZONE} ← NOW:       ${GE_R:.0f}–${HOLD_R:.0f}  (std ${GE_S:.0f}–${HOLD_S:.0f})  current ${CURRENT_PRICE}")
print(f"  ELITE BUY:        ${EB_R:.0f}–${GE_R:.0f}  (std ${EB_S:.0f}–${GE_S:.0f})")
print(f"  GENERATIONAL:     ${GEN_R:.0f}–${EB_R:.0f}  (std ${GEN_S:.0f}–${EB_S:.0f})")
print(f"  PUT LIFE SAVINGS: ≤ ${GEN_R:.0f}  (std ≤ ${GEN_S:.0f})")
