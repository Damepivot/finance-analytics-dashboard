#!/usr/bin/env python3
"""
META add_buying_entries_tab.py  (v2 - risk-adjusted)
Chain: analyst/DCF inputs -> 80/20 blend -> risk discount -> operative zones
Tier 1 Platform/Ecosystem blending
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
import os

WORKBOOK   = Path(__file__).parent / "META_DCF_Model.xlsx"
SHEET_NAME = "Buying Entries"

# -- Inputs ------------------------------------------------------------------
TICKER        = "META"
CURRENT_PRICE = 635.26
DATE          = "May 28, 2026"

STREET_HIGH = 1015; STREET_HIGH_FIRM = "Rosenblatt (Apr 30, 2026)"
STREET_AVG  = 834
STREET_LOW  = 622; STREET_LOW_FIRM  = "Scotiabank (Jan 29, 2026)"
DCF_BULL    = 870
DCF_BASE    = 580
DCF_BEAR    = 280

W_A = 0.80; W_D = 0.20   # Tier 1 Platform / Ecosystem

# -- Step 1: Blended standard zones ------------------------------------------
# TRIM:        0.80 x $1,015 + 0.20 x $870
# HOLD:        0.80 x $834  + 0.20 x $580
# GOOD ENTRY:  0.80 x $622  + 0.20 x $580
# ELITE BUY:   0.80 x ($622 x 0.75) + 0.20 x ($580 x 0.75)
# GENERATIONAL:0.80 x ($622 x 0.55) + 0.20 x $280

AS1  = round(STREET_LOW * 0.75)   # $466 (622 x 0.75)
AS2  = round(STREET_LOW * 0.55)   # $342 (622 x 0.55)
DB75 = round(DCF_BASE   * 0.75)   # $435 (580 x 0.75)

TRIM_S = round(W_A * STREET_HIGH + W_D * DCF_BULL)        # 0.80x1015 + 0.20x870 = 986
HOLD_S = round(W_A * STREET_AVG  + W_D * DCF_BASE)        # 0.80x834  + 0.20x580 = 783
GE_S   = round(W_A * STREET_LOW  + W_D * DCF_BASE)        # 0.80x622  + 0.20x580 = 614
EB_S   = round(W_A * AS1         + W_D * DB75)            # 0.80x466  + 0.20x435 = 460
GEN_S  = round(W_A * AS2         + W_D * DCF_BEAR)        # 0.80x342  + 0.20x280 = 330

# -- Step 2: Risk profile ----------------------------------------------------
ST_FACTORS = [
    ("Earnings beat/miss consistency", 1, "Beat Q1 2026 on revenue, EPS, and FCF; consistent multi-quarter track record"),
    ("Guidance trend",                 2, "Q2 guided $58-61B (in-line to slight beat); CapEx raised $125-145B caused AH selloff"),
    ("Revenue concentration",          2, "~98% of revenue from advertising; Family of Apps single-product dependency"),
    ("Balance sheet health",           1, "Net cash ~$72B ($81B cash minus ~$9B debt); $12.4B FCF in Q1 alone"),
    ("Near-term catalyst risk",        2, "CapEx spiral narrative, FTC appeal, EU DMA, CapEx ROI timeline pressure"),
]
LT_FACTORS = [
    ("Moat width",                        1, "Social network effects: 3.43B daily active people across apps; switching cost is social graph"),
    ("Competitive position",              2, "TikTok resurgent; AI assistants commoditizing; Threads needs monetization proof"),
    ("Industry structure",                1, "Digital advertising secular growth; meta has #2 global ad market share behind Google"),
    ("Management quality",                1, "Zuckerberg has long track record of pivots (mobile, video, AI) and capital allocation"),
    ("Structural tail risk",              2, "AI CapEx bet ($125-145B/yr) with unproven ROI; FTC appeal; DMA compliance"),
]

ST_SCORE = sum(f[1] for f in ST_FACTORS) / len(ST_FACTORS)  # (1+2+2+1+2)/5 = 1.6
LT_SCORE = sum(f[1] for f in LT_FACTORS) / len(LT_FACTORS)  # (1+2+1+1+2)/5 = 1.4

# Zone Discount = (LT - 1) / 4 x 35%
ZONE_DISC = (LT_SCORE - 1) / 4 * 0.35      # (0.4/4) x 0.35 = 0.035 = 3.5%
MOS_MULT  = 1 - ZONE_DISC                    # 0.965

# Size Multiplier = 1 - (ST - 1) / 4 x 0.65
SIZE_MULT = 1 - (ST_SCORE - 1) / 4 * 0.65   # 1 - (0.6/4 x 0.65) = 1 - 0.0975 = 0.9025

def risk_label(score):
    if score <= 1.5: return "Minimal"
    if score <= 2.0: return "Low"
    if score <= 2.5: return "Moderate-Low"
    if score <= 3.0: return "Moderate"
    if score <= 3.5: return "Moderate-High"
    if score <= 4.0: return "High"
    if score <= 4.5: return "Very High"
    return "Speculative"

# -- Step 3: Risk-adjusted operative zones -----------------------------------
TRIM = round(TRIM_S * MOS_MULT)   # 986 x 0.965 = 951
HOLD = round(HOLD_S * MOS_MULT)   # 783 x 0.965 = 756
GE   = round(GE_S   * MOS_MULT)   # 614 x 0.965 = 593
EB   = round(EB_S   * MOS_MULT)   # 460 x 0.965 = 444
GEN  = round(GEN_S  * MOS_MULT)   # 330 x 0.965 = 318

HARD_STOP = round(DCF_BEAR * 0.90)  # 280 x 0.90 = 252

# Current zone determination:
# Price $635.26 > GE ($593) and < HOLD ($756) -> GOOD ENTRY
CURRENT_ZONE = "GOOD ENTRY"

ADJ_GE_SZ  = round(30  * SIZE_MULT)  # ~27%
ADJ_EB_SZ  = round(50  * SIZE_MULT)  # ~45%
ADJ_GEN_SZ = round(70  * SIZE_MULT)  # ~63%
ADJ_PLS_SZ = round(100 * SIZE_MULT)  # ~90%

# -- Style helpers -----------------------------------------------------------
def _bd(color="D1D5DB"):
    s = Side(style="thin", color=color)
    return Border(left=s, right=s, top=s, bottom=s)

def _fill(h): return PatternFill("solid", fgColor=h)

def sec(ws, r, text, cols=6):
    c = ws.cell(row=r, column=1, value=text)
    c.font = Font(name="Times New Roman", bold=True, size=11, color="FFFFFF")
    c.fill = _fill("1F2937")
    c.alignment = Alignment(horizontal="left", vertical="center")
    c.border = _bd()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=cols)
    ws.row_dimensions[r].height = 20

def hdr(ws, r, values, bg="374151", fg="FFFFFF"):
    for col, v in enumerate(values, 1):
        c = ws.cell(row=r, column=col, value=v)
        c.font = Font(name="Times New Roman", bold=True, size=10, color=fg)
        c.fill = _fill(bg)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = _bd()
    ws.row_dimensions[r].height = 18

def _align(a):
    return a if a in ("left","center","right","general","justify") else "center"

def cells(ws, r, values, bg="FFFFFF", bold=False, aligns=None):
    for col, val in enumerate(values, 1):
        a = _align(aligns[col-1] if aligns and col-1 < len(aligns) else "center")
        c = ws.cell(row=r, column=col, value=val)
        c.font = Font(name="Times New Roman", bold=bold, size=10)
        c.fill = _fill(bg)
        c.alignment = Alignment(horizontal=a, vertical="center", wrap_text=True)
        c.border = _bd()
    ws.row_dimensions[r].height = 16

def blank(ws, r, cols=6):
    ws.row_dimensions[r].height = 8
    for col in range(1, cols+1):
        ws.cell(row=r, column=col).fill = _fill("F9FAFB")

ZONE_COLORS = {
    "TRIM":                  ("FEF9C3", "854D0E"),
    "HOLD":                  ("DBEAFE", "1E3A5F"),
    "GOOD ENTRY":            ("DCFCE7", "166534"),
    "ELITE BUY":             ("BBF7D0", "14532D"),
    "GENERATIONAL":          ("FED7AA", "7C2D12"),
    "PUT YOUR LIFE SAVINGS": ("FECACA", "7F1D1D"),
}
CURRENT_COLOR = "4ADE80"

# -- Sheet builder -----------------------------------------------------------
def build_sheet(ws):
    widths = [34, 16, 16, 22, 14, 32]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    r = 1

    # Title
    t = ws.cell(row=r, column=1, value=f"{TICKER} — RISK-ADJUSTED BUYING ENTRIES")
    t.font = Font(name="Times New Roman", bold=True, size=14, color="FFFFFF")
    t.fill = _fill("111827")
    t.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = 28; r += 1

    s = ws.cell(row=r, column=1,
        value=f"{DATE}  |  Platform / Ecosystem Tier 1: 80/20 blend  |  "
              f"LT Risk: {LT_SCORE:.1f}/5 ({risk_label(LT_SCORE)})  |  "
              f"ST Risk: {ST_SCORE:.1f}/5 ({risk_label(ST_SCORE)})  |  "
              f"Current: ${CURRENT_PRICE}")
    s.font = Font(name="Times New Roman", size=10, color="FFFFFF")
    s.fill = _fill("1F2937")
    s.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = 16; r += 1

    blank(ws, r); r += 1

    # -- RISK PROFILE --------------------------------------------------------
    sec(ws, r, "RISK PROFILE  —  Short-Term: affects position size  |  Long-Term: affects zone boundaries"); r += 1

    for col, txt in enumerate(["SHORT-TERM FACTOR","Score","Notes","LONG-TERM FACTOR","Score","Notes"], 1):
        c = ws.cell(row=r, column=col, value=txt)
        c.font = Font(name="Times New Roman", bold=True, size=10, color="FFFFFF")
        c.fill = _fill("374151" if col in (1,2,3) else "1F4E79")
        c.alignment = Alignment(horizontal="center" if col in (2,5) else "left",
                                vertical="center", wrap_text=True)
        c.border = _bd()
    ws.row_dimensions[r].height = 16; r += 1

    for i, (st, lt) in enumerate(zip(ST_FACTORS, LT_FACTORS)):
        bg_st = "F0FDF4" if i % 2 == 0 else "FFFFFF"
        bg_lt = "EFF6FF" if i % 2 == 0 else "F0F9FF"
        score_color_st = "166534" if st[1] <= 2 else ("854D0E" if st[1] <= 3 else "7F1D1D")
        score_color_lt = "166534" if lt[1] <= 2 else ("854D0E" if lt[1] <= 3 else "7F1D1D")
        for col, (val, bg, sc) in enumerate([
            (st[0], bg_st, None), (st[1], bg_st, score_color_st), (st[2], bg_st, None),
            (lt[0], bg_lt, None), (lt[1], bg_lt, score_color_lt), (lt[2], bg_lt, None),
        ], 1):
            c = ws.cell(row=r, column=col, value=val)
            c.font = Font(name="Times New Roman", bold=(col in (2,5)), size=10,
                          color=sc if sc else "000000")
            c.fill = _fill(bg)
            c.alignment = Alignment(
                horizontal="center" if col in (2,5) else "left",
                vertical="center", wrap_text=True)
            c.border = _bd()
        ws.row_dimensions[r].height = 16; r += 1

    hdr(ws, r, ["SHORT-TERM SCORE", f"{ST_SCORE:.2f} / 5  ->  {risk_label(ST_SCORE)}",
                "", "LONG-TERM SCORE", f"{LT_SCORE:.2f} / 5  ->  {risk_label(LT_SCORE)}", ""],
        bg="0F172A", fg="FFFFFF"); r += 1

    hdr(ws, r, ["Zone Discount",
                f"{ZONE_DISC*100:.2f}%  (= (LT-1)/4 x 35%)",
                "", "MoS Multiplier",
                f"{MOS_MULT:.4f}",
                f"Size Mult: {SIZE_MULT:.4f}  ->  ~{round(SIZE_MULT*100)}% of std sizing"],
        bg="1E3A5F", fg="FFFFFF"); r += 1

    blank(ws, r); r += 1

    # -- SECTION 1: BLENDING FRAMEWORK ---------------------------------------
    sec(ws, r, "SECTION 0 — BLENDING FRAMEWORK  (Tier 1 Platform/Ecosystem — 80/20)"); r += 1
    hdr(ws, r, ["Input","Value","Source","","",""]); r += 1
    blend_rows = [
        ("Tier",               "Tier 1 — Platform / Ecosystem",  "META: social graph network effects, AI ecosystem; DCF misses optionality"),
        ("Analyst Weight",     "80% (W_A)",                      "Analyst targets capture ecosystem optionality DCF cannot model"),
        ("DCF Weight",         "20% (W_D)",                      "DCF anchors extreme upside; prevents pure sentiment-driven pricing"),
        ("Street High",        f"${STREET_HIGH}",                STREET_HIGH_FIRM),
        ("Street Average",     f"${STREET_AVG}",                 "37-analyst post-Q1 2026 consensus"),
        ("Street Low",         f"${STREET_LOW}",                 STREET_LOW_FIRM),
        ("DCF Bull",           f"${DCF_BULL}",                   "9.0% WACC, 3.5% TG, 24%->8% rev growth, 42% EBIT margin"),
        ("DCF Base",           f"${DCF_BASE}",                   "9.5% WACC, 3.0% TG, 18%->7% rev growth, 38% EBIT margin"),
        ("DCF Bear",           f"${DCF_BEAR}",                   "10.5% WACC, 2.5% TG, 10%->5% rev growth, 30% EBIT (CapEx spiral)"),
    ]
    for lbl, val, src in blend_rows:
        cells(ws, r, [lbl, val, src, "", "", ""],
              aligns=["left","center","left","","",""])
        r += 1

    blank(ws, r); r += 1

    # -- SECTION 1: ZONE BOUNDARY CALCULATIONS --------------------------------
    sec(ws, r, f"SECTION 1 — ZONE BOUNDARY CALCULATIONS  "
               f"(80/20 blend x {MOS_MULT:.4f} risk multiplier)"); r += 1
    hdr(ws, r, ["Boundary","Formula","Standard (80/20)","x Risk Mult","Risk-Adjusted","Derivation"]); r += 1

    bnd_rows = [
        ("TRIM line",
         f"0.80x${STREET_HIGH} + 0.20x${DCF_BULL}",
         TRIM_S, TRIM, "TRIM",
         f"=${STREET_HIGH*0.80:.0f}+${DCF_BULL*0.20:.0f}=${TRIM_S} -> x{MOS_MULT:.3f}=${TRIM}"),
        ("HOLD line",
         f"0.80x${STREET_AVG} + 0.20x${DCF_BASE}",
         HOLD_S, HOLD, "HOLD",
         f"=${STREET_AVG*0.80:.0f}+${DCF_BASE*0.20:.0f}=${HOLD_S} -> x{MOS_MULT:.3f}=${HOLD}"),
        ("GOOD ENTRY line",
         f"0.80x${STREET_LOW} + 0.20x${DCF_BASE}",
         GE_S, GE, "GOOD ENTRY",
         f"=${STREET_LOW*0.80:.0f}+${DCF_BASE*0.20:.0f}=${GE_S} -> x{MOS_MULT:.3f}=${GE}"),
        ("ELITE BUY line",
         f"0.80x(${STREET_LOW}x0.75) + 0.20x(${DCF_BASE}x0.75)",
         EB_S, EB, "ELITE BUY",
         f"=${STREET_LOW*0.75*0.80:.0f}+${DCF_BASE*0.75*0.20:.0f}=${EB_S} -> x{MOS_MULT:.3f}=${EB}"),
        ("GENERATIONAL line",
         f"0.80x(${STREET_LOW}x0.55) + 0.20x${DCF_BEAR}",
         GEN_S, GEN, "GENERATIONAL",
         f"=${STREET_LOW*0.55*0.80:.0f}+${DCF_BEAR*0.20:.0f}=${GEN_S} -> x{MOS_MULT:.3f}=${GEN}"),
    ]
    for lbl, formula, std, adj, zone, deriv in bnd_rows:
        bg, _ = ZONE_COLORS.get(zone, ("FFFFFF","000000"))
        cells(ws, r, [lbl, formula, f"${std}", f"x{MOS_MULT:.4f}", f"${adj}", deriv],
              bg=bg, aligns=["left","left","center","center","center","left"])
        r += 1

    blank(ws, r); r += 1

    # Hard stop row
    hdr(ws, r, ["Hard Stop",
                f"DCF Bear x 0.90 = ${DCF_BEAR} x 0.90",
                f"${HARD_STOP}",
                "—",
                f"${HARD_STOP}",
                "Exit full position. No discretion. Thesis catastrophically broken."],
        bg="7F1D1D", fg="FFFFFF"); r += 1

    blank(ws, r); r += 1

    # -- SECTION 2: PRICE ANCHOR MAP -----------------------------------------
    sec(ws, r, "SECTION 2 — PRICE ANCHOR MAP  (descending)"); r += 1

    map_lines = [
        (TRIM,          f"TRIM line  (0.80x${STREET_HIGH}+0.20x${DCF_BULL}) x {MOS_MULT:.3f}",     "FEF9C3", False),
        (STREET_HIGH,   f"Street High  ({STREET_HIGH_FIRM})",                                       "FFFDE7", False),
        (796,           "52-Week High / ATH  (approx.)",                                             "FFF8E1", False),
        (None,          "--- --- --- --- --- --- --- --- --- --- --- --- ---",                       "F5F5F5", False),
        (HOLD,          f"HOLD line  (0.80x${STREET_AVG}+0.20x${DCF_BASE}) x {MOS_MULT:.3f}",      "DBEAFE", False),
        (STREET_AVG,    f"Street Average  (37-analyst consensus, post-Q1 2026)",                     "E8EEF9", False),
        (None,          "--- --- --- --- --- --- --- --- --- --- --- --- ---",                       "F5F5F5", False),
        (CURRENT_PRICE, f"★ CURRENT PRICE                                  ->  {CURRENT_ZONE}  (${round(CURRENT_PRICE - GE, 2):.2f} above GOOD ENTRY line)", "4ADE80", True),
        (None,          "--- --- --- --- --- --- --- --- --- --- --- --- ---",                       "F5F5F5", False),
        (GE,            f"GOOD ENTRY line  (0.80x${STREET_LOW}+0.20x${DCF_BASE}) x {MOS_MULT:.3f}", "DCFCE7", False),
        (STREET_LOW,    f"Street Low  ({STREET_LOW_FIRM})",                                          "E8F5E9", False),
        (DCF_BASE,      f"DCF Base Case  (9.5% WACC, 3.0% TG)",                                     "E8F5E9", False),
        (None,          "--- --- --- --- --- --- --- --- --- --- --- --- ---",                       "F5F5F5", False),
        (EB,            f"ELITE BUY line  (0.80x(${STREET_LOW}x0.75)+0.20x(${DCF_BASE}x0.75)) x {MOS_MULT:.3f}", "BBF7D0", False),
        (GEN,           f"GENERATIONAL line  (0.80x(${STREET_LOW}x0.55)+0.20x${DCF_BEAR}) x {MOS_MULT:.3f}",     "FED7AA", False),
        (DCF_BEAR,      f"DCF Bear Case  (10.5% WACC, 2.5% TG, CapEx spiral)",                     "FECACA", False),
        (HARD_STOP,     f"HARD STOP  (DCF Bear x 0.90 = ${DCF_BEAR} x 0.90)",                       "FCA5A5", False),
    ]

    for price_val, desc, bg, is_current in map_lines:
        if price_val is None:
            cells(ws, r, [desc, "", "", "", "", ""],
                  bg=bg, aligns=["left","","","","",""])
            ws.row_dimensions[r].height = 10
        else:
            price_str = f"${price_val}" if price_val else ""
            cells(ws, r, [desc, price_str, "", "", "", ""],
                  bg=bg, bold=is_current, aligns=["left","center","","","",""])
        r += 1

    blank(ws, r); r += 1

    # -- SECTION 3: CONVICTION ZONE MAP --------------------------------------
    sec(ws, r, "SECTION 3 — CONVICTION ZONE MAP  (risk-adjusted operative ranges)"); r += 1
    hdr(ws, r, ["Rating","Risk-Adj. Range","Std. Range","Position Size","Trigger","Today"]); r += 1

    zone_rows = [
        ("TRIM",               f">= ${TRIM}",        f">= ${TRIM_S}",     "Sell 25-50%",
         "At/above blended bull ceiling",                                    ""),
        ("HOLD",               f"${HOLD}-${TRIM}",   f"${HOLD_S}-${TRIM_S}", "0% new",
         "Fairly to fully valued; no new buys",                              ""),
        ("GOOD ENTRY",         f"${GE}-${HOLD}",     f"${GE_S}-${HOLD_S}", f"{ADJ_GE_SZ}% of max",
         "Below blended Street Low + DCF Base",                              f"<- ${CURRENT_PRICE}"),
        ("ELITE BUY",          f"${EB}-${GE}",       f"${EB_S}-${GE_S}",   f"{ADJ_EB_SZ}% of max",
         "Deep discount; below every analyst floor",                         ""),
        ("GENERATIONAL",       f"${GEN}-${EB}",      f"${GEN_S}-${EB_S}",  f"{ADJ_GEN_SZ}% of max",
         "Major dislocation; re-verify thesis",                              ""),
        ("PUT YOUR LIFE SAVINGS",f"<= ${GEN}",       f"<= ${GEN_S}",        f"{ADJ_PLS_SZ}% of max",
         "Panic selloff; confirm thesis before buying",                      ""),
    ]
    for z in zone_rows:
        bg, _ = ZONE_COLORS.get(z[0], ("FFFFFF","000000"))
        is_cur = "GOOD ENTRY" in z[0] and CURRENT_ZONE == "GOOD ENTRY"
        cells(ws, r, list(z), bg=CURRENT_COLOR if is_cur else bg, bold=is_cur,
              aligns=["left","center","center","center","left","center"])
        ws.row_dimensions[r].height = 18 if is_cur else 16
        r += 1

    blank(ws, r); r += 1

    # -- SECTION 4: CURRENT RATING -------------------------------------------
    sec(ws, r, "SECTION 4 — CURRENT RATING"); r += 1
    hdr(ws, r, ["Field","Value","","","",""], bg="4ADE80", fg="000000"); r += 1
    gep_diff = round(CURRENT_PRICE - GE, 2)
    hold_diff = round(HOLD - CURRENT_PRICE, 2)
    for lbl_txt, val in [
        ("Current Price",   f"${CURRENT_PRICE}  |  52W Range: $520.26 - $796.25"),
        ("Current Rating",  f"GOOD ENTRY  (${gep_diff} above GOOD ENTRY line ${GE}; ${hold_diff} below HOLD line ${HOLD})"),
        ("Risk-Adj. Zone",  f"${GE} - ${HOLD}  (std: ${GE_S} - ${HOLD_S})"),
        ("Rationale",
         f"At $635.26, META sits solidly in GOOD ENTRY zone (${GE}-${HOLD}). "
         f"${gep_diff} above the GOOD ENTRY line (${GE}) and ${hold_diff} below the HOLD line (${HOLD}). "
         f"Q1 2026 was a clean operational beat: +33% revenue, 41% operating margin, $12.4B FCF. "
         f"Post-earnings selloff was driven purely by CapEx raise narrative, not business deterioration. "
         f"1.2B Meta AI MAUs + 400M Threads MAUs represent significant unmonetized optionality. "
         f"31/38 analysts rate Buy; Street Average $834 = +31% upside from current. "
         f"MoS Multiplier 0.965 reflects low-moderate risk. Consider staged entry; tranche 1 near current levels."),
    ]:
        c1 = ws.cell(row=r, column=1, value=lbl_txt)
        c1.font = Font(name="Times New Roman", bold=True, size=10)
        c1.fill = _fill("DCFCE7")
        c1.alignment = Alignment(horizontal="left", vertical="center")
        c1.border = _bd()
        c2 = ws.cell(row=r, column=2, value=val)
        c2.font = Font(name="Times New Roman", bold=(lbl_txt == "Current Rating"), size=10)
        c2.fill = _fill("DCFCE7")
        c2.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        c2.border = _bd()
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
        for col in range(3, 7):
            ws.cell(row=r, column=col).fill = _fill("DCFCE7")
        ws.row_dimensions[r].height = 32 if lbl_txt == "Rationale" else 16
        r += 1

    blank(ws, r); r += 1

    # -- SECTION 5: POSITION SIZING ------------------------------------------
    sec(ws, r, f"SECTION 5 — POSITION SIZING  "
               f"(ST Risk {ST_SCORE:.1f}/5 -> {round(SIZE_MULT*100)}% of standard sizing)"); r += 1

    hdr(ws, r, ["Input","Value","Notes","","",""], bg="6B7280"); r += 1
    for lbl_txt, val, note in [
        ("Portfolio Total Value ($)", "", "<- Enter your total portfolio value"),
        ("Max Allocation per Stock (%)", "5%", "<- Suggested 3-7% per stock"),
        ("Full Position = Portfolio x Max Alloc.", "", "<- Portfolio x max alloc %"),
    ]:
        c1 = ws.cell(row=r, column=1, value=lbl_txt)
        c1.font = Font(name="Times New Roman", bold=True, size=10)
        c1.fill = _fill("FEF9C3")
        c1.alignment = Alignment(horizontal="left", vertical="center")
        c1.border = _bd()
        c2 = ws.cell(row=r, column=2, value=val)
        c2.font = Font(name="Times New Roman", size=10)
        c2.fill = _fill("FFFBEB")
        c2.alignment = Alignment(horizontal="center", vertical="center")
        c2.border = _bd()
        c3 = ws.cell(row=r, column=3, value=note)
        c3.font = Font(name="Times New Roman", italic=True, size=9, color="6B7280")
        c3.fill = _fill("FFFBEB")
        c3.alignment = Alignment(horizontal="left", vertical="center")
        c3.border = _bd()
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
        for col in range(4, 7): ws.cell(row=r, column=col).fill = _fill("FFFBEB")
        ws.row_dimensions[r].height = 16; r += 1

    blank(ws, r); r += 1

    hdr(ws, r, ["Rating","Std Size","Risk-Adj Size",
                "Full Position x","Example $100K/5%",""]); r += 1
    for z_label, std_sz, adj_sz, mult, example in [
        ("TRIM",                  "—",    "—",              "Sell 25-50%",       "—"),
        ("HOLD",                  "0%",   "0%",             "No new capital",    "—"),
        (f"GOOD ENTRY <- NOW",    "30%",  f"{ADJ_GE_SZ}%",  f"x {ADJ_GE_SZ/100:.2f}", f"${round(5000*ADJ_GE_SZ/100):,}"),
        ("ELITE BUY",             "50%",  f"{ADJ_EB_SZ}%",  f"x {ADJ_EB_SZ/100:.2f}", f"${round(5000*ADJ_EB_SZ/100):,}"),
        ("GENERATIONAL",          "70%",  f"{ADJ_GEN_SZ}%", f"x {ADJ_GEN_SZ/100:.2f}",f"${round(5000*ADJ_GEN_SZ/100):,}"),
        ("PUT YOUR LIFE SAVINGS", "100%", f"{ADJ_PLS_SZ}%", f"x {ADJ_PLS_SZ/100:.2f}",f"${round(5000*ADJ_PLS_SZ/100):,}"),
    ]:
        base = z_label.replace(" <- NOW","")
        bg, _ = ZONE_COLORS.get(base, ("FFFFFF","000000"))
        is_cur = "NOW" in z_label
        cells(ws, r, [z_label, std_sz, adj_sz, mult, example, ""],
              bg=CURRENT_COLOR if is_cur else bg, bold=is_cur,
              aligns=["left","center","center","center","center",""])
        r += 1

    blank(ws, r); r += 1

    # -- SECTION 5b: STAGED ENTRY PLAN ---------------------------------------
    sec(ws, r, f"SECTION 5b — STAGED ENTRY PLAN  "
               f"(GOOD ENTRY Zone: ${GE}-${HOLD}  |  Target full size: {ADJ_GE_SZ}% of max alloc.)"); r += 1
    hdr(ws, r, ["Tranche","Entry Price","Size","Cumulative","Condition","Notes"]); r += 1

    mid = round((GE + HOLD) / 2)
    for tranche, price, size, cum, cond, note, bg in [
        ("1st (initiate)",    f"~${CURRENT_PRICE}  (near zone entry)",  "10% of max", "10%",
         f"GOOD ENTRY zone confirmed; current price ${CURRENT_PRICE}",
         "Start small; CapEx narrative still an overhang", "DCFCE7"),
        ("2nd (add)",         f"~${round(CURRENT_PRICE*0.96)} (on any dip)",  "10% of max", "20%",
         f"Any pullback toward ${round(CURRENT_PRICE*0.96)} adds",
         "Add if thesis unchanged; watch Q2 setup",        "BBF7D0"),
        ("3rd (load)",        f"~${mid} (midpoint)",                    "7% of max",  f"{ADJ_GE_SZ}%",
         f"Pullback to zone midpoint ~${mid}",
         "Final tranche; re-read earnings first",          "86EFAC"),
    ]:
        cells(ws, r, [tranche, price, size, cum, cond, note], bg=bg,
              aligns=["left","center","center","center","left","left"])
        ws.row_dimensions[r].height = 20; r += 1

    note = ws.cell(row=r, column=1,
        value=f"If price drops to ELITE BUY (<=${GE}): add to {ADJ_EB_SZ}% total. "
              f"If GENERATIONAL (<=${GEN}): max at {ADJ_GEN_SZ}%. "
              f"If PUT LIFE SAVINGS (<=${GEN}): max at {ADJ_PLS_SZ}%. "
              f"Re-verify thesis at each lower zone. Hard stop: ${HARD_STOP}.")
    note.font = Font(name="Times New Roman", italic=True, size=9, color="374151")
    note.fill = _fill("F0FDF4")
    note.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    note.border = _bd()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = 24; r += 1

    blank(ws, r); r += 1

    # -- SECTION 6: EXIT TARGETS ----------------------------------------------
    sec(ws, r, "SECTION 6 — EXIT TARGETS"); r += 1
    hdr(ws, r, ["Exit","Price","Action","Hold-Through Condition","",""]); r += 1
    for exit_name, price, action, hold, bg in [
        ("First Trim",    f"${STREET_AVG}",  "Sell 25%",           "Ad impressions growth >= 15% YoY; AI tools ROI evidence emerging", "DCFCE7"),
        ("Second Trim",   f"${round((STREET_HIGH+TRIM)//2)}", "Sell 50% of remain", "CapEx generating measurable revenue uplift; Threads monetization live", "BBF7D0"),
        ("Full Reassess", f"${TRIM}",        "Re-underwrite",      "Hold only if AI CapEx thesis materially stronger than at purchase", "FEF9C3"),
    ]:
        cells(ws, r, [exit_name, price, action, hold, "", ""], bg=bg,
              aligns=["left","center","left","left","",""])
        ws.row_dimensions[r].height = 20; r += 1

    blank(ws, r); r += 1

    # -- SECTION 7: STOP LOSS ------------------------------------------------
    sec(ws, r, "SECTION 7 — STOP LOSS"); r += 1
    hdr(ws, r, ["Level","Price / Trigger","Action","","",""]); r += 1
    for level, price, action, bg in [
        ("Soft Stop",    f"~${round(GE*0.85)}  (~15% below GOOD ENTRY)", "Re-evaluate; re-read earnings before deciding",    "FEF9C3"),
        ("Hard Stop",    f"${HARD_STOP}  (DCF Bear x 0.90)",             "Exit full position — no discretion",                "FED7AA"),
        ("Thesis Stop",  "3+ checklist items flip red",                  "Exit regardless of price",                          "FECACA"),
        ("Time Stop",    "Q4 2027",                                       "Reassess if AI CapEx has shown no ROI by Q4 2027",  "F3F4F6"),
    ]:
        cells(ws, r, [level, price, action, "", "", ""], bg=bg,
              aligns=["left","center","left","","",""])
        r += 1

    blank(ws, r); r += 1

    # -- SECTION 8: THESIS MONITORING CHECKLIST ------------------------------
    sec(ws, r, "SECTION 8 — THESIS MONITORING CHECKLIST  (Exit if 3+ flip red in one quarter)"); r += 1
    hdr(ws, r, ["Metric","Threshold","Status","Last Checked","",""]); r += 1
    CHECK_BG = {"Green": "DCFCE7", "Watch": "FEF9C3", "Red": "FECACA"}
    for metric, threshold, status, status_key, checked in [
        ("Ad impressions growth YoY",      ">= 15% YoY",                    "+19% YoY",    "Green", DATE),
        ("Avg price per ad growth YoY",    ">= 10% YoY",                    "+12% YoY",    "Green", DATE),
        ("Operating margin (normalized)",  ">= 35%",                        "41% in Q1",   "Green", DATE),
        ("CapEx as % of revenue (trend)",  "Declining after 2026 peak",     "Peak ~58-62%","Watch", DATE),
        ("Reality Labs loss quarterly",    "<= $5B/quarter",                "$4.03B Q1",   "Green", DATE),
    ]:
        bg = CHECK_BG.get(status_key, "FFFFFF")
        icon = "GRN" if status_key == "Green" else ("WRN" if status_key == "Watch" else "RED")
        cells(ws, r, [metric, threshold, f"[{icon}] {status}", checked, "", ""], bg=bg,
              aligns=["left","center","center","center","",""])
        r += 1

    summ = ws.cell(row=r, column=1,
        value="Current: 4/5 green. Thesis intact. Monitor CapEx ROI quarterly. CapEx-as-%-revenue must peak and decline by 2027.")
    summ.font = Font(name="Times New Roman", bold=True, size=10)
    summ.fill = _fill("DCFCE7")
    summ.alignment = Alignment(horizontal="left", vertical="center")
    summ.border = _bd()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = 18; r += 1

    blank(ws, r); r += 1

    # Footer
    foot = ws.cell(row=r, column=1,
        value=f"Update after every earnings release.  "
              f"Re-score risk factors when thesis events occur (CapEx ROI, competitive, regulatory, FTC appeal).  "
              f"Cross-ref: META_Q1FY2026_Earnings_Update_2026-05-28.md")
    foot.font = Font(name="Times New Roman", italic=True, size=9, color="6B7280")
    foot.fill = _fill("F9FAFB")
    foot.alignment = Alignment(horizontal="left", vertical="center")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = 16


def main():
    if not os.path.exists(WORKBOOK):
        print(f"ERROR: {WORKBOOK} not found — run build_dcf.py first."); return

    wb = openpyxl.load_workbook(WORKBOOK)
    if SHEET_NAME in wb.sheetnames:
        del wb[SHEET_NAME]
    ws = wb.create_sheet(SHEET_NAME)
    build_sheet(ws)
    wb.save(WORKBOOK)

    print(f"Buying Entries sheet -> {WORKBOOK}")
    print(f"\nRisk Profile:")
    print(f"  ST Score: {ST_SCORE:.2f}/5  ({risk_label(ST_SCORE)})  -> {round(SIZE_MULT*100)}% of std sizing")
    print(f"  LT Score: {LT_SCORE:.2f}/5  ({risk_label(LT_SCORE)})  -> {ZONE_DISC*100:.2f}% zone discount")
    print(f"  MoS Multiplier: {MOS_MULT:.4f}")
    print(f"\nBlend formulas:")
    print(f"  TRIM:       0.80x${STREET_HIGH} + 0.20x${DCF_BULL} = ${TRIM_S} -> x{MOS_MULT:.3f} = ${TRIM}")
    print(f"  HOLD:       0.80x${STREET_AVG}  + 0.20x${DCF_BASE} = ${HOLD_S} -> x{MOS_MULT:.3f} = ${HOLD}")
    print(f"  GOOD ENTRY: 0.80x${STREET_LOW}  + 0.20x${DCF_BASE} = ${GE_S}   -> x{MOS_MULT:.3f} = ${GE}")
    print(f"  ELITE BUY:  0.80x${AS1}         + 0.20x${DB75}     = ${EB_S}   -> x{MOS_MULT:.3f} = ${EB}")
    print(f"  GENERATIONAL: 0.80x${AS2}       + 0.20x${DCF_BEAR} = ${GEN_S}  -> x{MOS_MULT:.3f} = ${GEN}")
    print(f"  HARD STOP:  DCF Bear x 0.90 = ${HARD_STOP}")
    print(f"\nCurrent price: ${CURRENT_PRICE}  ->  Zone: {CURRENT_ZONE}")
    print(f"  ${round(CURRENT_PRICE - GE, 2)} above GOOD ENTRY line (${GE})")
    print(f"  ${round(HOLD - CURRENT_PRICE, 2)} below HOLD line (${HOLD})")


if __name__ == "__main__":
    main()
