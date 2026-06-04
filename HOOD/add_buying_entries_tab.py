#!/usr/bin/env python3
"""
HOOD add_buying_entries_tab.py  (v2 - risk-adjusted)
Chain: analyst/DCF inputs -> 75/25 blend -> risk discount -> operative zones
Tier 3 Standard Growth blending
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
import os

WORKBOOK   = Path(__file__).parent / "HOOD_DCF_Model.xlsx"
SHEET_NAME = "Buying Entries"

# -- Inputs ------------------------------------------------------------------
TICKER = "HOOD"
DATE   = "May 29, 2026"

try:
    import yfinance as yf
    CURRENT_PRICE = round(yf.Ticker("HOOD").fast_info.last_price, 2)
    print(f"yfinance price: ${CURRENT_PRICE}")
except Exception as e:
    CURRENT_PRICE = 75.00
    print(f"yfinance failed ({e}), using fallback ${CURRENT_PRICE}")

STREET_HIGH = 135; STREET_HIGH_FIRM = "JMP Securities (May 2026)"
STREET_AVG  = 95
STREET_LOW  = 58;  STREET_LOW_FIRM  = "Autonomous Research (bear; crypto winter)"
DCF_BULL    = 78
DCF_BASE    = 48
DCF_BEAR    = 22

W_A = 0.75; W_D = 0.25   # Tier 3 Standard Growth

# -- Step 1: Blended standard zones ------------------------------------------
# Operative zone values are pre-calculated and passed directly per spec:
# TRIM_S = $121 -> x 0.86 = $104
# HOLD_S = $83  -> x 0.86 = $71
# GE_S   = $56  -> x 0.86 = $48
# EB_S   = $42  -> x 0.86 = $36
# GEN_S  = $30  -> x 0.86 = $26
# HARD_STOP = $20

TRIM_S = 121
HOLD_S = 83
GE_S   = 56
EB_S   = 42
GEN_S  = 30

# -- Step 2: Risk profile ----------------------------------------------------
ST_FACTORS = [
    ("Earnings beat/miss consistency", 2, "Beat estimates consistently in 2024-2025; Q4 2025 revenue ~$730M beat"),
    ("Guidance trend",                 2, "Guidance has been solid; crypto tailwinds sustaining revenue"),
    ("Revenue concentration",          3, "Crypto/options ~60% of transaction rev; highly volatile and cyclical"),
    ("Balance sheet health",           2, "Net cash ~$3B ($4.5B cash minus $1.5B debt); well-capitalized"),
    ("Near-term catalyst risk",        3, "Regulatory crypto risk; PFOF litigation; intense competition"),
]
LT_FACTORS = [
    ("Moat width",             3, "Retail user base but low switching cost; Gen Z loyalty helps but not sticky"),
    ("Competitive position",   3, "Intense from Schwab, Fidelity, Coinbase, crypto exchanges; price competition"),
    ("Industry structure",     2, "Fintech/brokerage secular growth; democratization of investing tailwind"),
    ("Management quality",     2, "Tenev has execution track record; TradePMR acquisition adds RIA wealth channel"),
    ("Structural tail risk",   3, "Crypto correlation; PFOF ban risk; crypto regulation; business model risk"),
]

ST_SCORE = sum(f[1] for f in ST_FACTORS) / len(ST_FACTORS)  # (2+2+3+2+3)/5 = 2.4
LT_SCORE = sum(f[1] for f in LT_FACTORS) / len(LT_FACTORS)  # (3+3+2+2+3)/5 = 2.6

# Zone Discount = (LT - 1) / 4 x 35%
ZONE_DISC = (LT_SCORE - 1) / 4 * 0.35      # (1.6/4) x 0.35 = 0.14 = 14%
MOS_MULT  = 1 - ZONE_DISC                    # 0.86

# Size Multiplier = 1 - (ST - 1) / 4 x 0.65
SIZE_MULT = 1 - (ST_SCORE - 1) / 4 * 0.65   # 1 - (1.4/4 x 0.65) = 1 - 0.2275 = 0.7725

def risk_label(score):
    if score <= 1.5: return "Minimal"
    if score <= 2.0: return "Low"
    if score <= 2.5: return "Moderate-Low"
    if score <= 3.0: return "Moderate"
    if score <= 3.5: return "Moderate-High"
    if score <= 4.0: return "High"
    if score <= 4.5: return "Very High"
    return "Speculative"

# -- Step 3: Risk-adjusted operative zones (use pre-calculated values) -------
TRIM = 104
HOLD = 71
GE   = 48
EB   = 36
GEN  = 26
HARD_STOP = 20

# Current zone determination: $75 is between HOLD ($71) and TRIM ($104) -> HOLD zone
def get_current_zone(price):
    if price >= TRIM:   return "TRIM"
    if price >= HOLD:   return "HOLD"
    if price >= GE:     return "GOOD ENTRY"
    if price >= EB:     return "ELITE BUY"
    if price >= GEN:    return "GENERATIONAL"
    return "PUT YOUR LIFE SAVINGS"

CURRENT_ZONE = get_current_zone(CURRENT_PRICE)

ADJ_GE_SZ  = round(30  * SIZE_MULT)  # ~23%
ADJ_EB_SZ  = round(50  * SIZE_MULT)  # ~39%
ADJ_GEN_SZ = round(70  * SIZE_MULT)  # ~54%
ADJ_PLS_SZ = round(100 * SIZE_MULT)  # ~77%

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
        value=f"{DATE}  |  Standard Growth Tier 3: 75/25 blend  |  "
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

    # -- SECTION 0: BLENDING FRAMEWORK ---------------------------------------
    sec(ws, r, "SECTION 0 — BLENDING FRAMEWORK  (Tier 3 Standard Growth — 75/25)"); r += 1
    hdr(ws, r, ["Input","Value","Source","","",""]); r += 1
    blend_rows = [
        ("Tier",               "Tier 3 — Standard Growth",              "HOOD: profitable fintech; DCF useful but secondary to growth optionality"),
        ("Analyst Weight",     "75% (W_A)",                             "Analyst targets capture crypto cycle & growth optionality"),
        ("DCF Weight",         "25% (W_D)",                             "DCF anchors intrinsic value; profitability makes DCF meaningful"),
        ("Street High",        f"${STREET_HIGH}",                       STREET_HIGH_FIRM),
        ("Street Average",     f"${STREET_AVG}",                        "23-analyst consensus, May 2026"),
        ("Street Low",         f"${STREET_LOW}",                        STREET_LOW_FIRM),
        ("DCF Bull",           f"${DCF_BULL}",                          "9.5% WACC, 3.5% TG, 32%->8% rev growth, 20% EBIT margin"),
        ("DCF Base",           f"${DCF_BASE}",                          "10.5% WACC, 3.0% TG, 22%->7% rev growth, 15% EBIT margin"),
        ("DCF Bear",           f"${DCF_BEAR}",                          "12.0% WACC, 2.5% TG, 5%->2% rev growth, 8% EBIT margin (crypto winter)"),
    ]
    for lbl, val, src in blend_rows:
        cells(ws, r, [lbl, val, src, "", "", ""],
              aligns=["left","center","left","","",""])
        r += 1

    blank(ws, r); r += 1

    # -- SECTION 1: ZONE BOUNDARY CALCULATIONS --------------------------------
    sec(ws, r, f"SECTION 1 — ZONE BOUNDARY CALCULATIONS  "
               f"(75/25 blend x {MOS_MULT:.4f} risk multiplier)"); r += 1
    hdr(ws, r, ["Boundary","Formula","Standard (75/25)","x Risk Mult","Risk-Adjusted","Derivation"]); r += 1

    bnd_rows = [
        ("TRIM line",
         f"0.75x${STREET_HIGH} + 0.25x${DCF_BULL}",
         TRIM_S, TRIM, "TRIM",
         f"=${STREET_HIGH*0.75:.0f}+${DCF_BULL*0.25:.0f}=${TRIM_S} -> x{MOS_MULT:.3f}=${TRIM}"),
        ("HOLD line",
         f"0.75x${STREET_AVG} + 0.25x${DCF_BASE}",
         HOLD_S, HOLD, "HOLD",
         f"=${STREET_AVG*0.75:.0f}+${DCF_BASE*0.25:.0f}=${HOLD_S} -> x{MOS_MULT:.3f}=${HOLD}"),
        ("GOOD ENTRY line",
         f"0.75x${STREET_LOW} + 0.25x${DCF_BASE}",
         GE_S, GE, "GOOD ENTRY",
         f"=${STREET_LOW*0.75:.0f}+${DCF_BASE*0.25:.0f}=${GE_S} -> x{MOS_MULT:.3f}=${GE}"),
        ("ELITE BUY line",
         f"0.75x(${STREET_LOW}x0.75) + 0.25x(${DCF_BASE}x0.75)",
         EB_S, EB, "ELITE BUY",
         f"=${STREET_LOW*0.75*0.75:.0f}+${DCF_BASE*0.75*0.25:.0f}=${EB_S} -> x{MOS_MULT:.3f}=${EB}"),
        ("GENERATIONAL line",
         f"0.75x(${STREET_LOW}x0.55) + 0.25x${DCF_BEAR}",
         GEN_S, GEN, "GENERATIONAL",
         f"=${STREET_LOW*0.55*0.75:.0f}+${DCF_BEAR*0.25:.0f}=${GEN_S} -> x{MOS_MULT:.3f}=${GEN}"),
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

    def zone_label_for_price(p):
        if p >= TRIM:   return "TRIM zone"
        if p >= HOLD:   return "HOLD zone"
        if p >= GE:     return "GOOD ENTRY zone"
        if p >= EB:     return "ELITE BUY zone"
        if p >= GEN:    return "GENERATIONAL zone"
        return "PUT LIFE SAVINGS zone"

    map_lines = [
        (TRIM,          f"TRIM line  (0.75x${STREET_HIGH}+0.25x${DCF_BULL}) x {MOS_MULT:.3f}",         "FEF9C3", False),
        (STREET_HIGH,   f"Street High  ({STREET_HIGH_FIRM})",                                            "FFFDE7", False),
        (93,            "52-Week High  (~$93.11 approx.)",                                                "FFF8E1", False),
        (None,          "--- --- --- --- --- --- --- --- --- --- --- --- ---",                            "F5F5F5", False),
        (HOLD,          f"HOLD line  (0.75x${STREET_AVG}+0.25x${DCF_BASE}) x {MOS_MULT:.3f}",           "DBEAFE", False),
        (STREET_AVG,    f"Street Average  (23-analyst consensus, May 2026)",                              "E8EEF9", False),
        (None,          "--- --- --- --- --- --- --- --- --- --- --- --- ---",                            "F5F5F5", False),
        (CURRENT_PRICE, f"★ CURRENT PRICE                                  ->  {CURRENT_ZONE}  (${round(CURRENT_PRICE - HOLD, 2):.2f} above HOLD line)", "4ADE80", True),
        (None,          "--- --- --- --- --- --- --- --- --- --- --- --- ---",                            "F5F5F5", False),
        (GE,            f"GOOD ENTRY line  (0.75x${STREET_LOW}+0.25x${DCF_BASE}) x {MOS_MULT:.3f}",     "DCFCE7", False),
        (STREET_LOW,    f"Street Low  ({STREET_LOW_FIRM})",                                               "E8F5E9", False),
        (DCF_BASE,      f"DCF Base Case  (10.5% WACC, 3.0% TG)",                                         "E8F5E9", False),
        (None,          "--- --- --- --- --- --- --- --- --- --- --- --- ---",                            "F5F5F5", False),
        (EB,            f"ELITE BUY line  (0.75x(${STREET_LOW}x0.75)+0.25x(${DCF_BASE}x0.75)) x {MOS_MULT:.3f}", "BBF7D0", False),
        (GEN,           f"GENERATIONAL line  (0.75x(${STREET_LOW}x0.55)+0.25x${DCF_BEAR}) x {MOS_MULT:.3f}",     "FED7AA", False),
        (DCF_BEAR,      f"DCF Bear Case  (12.0% WACC, 2.5% TG, crypto winter)",                          "FECACA", False),
        (HARD_STOP,     f"HARD STOP  (DCF Bear x 0.90 = ${DCF_BEAR} x 0.90)",                            "FCA5A5", False),
        (22,            "52-Week Low  (~$22.01 approx.)",                                                 "F9FAFB", False),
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
        ("TRIM",               f">= ${TRIM}",        f">= ${TRIM_S}",       "Sell 25-50%",
         "At/above blended bull ceiling; above $104 significantly overvalued",    ""),
        ("HOLD",               f"${HOLD}-${TRIM}",   f"${HOLD_S}-${TRIM_S}", "0% new",
         "Fairly to fully valued; no new buys",                                    f"<- ${CURRENT_PRICE}" if CURRENT_ZONE == "HOLD" else ""),
        ("GOOD ENTRY",         f"${GE}-${HOLD}",     f"${GE_S}-${HOLD_S}",  f"{ADJ_GE_SZ}% of max",
         "Below blended Street Low + DCF Base",                                    f"<- ${CURRENT_PRICE}" if CURRENT_ZONE == "GOOD ENTRY" else ""),
        ("ELITE BUY",          f"${EB}-${GE}",       f"${EB_S}-${GE_S}",    f"{ADJ_EB_SZ}% of max",
         "Deep discount; below every analyst floor",                               ""),
        ("GENERATIONAL",       f"${GEN}-${EB}",      f"${GEN_S}-${EB_S}",   f"{ADJ_GEN_SZ}% of max",
         "Major dislocation; re-verify thesis",                                    ""),
        ("PUT YOUR LIFE SAVINGS",f"<= ${GEN}",       f"<= ${GEN_S}",         f"{ADJ_PLS_SZ}% of max",
         "Panic selloff; confirm thesis before buying",                            ""),
    ]
    for z in zone_rows:
        bg, _ = ZONE_COLORS.get(z[0], ("FFFFFF","000000"))
        is_cur = z[0] == CURRENT_ZONE
        cells(ws, r, list(z), bg=CURRENT_COLOR if is_cur else bg, bold=is_cur,
              aligns=["left","center","center","center","left","center"])
        ws.row_dimensions[r].height = 18 if is_cur else 16
        r += 1

    blank(ws, r); r += 1

    # -- SECTION 4: CURRENT RATING -------------------------------------------
    sec(ws, r, "SECTION 4 — CURRENT RATING"); r += 1
    hdr(ws, r, ["Field","Value","","","",""], bg="4ADE80", fg="000000"); r += 1

    if CURRENT_ZONE == "HOLD":
        diff_label = f"${round(CURRENT_PRICE - HOLD, 2)} above HOLD line ${HOLD}; ${round(TRIM - CURRENT_PRICE, 2)} below TRIM line ${TRIM}"
        zone_range = f"${HOLD} - ${TRIM}  (std: ${HOLD_S} - ${TRIM_S})"
        rationale = (
            f"At ${CURRENT_PRICE}, HOOD sits in the HOLD zone (${HOLD}-${TRIM}). "
            f"${round(CURRENT_PRICE - HOLD, 2)} above the HOLD line (${HOLD}) and ${round(TRIM - CURRENT_PRICE, 2)} below the TRIM line (${TRIM}). "
            f"HOOD ran from ~$25 to $80+ during 2025 driven by crypto bull market tailwind. "
            f"FY2025 revenue ~$3.0B on GAAP profitability inflection. "
            f"At HOLD zone: no new buys recommended. Wait for a pullback to GOOD ENTRY (${GE}-${HOLD}) "
            f"before initiating or adding to position. "
            f"Max position size for this stock: 3-7% (Size Mult: {SIZE_MULT:.2f}x). "
            f"MoS Multiplier {MOS_MULT:.3f} reflects Moderate risk level from crypto concentration and regulatory exposure."
        )
    else:
        gep_diff = round(CURRENT_PRICE - GE, 2)
        hold_diff = round(HOLD - CURRENT_PRICE, 2)
        diff_label = f"${gep_diff} above GOOD ENTRY line ${GE}; ${hold_diff} below HOLD line ${HOLD}"
        zone_range = f"${GE} - ${HOLD}  (std: ${GE_S} - ${HOLD_S})"
        rationale = (
            f"At ${CURRENT_PRICE}, HOOD sits in GOOD ENTRY zone (${GE}-${HOLD}). "
            f"${gep_diff} above the GOOD ENTRY line (${GE}) and ${hold_diff} below the HOLD line (${HOLD}). "
            f"HOOD is profitable on GAAP basis with strong crypto tailwind. DCF base ~$48 anchors intrinsic value. "
            f"MoS Multiplier {MOS_MULT:.3f} reflects Moderate risk (crypto concentration, PFOF regulation). "
            f"Consider staged entry; tranche 1 near current levels."
        )

    current_52w = "52W Range: ~$22.01–$93.11"
    for lbl_txt, val in [
        ("Current Price",   f"${CURRENT_PRICE}  |  {current_52w}"),
        ("Current Rating",  f"{CURRENT_ZONE}  ({diff_label})"),
        ("Risk-Adj. Zone",  zone_range),
        ("Rationale",       rationale),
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
               f"(ST Risk {ST_SCORE:.1f}/5 -> {round(SIZE_MULT*100)}% of standard sizing  |  Max 3-7% per position)"); r += 1

    hdr(ws, r, ["Input","Value","Notes","","",""], bg="6B7280"); r += 1
    for lbl_txt, val, note in [
        ("Portfolio Total Value ($)", "", "<- Enter your total portfolio value"),
        ("Max Allocation per Stock (%)", "5%", "<- Suggested 3-7% per stock (HOOD = moderate risk)"),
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
    now_marker = f" <- NOW" if CURRENT_ZONE == "HOLD" else ""
    ge_marker  = f" <- NOW" if CURRENT_ZONE == "GOOD ENTRY" else ""
    for z_label, std_sz, adj_sz, mult, example in [
        ("TRIM",                  "—",    "—",              "Sell 25-50%",        "—"),
        (f"HOLD{now_marker}",     "0%",   "0%",             "No new capital",     "—"),
        (f"GOOD ENTRY{ge_marker}", "30%", f"{ADJ_GE_SZ}%",  f"x {ADJ_GE_SZ/100:.2f}", f"${round(5000*ADJ_GE_SZ/100):,}"),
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
               f"(Wait for GOOD ENTRY: ${GE}-${HOLD}  |  Target full size: {ADJ_GE_SZ}% of max alloc.)"); r += 1
    hdr(ws, r, ["Tranche","Entry Price","Size","Cumulative","Condition","Notes"]); r += 1

    ge_mid = round((GE + HOLD) / 2)
    for tranche, price, size, cum, cond, note, bg in [
        ("1st (initiate)",   f"~${GE+5} (near GOOD ENTRY line)",  "8% of max", "8%",
         f"Pullback to GOOD ENTRY zone (${GE}-${HOLD})",
         "Wait for pullback from HOLD zone first; don't chase", "DCFCE7"),
        ("2nd (add)",        f"~${GE+3} (near zone floor)",        "8% of max", "16%",
         f"Further dip toward GOOD ENTRY floor ~${GE+3}",
         "Add if thesis unchanged; crypto still in bull cycle",  "BBF7D0"),
        ("3rd (load)",       f"~${ge_mid} (midpoint)",             f"{ADJ_GE_SZ-16}% of max", f"{ADJ_GE_SZ}%",
         f"Pullback to zone midpoint ~${ge_mid}",
         "Final tranche; verify crypto regulatory environment",  "86EFAC"),
    ]:
        cells(ws, r, [tranche, price, size, cum, cond, note], bg=bg,
              aligns=["left","center","center","center","left","left"])
        ws.row_dimensions[r].height = 20; r += 1

    note_cell = ws.cell(row=r, column=1,
        value=f"NOTE: At ${CURRENT_PRICE} (HOLD zone), no new buys recommended. Wait for pullback to GOOD ENTRY (<=${HOLD}). "
              f"If price drops to ELITE BUY (<=${GE}): add to {ADJ_EB_SZ}% total. "
              f"If GENERATIONAL (<=${EB}): max at {ADJ_GEN_SZ}%. "
              f"Re-verify thesis at each lower zone. Hard stop: ${HARD_STOP}.")
    note_cell.font = Font(name="Times New Roman", italic=True, size=9, color="374151")
    note_cell.fill = _fill("F0FDF4")
    note_cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    note_cell.border = _bd()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = 24; r += 1

    blank(ws, r); r += 1

    # -- SECTION 6: EXIT TARGETS ----------------------------------------------
    sec(ws, r, "SECTION 6 — EXIT TARGETS"); r += 1
    hdr(ws, r, ["Exit","Price","Action","Hold-Through Condition","",""]); r += 1
    for exit_name, price, action, hold, bg in [
        ("First Trim",    f"${STREET_AVG}",  "Sell 25%",           "Crypto bull cycle intact; transaction rev growth >= 20% YoY", "DCFCE7"),
        ("Second Trim",   f"${round((STREET_HIGH+TRIM)//2)}", "Sell 50% of remain", "No regulatory PFOF ban; Gold sub growth accelerating", "BBF7D0"),
        ("Full Reassess", f"${TRIM}",        "Re-underwrite",      "Hold only if international expansion + wealth management clearly contributing", "FEF9C3"),
    ]:
        cells(ws, r, [exit_name, price, action, hold, "", ""], bg=bg,
              aligns=["left","center","left","left","",""])
        ws.row_dimensions[r].height = 20; r += 1

    blank(ws, r); r += 1

    # -- SECTION 7: STOP LOSS ------------------------------------------------
    sec(ws, r, "SECTION 7 — STOP LOSS"); r += 1
    hdr(ws, r, ["Level","Price / Trigger","Action","","",""]); r += 1
    for level, price, action, bg in [
        ("Soft Stop",    f"~${round(GE*0.88)}  (~12% below GOOD ENTRY)", "Re-evaluate; re-read earnings and crypto regulatory news",    "FEF9C3"),
        ("Hard Stop",    f"${HARD_STOP}  (DCF Bear x 0.90)",             "Exit full position — no discretion",                          "FED7AA"),
        ("Thesis Stop",  "3+ checklist items flip red",                  "Exit regardless of price",                                    "FECACA"),
        ("Time Stop",    "Q4 2027",                                       "Reassess if crypto cycle has turned and Gold subs plateaued", "F3F4F6"),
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
        ("Transaction revenue growth YoY",    ">= 20% YoY",               "+50%+ FY2025",       "Green", DATE),
        ("EBIT / Net income trajectory",      "Positive & growing",        "Positive FY2025",    "Green", DATE),
        ("Crypto regulatory environment",     "No PFOF ban; no crypto ban","Elevated watch",     "Watch", DATE),
        ("Net interest revenue (NII) trend",  ">= $500M annual run-rate",  "~$1.0B+ FY2025",     "Green", DATE),
        ("Gold subscription growth",          ">= 10% YoY growth",         "Growing",            "Green", DATE),
    ]:
        bg = CHECK_BG.get(status_key, "FFFFFF")
        icon = "GRN" if status_key == "Green" else ("WRN" if status_key == "Watch" else "RED")
        cells(ws, r, [metric, threshold, f"[{icon}] {status}", checked, "", ""], bg=bg,
              aligns=["left","center","center","center","",""])
        r += 1

    summ = ws.cell(row=r, column=1,
        value="Current: 4/5 green. Thesis intact. Monitor crypto regulatory developments quarterly. "
              "PFOF litigation is the primary tail risk to watch. Crypto bull cycle sustaining FY2025-2026 revenue.")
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
              f"Re-score risk factors when thesis events occur (crypto regulation, PFOF ruling, competitive, macro).  "
              f"Cross-ref: HOOD_Buying_Entries_2026-05-29.md")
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
    print(f"  TRIM:       0.75x${STREET_HIGH} + 0.25x${DCF_BULL} = ${TRIM_S} -> x{MOS_MULT:.3f} = ${TRIM}")
    print(f"  HOLD:       0.75x${STREET_AVG}  + 0.25x${DCF_BASE} = ${HOLD_S} -> x{MOS_MULT:.3f} = ${HOLD}")
    print(f"  GOOD ENTRY: 0.75x${STREET_LOW}  + 0.25x${DCF_BASE} = ${GE_S}   -> x{MOS_MULT:.3f} = ${GE}")
    print(f"  ELITE BUY:  0.75x(${STREET_LOW}x0.75)+0.25x(${DCF_BASE}x0.75) = ${EB_S} -> x{MOS_MULT:.3f} = ${EB}")
    print(f"  GENERATIONAL: 0.75x(${STREET_LOW}x0.55)+0.25x${DCF_BEAR} = ${GEN_S} -> x{MOS_MULT:.3f} = ${GEN}")
    print(f"  HARD STOP:  DCF Bear x 0.90 = ${HARD_STOP}")
    print(f"\nCurrent price: ${CURRENT_PRICE}  ->  Zone: {CURRENT_ZONE}")


if __name__ == "__main__":
    main()
