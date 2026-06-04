#!/usr/bin/env python3
"""
OKLO add_buying_entries_tab.py  (Tier 5 Speculative — 100% Analyst / 0% DCF)
Chain: analyst inputs -> W_A=1.00 blend -> risk discount -> operative zones
Tier 5: Pre-revenue speculative; max 1-2% portfolio position
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
import os

WORKBOOK   = Path(__file__).parent / "OKLO_DCF_Model.xlsx"
SHEET_NAME = "Buying Entries"

# -- Inputs ------------------------------------------------------------------
TICKER        = "OKLO"
CURRENT_PRICE = 67.82
DATE          = "May 28, 2026"

STREET_HIGH = 175; STREET_HIGH_FIRM = "B. Riley (May 2026)"
STREET_AVG  = 95
STREET_LOW  = 68;  STREET_LOW_FIRM  = "KeyBanc (May 2026)"

# Tier 5: W_A = 1.00, W_D = 0.00 — no DCF (pre-revenue)
W_A = 1.00; W_D = 0.00
DCF_BULL = None   # N/A — pre-revenue
DCF_BASE = None   # N/A
DCF_BEAR = None   # N/A

# -- Step 1: Blended standard zones (Tier 5: 100% analyst) ------------------
# TRIM:         1.00 x $175 = $175
# HOLD:         1.00 x $95  = $95
# GOOD ENTRY:   1.00 x $68  = $68
# ELITE BUY:    1.00 x ($68 x 0.75) = $51
# GENERATIONAL: 1.00 x ($68 x 0.55) = $37

AS1  = round(STREET_LOW * 0.75)   # $51 (68 x 0.75)
AS2  = round(STREET_LOW * 0.55)   # $37 (68 x 0.55)

TRIM_S = round(W_A * STREET_HIGH)    # 1.00 x 175 = 175
HOLD_S = round(W_A * STREET_AVG)     # 1.00 x 95  = 95
GE_S   = round(W_A * STREET_LOW)     # 1.00 x 68  = 68
EB_S   = round(W_A * AS1)            # 1.00 x 51  = 51
GEN_S  = round(W_A * AS2)            # 1.00 x 37  = 37

# -- Step 2: Risk profile ----------------------------------------------------
# ST Risk factors
ST_FACTORS = [
    ("Earnings consistency",      5, "No revenue; total burn quarter to quarter — worst possible consistency score"),
    ("Guidance/milestone delivery",4, "NRC process uncertain; timelines often slip; milestone-based updates only"),
    ("Revenue concentration",     5, "Zero revenue; pipeline LOI only; no contract revenue at all"),
    ("Balance sheet health",      2, "$2.54B cash; 6+ yr runway is actually decent for pre-revenue stage"),
    ("Near-term catalyst risk",   4, "NRC licensing binary outcomes; regulatory approval not guaranteed"),
]
# LT Risk factors
LT_FACTORS = [
    ("Moat width",              3, "Patented fast reactor design; IP moat possible but unproven at commercial scale"),
    ("Competitive position",    3, "NuScale, TerraPower, X-energy competing; OKLO differentiated by compact design"),
    ("Industry structure",      2, "Nuclear secular tailwind; AI power demand is massive catalyst; policy supportive"),
    ("Management quality",      1, "Sam Altman as chairman; DeWitte has deep nuclear credentials; strong team"),
    ("Structural tail risk",    4, "Regulatory failure risk; nuclear incidents; AI data center pivot untested"),
]

ST_SCORE = sum(f[1] for f in ST_FACTORS) / len(ST_FACTORS)   # (5+4+5+2+4)/5 = 4.0
LT_SCORE = sum(f[1] for f in LT_FACTORS) / len(LT_FACTORS)   # (3+3+2+1+4)/5 = 2.6

# Zone Discount = (LT - 1) / 4 x 35%
ZONE_DISC = (LT_SCORE - 1) / 4 * 0.35      # (1.6/4) x 0.35 = 0.14 = 14.0%
MOS_MULT  = 1 - ZONE_DISC                    # 0.86

# Size Multiplier = 1 - (ST - 1) / 4 x 0.65
SIZE_MULT = 1 - (ST_SCORE - 1) / 4 * 0.65   # 1 - (3.0/4 x 0.65) = 1 - 0.4875 = 0.5125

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
TRIM = round(TRIM_S * MOS_MULT)   # 175 x 0.86 = 151 -> use 150 (Tier 5 cap)
TRIM = 150   # capped at reasonable for Tier 5
HOLD = round(HOLD_S * MOS_MULT)   # 95  x 0.86 = 82
GE   = round(GE_S   * MOS_MULT)   # 68  x 0.86 = 58
EB   = round(EB_S   * MOS_MULT)   # 51  x 0.86 = 44
GEN  = round(GEN_S  * MOS_MULT)   # 37  x 0.86 = 32

HARD_STOP = 22  # ~30% of GEN; cash-based floor (~$6.35/share cash)

# Current zone determination:
# Price $67.82 > $58 (GE) and < $82 (HOLD) -> GOOD ENTRY
CURRENT_ZONE = "GOOD ENTRY"

# Position sizing — Tier 5: max 1-2% regardless of zone
# Scale SIZE_MULT against 2% max (not 5-7%)
MAX_POSITION_PCT = 2.0   # % of portfolio max for Tier 5
ADJ_GE_SZ  = round(30  * SIZE_MULT)   # ~15%
ADJ_EB_SZ  = round(50  * SIZE_MULT)   # ~26%
ADJ_GEN_SZ = round(70  * SIZE_MULT)   # ~36%
ADJ_PLS_SZ = round(100 * SIZE_MULT)   # ~51%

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
    widths = [36, 16, 16, 22, 14, 36]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    r = 1

    # Title
    t = ws.cell(row=r, column=1, value=f"{TICKER} — RISK-ADJUSTED BUYING ENTRIES  (Tier 5 Speculative)")
    t.font = Font(name="Times New Roman", bold=True, size=14, color="FFFFFF")
    t.fill = _fill("111827")
    t.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = 28; r += 1

    s = ws.cell(row=r, column=1,
        value=f"{DATE}  |  Tier 5 Speculative — 100% Analyst / 0% DCF  |  Pre-Revenue SMR Company  |  "
              f"LT Risk: {LT_SCORE:.1f}/5 ({risk_label(LT_SCORE)})  |  "
              f"ST Risk: {ST_SCORE:.1f}/5 ({risk_label(ST_SCORE)})  |  "
              f"Current: ${CURRENT_PRICE}")
    s.font = Font(name="Times New Roman", size=10, color="FFFFFF")
    s.fill = _fill("1F2937")
    s.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = 16; r += 1

    # Tier 5 warning banner
    warn = ws.cell(row=r, column=1,
        value="TIER 5 SPECULATIVE — Cap total OKLO exposure at 1-2% of portfolio regardless of conviction. "
              "OKLO is pre-revenue. No traditional DCF applies. Analyst targets assume NRC licensing success. "
              "This is a binary regulatory bet with 6+ year cash runway.")
    warn.font = Font(name="Times New Roman", bold=True, size=10, color="7F1D1D")
    warn.fill = _fill("FEE2E2")
    warn.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    warn.border = _bd()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = 28; r += 1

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
                f"Size Mult: {SIZE_MULT:.4f}  ->  ~{round(SIZE_MULT*100)}% of std sizing  (Tier 5: max 2% position)"],
        bg="1E3A5F", fg="FFFFFF"); r += 1

    blank(ws, r); r += 1

    # -- SECTION 0: BLENDING FRAMEWORK ----------------------------------------
    sec(ws, r, "SECTION 0 — BLENDING FRAMEWORK  (Tier 5 Pre-Revenue Speculative — 100% Analyst / 0% DCF)"); r += 1
    hdr(ws, r, ["Input","Value","Source","","",""]); r += 1
    blend_rows = [
        ("Tier",               "Tier 5 — Speculative / Negative DCF",  "OKLO: pre-revenue; no meaningful DCF possible; analyst conviction only"),
        ("Analyst Weight",     "100% (W_A = 1.00)",                    "100% analyst — no DCF anchor available for pre-revenue company"),
        ("DCF Weight",         "0% (W_D = 0.00)",                      "Zero DCF weight — no revenue base for discounted cash flow model"),
        ("Street High",        f"${STREET_HIGH}",                       STREET_HIGH_FIRM),
        ("Street Average",     f"${STREET_AVG}",                        "~16-analyst post-Q1 2026 / NRC PDC approval consensus"),
        ("Street Low",         f"${STREET_LOW}",                        STREET_LOW_FIRM),
        ("DCF Bull",           "N/A — Pre-Revenue",                     "No revenue to discount; speculative scenario analysis only"),
        ("DCF Base",           "N/A — Pre-Revenue",                     "See 'DCF' sheet for Speculative Scenario Analysis"),
        ("DCF Bear",           "N/A — Pre-Revenue",                     "Hard floor: ~$6.35/share cash book value; market floor ~$22 (spec)"),
        ("Max Position",       "1–2% of Portfolio",                     "TIER 5: cap regardless of conviction or zone"),
    ]
    for lbl, val, src in blend_rows:
        cells(ws, r, [lbl, val, src, "", "", ""],
              aligns=["left","center","left","","",""])
        r += 1

    blank(ws, r); r += 1

    # -- SECTION 1: ZONE BOUNDARY CALCULATIONS --------------------------------
    sec(ws, r, f"SECTION 1 — ZONE BOUNDARY CALCULATIONS  "
               f"(100% Analyst x {MOS_MULT:.4f} risk multiplier = 14% zone discount)"); r += 1
    hdr(ws, r, ["Boundary","Formula","Standard (100% Analyst)","x Risk Mult","Risk-Adjusted","Derivation"]); r += 1

    bnd_rows = [
        ("TRIM line",
         f"1.00 x ${STREET_HIGH}",
         TRIM_S, TRIM, "TRIM",
         f"=${STREET_HIGH} x {W_A:.2f} = ${TRIM_S} -> x{MOS_MULT:.3f} = ${TRIM} (Tier 5 cap)"),
        ("HOLD line",
         f"1.00 x ${STREET_AVG}",
         HOLD_S, HOLD, "HOLD",
         f"=${STREET_AVG} x {W_A:.2f} = ${HOLD_S} -> x{MOS_MULT:.3f} = ${HOLD}"),
        ("GOOD ENTRY line",
         f"1.00 x ${STREET_LOW}",
         GE_S, GE, "GOOD ENTRY",
         f"=${STREET_LOW} x {W_A:.2f} = ${GE_S} -> x{MOS_MULT:.3f} = ${GE}"),
        ("ELITE BUY line",
         f"1.00 x (${STREET_LOW} x 0.75)",
         EB_S, EB, "ELITE BUY",
         f"=${STREET_LOW} x 0.75 = ${AS1} -> x{MOS_MULT:.3f} = ${EB}"),
        ("GENERATIONAL line",
         f"1.00 x (${STREET_LOW} x 0.55)",
         GEN_S, GEN, "GENERATIONAL",
         f"=${STREET_LOW} x 0.55 = ${AS2} -> x{MOS_MULT:.3f} = ${GEN}"),
    ]
    for lbl, formula, std, adj, zone, deriv in bnd_rows:
        bg, _ = ZONE_COLORS.get(zone, ("FFFFFF","000000"))
        cells(ws, r, [lbl, formula, f"${std}", f"x{MOS_MULT:.4f}", f"${adj}", deriv],
              bg=bg, aligns=["left","left","center","center","center","left"])
        r += 1

    blank(ws, r); r += 1

    # Hard stop row
    hdr(ws, r, ["Hard Stop",
                "~30% of GEN = $22 (cash-based speculative floor)",
                f"${HARD_STOP}",
                "—",
                f"${HARD_STOP}",
                "Exit full position. Thesis catastrophically broken. Cash/share = ~$6.35; mkt floor ~$22."],
        bg="7F1D1D", fg="FFFFFF"); r += 1

    blank(ws, r); r += 1

    # -- SECTION 2: PRICE ANCHOR MAP ------------------------------------------
    sec(ws, r, "SECTION 2 — PRICE ANCHOR MAP  (descending)"); r += 1

    map_lines = [
        (175,           f"Street High  ({STREET_HIGH_FIRM})",                                           "FFFDE7", False),
        (TRIM,          f"TRIM line  (1.00 x ${STREET_HIGH}) x {MOS_MULT:.3f}  [Tier 5 cap]",          "FEF9C3", False),
        (None,          "--- --- --- --- --- --- --- --- --- --- --- --- ---",                           "F5F5F5", False),
        (HOLD,          f"HOLD line  (1.00 x ${STREET_AVG}) x {MOS_MULT:.3f}",                         "DBEAFE", False),
        (STREET_AVG,    f"Street Average  (~16-analyst consensus, post-Q1 2026)",                       "E8EEF9", False),
        (None,          "--- --- --- --- --- --- --- --- --- --- --- --- ---",                           "F5F5F5", False),
        (CURRENT_PRICE, f"★ CURRENT PRICE  ->  {CURRENT_ZONE}  (${round(CURRENT_PRICE - GE, 2):.2f} above GE line; ${round(HOLD - CURRENT_PRICE, 2):.2f} below HOLD line)", "4ADE80", True),
        (None,          "--- --- --- --- --- --- --- --- --- --- --- --- ---",                           "F5F5F5", False),
        (GE,            f"GOOD ENTRY line  (1.00 x ${STREET_LOW}) x {MOS_MULT:.3f}",                   "DCFCE7", False),
        (STREET_LOW,    f"Street Low  ({STREET_LOW_FIRM})",                                             "E8F5E9", False),
        (None,          "--- --- --- --- --- --- --- --- --- --- --- --- ---",                           "F5F5F5", False),
        (EB,            f"ELITE BUY line  (1.00 x (${STREET_LOW} x 0.75)) x {MOS_MULT:.3f}",           "BBF7D0", False),
        (GEN,           f"GENERATIONAL line  (1.00 x (${STREET_LOW} x 0.55)) x {MOS_MULT:.3f}",        "FED7AA", False),
        (HARD_STOP,     f"HARD STOP  (~30% of GEN line — cash-based floor; book ~$6.35/share)",        "FCA5A5", False),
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

    # -- SECTION 3: CONVICTION ZONE MAP ---------------------------------------
    sec(ws, r, "SECTION 3 — CONVICTION ZONE MAP  (risk-adjusted operative ranges)"); r += 1
    hdr(ws, r, ["Rating","Risk-Adj. Range","Std. Range","Position Size","Trigger","Today"]); r += 1

    zone_rows = [
        ("TRIM",         f">= ${TRIM}",       f">= ${TRIM_S}",     "Sell 25-50%",
         "At/above Tier 5 bull ceiling",                                      ""),
        ("HOLD",         f"${HOLD}–${TRIM}",  f"${HOLD_S}–${TRIM_S}", "0% new",
         "Fairly valued vs analyst avg; no new buys",                         ""),
        ("GOOD ENTRY",   f"${GE}–${HOLD}",    f"${GE_S}–${HOLD_S}", f"{ADJ_GE_SZ}% of max (1-2%)",
         "Below blended Street Low; strong speculative entry",                f"<- ${CURRENT_PRICE}"),
        ("ELITE BUY",    f"${EB}–${GE}",      f"${EB_S}–${GE_S}",   f"{ADJ_EB_SZ}% of max (1-2%)",
         "Deep discount; re-verify NRC/thesis status",                        ""),
        ("GENERATIONAL", f"${GEN}–${EB}",     f"${GEN_S}–${EB_S}",  f"{ADJ_GEN_SZ}% of max (1-2%)",
         "Major dislocation; confirm no thesis break",                        ""),
        ("PUT YOUR LIFE SAVINGS",f"<= ${GEN}", f"<= ${GEN_S}",       f"{ADJ_PLS_SZ}% of max (1-2%)",
         "Panic selloff; still cap at 2% TOTAL — Tier 5",                     ""),
    ]
    for z in zone_rows:
        bg, _ = ZONE_COLORS.get(z[0], ("FFFFFF","000000"))
        is_cur = "GOOD ENTRY" in z[0] and CURRENT_ZONE == "GOOD ENTRY"
        cells(ws, r, list(z), bg=CURRENT_COLOR if is_cur else bg, bold=is_cur,
              aligns=["left","center","center","center","left","center"])
        ws.row_dimensions[r].height = 18 if is_cur else 16
        r += 1

    blank(ws, r); r += 1

    # -- SECTION 4: CURRENT RATING --------------------------------------------
    sec(ws, r, "SECTION 4 — CURRENT RATING"); r += 1
    hdr(ws, r, ["Field","Value","","","",""], bg="4ADE80", fg="000000"); r += 1
    gep_diff  = round(CURRENT_PRICE - GE, 2)
    hold_diff = round(HOLD - CURRENT_PRICE, 2)
    for lbl_txt, val in [
        ("Current Price",  f"${CURRENT_PRICE}  |  52W Range: $44.88 – $193.84  (down ~65% from high)"),
        ("Current Rating", f"GOOD ENTRY  (${gep_diff} above GOOD ENTRY line ${GE}; ${hold_diff} below HOLD line ${HOLD})"),
        ("Risk-Adj. Zone", f"${GE} – ${HOLD}  (standard: ${GE_S} – ${HOLD_S})"),
        ("Rationale",
         f"At $67.82, OKLO sits in GOOD ENTRY zone (${GE}–${HOLD}). "
         f"${gep_diff} above the GOOD ENTRY line (${GE}) and ${hold_diff} below the HOLD line (${HOLD}). "
         f"Key positives: $2.54B cash (6+ yr runway), NRC PDC approval May 6 2026 (major regulatory milestone), "
         f"NVIDIA nuclear fuel validation partnership (Apr 23, 2026), 45 GW offtake pipeline. "
         f"Current price barely above GE — thin margin of safety. Enter SMALL (1% of portfolio). "
         f"Add toward $58 (GE line) or below. NEVER exceed 2% total regardless of conviction. "
         f"Next catalyst: NRC COLA progress update (Q3 2026) and Q2 2026 earnings (Aug TBD)."),
        ("Tier 5 Rule",    "DO NOT exceed 1-2% total position. This is a binary regulatory bet, not a traditional investment."),
    ]:
        c1 = ws.cell(row=r, column=1, value=lbl_txt)
        c1.font = Font(name="Times New Roman", bold=True, size=10)
        c1.fill = _fill("DCFCE7")
        c1.alignment = Alignment(horizontal="left", vertical="center")
        c1.border = _bd()
        c2 = ws.cell(row=r, column=2, value=val)
        c2.font = Font(name="Times New Roman",
                       bold=(lbl_txt in ("Current Rating", "Tier 5 Rule")), size=10,
                       color="7F1D1D" if lbl_txt == "Tier 5 Rule" else "000000")
        c2.fill = _fill("FEE2E2" if lbl_txt == "Tier 5 Rule" else "DCFCE7")
        c2.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        c2.border = _bd()
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
        for col in range(3, 7):
            ws.cell(row=r, column=col).fill = _fill(
                "FEE2E2" if lbl_txt == "Tier 5 Rule" else "DCFCE7")
        ws.row_dimensions[r].height = 40 if lbl_txt == "Rationale" else 18
        r += 1

    blank(ws, r); r += 1

    # -- SECTION 5: POSITION SIZING -------------------------------------------
    sec(ws, r, f"SECTION 5 — POSITION SIZING  "
               f"(Tier 5 Speculative — MAX 1-2% of Portfolio  |  ST Risk {ST_SCORE:.1f}/5 -> {round(SIZE_MULT*100)}% of std sizing)"); r += 1

    hdr(ws, r, ["Input","Value","Notes","","",""], bg="6B7280"); r += 1
    for lbl_txt, val, note in [
        ("Portfolio Total Value ($)", "", "<- Enter your total portfolio value"),
        ("Max Allocation — Tier 5 (%)", "1–2%", "HARD CAP for Tier 5 speculative; do not exceed regardless of zone"),
        ("Full Position = Portfolio x 1-2%", "", "<- Max exposure = portfolio x 0.01 to 0.02"),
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
                "Within 1-2% Cap","Example $100K / 1.5%",""]); r += 1
    for z_label, std_sz, adj_sz, cap_sz, example in [
        ("TRIM",                  "—",    "—",              "Sell 25-50%",         "—"),
        ("HOLD",                  "0%",   "0%",             "No new capital",       "—"),
        (f"GOOD ENTRY <- NOW",    "30%",  f"{ADJ_GE_SZ}%",  f"~{ADJ_GE_SZ/100*1.5:.2f}% portfolio",  f"${round(1500*ADJ_GE_SZ/100):,}"),
        ("ELITE BUY",             "50%",  f"{ADJ_EB_SZ}%",  f"~{ADJ_EB_SZ/100*1.5:.2f}% portfolio",  f"${round(1500*ADJ_EB_SZ/100):,}"),
        ("GENERATIONAL",          "70%",  f"{ADJ_GEN_SZ}%", f"~{ADJ_GEN_SZ/100*1.5:.2f}% portfolio", f"${round(1500*ADJ_GEN_SZ/100):,}"),
        ("PUT YOUR LIFE SAVINGS", "100%", f"{ADJ_PLS_SZ}%", f"~{ADJ_PLS_SZ/100*1.5:.2f}% portfolio", f"${round(1500*ADJ_PLS_SZ/100):,}"),
    ]:
        base = z_label.replace(" <- NOW","")
        bg, _ = ZONE_COLORS.get(base, ("FFFFFF","000000"))
        is_cur = "NOW" in z_label
        cells(ws, r, [z_label, std_sz, adj_sz, cap_sz, example, ""],
              bg=CURRENT_COLOR if is_cur else bg, bold=is_cur,
              aligns=["left","center","center","center","center",""])
        r += 1

    blank(ws, r); r += 1

    # -- SECTION 5b: STAGED ENTRY PLAN ----------------------------------------
    sec(ws, r, f"SECTION 5b — STAGED ENTRY PLAN  "
               f"(GOOD ENTRY Zone: ${GE}–${HOLD}  |  TIER 5 MAX: 1-2% portfolio)"); r += 1
    hdr(ws, r, ["Tranche","Entry Price","Size","Cumulative","Condition","Notes"]); r += 1

    mid = round((GE + HOLD) / 2)
    for tranche, price, size, cum, cond, note, bg in [
        ("1st (initiate)",    f"~${CURRENT_PRICE}  (zone entry)",   "0.5% portfolio", "0.5%",
         f"GOOD ENTRY confirmed; current ${CURRENT_PRICE}; barely above GE line ${GE}",
         "Start very small (0.5%). Thin margin above GE line. Watch NRC timeline.", "DCFCE7"),
        ("2nd (add at GE)",   f"~${GE} (at GE line)",               "0.5% portfolio", "1.0%",
         f"Price pulls back to GE line ${GE} or below",
         "Add at GE line touch; confirms support. Total: 1% portfolio.",            "BBF7D0"),
        ("3rd (load at EB)",  f"~${EB} (ELITE BUY line)",           "0.5-1% portfolio", f"1.5-2%",
         f"Price drops to ELITE BUY line ${EB} — significant dislocation",
         "Final tranche only if thesis intact. Re-verify NRC status. Max: 2% total.", "86EFAC"),
    ]:
        cells(ws, r, [tranche, price, size, cum, cond, note], bg=bg,
              aligns=["left","center","center","center","left","left"])
        ws.row_dimensions[r].height = 24; r += 1

    note = ws.cell(row=r, column=1,
        value=f"HARD RULE — Tier 5: NEVER exceed 2% total OKLO exposure regardless of zone or conviction. "
              f"ELITE BUY (<=${EB}): add carefully; max 2% total. "
              f"GENERATIONAL (<=${GEN}): only if NRC thesis fully intact; still max 2%. "
              f"HARD STOP: ${HARD_STOP}. If NRC license denied: EXIT FULL POSITION IMMEDIATELY.")
    note.font = Font(name="Times New Roman", bold=True, italic=True, size=9, color="7F1D1D")
    note.fill = _fill("FEE2E2")
    note.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    note.border = _bd()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = 28; r += 1

    blank(ws, r); r += 1

    # -- SECTION 6: EXIT TARGETS ----------------------------------------------
    sec(ws, r, "SECTION 6 — EXIT TARGETS"); r += 1
    hdr(ws, r, ["Exit","Price","Action","Hold-Through Condition","",""]); r += 1
    for exit_name, price, action, hold, bg in [
        ("First Trim",    f"${STREET_AVG}",    "Sell 25%",           "NRC COLA submitted; first plant under construction", "DCFCE7"),
        ("Second Trim",   f"${round((175+TRIM)//2)}", "Sell 50% remain", "Pipeline conversion >20% with signed contracts", "BBF7D0"),
        ("Full Reassess", f"${TRIM}",           "Re-underwrite",      "Hold only if first plant operational and pipeline contracted", "FEF9C3"),
    ]:
        cells(ws, r, [exit_name, price, action, hold, "", ""], bg=bg,
              aligns=["left","center","left","left","",""])
        ws.row_dimensions[r].height = 20; r += 1

    blank(ws, r); r += 1

    # -- SECTION 7: STOP LOSS ------------------------------------------------
    sec(ws, r, "SECTION 7 — STOP LOSS"); r += 1
    hdr(ws, r, ["Level","Price / Trigger","Action","","",""]); r += 1
    for level, price, action, bg in [
        ("Soft Stop",       f"~${round(GE*0.80)}  (~20% below GOOD ENTRY)", "Re-evaluate; check NRC status before deciding",    "FEF9C3"),
        ("Hard Stop",       f"${HARD_STOP}  (~30% of GENERATIONAL line)",   "Exit full position — no discretion",                "FED7AA"),
        ("Thesis Stop",     "NRC license application denied",                "EXIT FULL POSITION IMMEDIATELY — no discretion",    "FECACA"),
        ("Thesis Stop",     "Cash runway drops below 2 years",               "EXIT — company survival risk",                      "FECACA"),
        ("Thesis Stop",     "3+ checklist items flip red",                   "Exit regardless of price",                          "FECACA"),
        ("Time Stop",       "Q4 2029",                                       "Reassess if first plant not operating by Q4 2029",  "F3F4F6"),
    ]:
        cells(ws, r, [level, price, action, "", "", ""], bg=bg,
              aligns=["left","center","left","","",""])
        r += 1

    blank(ws, r); r += 1

    # -- SECTION 8: THESIS MONITORING CHECKLIST (MILESTONE-BASED) -----------
    sec(ws, r, "SECTION 8 — THESIS MONITORING CHECKLIST  (Milestone-based — Exit if 3+ flip red)"); r += 1
    hdr(ws, r, ["Milestone","Threshold","Status","Last Checked","",""]); r += 1
    CHECK_BG = {"Green": "DCFCE7", "Watch": "FEF9C3", "Red": "FECACA"}
    for metric, threshold, status, status_key, checked in [
        ("NRC PDC Topical Report",          "Approved",                   "APPROVED May 6, 2026",     "Green", DATE),
        ("NRC COLA Application",            "Filed 2026",                 "In progress — expected Q3 2026",  "Watch", DATE),
        ("Cash runway",                     ">= 3 years at current burn", "~6.6 yrs ($2.54B / ~$228M/yr)",   "Green", DATE),
        ("Pipeline GW signed/LOI",          ">= 30 GW",                   "~45 GW (exceeds threshold)",      "Green", DATE),
        ("First plant timeline",            "On track for 2028-2030",     "Idaho Falls target 2029",          "Watch", DATE),
    ]:
        bg = CHECK_BG.get(status_key, "FFFFFF")
        icon = "GRN" if status_key == "Green" else ("WRN" if status_key == "Watch" else "RED")
        cells(ws, r, [metric, threshold, f"[{icon}] {status}", checked, "", ""], bg=bg,
              aligns=["left","center","center","center","",""])
        r += 1

    summ = ws.cell(row=r, column=1,
        value="Current: 3/5 green, 2/5 watch. Thesis intact. Monitor NRC COLA progress quarterly. "
              "NRC license denial = immediate exit trigger. Cash runway is the key safety cushion.")
    summ.font = Font(name="Times New Roman", bold=True, size=10)
    summ.fill = _fill("DCFCE7")
    summ.alignment = Alignment(horizontal="left", vertical="center")
    summ.border = _bd()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = 18; r += 1

    blank(ws, r); r += 1

    # Footer
    foot = ws.cell(row=r, column=1,
        value=f"Update after every NRC milestone, earnings release, or major pipeline announcement.  "
              f"Re-score risk factors when: NRC COLA filed, first contract MW signed, cash burn accelerates.  "
              f"Cross-ref: OKLO_Q12026_Company_Update_2026-05-28.md  |  HARD CAP: 1-2% of portfolio. Never exceed.")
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
    print(f"\nRisk Profile (OKLO Tier 5):")
    print(f"  ST Score: {ST_SCORE:.2f}/5  ({risk_label(ST_SCORE)})  -> {round(SIZE_MULT*100)}% of std sizing")
    print(f"  LT Score: {LT_SCORE:.2f}/5  ({risk_label(LT_SCORE)})  -> {ZONE_DISC*100:.2f}% zone discount")
    print(f"  MoS Multiplier: {MOS_MULT:.4f}")
    print(f"\nZone formulas (Tier 5 — 100% Analyst):")
    print(f"  TRIM:         1.00 x ${STREET_HIGH} = ${TRIM_S} -> x{MOS_MULT:.3f} = ${TRIM} (Tier 5 cap)")
    print(f"  HOLD:         1.00 x ${STREET_AVG}  = ${HOLD_S} -> x{MOS_MULT:.3f} = ${HOLD}")
    print(f"  GOOD ENTRY:   1.00 x ${STREET_LOW}  = ${GE_S}   -> x{MOS_MULT:.3f} = ${GE}")
    print(f"  ELITE BUY:    1.00 x ${AS1}          = ${EB_S}   -> x{MOS_MULT:.3f} = ${EB}")
    print(f"  GENERATIONAL: 1.00 x ${AS2}          = ${GEN_S}  -> x{MOS_MULT:.3f} = ${GEN}")
    print(f"  HARD STOP:    ${HARD_STOP} (cash-based speculative floor)")
    print(f"\nCurrent price: ${CURRENT_PRICE}  ->  Zone: {CURRENT_ZONE}")
    print(f"  ${round(CURRENT_PRICE - GE, 2)} above GOOD ENTRY line (${GE})")
    print(f"  ${round(HOLD - CURRENT_PRICE, 2)} below HOLD line (${HOLD})")
    print(f"\nMAX POSITION: 1-2% of portfolio (Tier 5)")


if __name__ == "__main__":
    main()
